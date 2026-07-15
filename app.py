import sqlite3
import json
import os
import io
import csv
import time
import threading
import atexit
import openpyxl
import requests as req_lib
from flask import Flask, request, jsonify, render_template, send_file, Response

app = Flask(__name__)
DB_PATH = os.path.join(os.path.dirname(__file__), 'inventory.db')

# ── 테스트 모드 ───────────────────────────────────────────────────────────────
# True  : Drive / Google Sheets에서 데이터를 "받아오기"만 하고,
#         되돌려 저장(Drive 업로드 · Sheets 동기화)은 절대 하지 않음.
#         → 실제 창고 운영 데이터를 건드리지 않고 안전하게 테스트할 수 있음.
# False : 정상 운영 모드 (업로드 · 동기화 수행).
TEST_MODE = True

# 테스트 모드는 운영 프로그램(5000)과 동시에 켜둘 수 있도록 다른 포트를 사용
PORT = 5001 if TEST_MODE else 5000

# ── Size constants ──────────────────────────────────────────────────────────
SHOE_SIZES     = [str(s) for s in range(200, 305, 5)]
CLOTHING_SIZES = ['4XS', '3XS', '2XS', 'XS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL']

# ── Google Sheets config ────────────────────────────────────────────────────
SHEETS_CONFIG = os.path.join(os.path.dirname(__file__), 'sheets_config.json')
CREDENTIALS   = os.path.join(os.path.dirname(__file__), 'credentials.json')
TOKEN_FILE    = os.path.join(os.path.dirname(__file__), 'token.json')
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive.file',
]

DRIVE_DB_FILENAME = 'inventory_clearance.db'
DRIVE_API         = 'https://www.googleapis.com/drive/v3'
DRIVE_UPLOAD_API  = 'https://www.googleapis.com/upload/drive/v3'

sheets_status = {
    'enabled': False,
    'last_sync': None,
    'error': None,
}

drive_sync_status = {
    'last_upload':   None,   # 마지막 업로드 시각
    'last_download': None,   # 마지막 다운로드 시각
    'drive_modified': None,  # Drive 파일의 수정 시각
    'error': None,
    'uploading': False,
    'downloading': False,
}


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def init_db():
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS inventory (
                style_no        TEXT PRIMARY KEY,
                category        TEXT DEFAULT '',
                location        TEXT NOT NULL,
                brand           TEXT,
                name            TEXT,
                color           TEXT,
                sizes           TEXT NOT NULL DEFAULT '{}',
                note            TEXT,
                purchase_source TEXT DEFAULT '',
                purchase_price  TEXT DEFAULT '',
                created_at      TEXT DEFAULT (datetime('now', 'localtime')),
                updated_at      TEXT DEFAULT (datetime('now', 'localtime'))
            )
        """)
        # Migration: remove old NOT NULL CHECK constraint on category if present
        try:
            schema = conn.execute(
                "SELECT sql FROM sqlite_master WHERE type='table' AND name='inventory'"
            ).fetchone()
            if schema and 'CHECK(category IN' in schema[0]:
                conn.execute("ALTER TABLE inventory RENAME TO inventory_old")
                conn.execute("""
                    CREATE TABLE inventory (
                        style_no   TEXT PRIMARY KEY,
                        category   TEXT DEFAULT '',
                        location   TEXT NOT NULL,
                        brand      TEXT,
                        name       TEXT,
                        color      TEXT,
                        sizes      TEXT NOT NULL DEFAULT '{}',
                        note       TEXT,
                        created_at TEXT DEFAULT (datetime('now', 'localtime')),
                        updated_at TEXT DEFAULT (datetime('now', 'localtime'))
                    )
                """)
                conn.execute("INSERT INTO inventory SELECT * FROM inventory_old")
                conn.execute("DROP TABLE inventory_old")
                conn.commit()
        except Exception as e:
            print(f"DB migration warning: {e}")
        # Migration: add purchase columns if absent (existing DBs)
        for col in ('purchase_source', 'purchase_price'):
            try:
                conn.execute(f"ALTER TABLE inventory ADD COLUMN {col} TEXT DEFAULT ''")
            except Exception:
                pass
        conn.execute("""
            CREATE TABLE IF NOT EXISTS item_history (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                style_no        TEXT NOT NULL,
                changed_at      TEXT DEFAULT (datetime('now', 'localtime')),
                change_type     TEXT NOT NULL DEFAULT '수정',
                sizes_before    TEXT NOT NULL DEFAULT '{}',
                sizes_after     TEXT NOT NULL DEFAULT '{}',
                note            TEXT DEFAULT '',
                item_data_before TEXT DEFAULT '{}',
                item_data_after  TEXT DEFAULT '{}'
            )
        """)
        # Migrate existing table: add columns if absent
        for col in ('item_data_before', 'item_data_after'):
            try:
                conn.execute(f"ALTER TABLE item_history ADD COLUMN {col} TEXT DEFAULT '{{}}'")
            except Exception:
                pass
        # ── 반송·반품 테이블 ──────────────────────────────────────────
        # NOTE: restocked=1 은 "재고 반영 완료(+든 -든 무변경이든 처리 종료됨)"의 의미.
        #       DB 컬럼명은 기존 배포 호환을 위해 유지.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS returns (
                id                    INTEGER PRIMARY KEY AUTOINCREMENT,
                style_no              TEXT NOT NULL,
                category              TEXT DEFAULT '',
                location              TEXT DEFAULT '',
                brand                 TEXT DEFAULT '',
                name                  TEXT DEFAULT '',
                color                 TEXT DEFAULT '',
                sizes                 TEXT NOT NULL DEFAULT '{}',
                customer              TEXT DEFAULT '',
                method                TEXT DEFAULT '',
                reason                TEXT DEFAULT '',
                status                TEXT DEFAULT '미완료',
                memo                  TEXT DEFAULT '',
                images                TEXT DEFAULT '[]',
                return_date           TEXT DEFAULT '',
                restocked             INTEGER DEFAULT 0,
                exchange_new_style_no TEXT DEFAULT '',
                exchange_new_sizes    TEXT DEFAULT '{}',
                created_at            TEXT DEFAULT (datetime('now', 'localtime')),
                updated_at            TEXT DEFAULT (datetime('now', 'localtime'))
            )
        """)
        # Migration: add exchange columns if absent (existing DBs)
        for col_def in (
            "exchange_new_style_no TEXT DEFAULT ''",
            "exchange_new_sizes TEXT DEFAULT '{}'",
        ):
            col_name = col_def.split()[0]
            try:
                conn.execute(f"ALTER TABLE returns ADD COLUMN {col_def}")
            except Exception:
                pass
        # ── Indexes (10만 건+ 규모 대비) ────────────────────────────────
        # 이력: ORDER BY changed_at DESC 와 WHERE change_type / style_no 필터 가속
        # 재고: 카테고리·구역·등록일 필터 및 정렬 가속
        # 반품: 상태/처리방법 필터 및 최신순 정렬 가속
        for idx_sql in (
            "CREATE INDEX IF NOT EXISTS idx_history_changed_at ON item_history(changed_at DESC)",
            "CREATE INDEX IF NOT EXISTS idx_history_type       ON item_history(change_type)",
            "CREATE INDEX IF NOT EXISTS idx_history_style      ON item_history(style_no)",
            "CREATE INDEX IF NOT EXISTS idx_inventory_category ON inventory(category)",
            "CREATE INDEX IF NOT EXISTS idx_inventory_location ON inventory(location)",
            "CREATE INDEX IF NOT EXISTS idx_inventory_created  ON inventory(created_at)",
            "CREATE INDEX IF NOT EXISTS idx_inventory_updated  ON inventory(updated_at)",
            "CREATE INDEX IF NOT EXISTS idx_returns_created    ON returns(created_at DESC)",
            "CREATE INDEX IF NOT EXISTS idx_returns_status     ON returns(status)",
            "CREATE INDEX IF NOT EXISTS idx_returns_method     ON returns(method)",
        ):
            try:
                conn.execute(idx_sql)
            except Exception as e:
                print(f'index create warning: {e}')
        conn.commit()


# ---------- helpers ----------

def row_to_dict(row):
    d = dict(row)
    d['sizes'] = json.loads(d['sizes']) if d['sizes'] else {}
    return d


def return_row_to_dict(row):
    d = dict(row)
    d['sizes']     = json.loads(d['sizes'])  if d['sizes']  else {}
    d['images']    = json.loads(d['images']) if d['images'] else []
    d['restocked'] = bool(d['restocked'])
    d['exchange_new_sizes'] = json.loads(d.get('exchange_new_sizes') or '{}')
    d.setdefault('exchange_new_style_no', '')
    return d


def validate_item(data, is_new=True):
    errors = []
    if is_new or 'style_no' in data:
        if not data.get('style_no', '').strip():
            errors.append('제품번호는 필수입니다.')
    if is_new or 'location' in data:
        if not data.get('location', '').strip():
            errors.append('구역(위치) 정보는 필수입니다.')
    if 'sizes' in data:
        sizes = data.get('sizes', {})
        if not isinstance(sizes, dict):
            errors.append('사이즈 정보 형식이 올바르지 않습니다.')
        elif is_new and len(sizes) == 0:
            errors.append('사이즈 재고 정보는 필수입니다 (최소 1개 이상 입력).')
        else:
            for k, v in sizes.items():
                if not str(k).strip():
                    errors.append('사이즈 이름이 비어있습니다.')
                try:
                    if int(v) < 0:
                        errors.append(f'사이즈 {k} 수량은 0 이상이어야 합니다.')
                except (ValueError, TypeError):
                    errors.append(f'사이즈 {k} 수량은 숫자로 입력해야 합니다.')
    return errors


# ---------- export helpers ----------

def _build_xlsx():
    """Return an openpyxl Workbook with 신발/의류/기타 sheets."""
    with get_db() as conn:
        shoes    = [row_to_dict(r) for r in conn.execute(
            "SELECT * FROM inventory WHERE category='shoes' ORDER BY created_at ASC, style_no ASC"
        ).fetchall()]
        clothing = [row_to_dict(r) for r in conn.execute(
            "SELECT * FROM inventory WHERE category='clothing' ORDER BY created_at ASC, style_no ASC"
        ).fetchall()]
        other    = [row_to_dict(r) for r in conn.execute(
            "SELECT * FROM inventory WHERE category NOT IN ('shoes','clothing') OR category IS NULL ORDER BY created_at ASC, style_no ASC"
        ).fetchall()]

    wb = openpyxl.Workbook()
    common = ['구역', '제품번호', '브랜드', '상품명', '색상']
    tail   = ['기타사이즈', '비고', '매입처', '매입가', '등록일']

    def write_sheet(ws, items, size_cols):
        ws.append(common + size_cols + tail)
        for item in items:
            sizes   = item['sizes']
            known   = {sz: sizes[sz] for sz in size_cols if sz in sizes}
            unknown = ', '.join(f"{sz}:{qty}" for sz, qty in sizes.items()
                                if sz not in size_cols)
            row = [
                item.get('location', ''), item.get('style_no', ''),
                item.get('brand', ''),    item.get('name', ''),
                item.get('color', ''),
            ]
            row += [known.get(sz, '') for sz in size_cols]
            row += [unknown, item.get('note', ''),
                    item.get('purchase_source', ''), item.get('purchase_price', ''),
                    (item.get('created_at') or '')[:16]]
            ws.append(row)

    def write_other_sheet(ws, items):
        ws.append(common + ['사이즈별재고', '비고', '매입처', '매입가', '등록일'])
        for item in items:
            sizes_text = ', '.join(f"{sz}:{qty}" for sz, qty in item['sizes'].items())
            ws.append([
                item.get('location', ''), item.get('style_no', ''),
                item.get('brand', ''),    item.get('name', ''),
                item.get('color', ''),    sizes_text,
                item.get('note', ''),
                item.get('purchase_source', ''), item.get('purchase_price', ''),
                (item.get('created_at') or '')[:16],
            ])

    ws1 = wb.active
    ws1.title = '신발'
    write_sheet(ws1, shoes, SHOE_SIZES)

    ws2 = wb.create_sheet('의류')
    write_sheet(ws2, clothing, CLOTHING_SIZES)

    if other:
        ws3 = wb.create_sheet('기타')
        write_other_sheet(ws3, other)

    # ── 반송·반품 시트 ────────────────────────────────────
    with get_db() as conn:
        returns = [return_row_to_dict(r) for r in conn.execute(
            "SELECT * FROM returns ORDER BY created_at ASC, id ASC"
        ).fetchall()]
    if returns:
        wsr = wb.create_sheet('반송·반품')
        wsr.append(['상태', '제품번호', '구분', '구역', '브랜드', '상품명', '색상',
                    '반송사이즈/수량', '처리방법', '고객/거래처', '사유', '재고반영',
                    '반송입고일', '메모', '이미지수', '등록일'])
        for r in returns:
            catk = '신발' if r['category'] == 'shoes' else ('의류' if r['category'] == 'clothing' else '-')
            sizes_text = ', '.join(f"{sz}:{qty}" for sz, qty in r['sizes'].items())
            wsr.append([
                r['status'], r['style_no'], catk, r['location'], r['brand'], r['name'], r['color'],
                sizes_text, r['method'], r['customer'], r['reason'],
                '반영' if r['restocked'] else '미반영', r['return_date'], r['memo'],
                len(r['images']), (r['created_at'] or '')[:16],
            ])

    return wb


def _build_csv_bytes():
    """Return UTF-8 BOM CSV bytes (single sheet, sizes as text)."""
    with get_db() as conn:
        rows = [row_to_dict(r) for r in conn.execute(
            "SELECT * FROM inventory ORDER BY category, created_at ASC, style_no ASC"
        ).fetchall()]

    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(['카테고리', '구역', '제품번호', '브랜드', '상품명', '색상',
                     '사이즈별재고', '비고', '매입처', '매입가', '등록일'])
    for item in rows:
        cat        = '신발' if item['category'] == 'shoes' else ('의류' if item['category'] == 'clothing' else '-')
        sizes_text = ', '.join(f"{sz}:{qty}" for sz, qty in item['sizes'].items())
        writer.writerow([
            cat, item.get('location', ''), item.get('style_no', ''),
            item.get('brand', ''),         item.get('name', ''),
            item.get('color', ''),         sizes_text,
            item.get('note', ''),
            item.get('purchase_source', ''), item.get('purchase_price', ''),
            (item.get('created_at') or '')[:16],
        ])
    return ('\ufeff' + buf.getvalue()).encode('utf-8')


# ---------- Google 공통 인증 ----------

def _get_google_creds():
    """OAuth2 인증 객체 반환. 스코프 변경 시 자동 재인증."""
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import Request

    creds = None
    if os.path.exists(TOKEN_FILE):
        creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
        # 새 스코프가 추가된 경우 재인증
        if creds.scopes and not all(s in creds.scopes for s in SCOPES):
            print('[Auth] 새 권한 필요 → 재인증')
            creds = None

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except Exception:
                creds = None
        if not creds or not creds.valid:
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS, SCOPES)
            creds = flow.run_local_server(port=0)
        with open(TOKEN_FILE, 'w') as f:
            f.write(creds.to_json())

    return creds


# ---------- Google Drive 동기화 ----------

def _drive_headers(creds):
    """인증 헤더 반환 (토큰 만료 시 자동 갱신)."""
    from google.auth.transport.requests import Request
    if not creds.valid:
        creds.refresh(Request())
    return {'Authorization': f'Bearer {creds.token}'}


def _drive_find_file(creds):
    """Drive에서 inventory_clearance.db 파일을 검색. (file_id, modifiedTime) 반환."""
    headers = _drive_headers(creds)
    resp = req_lib.get(
        f'{DRIVE_API}/files',
        headers=headers,
        params={
            'q': f"name='{DRIVE_DB_FILENAME}' and trashed=false",
            'fields': 'files(id,name,modifiedTime)',
            'spaces': 'drive',
        },
        timeout=15,
    )
    resp.raise_for_status()
    files = resp.json().get('files', [])
    if not files:
        return None, None
    return files[0]['id'], files[0]['modifiedTime']


def drive_download_db(force=False):
    """Drive에서 DB를 다운로드. Drive 파일이 더 최신이거나 force=True 일 때만 덮어씀."""
    global drive_sync_status
    if not os.path.exists(CREDENTIALS):
        return False
    drive_sync_status['downloading'] = True
    try:
        creds = _get_google_creds()
        file_id, drive_mtime_str = _drive_find_file(creds)

        if not file_id:
            print('[Drive] Drive에 DB 없음 → 로컬 DB 사용')
            drive_sync_status['downloading'] = False
            return False

        from datetime import datetime, timezone
        drive_mtime = datetime.fromisoformat(drive_mtime_str.replace('Z', '+00:00'))
        drive_sync_status['drive_modified'] = drive_mtime.astimezone().strftime('%Y-%m-%d %H:%M')

        if not force and os.path.exists(DB_PATH):
            local_mtime = datetime.fromtimestamp(os.path.getmtime(DB_PATH), tz=timezone.utc)
            if local_mtime >= drive_mtime:
                print('[Drive] 로컬 DB가 최신 → 다운로드 건너뜀')
                drive_sync_status['downloading'] = False
                return False

        # 다운로드
        headers = _drive_headers(creds)
        resp = req_lib.get(
            f'{DRIVE_API}/files/{file_id}',
            headers=headers,
            params={'alt': 'media'},
            stream=True,
            timeout=60,
        )
        resp.raise_for_status()
        with open(DB_PATH, 'wb') as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)

        drive_sync_status['last_download'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        drive_sync_status['error'] = None
        print('[Drive] DB 다운로드 완료 ✓')
        return True

    except Exception as e:
        drive_sync_status['error'] = str(e)
        print(f'[Drive] 다운로드 오류: {e}')
        return False
    finally:
        drive_sync_status['downloading'] = False


def drive_upload_db():
    """로컬 DB를 Drive에 업로드 (종료 시 자동 호출 + 수동 호출 가능)."""
    global drive_sync_status
    if TEST_MODE:
        print('[TEST] Drive 업로드 생략 (테스트 모드)')
        return
    if not os.path.exists(CREDENTIALS) or not os.path.exists(DB_PATH):
        return
    drive_sync_status['uploading'] = True
    try:
        creds = _get_google_creds()
        file_id, _ = _drive_find_file(creds)
        headers = _drive_headers(creds)

        with open(DB_PATH, 'rb') as f:
            db_bytes = f.read()

        if file_id:
            # 기존 파일 업데이트
            resp = req_lib.patch(
                f'{DRIVE_UPLOAD_API}/files/{file_id}',
                headers={**headers, 'Content-Type': 'application/octet-stream'},
                params={'uploadType': 'media'},
                data=db_bytes,
                timeout=60,
            )
        else:
            # 새 파일 생성 (multipart)
            boundary = 'InventoryDBBoundary'
            metadata = json.dumps({'name': DRIVE_DB_FILENAME}).encode()
            body = (
                f'--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n'.encode()
                + metadata
                + f'\r\n--{boundary}\r\nContent-Type: application/octet-stream\r\n\r\n'.encode()
                + db_bytes
                + f'\r\n--{boundary}--'.encode()
            )
            resp = req_lib.post(
                f'{DRIVE_UPLOAD_API}/files',
                headers={**headers, 'Content-Type': f'multipart/related; boundary={boundary}'},
                params={'uploadType': 'multipart', 'fields': 'id'},
                data=body,
                timeout=60,
            )

        resp.raise_for_status()
        from datetime import datetime
        drive_sync_status['last_upload'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        drive_sync_status['error'] = None
        print('[Drive] DB 업로드 완료 ✓')

    except Exception as e:
        drive_sync_status['error'] = str(e)
        print(f'[Drive] 업로드 오류: {e}')
    finally:
        drive_sync_status['uploading'] = False


# ---------- Google Sheets sync ----------

def _get_gspread_client():
    """Return an authenticated gspread client."""
    import gspread
    return gspread.authorize(_get_google_creds())


def _get_spreadsheet(gc):
    """Load spreadsheet by ID saved in sheets_config.json. Returns None if not configured."""
    if not os.path.exists(SHEETS_CONFIG):
        return None
    with open(SHEETS_CONFIG) as f:
        cfg = json.load(f)
    spreadsheet_id = cfg.get('spreadsheet_id')
    if not spreadsheet_id:
        return None
    return gc.open_by_key(spreadsheet_id)


def _sync_worksheet(sh, sheet_name, items, size_cols):
    """Write items to a named worksheet (creates it if absent)."""
    import gspread

    try:
        ws = sh.worksheet(sheet_name)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=sheet_name, rows=2000, cols=60)

    common = ['구역', '제품번호', '브랜드', '상품명', '색상']
    tail   = ['기타사이즈', '비고', '매입처', '매입가', '등록일']
    headers = common + size_cols + tail

    matrix = [headers]
    for item in items:
        sizes   = item['sizes']
        known   = {sz: sizes[sz] for sz in size_cols if sz in sizes}
        unknown = ', '.join(f"{sz}:{qty}" for sz, qty in sizes.items()
                            if sz not in size_cols)
        row = [
            item.get('location', ''), item.get('style_no', ''),
            item.get('brand', ''),    item.get('name', ''),
            item.get('color', ''),
        ]
        row += [known.get(sz, '') for sz in size_cols]
        row += [unknown, item.get('note', ''),
                item.get('purchase_source', ''), item.get('purchase_price', ''),
                (item.get('created_at') or '')[:16]]
        matrix.append(row)

    ws.clear()
    ws.update(matrix, value_input_option='RAW')


def sync_to_sheets():
    """Sync all inventory to Google Sheets (called from background thread)."""
    global sheets_status
    if TEST_MODE:
        sheets_status['enabled'] = False
        sheets_status['error']   = None
        return
    if not os.path.exists(CREDENTIALS):
        sheets_status['enabled'] = False
        return

    sheets_status['enabled'] = True
    try:
        gc = _get_gspread_client()
        sh = _get_spreadsheet(gc)
        if sh is None:
            sheets_status['error'] = '스프레드시트 URL이 설정되지 않았습니다. 브라우저에서 설정해 주세요.'
            return

        with get_db() as conn:
            shoes    = [row_to_dict(r) for r in conn.execute(
                "SELECT * FROM inventory WHERE category='shoes' ORDER BY created_at ASC, style_no ASC"
            ).fetchall()]
            clothing = [row_to_dict(r) for r in conn.execute(
                "SELECT * FROM inventory WHERE category='clothing' ORDER BY created_at ASC, style_no ASC"
            ).fetchall()]

        _sync_worksheet(sh, '신발', shoes,    SHOE_SIZES)
        _sync_worksheet(sh, '의류', clothing, CLOTHING_SIZES)

        from datetime import datetime
        sheets_status['last_sync'] = datetime.now().strftime('%H:%M:%S')
        sheets_status['error']     = None
        print(f"[Sheets] 동기화 완료 ({sheets_status['last_sync']})")

    except Exception as e:
        sheets_status['error'] = str(e)
        print(f"[Sheets] 동기화 오류: {e}")


def _sheets_sync_loop():
    """Background daemon thread: sync every 60 seconds."""
    while True:
        sync_to_sheets()
        time.sleep(60)


# ---------- API ----------

def _paging_params(default_per=100, max_per=500):
    """Parse ?page=&per_page= from request; return (page, per_page, offset).
       page 는 1 이상, per_page 는 1..max_per 사이로 clamp."""
    try:    page = max(1, int(request.args.get('page', 1)))
    except (TypeError, ValueError): page = 1
    try:    per_page = int(request.args.get('per_page', default_per))
    except (TypeError, ValueError): per_page = default_per
    per_page = max(1, min(max_per, per_page))
    return page, per_page, (page - 1) * per_page


def _pagination_meta(total, page, per_page):
    pages = max(1, (total + per_page - 1) // per_page) if total > 0 else 1
    return {'total': total, 'page': page, 'per_page': per_page, 'pages': pages}


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/items', methods=['GET'])
def list_items():
    q        = request.args.get('q',        '').strip()
    category = request.args.get('category', '').strip()
    location = request.args.get('location', '').strip()
    date     = request.args.get('date',     '').strip()
    sort_dir = request.args.get('sort',     'asc').strip().lower()
    sort_by  = request.args.get('sort_by',  'created_at').strip().lower()
    if sort_by not in ('created_at', 'updated_at'):
        sort_by = 'created_at'

    where  = "WHERE 1=1"
    params = []

    if q:
        where += " AND (style_no LIKE ? OR brand LIKE ? OR name LIKE ? OR color LIKE ? OR purchase_source LIKE ?)"
        like = f'%{q}%'
        params += [like, like, like, like, like]
    if category == '__none__':
        where += " AND (category = '' OR category IS NULL)"
    elif category:
        where += " AND category = ?"
        params.append(category)
    if location:
        where += " AND location = ?"
        params.append(location)
    if date:
        where += " AND DATE(created_at) = ?"
        params.append(date)

    direction = "ASC" if sort_dir == "asc" else "DESC"
    order = f" ORDER BY {sort_by} {direction}, style_no ASC"

    page, per_page, offset = _paging_params()

    with get_db() as conn:
        total = conn.execute(f"SELECT COUNT(*) FROM inventory {where}", params).fetchone()[0]
        rows  = conn.execute(f"SELECT * FROM inventory {where} {order} LIMIT ? OFFSET ?",
                             params + [per_page, offset]).fetchall()

    return jsonify({
        'records': [row_to_dict(r) for r in rows],
        **_pagination_meta(total, page, per_page),
    })


@app.route('/api/items', methods=['POST'])
def create_item():
    data = request.get_json(force=True)
    errors = validate_item(data, is_new=True)
    if errors:
        return jsonify({'errors': errors}), 400

    style_no = data['style_no'].strip()
    sizes = {str(k).strip(): int(v) for k, v in data['sizes'].items() if int(v) > 0}
    if not sizes:
        return jsonify({'errors': ['유효한 SIZE 수량이 없습니다.']}), 400

    try:
        with get_db() as conn:
            conn.execute("""
                INSERT INTO inventory (style_no, category, location, brand, name, color, sizes, note, purchase_source, purchase_price)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                style_no,
                data.get('category', ''),
                data['location'].strip(),
                data.get('brand', ''),
                data.get('name', ''),
                data.get('color', ''),
                json.dumps(sizes, ensure_ascii=False),
                data.get('note', ''),
                data.get('purchase_source', ''),
                data.get('purchase_price', ''),
            ))
            item_snapshot = {
                'style_no': style_no, 'category': data.get('category', ''),
                'location': data['location'].strip(), 'brand': data.get('brand', ''),
                'name': data.get('name', ''), 'color': data.get('color', ''),
                'sizes': sizes, 'note': data.get('note', ''),
                'purchase_source': data.get('purchase_source', ''),
                'purchase_price':  data.get('purchase_price', ''),
            }
            conn.execute("""
                INSERT INTO item_history
                    (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
                VALUES (?, '입고', '{}', ?, ?, '{}', ?)
            """, (style_no, json.dumps(sizes, ensure_ascii=False), data.get('note', ''),
                  json.dumps(item_snapshot, ensure_ascii=False)))
            conn.commit()
        with get_db() as conn:
            row = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
        return jsonify(row_to_dict(row)), 201
    except sqlite3.IntegrityError:
        return jsonify({'errors': [f'제품번호 "{style_no}"은(는) 이미 등록되어 있습니다.']}), 409


@app.route('/api/items/<path:style_no>', methods=['GET'])
def get_item(style_no):
    with get_db() as conn:
        row = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
    if not row:
        return jsonify({'errors': ['존재하지 않는 제품번호입니다.']}), 404
    return jsonify(row_to_dict(row))


@app.route('/api/items/<path:style_no>', methods=['PUT'])
def update_item(style_no):
    with get_db() as conn:
        existing = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
    if not existing:
        return jsonify({'errors': ['존재하지 않는 제품번호입니다.']}), 404

    existing_data = row_to_dict(existing)
    sizes_before  = existing_data['sizes']

    data = request.get_json(force=True)
    errors = validate_item(data, is_new=False)
    if errors:
        return jsonify({'errors': errors}), 400

    fields      = []
    params      = []
    sizes_after = sizes_before

    if 'category' in data:
        fields.append("category=?"); params.append(data['category'])
    if 'location' in data:
        if not data['location'].strip():
            return jsonify({'errors': ['구역(위치) 정보는 비울 수 없습니다.']}), 400
        fields.append("location=?"); params.append(data['location'].strip())
    if 'brand' in data:
        fields.append("brand=?"); params.append(data['brand'])
    if 'name' in data:
        fields.append("name=?"); params.append(data['name'])
    if 'color' in data:
        fields.append("color=?"); params.append(data['color'])
    if 'sizes' in data:
        sizes_after = {str(k).strip(): int(v) for k, v in data['sizes'].items() if int(v) > 0}
        fields.append("sizes=?"); params.append(json.dumps(sizes_after, ensure_ascii=False))
    if 'note' in data:
        fields.append("note=?"); params.append(data['note'])
    if 'purchase_source' in data:
        fields.append("purchase_source=?"); params.append(data['purchase_source'])
    if 'purchase_price' in data:
        fields.append("purchase_price=?"); params.append(data['purchase_price'])

    change_type  = data.get('change_type',  '수정')
    history_note = data.get('history_note', '')

    if fields:
        # Build full after-state snapshot for history
        after_data = dict(existing_data)
        if 'category' in data: after_data['category'] = data['category']
        if 'location' in data: after_data['location'] = data['location'].strip()
        if 'brand'    in data: after_data['brand']    = data['brand']
        if 'name'     in data: after_data['name']     = data['name']
        if 'color'    in data: after_data['color']    = data['color']
        if 'note'     in data: after_data['note']     = data['note']
        if 'purchase_source' in data: after_data['purchase_source'] = data['purchase_source']
        if 'purchase_price'  in data: after_data['purchase_price']  = data['purchase_price']
        after_data['sizes'] = sizes_after

        fields.append("updated_at=datetime('now','localtime')")
        params.append(style_no)
        with get_db() as conn:
            conn.execute(f"UPDATE inventory SET {','.join(fields)} WHERE style_no=?", params)
            conn.execute("""
                INSERT INTO item_history
                    (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (style_no, change_type,
                  json.dumps(sizes_before,  ensure_ascii=False),
                  json.dumps(sizes_after,   ensure_ascii=False),
                  history_note,
                  json.dumps(existing_data, ensure_ascii=False),
                  json.dumps(after_data,    ensure_ascii=False)))
            conn.commit()

    with get_db() as conn:
        row = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
    return jsonify(row_to_dict(row))


@app.route('/api/items/<path:style_no>', methods=['DELETE'])
def delete_item(style_no):
    with get_db() as conn:
        existing = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
        if not existing:
            return jsonify({'errors': ['존재하지 않는 제품번호입니다.']}), 404
        existing_data = row_to_dict(existing)
        conn.execute("""
            INSERT INTO item_history
                (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
            VALUES (?, '삭제', ?, '{}', '', ?, '{}')
        """, (style_no,
              json.dumps(existing_data['sizes'], ensure_ascii=False),
              json.dumps(existing_data,          ensure_ascii=False)))
        conn.execute("DELETE FROM inventory WHERE style_no=?", (style_no,))
        conn.commit()
    return jsonify({'message': f'"{style_no}" 삭제 완료'})


@app.route('/api/history', methods=['GET'])
def list_all_history():
    change_type = request.args.get('type', '').strip()
    where  = "WHERE 1=1"
    params = []
    if change_type == '반품':
        # '반품 관련만' 조회: '반품', '반품-환불', '반품-교환입고', '반품-교환출고',
        # '반품-폐기', '반품-재입고', '반품-기타반영', '반품-기타차감' 등 모두 매칭.
        where += " AND change_type LIKE '반품%'"
    elif change_type:
        where += " AND change_type = ?"
        params.append(change_type)
    order = " ORDER BY changed_at DESC, id DESC"

    page, per_page, offset = _paging_params()

    with get_db() as conn:
        total = conn.execute(f"SELECT COUNT(*) FROM item_history {where}", params).fetchone()[0]
        rows  = conn.execute(f"SELECT * FROM item_history {where} {order} LIMIT ? OFFSET ?",
                             params + [per_page, offset]).fetchall()

    result = []
    for row in rows:
        d = dict(row)
        d['sizes_before']    = json.loads(d['sizes_before'])             if d['sizes_before']    else {}
        d['sizes_after']     = json.loads(d['sizes_after'])              if d['sizes_after']     else {}
        d['item_data_before'] = json.loads(d.get('item_data_before') or '{}')
        d['item_data_after']  = json.loads(d.get('item_data_after')  or '{}')
        result.append(d)
    return jsonify({
        'records': result,
        **_pagination_meta(total, page, per_page),
    })


@app.route('/api/items/<path:style_no>/history', methods=['GET'])
def get_item_history(style_no):
    with get_db() as conn:
        exists = conn.execute("SELECT 1 FROM inventory WHERE style_no=?", (style_no,)).fetchone()
        if not exists:
            return jsonify({'errors': ['존재하지 않는 제품번호입니다.']}), 404
        rows = conn.execute(
            "SELECT * FROM item_history WHERE style_no=? ORDER BY changed_at DESC, id DESC",
            (style_no,)
        ).fetchall()
    result = []
    for row in rows:
        d = dict(row)
        d['sizes_before'] = json.loads(d['sizes_before']) if d['sizes_before'] else {}
        d['sizes_after']  = json.loads(d['sizes_after'])  if d['sizes_after']  else {}
        result.append(d)
    return jsonify(result)


# ---------- 반송·반품 API ----------

def _clean_return_sizes(raw):
    sizes = {}
    for k, v in (raw or {}).items():
        try:
            iv = int(v)
        except (ValueError, TypeError):
            continue
        if iv > 0 and str(k).strip():
            sizes[str(k).strip()] = iv
    return sizes


@app.route('/api/returns', methods=['GET'])
def list_returns():
    q      = request.args.get('q',      '').strip()
    status = request.args.get('status', '').strip()
    method = request.args.get('method', '').strip()

    where  = "WHERE 1=1"
    params = []
    if q:
        where += " AND (style_no LIKE ? OR brand LIKE ? OR name LIKE ? OR color LIKE ? OR customer LIKE ?)"
        like = f'%{q}%'
        params += [like, like, like, like, like]
    if status:
        where += " AND status = ?"; params.append(status)
    if method:
        where += " AND method = ?"; params.append(method)
    order = " ORDER BY created_at DESC, id DESC"

    page, per_page, offset = _paging_params()

    with get_db() as conn:
        total = conn.execute(f"SELECT COUNT(*) FROM returns {where}", params).fetchone()[0]
        rows  = conn.execute(f"SELECT * FROM returns {where} {order} LIMIT ? OFFSET ?",
                             params + [per_page, offset]).fetchall()
    return jsonify({
        'records': [return_row_to_dict(r) for r in rows],
        **_pagination_meta(total, page, per_page),
    })


def _validate_exchange_new(conn, new_style_no, new_sizes):
    """교환 method의 새 제품 검증 — 존재 여부만 확인(수량은 완료 시점 재검증)."""
    if not new_style_no:
        return '교환 시 새 제품 제품번호는 필수입니다.'
    if not new_sizes:
        return '교환 시 새 제품 사이즈/수량을 최소 1개 입력해 주세요.'
    inv = conn.execute("SELECT 1 FROM inventory WHERE style_no=?", (new_style_no,)).fetchone()
    if not inv:
        return f'교환용 새 제품 "{new_style_no}"이(가) 재고에 존재하지 않습니다.'
    return None


@app.route('/api/returns', methods=['POST'])
def create_return():
    data     = request.get_json(force=True)
    style_no = (data.get('style_no') or '').strip()
    if not style_no:
        return jsonify({'errors': ['제품번호는 필수입니다.']}), 400

    sizes = _clean_return_sizes(data.get('sizes'))
    if not sizes:
        return jsonify({'errors': ['반송·반품 사이즈/수량을 최소 1개 입력해 주세요.']}), 400

    images = data.get('images') or []
    if not isinstance(images, list):
        images = []

    method       = data.get('method', '') or ''
    new_style_no = (data.get('exchange_new_style_no') or '').strip()
    new_sizes    = _clean_return_sizes(data.get('exchange_new_sizes'))

    with get_db() as conn:
        if method == '교환':
            err = _validate_exchange_new(conn, new_style_no, new_sizes)
            if err:
                return jsonify({'errors': [err]}), 400
        cur = conn.execute("""
            INSERT INTO returns (style_no, category, location, brand, name, color, sizes,
                                 customer, method, reason, status, memo, images, return_date, restocked,
                                 exchange_new_style_no, exchange_new_sizes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?)
        """, (
            style_no, data.get('category', ''), data.get('location', ''),
            data.get('brand', ''), data.get('name', ''), data.get('color', ''),
            json.dumps(sizes, ensure_ascii=False),
            data.get('customer', ''), method, data.get('reason', ''),
            data.get('status', '미완료') or '미완료', data.get('memo', ''),
            json.dumps(images, ensure_ascii=False), data.get('return_date', ''),
            new_style_no, json.dumps(new_sizes, ensure_ascii=False),
        ))
        conn.commit()
        row = conn.execute("SELECT * FROM returns WHERE id=?", (cur.lastrowid,)).fetchone()
    return jsonify(return_row_to_dict(row)), 201


@app.route('/api/returns/<int:rid>', methods=['GET'])
def get_return(rid):
    with get_db() as conn:
        row = conn.execute("SELECT * FROM returns WHERE id=?", (rid,)).fetchone()
    if not row:
        return jsonify({'errors': ['존재하지 않는 기록입니다.']}), 404
    return jsonify(return_row_to_dict(row))


@app.route('/api/returns/<int:rid>', methods=['PUT'])
def update_return(rid):
    with get_db() as conn:
        existing = conn.execute("SELECT * FROM returns WHERE id=?", (rid,)).fetchone()
    if not existing:
        return jsonify({'errors': ['존재하지 않는 기록입니다.']}), 404
    existing_data = return_row_to_dict(existing)
    locked = bool(existing_data.get('restocked'))

    data   = request.get_json(force=True)
    # 완료(재고 반영 완료) 상태에서는 재고에 영향 있는 코어 필드 편집 금지.
    # 사후 조정 가능한 필드만 허용: memo / customer / return_date / images / reason.
    ALLOWED_WHEN_LOCKED = {'memo', 'customer', 'return_date', 'images', 'reason'}
    if locked:
        blocked = [k for k in data.keys() if k not in ALLOWED_WHEN_LOCKED]
        if blocked:
            return jsonify({'errors': [f'재고 반영이 완료된 기록은 수정할 수 없습니다. (수정 불가 필드: {", ".join(blocked)})']}), 400

    fields = []
    params = []
    for col in ('style_no', 'category', 'location', 'brand', 'name', 'color',
                'customer', 'method', 'reason', 'status', 'memo', 'return_date',
                'exchange_new_style_no'):
        if col in data:
            fields.append(f"{col}=?"); params.append(data[col])
    if 'sizes' in data:
        fields.append("sizes=?"); params.append(json.dumps(_clean_return_sizes(data.get('sizes')), ensure_ascii=False))
    if 'exchange_new_sizes' in data:
        fields.append("exchange_new_sizes=?")
        params.append(json.dumps(_clean_return_sizes(data.get('exchange_new_sizes')), ensure_ascii=False))
    if 'images' in data:
        imgs = data.get('images') or []
        if not isinstance(imgs, list):
            imgs = []
        fields.append("images=?"); params.append(json.dumps(imgs, ensure_ascii=False))

    # 교환 method로 변경/유지될 경우 새 제품 존재 검증
    if not locked:
        merged_method = data.get('method', existing_data.get('method', ''))
        if merged_method == '교환':
            new_style_no = (data.get('exchange_new_style_no', existing_data.get('exchange_new_style_no', '')) or '').strip()
            new_sizes    = data.get('exchange_new_sizes', existing_data.get('exchange_new_sizes', {}))
            new_sizes    = _clean_return_sizes(new_sizes)
            with get_db() as conn:
                err = _validate_exchange_new(conn, new_style_no, new_sizes)
            if err:
                return jsonify({'errors': [err]}), 400

    if fields:
        fields.append("updated_at=datetime('now','localtime')")
        params.append(rid)
        with get_db() as conn:
            conn.execute(f"UPDATE returns SET {','.join(fields)} WHERE id=?", params)
            conn.commit()

    with get_db() as conn:
        row = conn.execute("SELECT * FROM returns WHERE id=?", (rid,)).fetchone()
    return jsonify(return_row_to_dict(row))


@app.route('/api/returns/<int:rid>', methods=['DELETE'])
def delete_return(rid):
    with get_db() as conn:
        existing = conn.execute("SELECT 1 FROM returns WHERE id=?", (rid,)).fetchone()
        if not existing:
            return jsonify({'errors': ['존재하지 않는 기록입니다.']}), 404
        conn.execute("DELETE FROM returns WHERE id=?", (rid,))
        conn.commit()
    return jsonify({'message': '삭제 완료'})


# ---------- 재고 증감 헬퍼 (트랜잭션 내부에서 호출) ----------

def _apply_add(conn, style_no, delta_sizes, rec, change_type, note):
    """재고 +N. 없는 style_no는 신규 생성 (반품 카테고리/구역 정보 이관)."""
    inv = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
    if inv:
        inv_data = row_to_dict(inv)
        before   = dict(inv_data['sizes'])
        after    = dict(before)
        for sz, qty in delta_sizes.items():
            after[sz] = int(after.get(sz, 0)) + int(qty)
        after_full = dict(inv_data); after_full['sizes'] = after
        conn.execute("UPDATE inventory SET sizes=?, updated_at=datetime('now','localtime') WHERE style_no=?",
                     (json.dumps(after, ensure_ascii=False), style_no))
        conn.execute("""
            INSERT INTO item_history
                (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (style_no, change_type,
              json.dumps(before, ensure_ascii=False), json.dumps(after, ensure_ascii=False),
              note, json.dumps(inv_data, ensure_ascii=False), json.dumps(after_full, ensure_ascii=False)))
    else:
        new_data = {
            'style_no': style_no, 'category': rec.get('category', ''),
            'location': rec.get('location', '') or '미지정', 'brand': rec.get('brand', ''),
            'name': rec.get('name', ''), 'color': rec.get('color', ''),
            'sizes': delta_sizes, 'note': '반송·반품 처리로 신규 생성',
            'purchase_source': '', 'purchase_price': '',
        }
        conn.execute("""
            INSERT INTO inventory (style_no, category, location, brand, name, color, sizes, note)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (style_no, new_data['category'], new_data['location'], new_data['brand'],
              new_data['name'], new_data['color'], json.dumps(delta_sizes, ensure_ascii=False), new_data['note']))
        conn.execute("""
            INSERT INTO item_history
                (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
            VALUES (?, ?, '{}', ?, ?, '{}', ?)
        """, (style_no, change_type,
              json.dumps(delta_sizes, ensure_ascii=False), note,
              json.dumps(new_data, ensure_ascii=False)))


def _apply_subtract(conn, style_no, delta_sizes, change_type, note):
    """재고 −N. 없거나 부족하면 에러 문자열 반환, 성공 시 None."""
    inv = conn.execute("SELECT * FROM inventory WHERE style_no=?", (style_no,)).fetchone()
    if not inv:
        return f'제품 "{style_no}"이(가) 재고에 존재하지 않습니다.'
    inv_data = row_to_dict(inv)
    before   = dict(inv_data['sizes'])
    # 재고 충분성 검증
    lacking = []
    for sz, qty in delta_sizes.items():
        have = int(before.get(sz, 0))
        if have < int(qty):
            lacking.append(f'{sz}({have}<{qty})')
    if lacking:
        return f'제품 "{style_no}"의 재고가 부족합니다: {", ".join(lacking)}'
    after = dict(before)
    for sz, qty in delta_sizes.items():
        after[sz] = int(after.get(sz, 0)) - int(qty)
        if after[sz] == 0:
            del after[sz]
    after_full = dict(inv_data); after_full['sizes'] = after
    conn.execute("UPDATE inventory SET sizes=?, updated_at=datetime('now','localtime') WHERE style_no=?",
                 (json.dumps(after, ensure_ascii=False), style_no))
    conn.execute("""
        INSERT INTO item_history
            (style_no, change_type, sizes_before, sizes_after, note, item_data_before, item_data_after)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (style_no, change_type,
          json.dumps(before, ensure_ascii=False), json.dumps(after, ensure_ascii=False),
          note, json.dumps(inv_data, ensure_ascii=False), json.dumps(after_full, ensure_ascii=False)))
    return None


# ---------- 통합 처리 엔드포인트 ----------
# method + mode 매트릭스 (허용 조합)
_ALLOWED = {
    '환불':  {'restock'},
    '재입고': {'restock'},
    '교환':  {'exchange'},
    '폐기':  {'dispose'},
    '기타':  {'other-add', 'other-subtract', 'other-none'},
}

@app.route('/api/returns/<int:rid>/process', methods=['POST'])
def process_return(rid):
    """반품 method + 요청 mode 에 따라 재고 반영. 실패 시 트랜잭션 롤백."""
    payload = request.get_json(force=True, silent=True) or {}
    mode    = (payload.get('mode') or '').strip()

    with get_db() as conn:
        row = conn.execute("SELECT * FROM returns WHERE id=?", (rid,)).fetchone()
        if not row:
            return jsonify({'errors': ['존재하지 않는 기록입니다.']}), 404
        rec = return_row_to_dict(row)
        if rec['restocked']:
            return jsonify({'errors': ['이미 처리가 완료된 기록입니다.']}), 400

        method = rec.get('method', '') or ''
        if method not in _ALLOWED:
            return jsonify({'errors': [f'처리방법 "{method or "-"}" 은(는) 자동 처리할 수 없습니다. 처리방법을 지정해 주세요.']}), 400
        if mode not in _ALLOWED[method]:
            return jsonify({'errors': [f'처리방법 "{method}" 에는 mode "{mode}" 를 사용할 수 없습니다. (허용: {", ".join(sorted(_ALLOWED[method]))})']}), 400

        style_no  = rec['style_no']
        add_sizes = rec['sizes']
        customer  = rec.get('customer') or '-'

        try:
            if mode == 'restock':
                # 환불 or 재입고 → +N
                ct = '반품-환불' if method == '환불' else '반품-재입고'
                note = f'{method} 처리 (고객/거래처: {customer})'
                _apply_add(conn, style_no, add_sizes, rec, ct, note)

            elif mode == 'exchange':
                new_style = (rec.get('exchange_new_style_no') or '').strip()
                new_sizes = rec.get('exchange_new_sizes') or {}
                err = _validate_exchange_new(conn, new_style, new_sizes)
                if err:
                    conn.rollback()
                    return jsonify({'errors': [err]}), 400
                # 새 제품 재고 충분성 재검증 및 -M
                sub_note = f'교환 처리 - 새 제품 출고 (반품건 id={rid}, 고객/거래처: {customer})'
                sub_err = _apply_subtract(conn, new_style, new_sizes, '반품-교환출고', sub_note)
                if sub_err:
                    conn.rollback()
                    return jsonify({'errors': [f'교환 불가: {sub_err}']}), 400
                # 반품분 +N
                add_note = f'교환 처리 - 반품 입고 (새 제품: {new_style}, 고객/거래처: {customer})'
                _apply_add(conn, style_no, add_sizes, rec, '반품-교환입고', add_note)

            elif mode == 'dispose':
                sub_note = f'폐기 완료 처리 (반품건 id={rid}, 고객/거래처: {customer})'
                sub_err = _apply_subtract(conn, style_no, add_sizes, '반품-폐기', sub_note)
                if sub_err:
                    conn.rollback()
                    return jsonify({'errors': [f'폐기 불가: {sub_err}']}), 400

            elif mode == 'other-add':
                note = f'기타 처리 - 재고 반영 (사유: {rec.get("reason") or "-"}, 메모: {rec.get("memo") or "-"})'
                _apply_add(conn, style_no, add_sizes, rec, '반품-기타반영', note)

            elif mode == 'other-subtract':
                note = f'기타 처리 - 재고 차감 (사유: {rec.get("reason") or "-"}, 메모: {rec.get("memo") or "-"})'
                sub_err = _apply_subtract(conn, style_no, add_sizes, '반품-기타차감', note)
                if sub_err:
                    conn.rollback()
                    return jsonify({'errors': [f'차감 불가: {sub_err}']}), 400

            elif mode == 'other-none':
                pass  # 재고 무변경 완료

            conn.execute("UPDATE returns SET restocked=1, status='완료', updated_at=datetime('now','localtime') WHERE id=?", (rid,))
            conn.commit()
        except Exception as e:
            conn.rollback()
            return jsonify({'errors': [f'처리 중 오류: {e}']}), 500

        row = conn.execute("SELECT * FROM returns WHERE id=?", (rid,)).fetchone()
    return jsonify(return_row_to_dict(row))




@app.route('/api/locations', methods=['GET'])
def list_locations():
    with get_db() as conn:
        rows = conn.execute("SELECT DISTINCT location FROM inventory ORDER BY location").fetchall()
    return jsonify([r['location'] for r in rows])


@app.route('/api/stats', methods=['GET'])
def stats():
    with get_db() as conn:
        total     = conn.execute("SELECT COUNT(*) as c FROM inventory").fetchone()['c']
        shoes     = conn.execute("SELECT COUNT(*) as c FROM inventory WHERE category='shoes'").fetchone()['c']
        clothing  = conn.execute("SELECT COUNT(*) as c FROM inventory WHERE category='clothing'").fetchone()['c']
        locations = conn.execute("SELECT COUNT(DISTINCT location) as c FROM inventory").fetchone()['c']
        returns_total   = conn.execute("SELECT COUNT(*) as c FROM returns").fetchone()['c']
        returns_pending = conn.execute("SELECT COUNT(*) as c FROM returns WHERE status != '완료'").fetchone()['c']
    return jsonify({'total': total, 'shoes': shoes, 'clothing': clothing, 'locations': locations,
                    'returns_total': returns_total, 'returns_pending': returns_pending})


@app.route('/api/drive/status', methods=['GET'])
def drive_status_api():
    return jsonify({
        **drive_sync_status,
        'configured': os.path.exists(CREDENTIALS),
        'test_mode':  TEST_MODE,
    })


@app.route('/api/drive/upload', methods=['POST'])
def drive_upload_api():
    """수동 업로드 (백그라운드 스레드로 실행)."""
    if TEST_MODE:
        return jsonify({'error': '테스트 모드에서는 업로드가 비활성화되어 있습니다.'}), 403
    if drive_sync_status.get('uploading') or drive_sync_status.get('downloading'):
        return jsonify({'error': '이미 동기화 중입니다.'}), 409
    t = threading.Thread(target=drive_upload_db, daemon=True)
    t.start()
    return jsonify({'ok': True, 'message': '업로드를 시작했습니다.'})


@app.route('/api/drive/download', methods=['POST'])
def drive_download_api():
    """수동 다운로드 (force=true 이면 타임스탬프 무시하고 덮어씀)."""
    if drive_sync_status.get('uploading') or drive_sync_status.get('downloading'):
        return jsonify({'error': '이미 동기화 중입니다.'}), 409
    force = request.get_json(force=True, silent=True) or {}
    force_flag = bool(force.get('force', False))

    def _do_download():
        drive_download_db(force=force_flag)
        init_db()  # 다운로드 후 마이그레이션 보장

    t = threading.Thread(target=_do_download, daemon=True)
    t.start()
    return jsonify({'ok': True, 'message': '다운로드를 시작했습니다. 완료 후 페이지를 새로고침하세요.'})


@app.route('/api/shutdown', methods=['POST'])
def shutdown():
    """Drive 업로드 후 서버 종료."""
    def _do_shutdown():
        time.sleep(0.5)   # 응답이 브라우저에 도달할 때까지 대기
        drive_upload_db()
        time.sleep(0.3)
        os._exit(0)       # atexit 중복 실행 없이 즉시 종료
    t = threading.Thread(target=_do_shutdown, daemon=False)
    t.start()
    return jsonify({'ok': True})


@app.route('/api/sheets/status', methods=['GET'])
def sheets_status_api():
    cfg = {}
    if os.path.exists(SHEETS_CONFIG):
        with open(SHEETS_CONFIG) as f:
            cfg = json.load(f)
    return jsonify({**sheets_status, 'spreadsheet_url': cfg.get('url', ''), 'test_mode': TEST_MODE})


@app.route('/api/sheets/config', methods=['POST'])
def sheets_config_api():
    """Save spreadsheet URL (extract ID from URL)."""
    data = request.get_json(force=True)
    url  = (data.get('url') or '').strip()
    if not url:
        return jsonify({'error': 'URL을 입력해 주세요.'}), 400

    # Extract spreadsheet ID from URL: /spreadsheets/d/<ID>/
    import re
    m = re.search(r'/spreadsheets/d/([a-zA-Z0-9_-]+)', url)
    if not m:
        return jsonify({'error': '유효한 Google Sheets URL이 아닙니다.'}), 400

    spreadsheet_id = m.group(1)
    cfg = {'spreadsheet_id': spreadsheet_id, 'url': url}
    with open(SHEETS_CONFIG, 'w') as f:
        json.dump(cfg, f, indent=2)

    # Reset last_sync so next loop picks it up immediately
    sheets_status['last_sync'] = None
    sheets_status['error']     = None
    return jsonify({'ok': True, 'spreadsheet_id': spreadsheet_id})


@app.route('/api/export')
def export_items():
    fmt = request.args.get('format', 'xlsx').lower()

    if fmt == 'csv':
        data = _build_csv_bytes()
        return Response(
            data,
            mimetype='text/csv; charset=utf-8',
            headers={'Content-Disposition': 'attachment; filename=inventory.csv'},
        )

    # xlsx (default)
    wb  = _build_xlsx()
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='inventory.xlsx',
    )


if __name__ == '__main__':
    # Werkzeug debug 모드에서 child process에서만 실행
    is_main_process = not app.debug or os.environ.get('WERKZEUG_RUN_MAIN') == 'true'

    if is_main_process and os.path.exists(CREDENTIALS):
        print('[Drive] 시작 시 Drive에서 최신 DB 확인 중...')
        downloaded = drive_download_db()
        if downloaded:
            print('[Drive] Drive에서 최신 DB를 다운로드했습니다.')

    init_db()

    if is_main_process:
        # 종료 시 자동 업로드 (테스트 모드에서는 등록하지 않음)
        if os.path.exists(CREDENTIALS) and not TEST_MODE:
            atexit.register(drive_upload_db)
            print('[Drive] 종료 시 자동 업로드 등록됨')

        # Google Sheets 백그라운드 싱크
        t = threading.Thread(target=_sheets_sync_loop, daemon=True)
        t.start()
        if os.path.exists(CREDENTIALS):
            print('[Sheets] 구글 스프레드시트 동기화 활성화 (1분 간격)')
        else:
            print('[Sheets] credentials.json 없음 → 동기화 비활성')

    if TEST_MODE:
        print('=' * 56)
        print('  [TEST MODE] Drive/Sheets에서 받아오기만 하며,')
        print('     업로드/동기화(저장)은 하지 않습니다.')
        print('=' * 56)
    print(f'재고 관리 시스템 시작: http://127.0.0.1:{PORT}')
    app.run(debug=True, host='0.0.0.0', port=PORT)
