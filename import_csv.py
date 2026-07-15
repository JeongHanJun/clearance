"""
CSV 데이터를 inventory.db 에 임포트하는 스크립트.
python import_csv.py
"""
import csv
import json
import sqlite3
import os
import sys

DB_PATH = os.path.join(os.path.dirname(__file__), 'inventory.db')

# ---------- 시즈 컬럼 정제 ----------

SHOE_SIZE_COLS = [
    '215', '220', '225', '230', '235', '240', '245', '250',
    '255', '260', '265', '270', '275', '280', '285', '290',
    '295', '300', '305', '310'
]

CLOTHING_SIZE_COLS = [
    ('ONE SIZE', 'ONE SIZE'),
    ('2XS',      '2XS'),
    ('XS',       'XS'),
    ('S',        'S'),
    ('sm',       'SM'),     # 정규화
    ('M',        'M'),
    ('md',       'M/L'),    # md\nM/L → M/L
    ('L',        'L'),
    ('l/xl',     'L/XL'),   # 정규화
    ('XL',       'XL'),
    ('2XL',      '2XL'),
    ('3XL',      '3XL'),
    ('4XL',      '4XL'),
]


def clean_header(h: str) -> str:
    """셀 내 줄바꿈이 있을 경우 첫 번째 토큰만 반환."""
    return h.split('\n')[0].strip()


def parse_qty(val: str) -> int:
    val = val.strip()
    if not val or val == '0':
        return 0
    try:
        return int(float(val))
    except ValueError:
        return 0


def load_shoes(path: str) -> list[dict]:
    items = []
    with open(path, encoding='utf-8') as f:
        reader = csv.reader(f)
        raw_header = next(reader)

    # 헤더 정제: 각 컬럼의 clean 이름 매핑
    header = [clean_header(h) for h in raw_header]

    # 신발 사이즈 컬럼 인덱스 매핑
    size_idx = {}
    for size in SHOE_SIZE_COLS:
        try:
            size_idx[size] = header.index(size)
        except ValueError:
            pass  # 없는 사이즈는 스킵

    with open(path, encoding='utf-8') as f:
        reader = csv.reader(f)
        next(reader)  # skip header

        for row in reader:
            if len(row) < 5:
                continue
            style_no = row[4].strip()  # Style No. (index 4)
            if not style_no or style_no.lower() in ('style no.', 'sku', ''):
                continue

            location = row[0].strip()
            if not location:
                continue

            sizes = {}
            for size, idx in size_idx.items():
                if idx < len(row):
                    qty = parse_qty(row[idx])
                    if qty > 0:
                        sizes[size] = qty

            items.append({
                'style_no': style_no,
                'category': 'shoes',
                'location': location,
                'brand':    row[1].strip() if len(row) > 1 else '',
                'name':     row[2].strip() if len(row) > 2 else '',
                'color':    row[3].strip() if len(row) > 3 else '',
                'sizes':    sizes,
                'note':     row[27].strip() if len(row) > 27 else '',
            })

    return items


def load_clothing(path: str) -> list[dict]:
    items = []
    with open(path, encoding='utf-8') as f:
        reader = csv.reader(f)
        raw_header = next(reader)

    header = [clean_header(h) for h in raw_header]

    # 의류 사이즈 컬럼 인덱스 매핑: (원본 clean 헤더 → 정규화 이름)
    size_idx = {}
    for raw_key, norm_name in CLOTHING_SIZE_COLS:
        try:
            size_idx[norm_name] = header.index(clean_header(raw_key))
        except ValueError:
            # 소문자로도 시도
            try:
                size_idx[norm_name] = header.index(clean_header(raw_key).lower())
            except ValueError:
                pass

    with open(path, encoding='utf-8') as f:
        reader = csv.reader(f)
        next(reader)

        for row in reader:
            if len(row) < 5:
                continue
            style_no = row[4].strip()  # SKU (index 4)
            if not style_no or style_no.lower() in ('sku', ''):
                continue

            location = row[0].strip()
            if not location:
                continue

            sizes = {}
            for norm_name, idx in size_idx.items():
                if idx < len(row):
                    qty = parse_qty(row[idx])
                    if qty > 0:
                        sizes[norm_name] = qty

            items.append({
                'style_no': style_no,
                'category': 'clothing',
                'location': location,
                'brand':    row[1].strip() if len(row) > 1 else '',
                'name':     row[2].strip() if len(row) > 2 else '',
                'color':    row[3].strip() if len(row) > 3 else '',
                'sizes':    sizes,
                'note':     row[19].strip() if len(row) > 19 else '',
            })

    return items


def import_to_db(items: list[dict], conn: sqlite3.Connection) -> tuple[int, int, list[str]]:
    inserted = 0
    skipped = 0
    warnings = []

    for item in items:
        style_no = item['style_no']
        if not item['sizes']:
            warnings.append(f"  SKIP (재고 없음): [{item['category']}] {style_no}")
            skipped += 1
            continue

        existing = conn.execute(
            "SELECT style_no FROM inventory WHERE style_no=?", (style_no,)
        ).fetchone()

        if existing:
            # 중복이면 sizes를 병합(합산)
            old = json.loads(
                conn.execute("SELECT sizes FROM inventory WHERE style_no=?", (style_no,)).fetchone()[0]
            )
            merged = dict(old)
            for sz, qty in item['sizes'].items():
                merged[sz] = merged.get(sz, 0) + qty
            conn.execute(
                "UPDATE inventory SET sizes=?, updated_at=datetime('now','localtime') WHERE style_no=?",
                (json.dumps(merged, ensure_ascii=False), style_no)
            )
            warnings.append(f"  MERGE (중복 합산): {style_no}")
            skipped += 1
        else:
            conn.execute("""
                INSERT INTO inventory (style_no, category, location, brand, name, color, sizes, note)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                style_no,
                item['category'],
                item['location'],
                item['brand'],
                item['name'],
                item['color'],
                json.dumps(item['sizes'], ensure_ascii=False),
                item['note'],
            ))
            inserted += 1

    conn.commit()
    return inserted, skipped, warnings


def main():
    base = os.path.dirname(__file__)
    shoes_csv   = os.path.join(base, '2026_신발_재고.csv')
    clothing_csv = os.path.join(base, '2026_의류_재고.csv')

    if not os.path.exists(shoes_csv) or not os.path.exists(clothing_csv):
        print("CSV 파일을 찾을 수 없습니다.")
        sys.exit(1)

    print("신발 CSV 파싱 중...")
    shoes = load_shoes(shoes_csv)
    print(f"  → {len(shoes)}행 파싱 완료")

    print("의류 CSV 파싱 중...")
    clothing = load_clothing(clothing_csv)
    print(f"  → {len(clothing)}행 파싱 완료")

    # DB 초기화
    from app import init_db
    init_db()

    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")

    try:
        print("\n신발 임포트...")
        ins, skip, warns = import_to_db(shoes, conn)
        print(f"  신규: {ins}건, 처리: {skip}건")
        for w in warns[:20]:
            print(w)
        if len(warns) > 20:
            print(f"  ... 외 {len(warns)-20}건")

        print("\n의류 임포트...")
        ins2, skip2, warns2 = import_to_db(clothing, conn)
        print(f"  신규: {ins2}건, 처리: {skip2}건")
        for w in warns2[:20]:
            print(w)
        if len(warns2) > 20:
            print(f"  ... 외 {len(warns2)-20}건")

        total = conn.execute("SELECT COUNT(*) FROM inventory").fetchone()[0]
        print(f"\n임포트 완료. DB 총 {total}건")
    finally:
        conn.close()


if __name__ == '__main__':
    main()
