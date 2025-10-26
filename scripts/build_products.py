import json
import os
import re
import sys
from urllib.parse import urlparse

try:
    import requests
    from openpyxl import load_workbook
except Exception as e:
    print("Missing dependencies. Please install: pip install requests openpyxl", file=sys.stderr)
    sys.exit(1)

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
XLSX_PATH = os.path.join(ROOT, 'productsample.xlsx')
ASSETS_DIR = os.path.join(ROOT, 'assets', 'products')
MANIFEST_PATH = os.path.join(ASSETS_DIR, 'products.json')

TRADE_DISCOUNT_PCT = 0.25  # 25%

os.makedirs(ASSETS_DIR, exist_ok=True)

def sluggify(value: str) -> str:
    value = value.strip().lower()
    value = re.sub(r'[^a-z0-9\-_.]+', '-', value)
    value = re.sub(r'-+', '-', value)
    return value.strip('-') or 'item'

def map_header_indexes(headers):
    # Normalize header names
    norm = [h.strip().lower() for h in headers]
    def find(*cands):
        for c in cands:
            c = c.strip().lower()
            if c in norm:
                return norm.index(c)
        return None
    return {
        'title': find('title', 'product title', 'name', 'product', 'product name'),
        'sku': find('sku', 'variant sku', 'code', 'product code'),
        'retail': find('retail', 'retail price', 'price', 'list', 'rrp', 'variant price', 'retail inc vat', 'retail ex vat'),
        'image': find('image', 'image url', 'imageurl', 'photo', 'image link', 'img', 'image src', 'image 1', 'image'),
        'stock': find('inventory', 'stock', 'qty', 'quantity', 'variant inventory qty', 'inventory quantity', 'available', 'stock on hand')
    }

def main():
    if not os.path.exists(XLSX_PATH):
        print(f"Not found: {XLSX_PATH}", file=sys.stderr)
        sys.exit(1)

    wb = load_workbook(XLSX_PATH, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("No rows in workbook", file=sys.stderr)
        sys.exit(1)

    headers = [str(h or '').strip() for h in rows[0]]
    idx = map_header_indexes(headers)
    items = []

    for i, row in enumerate(rows[1:], start=1):
        def get(k):
            j = idx[k]
            return row[j] if (j is not None and j < len(row)) else None

        title = str(get('title') or '').strip()
        if not title:
            continue
        sku_raw = get('sku')
        sku = str(sku_raw or f'SKU-{i}').strip()
        retail_raw = get('retail')
        try:
            retail_str = str(retail_raw) if retail_raw is not None else '0'
            retail = float(retail_str.replace('£','').replace(',','').strip())
        except Exception:
            retail = 0.0
        trade = round(retail * (1 - TRADE_DISCOUNT_PCT), 2)
        stock_raw = get('stock')
        try:
            stock = int(stock_raw) if stock_raw is not None else None
        except Exception:
            stock = None
        image_url = str(get('image') or '').strip()

        local_thumb = None
        if image_url and image_url.lower().startswith(('http://', 'https://')):
            try:
                parsed = urlparse(image_url)
                ext = os.path.splitext(parsed.path)[1] or '.jpg'
                filename = f"{sluggify(sku or title)}{ext}"
                dest = os.path.join(ASSETS_DIR, filename)
                # Download if not present or zero size
                if not os.path.exists(dest) or os.path.getsize(dest) == 0:
                    r = requests.get(image_url, timeout=20)
                    r.raise_for_status()
                    with open(dest, 'wb') as f:
                        f.write(r.content)
                local_thumb = os.path.relpath(dest, ROOT).replace('\\','/')
            except Exception as e:
                print(f"Warn: failed to download {image_url}: {e}", file=sys.stderr)

        item = {
            'id': f'ps-{i}',
            'name': title,
            'sku': sku,
            'retail': retail,
            'trade': trade,
            'thumb': local_thumb or image_url,
            'stock': stock
        }
        items.append(item)

    with open(MANIFEST_PATH, 'w', encoding='utf-8') as f:
        json.dump(items, f, ensure_ascii=False, indent=2)
    print(f"Wrote {len(items)} items to {MANIFEST_PATH}")

if __name__ == '__main__':
    main()


