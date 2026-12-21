import argparse
import datetime as dt
import json
from pathlib import Path
from openpyxl import load_workbook

def clean(value):
    return ' '.join(str(value).split()) if value is not None else ''

def read_shops(path):
    workbook = load_workbook(path, data_only=True)
    expected = ['status', 'name', 'owner', 'coords', 'for sale']
    for sheet in workbook:
        for header in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), max_col=5):
            if [clean(c.value).lower() for c in header] == expected:
                rows = []
                for cells in sheet.iter_rows(min_row=header[0].row + 1, max_col=5):
                    status, name, owner, coords, products = [clean(c.value) for c in cells]
                    if not name or not any((status, owner, coords, products)):
                        continue
                    verified = any(c.fill.patternType == 'solid' and c.fill.fgColor.type == 'rgb' and c.fill.fgColor.rgb[-6:].upper() == 'B6D7A8' for c in cells)
                    rows.append(dict(name=name, owner=owner, status=status, coords=coords, products=products, verified=verified))
                if not rows:
                    raise ValueError('No shop rows found; refusing to replace the live directory')
                return rows
    raise ValueError('Shop headers not found; refusing to replace the live directory')

if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('workbook', type=Path)
    p.add_argument('output', type=Path)
    a = p.parse_args()
    shops = read_shops(a.workbook)
    result = {'syncedAt': dt.datetime.now(dt.timezone.utc).isoformat(timespec='seconds'), 'shops': shops}
    a.output.write_text(json.dumps(result, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
    print(f'{len(shops)} shops, {sum(x["verified"] for x in shops)} verified')
