"""
Manna Cafe — Easy Website Updater Helper
----------------------------------------
Run via Update-Website.bat (or: python update_website.py)

Options:
  1. Connect or change your live Google Sheet CSV link in index.html
  2. Apply permanent menu edits from Manna-Cafe-Website-Manager.xlsx (Updates tab) to index.html
  3. Export the Updates tab to manna-cafe-updates-export.csv
"""
import csv
import datetime
import json
import os
import re
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
HTML_PATH = os.path.join(HERE, 'index.html')
XLSX_PATH = os.path.join(HERE, 'Manna-Cafe-Website-Manager.xlsx')
BACKUP_DIR = os.path.join(HERE, 'backups')


def backup_html():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
    dest = os.path.join(BACKUP_DIR, f'index-{stamp}.html')
    shutil.copy2(HTML_PATH, dest)
    return dest


def load_html():
    with open(HTML_PATH, 'r', encoding='utf-8') as f:
        return f.read()


def save_html(text):
    bkp = backup_html()
    with open(HTML_PATH, 'w', encoding='utf-8') as f:
        f.write(text)
    print(f'  Backup saved to: {os.path.relpath(bkp, HERE)}')


def parse_tag(raw):
    t = str(raw or '').strip().lower()
    if not t:
        return None
    if t in ('b', 'best', 'best seller', 'bestseller'):
        return 'B'
    if t in ('m', 'must', 'must try', 'must-try', 'musttry'):
        return 'M'
    if t in ('none', 'clear', '-', 'no'):
        return ''
    return None


def set_sheet_url():
    html = load_html()
    cur = re.search(r'const SHEET_URL = "([^"]*)";', html)
    if cur:
        print(f'\nCurrent SHEET_URL: {cur.group(1) or "(not connected yet)"}')
    print('\nPaste your published Google Sheets CSV link (or leave blank to disconnect):')
    url = input('> ').strip()

    if url and not url.startswith('https://'):
        print('  Error: Link must start with https:// (no changes made).')
        return
    if url and ('"' in url or '\\' in url or '\n' in url):
        print('  Error: Invalid characters in link (no changes made).')
        return
    if url and 'csv' not in url.lower():
        print('  Note: This link does not contain "csv". Make sure you published as CSV!')
        confirm = input('  Save it anyway? (y/N): ').strip().lower()
        if confirm != 'y':
            print('  Cancelled.')
            return

    new_html, count = re.subn(
        r'const SHEET_URL = "[^"]*";',
        f'const SHEET_URL = "{url}";',
        html,
        count=1
    )
    if count != 1:
        print('  Error: Could not find const SHEET_URL in index.html.')
        return
    save_html(new_html)
    print('  DONE! index.html updated successfully.')


def load_xlsx_updates():
    try:
        import openpyxl
    except ImportError:
        print('  Error: openpyxl is not installed. Run: pip install openpyxl')
        return None
    if not os.path.exists(XLSX_PATH):
        print(f'  Error: Could not find {os.path.basename(XLSX_PATH)}')
        return None
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    if 'Updates' not in wb.sheetnames:
        print('  Error: Sheet tab named "Updates" not found.')
        return None
    ws = wb['Updates']
    rows = []
    for r in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        if any(v is not None and str(v).strip() != '' for v in r):
            rows.append([ '' if v is None else str(v).strip() for v in r ])
    return rows


def bake_menu_from_excel():
    rows = load_xlsx_updates()
    if rows is None:
        return
    html = load_html()
    m = re.search(r'const menu = (\{[\s\S]*?\});', html)
    if not m:
        print('  Error: Could not find const menu in index.html.')
        return
    menu = json.loads(m.group(1))

    changes = 0
    skipped = []
    for row in rows:
        kind = row[0].lower()
        title = row[1]
        details = row[2]
        price_raw = row[3].replace('₱', '').replace(',', '').strip()
        tag_raw = row[5]

        if not title:
            continue
        if kind == 'menu':
            try:
                price = int(round(float(price_raw)))
                if price <= 0:
                    raise ValueError
            except ValueError:
                skipped.append(f'menu "{title}" (invalid price: {row[3]})')
                continue
            tag = parse_tag(tag_raw)
            target_cat = next((c for c in menu if c.lower() == details.lower()), details or 'New')
            if target_cat not in menu:
                menu[target_cat] = []
            items = menu[target_cat]
            found_idx = next(
                (i for i, it in enumerate(items) if it.split('|')[0].lower() == title.lower()),
                None
            )
            if found_idx is not None:
                parts = items[found_idx].split('|')
                old_tag = parts[2] if len(parts) > 2 else ''
                new_tag = old_tag if tag is None else tag
                items[found_idx] = f'{parts[0]}|{price}' + (f'|{new_tag}' if new_tag else '')
            else:
                new_tag = tag or ''
                items.append(f'{title}|{price}' + (f'|{new_tag}' if new_tag else ''))
            changes += 1
        elif kind == 'remove':
            for cat in list(menu.keys()):
                if details and cat.lower() != details.lower():
                    continue
                before = len(menu[cat])
                menu[cat] = [it for it in menu[cat] if it.split('|')[0].lower() != title.lower()]
                changes += (before - len(menu[cat]))
        else:
            skipped.append(f'{kind} "{title}" (use Google Sheets live link for this)')

    if changes == 0:
        print('\n  No permanent menu/remove edits found in Updates tab.')
        if skipped:
            print('  Skipped items:')
            for s in skipped:
                print('   -', s)
        return

    # Format nicely matching original style
    lines = ['{']
    cats = list(menu.items())
    for i, (cat, items) in enumerate(cats):
        comma = ',' if i < len(cats) - 1 else ''
        lines.append(f'  {json.dumps(cat)}: {json.dumps(items, ensure_ascii=False)}{comma}')
    lines.append('}')
    new_menu_js = '\n'.join(lines)

    new_html = html[:m.start(1)] + new_menu_js + html[m.end(1):]
    save_html(new_html)
    print(f'\n  DONE! Applied {changes} permanent menu change(s) into index.html.')
    if skipped:
        print('  Notes / skipped:')
        for s in skipped:
            print('   -', s)


def export_csv():
    rows = load_xlsx_updates()
    if rows is None:
        return
    out_path = os.path.join(HERE, 'manna-cafe-updates-export.csv')
    with open(out_path, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(['type', 'title', 'details', 'price', 'image', 'tag', 'status'])
        w.writerows(rows)
    print(f'\n  DONE! Exported {len(rows)} row(s) to {os.path.basename(out_path)}')


def main():
    print('=' * 54)
    print('   MANNA CAFE  ·  Website Manager Helper (Exodus 16:4)')
    print('=' * 54)
    print('  [1] Connect / change live Google Sheet CSV link')
    print('  [2] Bake Excel menu/price edits into index.html')
    print('  [3] Export Excel "Updates" tab to CSV')
    print('  [0] Exit')
    print('-' * 54)
    choice = input('Choose an option (0-3): ').strip()
    if choice == '1':
        set_sheet_url()
    elif choice == '2':
        bake_menu_from_excel()
    elif choice == '3':
        export_csv()
    elif choice == '0':
        print('  Goodbye!')
    else:
        print('  Invalid choice.')


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\n  Cancelled.')
        sys.exit(0)
