"""Sync the website with project-details/NXS-project-details.xlsx.

Run:  python sync-projects.py      (run-site.py runs it automatically on every change)

The spreadsheet has two sheets:
- Services: one row per service (Service, Group, Short description). Row order = order on the site.
  Add a row here and the whole site updates: Services list, gallery filters, contact form,
  "Who we are" groups and the services count.
- Projects: one row per project. Each service has a Yes column with the same name as in the
  Services sheet. Missing service columns are added automatically when the file is not open
  in Excel. Columns are found by their header, so their order does not matter.

Images:
- project-details/projects/<Project name>/  first image = thumbnail (else the YouTube one).
- project-details/partners/<Partner name>/  first image = partner photo (else a dummy avatar).
"""
import copy, json, os, re, shutil
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(ROOT, 'project-details', 'NXS-project-details.xlsx')
SITE = os.path.join(ROOT, 'site', 'index.html')
PROJ_DIR = os.path.join(ROOT, 'project-details', 'projects')
PART_DIR = os.path.join(ROOT, 'project-details', 'partners')
MEDIA = os.path.join(ROOT, 'site', 'media')
IMG = ('.jpg', '.jpeg', '.png', '.webp')
DATA_ROWS = 300            # rows of the Projects sheet that get the Yes dropdown

# Used only until the spreadsheet has a Services sheet.
DEFAULT_SERVICES = [
    ('Direction', 'Film & Video', 'We plan and shoot music videos, short films, ad films and web series'),
    ('Cinematography', 'Film & Video', 'Camera, lighting and shot design for music videos, films and ads'),
    ('Video Editing & Colour Grading', 'Film & Video', 'We cut your footage into a story and give it one consistent look'),
    ('Poster & Graphic Design', 'Design & Animation', 'Song and movie posters in every size the platforms need, plus key art and social graphics'),
    ('Illustration', 'Design & Animation', 'Drawn artwork for posters, covers and music videos'),
    ('2D Animation & Motion Design', 'Design & Animation', 'Animated songs and films, title sequences and motion graphics'),
    ('Music Production', 'Music', 'Composing, recording, mixing and mastering your songs'),
    ('Music Distribution', 'Music', 'Your release on Spotify, Apple Music, JioSaavn, YouTube and more'),
    ('Wedding & Photography', 'Weddings & Photography', 'Wedding films and photographs that keep the day the way it felt'),
]
ALIASES = {'film direction': 'direction'}   # old header names still accepted

def safe(n):
    return re.sub(r'[<>:"/\\|?*]', '', str(n)).strip().rstrip('.')

def slug(n):
    return re.sub(r'[^a-z0-9]+', '-', str(n).lower()).strip('-') or 'item'

def norm(n):
    return re.sub(r'\s+', '', str(n)).lower()

def hkey(h):
    h = re.sub(r'\s+', ' ', str(h or '')).strip().lower()
    return ALIASES.get(h, h)

def txt(v):
    return '' if v is None else str(v).strip()

def first_image(folder):
    if not os.path.isdir(folder):
        return None
    files = sorted(f for f in os.listdir(folder) if f.lower().endswith(IMG))
    return os.path.join(folder, files[0]) if files else None

def publish_image(src, sub, name, size):
    os.makedirs(os.path.join(MEDIA, sub), exist_ok=True)
    try:
        from PIL import Image
        out = os.path.join(MEDIA, sub, name + '.jpg')
        im = Image.open(src).convert('RGB')
        im.thumbnail((size, size))
        im.save(out, 'JPEG', quality=84, optimize=True)
        return f'media/{sub}/{name}.jpg'
    except ImportError:
        ext = os.path.splitext(src)[1].lower()
        shutil.copyfile(src, os.path.join(MEDIA, sub, name + ext))
        return f'media/{sub}/{name}{ext}'

# ---------------------------------------------------------------- spreadsheet

def read_services(wb):
    if 'Services' not in wb.sheetnames:
        return [{'n': n, 'g': g, 'd': d} for n, g, d in DEFAULT_SERVICES], False
    ws = wb['Services']
    head = [hkey(c.value) for c in ws[1]]
    col = lambda name: head.index(name) if name in head else None
    ci, cg, cd = col('service'), col('group'), col('short description')
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        n = txt(r[ci]) if ci is not None else ''
        if not n:
            continue
        out.append({'n': n, 'g': txt(r[cg]) if cg is not None else '' or 'Services',
                    'd': txt(r[cd]) if cd is not None else ''})
    for s in out:
        s['g'] = s['g'] or 'Services'
    return out, True

def header_row(ws):
    """Projects headers are on row 2 (row 1 holds group titles)."""
    return 2 if any(hkey(c.value) == 'project name' for c in ws[2]) else 1

def add_service_columns(ws, hr, missing):
    """Append a Yes column for each missing service, styled like the last column."""
    last = ws.max_column
    tmpl = [ws.cell(row=r, column=last) for r in range(1, DATA_ROWS + 1)]
    dv = DataValidation(type='list', formula1='"Yes"', allow_blank=True)
    dv.prompt = 'Pick Yes if NXS did this service. Pick as many as apply.'
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    for name in missing:
        last += 1
        L = get_column_letter(last)
        for r in range(1, DATA_ROWS + 1):
            src = tmpl[r - 1]
            dst = ws.cell(row=r, column=last)
            if src.has_style:
                dst._style = copy.copy(src._style)
        ws.cell(row=hr, column=last, value=name)
        if hr == 2:
            ws.cell(row=1, column=last, value='NEW SERVICE')
        ws.column_dimensions[L].width = 16
        dv.add(f'{L}{hr + 1}:{L}{DATA_ROWS}')

def main():
    wb = openpyxl.load_workbook(XLSX)
    services, has_sheet = read_services(wb)
    for s in services:
        s['k'] = slug(s['n'])
    ws = wb['Projects']
    hr = header_row(ws)
    heads = {hkey(c.value): i for i, c in enumerate(ws[hr]) if c.value}

    missing = [s['n'] for s in services if hkey(s['n']) not in heads]
    if missing:
        try:
            add_service_columns(ws, hr, missing)
            wb.save(XLSX)
            print('Added columns to the Projects sheet:', ', '.join(missing))
            heads = {hkey(c.value): i for i, c in enumerate(ws[hr]) if c.value}
        except PermissionError:
            print('NOTE: close the spreadsheet in Excel so these columns can be added:', ', '.join(missing))

    def cell(r, name):
        i = heads.get(name)
        return r[i] if i is not None and i < len(r) else None

    rows, partners = [], {}
    for r in ws.iter_rows(min_row=hr + 1, values_only=True):
        t = txt(cell(r, 'project name'))
        if not t or t.lower() == 'example':
            continue
        link = txt(cell(r, 'platform link'))
        m = re.search(r'(?:youtu\.be/|v=|shorts/|embed/)([\w-]{11})', link)
        p = {
            't': t,
            'y': txt(cell(r, 'year')),
            'by': [txt(cell(r, f'partner {i}')) for i in (1, 2, 3) if txt(cell(r, f'partner {i}'))],
            'cats': [s['k'] for s in services if txt(cell(r, hkey(s['n']))).lower() == 'yes'],
            'link': link,
            'yt': m.group(1) if m else '',
        }
        loc = txt(cell(r, 'location'))
        if loc:
            p['loc'] = loc
        # Vimeo bite: id, plus the extra code that unlisted links carry
        b = re.search(r'vimeo\.com/(?:video/)?(\d+)(?:/([0-9a-f]+)|\S*?[?&]h=([0-9a-f]+))?', txt(cell(r, 'bite link')))
        if b:
            p['bite'] = b.group(1) + ('/' + (b.group(2) or b.group(3)) if b.group(2) or b.group(3) else '')
        for n in p['by']:
            partners.setdefault(norm(n), n)
        folder = os.path.join(PROJ_DIR, safe(t))
        os.makedirs(folder, exist_ok=True)
        img = first_image(folder)
        if img:
            p['img'] = publish_image(img, 'projects', slug(t), 1280)
        rows.append(p)
    rows.sort(key=lambda p: -int(p['y']) if p['y'].isdigit() else 0)

    photos = {}
    for key, name in partners.items():
        folder = os.path.join(PART_DIR, safe(name))
        os.makedirs(folder, exist_ok=True)
        img = first_image(folder)
        if img:
            web = publish_image(img, 'partners', slug(name), 240)
            for p in rows:
                for n in p['by']:
                    if norm(n) == key:
                        photos[n] = web

    used = {p['img'] for p in rows if 'img' in p} | set(photos.values())
    for sub in ('projects', 'partners'):
        d = os.path.join(MEDIA, sub)
        if os.path.isdir(d):
            for f in os.listdir(d):
                if f'media/{sub}/{f}' not in used:
                    os.remove(os.path.join(d, f))

    groups = []
    for s in services:
        if s['g'] not in [g['n'] for g in groups]:
            groups.append({'k': slug(s['g']), 'n': s['g']})
        s['g'] = slug(s['g'])
    catalog = {'groups': groups, 'services': services}

    site = open(SITE, encoding='utf-8').read()
    a = site.index('  const PROJECTS = [')
    b = site.index('  ];', a)
    site = site[:a] + '  const PROJECTS = [\n' + ',\n'.join('    ' + json.dumps(p, ensure_ascii=False) for p in rows) + '\n' + site[b:]
    site = re.sub(r'  const PARTNER_PHOTOS = \{.*?\};', lambda _: '  const PARTNER_PHOTOS = ' + json.dumps(photos, ensure_ascii=False) + ';', site, count=1, flags=re.S)
    site = re.sub(r'  const CATALOG = .*?;\n', lambda _: '  const CATALOG = ' + json.dumps(catalog, ensure_ascii=False) + ';\n', site, count=1)
    open(SITE, 'w', encoding='utf-8').write(site)

    print(f'{len(services)} services in {len(groups)} groups' + ('' if has_sheet else ' (default list: no Services sheet yet)'))
    print(f'{len(rows)} projects synced. Recent: ' + ', '.join(p['t'] for p in rows[:3]))
    print(f'Thumbnails used: {sum(1 for p in rows if "img" in p)} of {len(rows)}; partner photos: {len(set(photos.values()))} of {len(partners)}')

if __name__ == '__main__':
    main()
