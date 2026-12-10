"""One-time update of NXS-project-details.xlsx: adds the Services sheet, the new service
columns and a Location column. Existing rows and columns are not moved or changed.
A backup copy is saved first in project-details/backup/.

Run (with the file closed in Excel):  python update-sheet.py
"""
import copy, os, shutil, sys, time
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

import importlib.util
ROOT = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location('sync_projects', os.path.join(ROOT, 'sync-projects.py'))
sync = importlib.util.module_from_spec(spec); spec.loader.exec_module(sync)

XLSX = sync.XLSX
F = 'Arial'; INK = '0D0D0D'; GREY = 'ECEBE7'
thin = Side(style='thin', color='DEDCD7'); box = Border(left=thin, right=thin, top=thin, bottom=thin)
fill_in = PatternFill('solid', fgColor='FFFDE7')

def main():
    try:
        open(XLSX, 'r+b').close()
    except PermissionError:
        sys.exit('Close NXS-project-details.xlsx in Excel, then run this again.')
    os.makedirs(os.path.join(os.path.dirname(XLSX), 'backup'), exist_ok=True)
    backup = os.path.join(os.path.dirname(XLSX), 'backup', time.strftime('NXS-project-details %Y-%m-%d %H%M.xlsx'))
    shutil.copyfile(XLSX, backup)

    wb = openpyxl.load_workbook(XLSX)
    ws = wb['Projects']
    hr = sync.header_row(ws)

    # rename the old header (data untouched)
    for c in ws[hr]:
        if sync.hkey(c.value) == 'direction' and c.value != 'Direction':
            c.value = 'Direction'

    # Services sheet
    if 'Services' not in wb.sheetnames:
        ss = wb.create_sheet('Services', 1)
        heads = [('Service', 34), ('Group', 26), ('Short description', 80)]
        for i, (h, w) in enumerate(heads, 1):
            c = ss.cell(row=1, column=i, value=h)
            c.font = Font(name=F, bold=True, color='FFFFFF', size=10)
            c.fill = PatternFill('solid', fgColor=INK); c.border = box
            c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
            ss.column_dimensions[get_column_letter(i)].width = w
        ss.row_dimensions[1].height = 28
        for r in range(2, 41):
            for i in range(1, 4):
                c = ss.cell(row=r, column=i)
                c.font = Font(name=F, size=10, color=INK); c.fill = fill_in; c.border = box
                c.alignment = Alignment(vertical='center', wrap_text=(i == 3))
            ss.row_dimensions[r].height = 22
        for r, (n, g, d) in enumerate(sync.DEFAULT_SERVICES, 2):
            ss.cell(row=r, column=1, value=n); ss.cell(row=r, column=2, value=g); ss.cell(row=r, column=3, value=d)
        ss.freeze_panes = 'A2'

    # Location column (for weddings)
    heads = {sync.hkey(c.value) for c in ws[hr]}
    if 'location' not in heads:
        col = ws.max_column + 1
        src_col = 2   # copy the look of the Year column
        for r in range(1, sync.DATA_ROWS + 1):
            s = ws.cell(row=r, column=src_col)
            if s.has_style:
                ws.cell(row=r, column=col)._style = copy.copy(s._style)
        ws.cell(row=hr, column=col, value='Location')
        if hr == 2:
            ws.cell(row=1, column=col, value='WEDDINGS')
        ws.column_dimensions[get_column_letter(col)].width = 22
        for r in range(hr + 1, sync.DATA_ROWS + 1):
            ws.cell(row=r, column=col).alignment = Alignment(vertical='center', horizontal='left')

    # missing service columns
    services, _ = sync.read_services(wb)
    heads = {sync.hkey(c.value) for c in ws[hr]}
    missing = [s['n'] for s in services if sync.hkey(s['n']) not in heads]
    if missing:
        # insert service columns before Location so services stay together
        loc_idx = [sync.hkey(c.value) for c in ws[hr]].index('location') + 1
        ws.insert_cols(loc_idx, len(missing))
        tmpl_col = loc_idx - 1
        dv = DataValidation(type='list', formula1='"Yes"', allow_blank=True)
        dv.prompt = 'Pick Yes if NXS did this service. Pick as many as apply.'; dv.showInputMessage = True
        ws.add_data_validation(dv)
        for j, name in enumerate(missing):
            col = loc_idx + j
            for r in range(1, sync.DATA_ROWS + 1):
                s = ws.cell(row=r, column=tmpl_col)
                if s.has_style:
                    ws.cell(row=r, column=col)._style = copy.copy(s._style)
            ws.cell(row=hr, column=col, value=name)
            L = get_column_letter(col)
            ws.column_dimensions[L].width = 16
            dv.add(f'{L}{hr + 1}:{L}{sync.DATA_ROWS}')
        # widen the "SERVICES" title over all service columns
        if hr == 2:
            for m in list(ws.merged_cells.ranges):
                if m.min_row == 1 and str(ws.cell(row=1, column=m.min_col).value or '').upper().startswith('SERVICES'):
                    ws.unmerge_cells(str(m))
                    ws.merge_cells(start_row=1, start_column=m.min_col, end_row=1, end_column=loc_idx + len(missing) - 1)
                    break

    # How to fill notes
    if 'How to fill' in wb.sheetnames:
        hs = wb['How to fill']
        if not any('Services sheet' in str(c.value or '') for row in hs.iter_rows() for c in row):
            r = hs.max_row + 2
            notes = [
                ('Services sheet', 'One row per service: name, group and a short description. Row order = order on the site.'),
                ('', 'Add a row to add a service everywhere on the site. Its Yes column is added to Projects automatically (keep Excel closed for a moment, or run update-sheet.py).'),
                ('Music distribution', 'Fill Project name (song), Year, Platform link, and Yes under Music Distribution. Partners are optional.'),
                ('Weddings', 'Fill Project name (the couple, e.g. Rahul & Priya), Year, Location, and Yes under Wedding & Photography. Partners are optional.'),
            ]
            for i, (a, b) in enumerate(notes):
                ca = hs.cell(row=r + i, column=1, value=a); cb = hs.cell(row=r + i, column=2, value=b)
                ca.font = Font(name=F, bold=True, size=10, color=INK); cb.font = Font(name=F, size=10, color=INK)
                cb.alignment = Alignment(wrap_text=True, vertical='top')

    wb.save(XLSX)
    print('Spreadsheet updated. Backup saved:', backup)

if __name__ == '__main__':
    main()
