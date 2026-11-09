"""Render the top part of some sheets of a recalculated workbook to PNG (values + styles), for a visual check."""
import copy
import os
import subprocess
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

src, outdir = sys.argv[1], sys.argv[2]
targets = [a.split(':') for a in sys.argv[3:]]          # sheet:rows:cols
w = load_workbook(src, data_only=True)
os.makedirs(outdir, exist_ok=True)
for sheet, nrows, ncols in targets:
    nrows, ncols = int(nrows), int(ncols)
    s = w[sheet]
    nb = Workbook(); t = nb.active; t.title = 'x'
    for r in range(1, nrows + 1):
        if s.row_dimensions[r].height:
            t.row_dimensions[r].height = s.row_dimensions[r].height
        for c in range(1, ncols + 1):
            a = s.cell(r, c)
            if type(a).__name__ == 'MergedCell':
                continue
            b = t.cell(r, c, a.value)
            if a.has_style:
                b.font = copy.copy(a.font); b.fill = copy.copy(a.fill); b.border = copy.copy(a.border)
                b.alignment = copy.copy(a.alignment); b.number_format = a.number_format
    for c in range(1, ncols + 1):
        L = get_column_letter(c)
        d = s.column_dimensions[L]
        if d.width:
            t.column_dimensions[L].width = d.width
        t.column_dimensions[L].hidden = d.hidden
    for m in s.merged_cells.ranges:
        if m.min_row <= nrows and m.min_col <= ncols:
            t.merge_cells(start_row=m.min_row, start_column=m.min_col, end_row=min(m.max_row, nrows), end_column=min(m.max_col, ncols))
    t.page_setup.orientation = 'landscape'
    t.page_setup.fitToWidth = 1; t.page_setup.fitToHeight = 0
    t.sheet_properties.pageSetUpPr.fitToPage = True
    p = os.path.join(outdir, f'{sheet}.xlsx')
    nb.save(p)
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', outdir, p], capture_output=True, timeout=180)
    subprocess.run(['pdftoppm', '-png', '-r', '60', '-f', '1', '-l', '1', os.path.join(outdir, f'{sheet}.pdf'), os.path.join(outdir, sheet)], timeout=120)
    print(sheet, 'done')
