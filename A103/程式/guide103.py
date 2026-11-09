"""填写说明 (entry book) and 使用说明 (report book) of A103."""
from common import *

ENTRY_GUIDE = [('一、这本怎么填', ['（待补）'])]
REPORT_GUIDE = [('一、两本怎么用', ['（待补）'])]


def _write(ws, title_text, sections):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, title_text, 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 150
    r = 3
    for head_, lines in sections:
        c = ws.cell(r, 1, head_)
        c.font = F_SECTION
        r += 1
        for t in lines:
            c = ws.cell(r, 2, t)
            c.font = F_PLAIN
            c.alignment = A_WRAP
            ws.row_dimensions[r].height = max(16, 16 * (len(t) // 70 + 1))
            r += 1
        r += 1


def entry_guide(ws):
    _write(ws, 'A103 · 填写说明（录入本）', ENTRY_GUIDE)


def report_guide(ws):
    _write(ws, 'A103 · 使用说明', REPORT_GUIDE)
