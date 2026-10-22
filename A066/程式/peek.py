"""peek.py <xlsx> <sheet> <r0> <r1> <c0> <c1>: print values of a block (data_only)"""
import sys, warnings
warnings.filterwarnings('ignore')
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string as CI, get_column_letter as CL
wb = load_workbook(sys.argv[1], data_only=True, read_only=True)
ws = wb[sys.argv[2]]
r0, r1 = int(sys.argv[3]), int(sys.argv[4])
c0, c1 = CI(sys.argv[5]), CI(sys.argv[6])
for row in ws.iter_rows(min_row=r0, max_row=r1, min_col=c0, max_col=c1):
    vals = []
    for c in row:
        v = c.value
        if v is None or v == '':
            continue
        if isinstance(v, float):
            v = round(v, 2)
        vals.append(f'{c.coordinate}={str(v)[:40]}')
    if vals:
        print(' | '.join(vals))
