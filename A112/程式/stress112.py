"""stress112.py <xlsx> <out dir> <factor> sheet!range ...: open the book with its saved values (no link update), switch off
auto-calculation, multiply every number in the ranges (not dates) by <factor> (formulas become constants; nothing is saved),
export each range to a PDF page like render112, so `pdftotext | grep ###` shows the columns too narrow for bigger amounts."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uno
from linktest import Office, _pv

path, outdir, factor = sys.argv[1], sys.argv[2], float(sys.argv[3])
targets = sys.argv[4:]
os.makedirs(outdir, exist_ok=True)
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    d = o.open(path, update=False)
    d.enableAutomaticCalculation(False)
    nf = d.NumberFormats
    for t in targets:
        sheet, rng = t.split('!')
        r = d.Sheets.getByName(sheet).getCellRangeByName(rng)
        ra = r.RangeAddress
        for row in range(ra.StartRow, ra.EndRow + 1):
            for col in range(ra.StartColumn, ra.EndColumn + 1):
                c = r.Spreadsheet.getCellByPosition(col, row)
                if c.Type.value not in ('VALUE', 'FORMULA'):
                    continue
                if c.Type.value == 'FORMULA' and c.FormulaResultType2 != 1:      # 1 = VALUE
                    continue
                v = c.getValue()
                if v == 0:
                    continue
                typ = nf.getByKey(c.NumberFormat).Type
                if typ & 2 or typ & 4:          # DATE / TIME
                    continue
                c.setValue(v * factor)
    styles = d.StyleFamilies.getByName('PageStyles')
    for i, t in enumerate(targets):
        sheet, rng = t.split('!')
        sh = d.Sheets.getByName(sheet)
        ps = styles.getByName(sh.PageStyle)
        ps.ScaleToPagesX = 1
        ps.ScaleToPagesY = 1
        ps.IsLandscape = True
        w, h = ps.Width, ps.Height
        if w < h:
            ps.Width, ps.Height = h, w
        sh.setPrintAreas(())
        r = sh.getCellRangeByName(rng)
        fd = uno.Any('[]com.sun.star.beans.PropertyValue', (_pv('Selection', r),))
        out = os.path.join(os.path.abspath(outdir), f'{i:02d}_{sheet}.pdf')
        d.storeToURL(uno.systemPathToFileUrl(out), (_pv('FilterName', 'calc_pdf_Export'), _pv('FilterData', fd)))
    print('wrote', len(targets), 'pdfs', flush=True)
finally:
    if d is not None:
        try: d.close(True)
        except Exception: pass
    o.close()
