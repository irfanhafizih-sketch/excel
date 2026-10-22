"""render66.py <recalculated xlsx> <out dir> sheet!range ...: export each range to its own PDF page (fit to one page),
to look at the formatting (pdftoppm turns the PDFs into pictures). Nothing is saved back."""
import os, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uno
from linktest import Office, _pv

path, outdir = sys.argv[1], sys.argv[2]
targets = sys.argv[3:]
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    d = o.open(path, update=False)
    d.calculateAll()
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
        r.Rows.IsVisible = True          # rows hidden by a saved filter would print blank
        fd = uno.Any('[]com.sun.star.beans.PropertyValue', (_pv('Selection', r),))
        out = os.path.join(os.path.abspath(outdir), f'{i:02d}_{sheet}.pdf')
        d.storeToURL(uno.systemPathToFileUrl(out), (_pv('FilterName', 'calc_pdf_Export'), _pv('FilterData', fd)))
        print('wrote', out, flush=True)
finally:
    if d is not None:
        try: d.close(True)
        except Exception: pass
    o.close()
