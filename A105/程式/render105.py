"""render105.py <xlsx> <out dir> sheet!range ...: export each range to its own PDF page (fit to one page) to look at the
formatting (pdftoppm turns the PDFs into pictures). The report book is opened with its link to the entry book (same folder)
refreshed, so it shows real numbers; nothing is saved back."""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uno
from linktest import Office, _pv, refresh

path, outdir = sys.argv[1], sys.argv[2]
targets = sys.argv[3:]
os.makedirs(outdir, exist_ok=True)
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    linked = '报表本' in os.path.basename(path)
    d = o.open(path, update=linked)
    if linked:                          # LibreOffice fills its link cache bit by bit: refresh until a few sheets read the same twice
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()
        probe = lambda: [d.Sheets.getByName(t.split('!')[0]).getCellRangeByName(t.split('!')[1]).getDataArray() for t in targets]
        last = probe()
        for _ in range(6):
            refresh(o, d)
            d.calculateAll()
            now = probe()
            if now == last:
                break
            last = now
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
        fd = uno.Any('[]com.sun.star.beans.PropertyValue', (_pv('Selection', r),))
        out = os.path.join(os.path.abspath(outdir), f'{i:02d}_{sheet}.pdf')
        d.storeToURL(uno.systemPathToFileUrl(out), (_pv('FilterName', 'calc_pdf_Export'), _pv('FilterData', fd)))
        print('wrote', out, flush=True)
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
