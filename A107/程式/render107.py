"""render107.py <xlsx> <out dir> [--recalc] sheet!range ...: export each range to its own PDF page (fit to one page) to look at
the formatting (pdftoppm turns the PDFs into pictures). --recalc (needed for the report book: its 首页 uses TODAY(), so
LibreOffice recalculates it on load) refreshes the link to the entry book in the same folder until two reads of the 首页 agree
(LibreOffice fills its link cache bit by bit). Nothing is saved back."""
import os, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True
import uno
from linktest import Office, _pv, refresh

path, outdir = sys.argv[1], sys.argv[2]
recalc = '--recalc' in sys.argv
targets = [t for t in sys.argv[3:] if t != '--recalc']
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    d = o.open(path, update=recalc)
    if recalc:
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()
        home = d.Sheets.getByName('首页') if '首页' in d.Sheets.ElementNames else None
        read = lambda: home.getCellRangeByName('A3:L20').getDataArray() if home else ()
        last, rounds = read(), 1
        while rounds < 10:
            time.sleep(5)                       # the link data arrives in the background
            refresh(o, d)
            d.calculateAll()
            now = read()
            rounds += 1
            ok = not home or str(now[0][0]).startswith('✔')
            if ok and now == last:
                break
            last = now
        print('link refreshed, stable after', rounds, 'reads:', last[0][0] if last else '', flush=True)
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
        try: d.close(True)
        except Exception: pass
    o.close()
