"""render97.py <xlsx> <out dir> [--cached] [--own] sheet!range ...: export each range to its own PDF page (fit to one page; --own =
with the sheet's own page setup, the way it prints) to look at the
formatting (pdftoppm turns the PDFs into pictures; `pdftotext -layout` finds ###). Opens the book with its links updated (the report
book pulls the entry book from the same folder, refreshed until two reads agree) and recalculates; --cached shows the values saved
in the file instead (no link update, no recalculation: fast, e.g. for the merged copy _merged_recalc.xlsx). Nothing is saved back."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uno
from linktest import Office, _pv, refresh

path, outdir = sys.argv[1], sys.argv[2]
cached = '--cached' in sys.argv
own = '--own' in sys.argv                # keep the sheet's own page setup (how it prints), not one page per range
targets = [t for t in sys.argv[3:] if t not in ('--cached', '--own')]
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    d = o.open(path, update=not cached)
    if not cached:
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()

    def snap():                          # the targets and the top of every visible sheet (a small range alone can look settled too early)
        out = [d.Sheets.getByName(t.split('!')[0]).getCellRangeByName(t.split('!')[1]).getDataArray() for t in targets]
        for i in range(d.Sheets.Count):
            sh = d.Sheets.getByIndex(i)
            if sh.IsVisible:
                out.append(sh.getCellRangeByName('A1:Z120').getDataArray())
        return out
    last, rounds = snap(), 1
    while rounds < 10 and not cached:                   # LibreOffice fills its link cache bit by bit: refresh until two reads agree (at least 3 reads)
        refresh(o, d)
        d.calculateAll()
        now = snap()
        rounds += 1
        if now == last and rounds >= 3:
            break
        last = now
    print('links refreshed,', rounds, 'reads', flush=True)
    styles = d.StyleFamilies.getByName('PageStyles')
    for i, t in enumerate(targets):
        sheet, rng = t.split('!')
        sh = d.Sheets.getByName(sheet)
        ps = styles.getByName(sh.PageStyle)
        if not own:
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
