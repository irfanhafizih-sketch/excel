"""renderhy.py <xlsx> <输出资料夹> 表!范围 ...: export each range to its own PDF page (fit to one page) to look at the formatting
(pdftoppm turns the PDFs into pictures: pdftoppm -png -r 80 x.pdf x). The report book is opened with its link to the entry book
(same folder) refreshed until every sheet reads the same twice (at least three reads), so it shows real numbers; formula cells that
show an error value are listed (ERROR VALUES …). Nothing is saved back."""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.dont_write_bytecode = True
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
    if linked:
        d.calculateAll()
        refresh(o, d)
        refresh(o, d)
        d.calculateAll()

        def probe():                    # every value of every sheet (hidden 底稿 too), not only the ranges to export
            out = []
            for k in range(d.Sheets.Count):
                sh = d.Sheets.getByIndex(k)
                cur = sh.createCursor()
                cur.gotoEndOfUsedArea(False)
                a = cur.getRangeAddress()
                out.append(sh.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray())
            return out
        last = probe()
        reads, stable = 1, False
        while reads < 7 and (not stable or reads < 3):
            refresh(o, d)
            d.calculateAll()
            now = probe()
            reads += 1
            stable = now == last
            last = now
        print('links refreshed:', f'stable after {reads} reads' if stable else 'STILL CHANGING', flush=True)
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
        fd = uno.Any('[]com.sun.star.beans.PropertyValue', (_pv('Selection', r), _pv('ExportNotes', False),
                                                            _pv('ExportNotesInMargin', False)))   # comment icons would cover cells
        out = os.path.join(os.path.abspath(outdir), f'{i:02d}_{sheet}.pdf')
        d.storeToURL(uno.systemPathToFileUrl(out), (_pv('FilterName', 'calc_pdf_Export'), _pv('FilterData', fd)))
        print('wrote', out, flush=True)
    for k in range(d.Sheets.Count):                # formula cells that show an error value (they would print as #VALUE! …)
        sh = d.Sheets.getByIndex(k)
        q = sh.queryFormulaCells(4)                 # com.sun.star.sheet.FormulaResult.ERROR
        if q.getRangeAddresses():
            print('ERROR VALUES', sh.Name, q.getRangeAddressesAsString()[:200], flush=True)
finally:
    if d is not None:
        try:
            d.close(True)
        except Exception:
            pass
    o.close()
