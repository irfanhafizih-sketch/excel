"""renderzj.py <xlsx> <输出资料夹> [--recalc] 表!范围 ...：把每个范围输出成一页 PDF 看格式（pdftoppm 转图、pdftotext -layout 找 ###）。
预设用檔案里存的值（不重算；账户子表的 FILTER 公式在看格式的那份拿掉，只留存的值：这里的 LibreOffice 24.2 算不了 FILTER）；--recalc 先重算。不存回去。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uno  # noqa: E402
from linktest import Office, _pv  # noqa: E402

path, outdir = sys.argv[1], sys.argv[2]
recalc = '--recalc' in sys.argv
targets = [t for t in sys.argv[3:] if not t.startswith('--')]
if not recalc:
    # 檔里写了 fullCalcOnLoad="1"（Excel / WPS 打开会全部重算），LibreOffice 打开也会重算，FILTER 就变成 #NAME?：拿掉再开
    import re
    import zipfile
    tmp = os.path.join(os.path.abspath(outdir), '_render_copy.xlsx')
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename == 'xl/workbook.xml':
                data = re.sub(rb' fullCalcOnLoad="1"', b'', data)
            elif it.filename.startswith('xl/worksheets/'):
                # 这里的 LibreOffice 24.2 没有 FILTER，打开就把账户子表下面那块算成 #NAME?：看格式的这份只留存的值
                data = re.sub(rb'<f t="array" ref="[^"]*">[^<]*FILTER[^<]*</f>', b'', data)
            zout.writestr(it, data)
    path = tmp
o = Office(trusted=[os.path.dirname(os.path.abspath(path))])
d = None
try:
    d = o.open(path, update=False)
    if recalc:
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
