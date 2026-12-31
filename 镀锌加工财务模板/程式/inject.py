"""Write cached values (computed by LibreOffice in a merged copy) into an openpyxl-written workbook,
leaving every formula, style and other part of the target untouched."""
import datetime
import re
import shutil
import zipfile
from xml.sax.saxutils import escape
from openpyxl.utils.datetime import to_excel

ERRORS = {'#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!'}
NCR_RE = re.compile(r'&#(\d+);')
CELL_RE = re.compile(r'<c r="([A-Z]+\d+)"((?: [a-zA-Z]+="[^"]*")*)><f>(.*?)</f><v></v></c>', re.S)


def _val(v):
    if v is None:
        return ' t="str"', ''
    if isinstance(v, bool):
        return ' t="b"', '1' if v else '0'
    if isinstance(v, (datetime.datetime, datetime.date)):
        return '', repr(float(to_excel(v)))
    if isinstance(v, datetime.time):
        # openpyxl reads 0 (or a fraction) in a date-formatted cell as a time: write the number back, not the text
        # "00:00:00" (a cached text there makes comparisons like d>0 come out TRUE until the next full recalculation)
        return '', repr((v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400)
    if isinstance(v, datetime.timedelta):
        return '', repr(v.total_seconds() / 86400)
    if isinstance(v, int):
        return '', str(v)
    if isinstance(v, float):
        return '', repr(v)
    s = str(v)
    if s in ERRORS:
        return ' t="e"', s
    return ' t="str"', escape(s)


def _sheet_files(z):
    wbx = z.read('xl/workbook.xml').decode('utf-8')
    rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
    rid_target = dict(re.findall(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels))
    rid_target = {rid: t for t, rid in rid_target.items()}
    out = {}
    for name, rid in re.findall(r'<sheet[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
        t = rid_target[rid].lstrip('/')
        if not t.startswith('xl/'):
            t = 'xl/' + t
        out[name] = t
    return out


def inject(target_path, source_wb, sheet_names):
    """source_wb: openpyxl workbook loaded with data_only=True from the recalculated merged copy."""
    tmp = target_path + '.tmp'
    with zipfile.ZipFile(target_path) as zin:
        files = _sheet_files(zin)
        wanted = {files[n]: n for n in sheet_names}
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            stats = {}
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in wanted:
                    ws = source_wb[wanted[item.filename]]
                    values = {}
                    for row in ws.iter_rows():
                        for c in row:
                            if c.value is not None:
                                values[c.coordinate] = c.value
                    n = [0, 0]

                    def rep(m):
                        ref, attrs, f = m.group(1), m.group(2), m.group(3)
                        attrs = re.sub(r' t="[^"]*"', '', attrs)
                        t, v = _val(values.get(ref))
                        n[0] += 1
                        if ref in values:
                            n[1] += 1
                        return f'<c r="{ref}"{attrs}{t}><f>{f}</f><v>{v}</v></c>'
                    text = CELL_RE.sub(rep, data.decode('utf-8'))
                    # openpyxl writes every non-ASCII character as &#NNNNN; (8 bytes); plain UTF-8 makes the sheet
                    # XML smaller and quicker to open, and means exactly the same thing
                    text = NCR_RE.sub(lambda m: chr(int(m.group(1))) if int(m.group(1)) >= 128 else m.group(0), text)
                    data = text.encode('utf-8')
                    stats[wanted[item.filename]] = tuple(n)
                zout.writestr(item, data)
    shutil.move(tmp, target_path)
    return stats
