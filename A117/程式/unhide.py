"""unhide.py <src.xlsx> <dst.xlsx>: copy an xlsx with every column visible. LibreOffice's xlsx export drops the cells
of hidden columns that lie below the last row used by visible columns, so the copy that gets recalculated must have
no hidden columns."""
import re
import sys
import zipfile


def unhide(src, dst):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename.startswith('xl/worksheets/sheet') and it.filename.endswith('.xml'):
                t = data.decode('utf-8')
                t = re.sub(r'<col [^>]*>', lambda m: m.group(0).replace(' hidden="1"', '').replace(' hidden="true"', ''), t)
                data = t.encode('utf-8')
            zout.writestr(it, data)


if __name__ == '__main__':
    unhide(sys.argv[1], sys.argv[2])
