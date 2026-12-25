"""rc.py <dir> <file> : copy new/<file> to <dir>, open there with links updated, recalculate, save back over the copy"""
import sys, os, time, shutil
sys.path.insert(0,__import__('os').path.abspath(__file__+'/../../../门业出纳往来财务模板/程式'))
from linktest import Office, _pv, refresh
import uno
def recalc(d, f, src=__import__('os').environ.get('A050_TMP','/tmp/a050')+'/new/'):
    d = os.path.abspath(d); p = os.path.join(d, f)
    if src: shutil.copy(src + f, p)
    o = Office(trusted=[d])
    try:
        t = time.time(); doc = o.open(p); t1 = time.time() - t
        t = time.time(); refresh(o, doc); t2 = time.time() - t
        t = time.time(); doc.calculateAll(); t3 = time.time() - t
        doc.storeToURL(uno.systemPathToFileUrl(p + '.tmp.xlsx'), (_pv('FilterName', 'Calc MS Excel 2007 XML'),))
        doc.close(True)
        os.replace(p + '.tmp.xlsx', p)
        print(f, '打开', round(t1, 1), '更新', round(t2, 1), '全表重算', round(t3, 1), flush=True)
    finally:
        o.close()
if __name__ == '__main__':
    for f in sys.argv[2:]: recalc(sys.argv[1], f)
