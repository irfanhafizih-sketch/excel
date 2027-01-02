"""要交出去的那几本：搬到别的文件夹、只开报表本、更新链接，再跟独立算法比；顺便看链接是不是相对路径、有没有不该出现的字。
python3 final.py <暂存夹> <放两本的夹> nice|none"""
import sys, zipfile
from ekit import *
import test, view
from model import Model
tmp, src, kind = os.path.abspath(sys.argv[1]), os.path.abspath(sys.argv[2]), sys.argv[3]; shutil.rmtree(tmp, ignore_errors=True); shutil.copytree(src, tmp + '/pair'); say = None
for f in (ENTRY_FILE, REPORT_FILE):
    z = zipfile.ZipFile(f'{tmp}/pair/{f}'); t = {n: z.read(n).decode('utf8', 'ignore') for n in z.namelist() if n.endswith(('.xml', '.rels'))}; al = ''.join(t.values()); words = ''.join(v for n, v in t.items() if 'sharedStrings' in n or 'docProps' in n or 'workbook' in n); bad = [w for w in ('假资' + '料', '假' + '数据', '欧通', '千为', '/tmp/', '/home/', '#REF!') if w in al] + [w for w in ('A146', 'A084', 'Claude', 'claude') if w in words]
    link = [re.search(r'Target="([^"]*)"', x).group(1) for n, x in t.items() if n.startswith('xl/externalLinks/_rels')]; print('✓' if not bad and link in ([], [ENTRY_FILE]) else '✗', f, '不该有的字', bad or '无', '｜链接', link or '无')
say, W, o = start(tmp, '换一台 电脑（D盘）'); dat = test.data(kind)
if kind == 'none':                                                           # 空白版：只有预先放的账户、类别
    dat = dict(公司=None, 启用=D(2027, 1, 1), 账户=[(a, b, None, None) for a, b in ACCS], 类别=CATS, 其他=[], 表={k: [] for k in LEDGERS})
m = Model(dat); CELLS = list(test.CELLS.values()) + [(x[0], c) for x in test.TRI.values() for c in x[1:]]
try:
    r = o.open(W + REPORT_FILE); settle(o, r, (HOME, RB, YS, YF, XF, DK, GX))
    for k in (0, 1, 2):
        v = dict(test.VS[k]); pick(r, test.picks(v) if kind != 'none' else {}, CELLS); L = Live(r)
        if kind == 'none':
            c = test.Cmp(L, 'none'); x = test.Ctx(m, {}); test.money(c, x, {}); test.owe(c, x, 1); test.owe(c, x, 2); test.invoices(c, x, 1); test.invoices(c, x, 2); test.trade(c, x); test.home(c, x, test.others(c, x), True)
        else:
            c = test.check_all(L, m, v, f'第 {k} 组', True)
        say(f'{kind} 第 {k} 组：{c.n:,} 项跟独立算法一样，没有错误值', not c.bad and not errors(r), (len(c.bad), [q[1:] for q in c.bad[:6]], errors(r)))
        if kind == 'none':
            break
    r.close(True)
finally:
    o.close()
sys.exit(1 if say.bad else 0)
