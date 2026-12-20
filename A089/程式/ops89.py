"""ops89.py <暂存资料夹> <xlsx skill 的 recalc.py>
需求 7（交付前测试）的「实际操作」：用 LibreOffice（UNO）真的打开两本，一步一步做；每一步存好、关掉录入本，再打开报表本（更新链接）读数核对。
  ① 新增与跨年：一套小帐（2026-12、2027-01 的销售、采购、收付款）；报表本看 2026年12月、2027年1月，应收汇总、客户销售看 2026 年、2027 年；
     数字跟独立模型（tentry89 + tmodel89）算的比。
  ② 插行：销售录入在第一行资料上面插一行（乙卖 10 盒）、资金录入在第 1、2 笔中间插一行（收这 190 元），核对余额、库存、报表增量。
  ③ 删行：删掉刚插的两行，报表回到插行以前的数。
  ④ 整行复制：把最后一行带公式的空行复制到预留区以外（中间隔几行空的），录一笔，下面再留一行带公式的空白；检查下拉、格式、隐藏栏、公式。
  ⑤ 取数边界：在报表取数上限的最后一行和上限以外各录一笔，首页提示超出取数上限；照使用说明在报表本销售镜像「▲ 到这里为止」上面插入复制的行，
     上限以外那笔也算进来。
  ⑥ 重开：两本都关掉，再从同一个资料夹打开报表本、更新链接，数一样。
资料夹里留下 ops.log（每一步的结果）。A089_SMALL=1 小容量（开发用）；交付前用正式容量跑。"""
import datetime as dt
import json
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.dont_write_bytecode = True
from linktest import Office, cell, refresh
from layout89 import *
import build89
import entry89
import tentry89
import tmodel89
from rbase89 import ROWS, HOME, PLS, ZK, KXS, YSH, YWG, CB, MIRROR
from report89a import PL_ROW

D = dt.datetime
EPOCH = D(1899, 12, 30)
serial = lambda d: (d - EPOCH).days


def fixture():
    """一套小帐：开账 2026-12-01；沧县医药药材 过票（3.5点、16.5点）；业务员 甲、乙；直营；12 月、1 月的销售"""
    cells = {}

    def put(sheet, r, c, v):
        if v is not None and v != '':
            cells.setdefault(sheet, {})[(r, c)] = v
    put(JC, SET['name'], 'B', '天津安和医药供应链有限公司')
    put(JC, SET['open'], 'B', D(2026, 12, 1))
    put(JC, SET['asof'], 'B', D(2027, 1, 15))
    for i, (n, a) in enumerate((('招商银行卡', 10000), ('微信', 0))):
        put(JC, JR0 + i, ACCc['name'], n)
        put(JC, JR0 + i, ACCc['open'], a)
    for i, (n, t, it) in enumerate((('收客户回款', '收货款', ''), ('付采购货款', '付货款', ''), ('付快递费用', '费用', '配送成本'),
                                     ('付业务高开返点', '高开返点', ''), ('股东往来', '股东往来', ''))):
        put(JC, JR0 + i, CATc['name'], n)
        put(JC, JR0 + i, CATc['type'], t)
        put(JC, JR0 + i, CATc['item'], it)
    for k, v in dict(code='01', name='沧县医药药材', full='沧县医药药材有限公司', type='过票商业', r1=0.02, b1='出库金额（票面金额）',
                     r2=0.01, s_noinv=0.035, s_inv=0.165, e_hi=450, e_mid=225, e_half=0.5).items():
        put(SY, SY_R0, SYc[k], v)
    for i, row in enumerate((('业务帐期', '客户', '按回款', 30, '', ''), ('直营帐期', '客户', '按回款', 60, '', ''))):
        for k, v in zip(('name', 'who', 'gkr', 'days', 'note', 'fast'), row):
            put(KH, JS_R0 + i, JSc[k], v)
    for i, d in enumerate((dict(code='01', name='甲', dept='天津', rtype='业务员'), dict(code='02', name='乙', dept='天津', rtype='业务员'),
                           dict(code='03', name='直营', dept='公司', rtype='公司'))):
        for k, v in d.items():
            put(RY, RY_R0 + i, RYc[k], v)
    for k, v in dict(code='001', name='六味地黄丸', unit='盒', sup='安徽同济医药有限公司', cost=12.5, dj=14.5, gh=19).items():
        put(SP, SP_R0, SPc[k], v)
    for i, (n, sp, biz, st) in enumerate((('天津仁和堂药店', '甲', '沧县医药药材', '业务帐期'), ('河北安泰连锁', '直营', '沧县医药药材', '直营帐期'))):
        for k, v in dict(code=f'0{i + 1}', name=n, sp=sp, biz=biz, settle=st).items():
            put(KH, KH_R0 + i, KHc[k], v)
    C = kc_cols(1)
    put(KC, KC_HR, C['biz'], '沧县医药药材')
    put(KC, KC_R0, C['no'], 1)
    put(KC, KC_R0, C['prod'], '六味地黄丸')
    put(KC, KC_R0, C['q0'], 100)
    put(KC, KC_R0, C['safe'], 50)
    gj = [dict(date=D(2026, 12, 2), idate=D(2026, 12, 3), biz='沧县医药药材', sup='安徽同济医药有限公司', prod='六味地黄丸', qty=200,
               st='已付清')]
    xs = [dict(date=D(2026, 12, 10), cus='天津仁和堂药店', prod='六味地黄丸', qty=100, inv='否', st='未付清'),
          dict(date=D(2026, 12, 20), cus='河北安泰连锁', prod='六味地黄丸', qty=50, inv='是', st='未付清'),
          dict(date=D(2027, 1, 5), cus='天津仁和堂药店', prod='六味地黄丸', qty=20, inv='是', st='未付清')]
    zj = [dict(date=D(2026, 12, 15), acct='招商银行卡', memo='仁和堂回款', inc=1900, cat='收客户回款', obj='天津仁和堂药店'),
          dict(date=D(2026, 12, 28), acct='招商银行卡', memo='付货款', out=2500, cat='付采购货款'),
          dict(date=D(2027, 1, 10), acct='微信', memo='甲的高开', out=150, cat='付业务高开返点', obj='甲')]
    for sheet, rows_, spec in ((GJ, gj, GJc), (XS, xs, XSc), (ZJ, zj, ZJc)):
        for i, d in enumerate(rows_):
            for k, v in d.items():
                put(sheet, ROW0[sheet] + i, spec[k], v)
    return {'cells': cells, 'used': {XS: len(xs), GJ: len(gj), ZJ: len(zj), HB: 0, GZ: 0, TZ: 0}}


def shifted(bk, sheet, at, n=1):
    """bk with n rows inserted in `sheet` at row `at` (rows at and below move down)"""
    out = {'cells': {s: dict(c) for s, c in bk['cells'].items()}, 'used': dict(bk['used'])}
    cs = out['cells'].setdefault(sheet, {})
    moved = {}
    for (r, c), v in cs.items():
        moved[(r + n if r >= at else r, c)] = v
    out['cells'][sheet] = moved
    out['used'][sheet] += n
    return out


def add_row(bk, sheet, r, d):
    spec = {XS: XSc, ZJ: ZJc, GJ: GJc}[sheet]
    for k, v in d.items():
        bk['cells'].setdefault(sheet, {})[(r, spec[k])] = v


def model_keys(bk, view):
    """the figures the steps check, from the independent model"""
    e = tentry89.E(bk['cells'], bk['used']).run({t: entry89.KD_AT[t] for t in entry89.KD_ROWS})
    m = tmodel89.Model(e.v, view).run()
    pv = m.pl_view()
    out = {f'PL_{k}_m': pv[k][1] for k in ('sales', 'mat', 'dist', 'rpt', 'inc', 'cost', 'profit')}
    out.update({f'PL_{k}_y': pv[k][2] for k in ('sales', 'mat', 'dist', 'rpt', 'inc', 'cost', 'profit')})
    out['ZK_a'], out['ZK_l'] = m.zk_ta, m.zk_tl
    out['ZK_chk'] = tentry89.xround(m.zk_ta - m.zk_tl - (m.bsT['e0'] + m.bsT['pft'] + m.bsT['eq']))
    out['KS_tot'] = tentry89.xround(sum(t[5] for t in m.ks))
    out['YS_tot'] = tentry89.xround(sum(t[5] for t in m.ys))
    for name, fa, v in m.yw:
        for k in ('amt', 'p35', 'p165', 'fan'):
            out[f'YW_{name}_{k}'] = v[k]
    return out, e, m


def read_keys(d):
    g = lambda sh, ref: cell(d, sh, ref)
    out = {}
    for k in ('sales', 'mat', 'dist', 'rpt', 'inc', 'cost', 'profit'):
        out[f'PL_{k}_m'] = g(PLS, f'D{PL_ROW[k]}')
        out[f'PL_{k}_y'] = g(PLS, f'E{PL_ROW[k]}')
    Z = ROWS['zk']
    out['ZK_a'], out['ZK_l'], out['ZK_chk'] = g(ZK, f'D{Z["r_a"]}'), g(ZK, f'D{Z["r_l"]}'), g(ZK, f'D{Z["rc"] + 5}')
    out['KS_tot'] = g(KXS, f'P{ROWS["ks"]["rt"]}')
    out['KS_chk'] = g(KXS, 'D4')
    out['YS_tot'] = g(YSH, f'Q{ROWS["ys"]["rt"]}')
    R = ROWS['yw']
    for t in range(N_RY):
        name = g(YWG, f'B{R["rs"] + t}')
        if name:
            for k, L_ in (('amt', 'C'), ('p35', 'F'), ('p165', 'G'), ('fan', 'I')):
                v = g(YWG, f'{L_}{R["rs"] + t}')
                out[f'YW_{name}_{k}'] = v if isinstance(v, float) else 0.0
    for j, nm_ in enumerate(('销售录入', '采购录入', '资金录入', '往来调整', '直营红包费用', '后勤工资费用')):
        out[f'HOME_{nm_}_red'] = g(HOME, f'B{16 + j}')
        out[f'HOME_{nm_}_cap'] = g(HOME, f'D{16 + j}')
    return out


class Log:
    def __init__(self, path):
        self.path = path
        self.items = []
        self.fail = 0

    def check(self, label, got, want, tol=0.005):
        if isinstance(want, (int, float)) and isinstance(got, (int, float)):
            ok = abs(float(got) - float(want)) <= tol
        else:
            ok = got == want
        self.items.append(dict(check=label, got=got, want=want, ok=ok))
        if not ok:
            self.fail += 1
        print(('  ok   ' if ok else '  FAIL ') + f'{label}: {got!r}' + ('' if ok else f'（应该是 {want!r}）'), flush=True)
        return ok

    def note(self, text):
        self.items.append(dict(note=text))
        print(text, flush=True)

    def save(self):
        with open(self.path, 'w', encoding='utf-8') as f:
            json.dump(self.items, f, ensure_ascii=False, indent=1, default=str)


def last_col(sheet):
    cur = sheet.createCursor()
    cur.gotoEndOfUsedArea(False)
    return cur.RangeAddress.EndColumn


def copy_row(sheet, src_row, dst_row):
    lc = last_col(sheet)
    src = sheet.getCellRangeByPosition(0, src_row - 1, lc, src_row - 1).RangeAddress
    sheet.copyRange(sheet.getCellByPosition(0, dst_row - 1).CellAddress, src)


def insert_copied_row(sheet, template_row, at_row):
    """插入一行，再把带公式的空行复制过来（＝「插入复制的单元格」）"""
    sheet.Rows.insertByIndex(at_row - 1, 1)
    t = template_row + (1 if template_row >= at_row else 0)
    copy_row(sheet, t, at_row)


def setv(sheet, ref, v):
    c = sheet.getCellRangeByName(ref)
    if isinstance(v, D):
        c.Value = serial(v)
    elif isinstance(v, str):
        c.String = v
    else:
        c.Value = v


def last_formula_row(sheet, col_, first, last):
    arr = sheet.getCellRangeByName(f'{col_}{first}:{col_}{last}').getFormulaArray()
    n = -1
    for i, row in enumerate(arr):
        if str(row[0]).startswith('='):
            n = i
    return first + n


def stable(o, d, least=3, most=10):
    prev, n = None, 0
    while True:
        refresh(o, d)
        n += 1
        cur = read_keys(d)
        if n >= least and cur == prev:
            return n
        if n >= most:
            raise RuntimeError('报表本读了 %d 次还在变' % n)
        prev = cur


class Pair:
    def __init__(self, folder):
        self.folder = folder
        self.entry = os.path.join(folder, ENTRY_FILE)
        self.report = os.path.join(folder, REPORT_FILE)

    def report_values(self, o, settings):
        """settings: {tag: (年, 月, 报表年)}: 首页 B4/D4 and the year selectors (B3 of 应收汇总、客户销售)"""
        t0 = time.time()
        d = o.open(self.report, update=True)
        out = {}
        try:
            stable(o, d)
            t_open = time.time() - t0
            for tag, (y, mo, yy) in settings.items():
                h = d.Sheets.getByName(HOME)
                for ref, v in (('B4', y), ('D4', mo)):
                    c = h.getCellRangeByName(ref)
                    c.setString('') if v is None else setattr(c, 'Value', v)
                for sh_ in (YSH, KXS):
                    c = d.Sheets.getByName(sh_).getCellRangeByName('B3')
                    c.setString('') if yy is None else setattr(c, 'Value', yy)
                d.calculateAll()
                out[tag] = read_keys(d)
        finally:
            d.close(True)
        out['_open_s'] = round(t_open, 1)
        return out


VIEWS = {'12': (2026, 12, 2026), '1': (2027, 1, 2027)}


def model_views(bk):
    out = {}
    for tag, (y, mo, yy) in VIEWS.items():
        out[tag] = model_keys(bk, dict(B4=y, D4=mo, year=yy))[0]
    return out


def compare(log, step, got, want):
    for tag in want:
        for k, v in want[tag].items():
            log.check(f'{step} {tag} 月 {k}', got[tag].get(k, 0.0 if isinstance(v, float) else None), v)


def main(tmp, recalc):
    os.makedirs(tmp, exist_ok=True)
    folder = os.path.join(tmp, 'pair')
    if os.path.exists(folder):
        shutil.rmtree(folder)
    log = Log(os.path.join(tmp, 'ops.log'))
    bk = fixture()
    t0 = time.time()
    build89.main(folder, recalc, sizes={s: bk['used'].get(s, 0) for s in LIGHT}, fill=lambda wb: _fill(wb, bk),
                 merged_path=os.path.join(tmp, '_ops_merged.xlsx'))
    log.note(f'建好两本（容量：销售录入预留 {RESERVE[XS]} 行、报表读 {CAP[XS]} 行），{round(time.time() - t0)} 秒')
    P = Pair(folder)
    o = Office(trusted=[folder])
    R0x, R0z = XS_R0, ZJ_R0
    try:
        # ------------------------------------------------------------ ① 新增与跨年
        log.note('① 新增与跨年：打开报表本（录入本关着）、更新链接，看 2026年12月（2026 年）和 2027年1月（2027 年）')
        base = P.report_values(o, VIEWS)
        log.note(f'   报表本打开、更新链接 {base["_open_s"]} 秒')
        want = model_views(bk)
        compare(log, '①', base, want)
        log.check('① 12 月销售收入（100×19＋50×19）', base['12']['PL_sales_m'], 2850)
        log.check('① 1 月销售收入（20×19）', base['1']['PL_sales_m'], 380)
        log.check('① 2027 年本年只有 1 月', base['1']['PL_sales_y'], 380)
        log.check('① 甲 12 月 3.5点（(19－14.5)×100×3.5%）', base['12']['YW_甲_p35'], 15.75)
        log.check('① 甲 1 月 16.5点（(19－14.5)×20×16.5%）', base['1']['YW_甲_p165'], 14.85)
        log.check('① 客户销售 2027 年合计', base['1']['KS_tot'], 380)
        log.check('① 应收汇总 2026 年（以前年度＋12 月）', base['12']['YS_tot'], 2850 + 380 * 0)
        # ------------------------------------------------------------ ② 插行
        log.note('② 插行：销售录入在第一行资料上面插一行（乙 2026-12-12 卖 10 盒），资金录入在第 1、2 笔中间插一行（收这 190 元），'
                 '采购录入在第一行资料上面插一行（12-05 进 100 盒，进货价 13）')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        zj = e.Sheets.getByName(ZJ)
        gjs = e.Sheets.getByName(GJ)
        tx = last_formula_row(xs, XSH['has'], R0x, R0x + CAP[XS] + 10)
        tz = last_formula_row(zj, ZJH['has'], R0z, R0z + CAP[ZJ] + 10)
        tg = last_formula_row(gjs, GJH['has'], GJ_R0, GJ_R0 + CAP[GJ] + 10)
        log.note(f'   销售录入公式到第 {tx} 行、资金录入公式到第 {tz} 行、采购录入公式到第 {tg} 行（预留的空行）')
        gnet0 = gjs.getCellRangeByName('D3').Value
        insert_copied_row(gjs, tg, GJ_R0)
        new_gj = dict(date=D(2026, 12, 5), idate=D(2026, 12, 6), biz='沧县医药药材', sup='安徽同济医药有限公司', prod='六味地黄丸', qty=100,
                      price=13, st='未付清')
        for k, v in new_gj.items():
            setv(gjs, f'{GJc[k]}{GJ_R0}', v)
        bal_before = [zj.getCellRangeByName(f'{ZJc["bal"]}{r}').Value for r in range(R0z, R0z + 3)]
        kc = e.Sheets.getByName(KC)
        C1 = kc_cols(1)
        qout0 = kc.getCellRangeByName(f'{C1["qout"]}{KC_R0}').Value
        insert_copied_row(xs, tx, R0x)
        new_xs = dict(date=D(2026, 12, 12), cus='天津仁和堂药店', sp='乙', prod='六味地黄丸', qty=10, inv='否', st='未付清')
        for k, v in new_xs.items():
            setv(xs, f'{XSc[k]}{R0x}', v)
        insert_copied_row(zj, tz, R0z + 1)
        new_zj = dict(date=D(2026, 12, 16), acct='招商银行卡', memo='仁和堂回款（乙）', inc=190, cat='收客户回款', obj='天津仁和堂药店')
        for k, v in new_zj.items():
            setv(zj, f'{ZJc[k]}{R0z + 1}', v)
        e.calculateAll()
        log.check('插的销售行金额（10×19，淡绿默认单价）', xs.getCellRangeByName(f'{XSc["amt"]}{R0x}').Value, 190)
        log.check('插的销售行 3.5点（(19－14.5)×10×3.5%）', xs.getCellRangeByName(f'{XSc["p35"]}{R0x}').Value, 1.58)
        log.check('插的销售行底价（业务员乙）', xs.getCellRangeByName(f'{XSc["dj"]}{R0x}').Value, 14.5)
        log.check('原来第一行（甲）还在下一行', xs.getCellRangeByName(f'{XSc["sp"]}{R0x + 1}').String, '甲')
        log.check('插的资金行余额（10000＋1900＋190）', zj.getCellRangeByName(f'{ZJc["bal"]}{R0z + 1}').Value, 12090)
        log.check('后面一笔的余额跟着加 190', zj.getCellRangeByName(f'{ZJc["bal"]}{R0z + 2}').Value, bal_before[1] + 190)
        log.check('实时自动库存销售数量多 10', kc.getCellRangeByName(f'{C1["qout"]}{KC_R0}').Value, qout0 + 10)
        log.check('插的采购行金额（100×13）', gjs.getCellRangeByName(f'{GJc["amt"]}{GJ_R0}').Value, 1300)
        log.check('原来第一行采购还在下一行（数量 200）', gjs.getCellRangeByName(f'{GJc["qty"]}{GJ_R0 + 1}').Value, 200)
        log.check('采购看板的采购净额多 1300', gjs.getCellRangeByName('D3').Value, gnet0 + 1300)
        e.store()
        e.close(True)
        bk2 = shifted(shifted(shifted(bk, XS, R0x), ZJ, R0z + 1), GJ, GJ_R0)
        add_row(bk2, XS, R0x, new_xs)
        add_row(bk2, ZJ, R0z + 1, new_zj)
        add_row(bk2, GJ, GJ_R0, new_gj)
        ins = P.report_values(o, VIEWS)
        compare(log, '②', ins, model_views(bk2))
        log.check('② 12 月销售收入多 190', ins['12']['PL_sales_m'], base['12']['PL_sales_m'] + 190)
        log.check('② 乙的实发高开（45－1.58）', ins['12']['YW_乙_fan'], 43.42)
        log.check('② 资产负债表核对', ins['12']['ZK_chk'], 0)
        # ------------------------------------------------------------ ③ 删行
        log.note('③ 删行：删掉刚插的三行')
        e = o.open(P.entry, update=False)
        e.Sheets.getByName(XS).Rows.removeByIndex(R0x - 1, 1)
        e.Sheets.getByName(ZJ).Rows.removeByIndex(R0z, 1)
        e.Sheets.getByName(GJ).Rows.removeByIndex(GJ_R0 - 1, 1)
        e.calculateAll()
        zj = e.Sheets.getByName(ZJ)
        log.check('删行后余额回到原来', [zj.getCellRangeByName(f'{ZJc["bal"]}{r}').Value for r in range(R0z, R0z + 3)], bal_before)
        e.store()
        e.close(True)
        dele = P.report_values(o, VIEWS)
        for tag in VIEWS:
            diff = [k for k in base[tag] if base[tag][k] != dele[tag].get(k)]
            log.check(f'③ 删行后 {tag} 月报表回到插行以前（不一样的格子）', diff, [])
        # ------------------------------------------------------------ ④ 整行复制
        log.note('④ 整行复制：把最后一行带公式的空行复制到预留区以外（中间隔 5 行空的），录一笔，下面再留一行带公式的空白')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        tx = last_formula_row(xs, XSH['has'], R0x, R0x + CAP[XS] + 10)
        far = tx + 6
        copy_row(xs, tx, far)
        copy_row(xs, tx, far + 1)
        new4 = dict(date=D(2026, 12, 26), cus='河北安泰连锁', prod='六味地黄丸', qty=5, inv='否', st='未付清')
        for k, v in new4.items():
            setv(xs, f'{XSc[k]}{far}', v)
        e.calculateAll()
        log.check('复制的行有下拉（客户）', xs.getCellRangeByName(f'{XSc["cus"]}{far}').Validation.Type.value, 'LIST')
        log.check('复制的行日期格式', xs.getCellRangeByName(f'{XSc["date"]}{far}').NumberFormat
                  == xs.getCellRangeByName(f'{XSc["date"]}{R0x}').NumberFormat, True)
        log.check('复制的行隐藏栏有公式', xs.getCellRangeByName(f'{XSH["has"]}{far}').Formula.startswith('='), True)
        log.check('隐藏栏还是隐藏的', xs.Columns.getByName(XSH['has']).IsVisible, False)
        log.check('复制的行出库商业（淡绿默认）', xs.getCellRangeByName(f'{XSc["biz"]}{far}').String, '沧县医药药材')
        log.check('复制的行金额（5×19）', xs.getCellRangeByName(f'{XSc["amt"]}{far}').Value, 95)
        log.check('下面留的空白行有公式', xs.getCellRangeByName(f'{XSH["has"]}{far + 1}').Formula.startswith('='), True)
        log.check('中间的空行没公式（有内容＝空）', xs.getCellRangeByName(f'{XSH["has"]}{tx + 3}').String, '')
        e.store()
        e.close(True)
        bk4 = {'cells': {s: dict(c) for s, c in bk['cells'].items()}, 'used': dict(bk['used'])}
        add_row(bk4, XS, far, new4)
        bk4['used'][XS] = far - R0x + 2 - RESERVE[XS]          # the model's rows reach down to the copied blank row
        cp = P.report_values(o, VIEWS)
        compare(log, '④', cp, model_views(bk4))
        log.check('④ 12 月销售收入多 95', cp['12']['PL_sales_m'], base['12']['PL_sales_m'] + 95)
        log.check('④ 首页取数提示（空＝没超出）', cp['12']['HOME_销售录入_cap'], '')
        # ------------------------------------------------------------ ⑤ 取数边界
        cap = CAP[XS]
        r_last, r_out = R0x + cap - 1, R0x + cap
        log.note(f'⑤ 取数边界：报表本销售镜像读 {cap} 行（录入本第 {R0x}～{r_last} 行）；在第 {r_last} 行、第 {r_out} 行各录一笔')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        tx = last_formula_row(xs, XSH['has'], R0x, R0x + cap + 10)
        for rr, q in ((r_last, 2), (r_out, 3)):
            copy_row(xs, tx, rr)
            for k, v in dict(date=D(2026, 12, 27), cus='河北安泰连锁', prod='六味地黄丸', qty=q, inv='否', st='未付清').items():
                setv(xs, f'{XSc[k]}{rr}', v)
        copy_row(xs, tx, r_out + 1)
        e.calculateAll()
        e.store()
        e.close(True)
        bd = P.report_values(o, {'12': VIEWS['12']})['12']
        log.check('⑤ 上限最后一行那笔算了、上限以外那笔没算（＋2×19）', bd['PL_sales_m'], cp['12']['PL_sales_m'] + 38)
        log.check('⑤ 首页提示超出取数上限', bd['HOME_销售录入_cap'], '超出取数上限（见使用说明）')
        log.note('   照使用说明：报表本取消隐藏「销售镜像」，在「▲ 到这里为止」上面插入复制的行（加 10 行）')
        d = o.open(P.report, update=True)
        stable(o, d)
        mws = d.Sheets.getByName(MIRROR[XS])
        sent = cap + 2
        log.check('镜像最后一行是「▲ 到这里为止」', mws.getCellRangeByName(f'A{sent}').String.startswith('▲'), True)
        mws.Rows.insertByIndex(sent - 1, 10)
        for k in range(10):
            copy_row(mws, sent - 1, sent + k)
        log.check('「▲ 到这里为止」往下移了 10 行', mws.getCellRangeByName(f'A{sent + 10}').String.startswith('▲'), True)
        h = d.Sheets.getByName(HOME)
        h.getCellRangeByName('B4').Value = 2026
        h.getCellRangeByName('D4').Value = 12
        d.calculateAll()
        d.calculateAll()
        ext = read_keys(d)
        log.check('⑤ 加长以后上限以外那笔也算了（再＋3×19）', ext['PL_sales_m'], cp['12']['PL_sales_m'] + 38 + 57)
        log.check('⑤ 首页不再提示超出，改提示快满了（读 10 行以上）', ext['HOME_销售录入_cap'],
                  f'快满了：读到第 {cap + 1} 行，最多 {cap + 10} 行')
        log.check('⑤ 资产负债表核对', ext['ZK_chk'], 0)
        d.store()
        d.close(True)
        # ------------------------------------------------------------ ⑥ 重开
        log.note('⑥ 两本都关掉，再从同一个资料夹打开报表本、更新链接')
        again = P.report_values(o, VIEWS)
        log.check('⑥ 重开后 12 月跟加长以后一样（不一样的格子）', [k for k in ext if ext[k] != again['12'].get(k)], [])
        log.check('⑥ 重开后 1 月资产负债表核对', again['1']['ZK_chk'], 0)
        log.note(f'   报表本打开、更新链接 {again["_open_s"]} 秒')
    finally:
        o.close()
        log.save()
    print('FAILED', log.fail) if log.fail else print('ALL OK')
    return log.fail


def _fill(wb, bk):
    for sheet, cells in bk['cells'].items():
        ws = wb[sheet]
        for (r, c), v in cells.items():
            ws[f'{c}{r}'].value = v


if __name__ == '__main__':
    sys.exit(1 if main(sys.argv[1], sys.argv[2]) else 0)
