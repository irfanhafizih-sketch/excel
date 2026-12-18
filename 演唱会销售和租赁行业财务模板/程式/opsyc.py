"""opsyc.py <暂存资料夹> <xlsx skill 的 recalc.py>
需求第 7 项、双表测试用例的「实际操作」：用 LibreOffice（UNO）真的打开两本，一步一步做，每一步关掉录入本、再打开报表本更新链接读数核对。
  ① 新增与跨年：双表测试用例的资料（12 月销售、租赁、押金，1 月发提成、退押金），查 12 月、1 月、2026 年、2027 年。
  ② 中间插行：销售单在甲那一行上面插一行（乙卖 10 支）、资金台账在两笔中间插一行（收这笔钱），核对单号、凭证号、余额、业绩提成、报表增量。
  ③ 删除：删掉刚插的两行，报表回到插行以前的数。
  ④ 整行复制：把最后一行带公式的空行复制到预留区以外（中间留空行），录一笔、下面再留一行空白，报表只算一次；检查下拉、格式、隐藏栏、公式。
  ⑤ 取数边界：在报表取数上限的最后一行和上限以外各录一笔，首页提示超过上限；照使用说明在报表本的销售镜像「到这里为止」上面插入复制的行，
     上限以外那笔也算进来。
  ⑥ 重开：两本都关掉，再从同一个资料夹打开报表本、更新链接，数一样。
资料夹里留下：ops.log（每一步的结果）。性能（预计一年的资料量）用 perfyc.py。"""
import datetime as dt
import json
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office, cell, refresh
from layoutyc import *
import buildyc
from rbaseyc import ROWS, HOME, LR, BK, BS, XL, YJ, KMB, PZL, MIRROR

D = dt.datetime
EPOCH = D(1899, 12, 30)
serial = lambda d: (d - EPOCH).days


def fixture():
    """双表测试用例：销售 甲 100 支×30（单位成本 18，提成按销售额 5%），租赁 租金 1200、直接成本 400；押金跨年收、退；1 月发提成"""
    return {
        'set': {'name': '星河应援用品有限公司', 'open': D(2026, 12, 1)},
        'accounts': [('现金', '现金', 0, ''), ('公司银行', '银行', 10000, '对公账户'), ('微信收款', '微信', 0, ''),
                     ('支付宝收款', '支付宝', 0, '')],
        'products': [{'code': 'YYB01', 'name': '应援棒', 'unit': '支', 'price': 30, 'rent': 12, 'comp': 40},
                     {'code': 'DP01', 'name': '灯牌', 'unit': '块', 'price': 60, 'rent': 30, 'comp': 80}],
        'units': [{'name': '零售客户', 'type': '客户'}, {'name': '星河演出公司', 'type': '客户'}, {'name': '应援棒工厂', 'type': '供应商'}],
        'employees': [{'name': '甲', 'seg': '销售'}, {'name': '乙', 'seg': '销售'}],
        'opening': [{'item': '实收资本', 'amt': 10000}],
        'cg': [{'date': D(2026, 12, 5), 'sup': '应援棒工厂', 'prod': '应援棒', 'qty': 110, 'price': 18}],
        'xs': [{'date': D(2026, 12, 20), 'emp': '甲', 'prod': '应援棒', 'qty': 100, 'event': '12·20 跨年预热演唱会'}],
        'zl': [{'date': D(2026, 12, 20), 'cust': '星河演出公司', 'prod': '灯牌', 'qty': 40, 'rdate': D(2026, 12, 22),
                'event': '12·20 跨年预热演唱会'}],
        'zj': [{'date': D(2026, 12, 20), 'cat': '收销售货款', 'party': '零售客户', 'acct': '现金', 'inc': 3000, 'memo': '现场零售'},
               {'date': D(2026, 12, 20), 'cat': '收租金', 'party': '星河演出公司', 'acct': '公司银行', 'inc': 1200},
               {'date': D(2026, 12, 20), 'cat': '收租赁押金', 'party': '星河演出公司', 'acct': '公司银行', 'inc': 500},
               {'date': D(2026, 12, 21), 'cat': '租赁物流运费', 'acct': '现金', 'out': 400, 'memo': '应援棒来回运费'},
               {'date': D(2026, 12, 28), 'cat': '付供应商货款', 'party': '应援棒工厂', 'acct': '公司银行', 'out': 1980},
               {'date': D(2027, 1, 5), 'cat': '退租赁押金', 'party': '星河演出公司', 'acct': '公司银行', 'out': 500},
               {'date': D(2027, 1, 10), 'cat': '发工资', 'emp': '甲', 'acct': '公司银行', 'out': 150, 'memo': '发 12 月提成'}],
    }


class Log:
    def __init__(self, path):
        self.path = path
        self.items = []
        self.fail = 0

    def check(self, label, got, want, tol=0.005):
        ok = (abs(float(got) - float(want)) <= tol) if isinstance(want, (int, float)) and isinstance(got, (int, float)) else got == want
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
    """复制一整行（公式、格式、下拉、隐藏栏的公式）到另一行（1 开始的行号）"""
    lc = last_col(sheet)
    src = sheet.getCellRangeByPosition(0, src_row - 1, lc, src_row - 1).RangeAddress
    sheet.copyRange(sheet.getCellByPosition(0, dst_row - 1).CellAddress, src)


def insert_copied_row(sheet, template_row, at_row):
    """在 at_row 插入一行，再把带公式的空行复制过来（就是「插入复制的单元格」）"""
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


class Pair:
    def __init__(self, folder):
        self.folder = folder
        self.entry = os.path.join(folder, ENTRY_FILE)
        self.report = os.path.join(folder, REPORT_FILE)

    def report_values(self, o, settings):
        """打开报表本（更新链接），按 settings 选首页年月，读核对的格子；返回 {名字: 值}"""
        t0 = time.time()
        d = o.open(self.report, update=True)
        out = {}
        try:
            stable(o, d)
            t_open = time.time() - t0
            for tag, (y, mo) in settings.items():
                h = d.Sheets.getByName(HOME)
                for ref, v in (('B4', y), ('D4', mo)):
                    c = h.getCellRangeByName(ref)
                    if v is None:
                        c.setString('')
                    else:
                        c.Value = v
                d.calculateAll()
                out[tag] = read_report(d)
        finally:
            d.close(True)
        out['_open_s'] = round(t_open, 1)
        return out


def stable(o, d, least=3, most=8):
    """LibreOffice fills the link cache bit by bit: refresh until two reads in a row are the same (at least `least` reads)"""
    prev, n = None, 0
    while True:
        refresh(o, d)
        n += 1
        cur = read_report(d)
        if n >= least and cur == prev:
            return n
        if n >= most:
            raise RuntimeError('报表本读了 %d 次还在变' % n)
        prev = cur


def vcount(title):
    import re
    m = re.search(r'记账凭证 (\d+) 张，转账凭证 (\d+) 张', title or '')
    return (int(m.group(1)), int(m.group(2))) if m else None


def read_report(d):
    g = lambda sh, ref: cell(d, sh, ref)
    lr, bk = ROWS['lr'], ROWS['bk']
    v = {f'LR{no}_m': g(LR, f'C{r}') for no, r in lr.items()}
    v.update({f'LR{no}_y': g(LR, f'D{r}') for no, r in lr.items()})
    for k in ('rev', 'cost', 'gp', 'sell', 'comm', 'sp', 'spa'):
        for col_, seg in zip('BCDE', ('销售', '租赁', '公共', '合计')):
            v[f'BK_{k}_{seg}'] = g(BK, f'{col_}{bk[k]}')
    for k, r in ROWS['bs_l'].items():
        v[f'BS_{k}'] = g(BS, f'B{r}')
        v[f'BS_{k}_y0'] = g(BS, f'C{r}')
    for k, r in ROWS['bs_r'].items():
        v[f'BS_{k}'] = g(BS, f'E{r}')
        v[f'BS_{k}_y0'] = g(BS, f'F{r}')
    v['BS_chk'] = g(BS, f'B{ROWS["bs_chk"]}')
    v['XL_end'] = g(XL, f'B{ROWS["xl"]["end"]}')
    v['XL_chk'] = g(XL, f'B{ROWS["xl"]["chk"]}')
    v['KMB_chk'] = g(KMB, 'E4')
    v['PZL_bad'] = g(PZL, 'E3')
    v['PZL_title'] = g(PZL, 'A3')
    yj = ROWS['yj']
    for k in range(6):
        name = g(YJ, f'A{yj["r0"] + k}')
        if name:
            v[f'YJ_{name}_sales'] = g(YJ, f'C{yj["r0"] + k}')
            v[f'YJ_{name}_comm'] = g(YJ, f'H{yj["r0"] + k}')
            v[f'YJ_{name}_rent'] = g(YJ, f'E{yj["r0"] + k}')
    ha, hb = ROWS['home_chk']
    for r in range(ha, hb + 1):
        nm_ = g(HOME, f'A{r}')
        v[f'HOME_{nm_}_red'] = g(HOME, f'B{r}')
        v[f'HOME_{nm_}_cap'] = g(HOME, f'E{r}')
        v[f'HOME_{nm_}_nof'] = g(HOME, f'D{r}')
    return v


def main(tmp, recalc):
    os.makedirs(tmp, exist_ok=True)
    folder = os.path.join(tmp, 'pair')
    if os.path.exists(folder):
        shutil.rmtree(folder)
    log = Log(os.path.join(tmp, 'ops.log'))
    t0 = time.time()
    buildyc.main(folder, recalc, book=fixture(), merged_path=os.path.join(tmp, '_ops_merged.xlsx'))
    log.note(f'建好两本（双表测试用例的资料），{round(time.time() - t0)} 秒')
    P = Pair(folder)
    o = Office(trusted=[folder])
    try:
        # ------------------------------------------------------------ ① 新增与跨年
        log.note('① 新增与跨年：打开报表本（录入本关着）、更新链接，查 2026-12、2027-01、2026 年、2027 年')
        base = P.report_values(o, {'12': (2026, 12), '1': (2027, 1), 'y26': (2026, None), 'y27': (2027, None)})
        log.note(f'   报表本打开、更新链接 {base["_open_s"]} 秒')
        b12, b1 = base['12'], base['1']
        for k, want in (('LR2_m', 3000), ('LR6_m', 1800), ('LR3_m', 1200), ('LR7_m', 400), ('LR1_m', 4200), ('LR5_m', 2200),
                        ('LR11_m', 150), ('LR19_m', 1850), ('BK_rev_销售', 3000), ('BK_cost_销售', 1800), ('BK_gp_销售', 1200),
                        ('BK_comm_销售', 150), ('BK_sp_销售', 1050), ('BK_sp_租赁', 800), ('BK_sp_合计', 1850), ('YJ_甲_sales', 3000),
                        ('YJ_甲_comm', 150), ('YJ_乙_sales', 0), ('BS_dep', 500), ('BS_pay', 150), ('BS_chk', 0), ('KMB_chk', 0),
                        ('PZL_bad', 0), ('XL_chk', 0)):
            log.check(f'12 月 {k}', b12[k], want)
        for k, want in (('LR1_m', 0), ('LR19_m', 0), ('LR19_y', 0), ('LR11_m', 0), ('BS_dep', 0), ('BS_pay', 0), ('BS_chk', 0),
                        ('BS_re', 1850), ('YJ_甲_sales', 0), ('YJ_甲_comm', 0)):
            log.check(f'1 月 {k}', b1[k], want)
        for k in ('cash', 'ta', 're', 'dep', 'pay', 'tle'):
            log.check(f'1 月年初＝12 月月末 BS_{k}', b1[f'BS_{k}_y0'], b12[f'BS_{k}'])
        log.check('2026 年（月份空着＝12 月）净利润本年', base['y26']['LR19_y'], 1850)
        log.check('2027 年（月份空着＝最后记账的 1 月）净利润本年', base['y27']['LR19_y'], 0)
        log.check('1 月发已计提的提成不重复算费用：1 月销售费用', b1['LR10_m'], 0)
        log.check('押金跟租金分开：12 月租金收入', b12['LR3_m'], 1200)
        # ------------------------------------------------------------ ② 中间插行
        log.note('② 中间插行：销售单在甲那一行上面插一行（乙卖 10 支），资金台账在第 1、2 笔中间插一行（收这 300 元）')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        zj = e.Sheets.getByName(ZJ)
        Cx, Cz = XSc, ZJc
        tx = last_formula_row(xs, Cx['tip'], R0, 3000)
        tz = last_formula_row(zj, Cz['tip'], R0, 3000)
        log.note(f'   销售单公式到第 {tx} 行、资金台账公式到第 {tz} 行（预留的空行）')
        no_before = xs.getCellRangeByName(f'{Cx["no"]}{R0}').String
        vno_before = [zj.getCellRangeByName(f'{Cz["vno"]}{r}').String for r in range(R0, R0 + 5)]
        bal_before = [zj.getCellRangeByName(f'{Cz["bal"]}{r}').Value for r in range(R0, R0 + 5)]
        insert_copied_row(xs, tx, R0)
        for k, v in (('date', D(2026, 12, 20)), ('emp', '乙'), ('prod', '应援棒'), ('qty', 10), ('event', '12·20 跨年预热演唱会')):
            setv(xs, f'{Cx[k]}{R0}', v)
        insert_copied_row(zj, tz, R0 + 1)
        for k, v in (('date', D(2026, 12, 20)), ('cat', '收销售货款'), ('party', '零售客户'), ('acct', '现金'), ('inc', 300),
                     ('memo', '乙现场零售')):
            setv(zj, f'{Cz[k]}{R0 + 1}', v)
        e.calculateAll()
        log.check('插的那一行单号', xs.getCellRangeByName(f'{Cx["no"]}{R0}').String, 'XS261220-01')
        log.check('原来甲那一行的单号往后编', xs.getCellRangeByName(f'{Cx["no"]}{R0 + 1}').String, 'XS261220-02')
        log.check('甲那一行插之前是', no_before, 'XS261220-01')
        log.check('插的资金台账凭证号', zj.getCellRangeByName(f'{Cz["vno"]}{R0 + 1}').String, '记-002')
        log.check('后面一笔的凭证号往后编', zj.getCellRangeByName(f'{Cz["vno"]}{R0 + 2}').String, '记-003')
        log.check('插的那一行余额（现金 3000＋300）', zj.getCellRangeByName(f'{Cz["bal"]}{R0 + 1}').Value, 3300)
        log.check('后面现金那一笔的余额跟着加 300', zj.getCellRangeByName(f'{Cz["bal"]}{R0 + 4}').Value, bal_before[3] + 300)
        log.check('插的销售单没有红字', xs.getCellRangeByName(f'{Cx["tip"]}{R0}').String, '')
        e.store()
        e.close(True)
        ins = P.report_values(o, {'12': (2026, 12)})['12']
        for k, want in (('LR2_m', 3300), ('LR6_m', 1980), ('LR11_m', 165), ('LR19_m', 1850 + 300 - 180 - 15), ('YJ_甲_sales', 3000),
                        ('YJ_甲_comm', 150), ('YJ_乙_sales', 300), ('YJ_乙_comm', 15), ('BK_sp_销售', 1050 + 105), ('BK_sp_租赁', 800),
                        ('BS_cash', b12['BS_cash'] + 300), ('BS_chk', 0), ('KMB_chk', 0), ('PZL_bad', 0)):
            log.check(f'插行后 12 月 {k}', ins[k], want)
        n0, n1 = vcount(b12['PZL_title']), vcount(ins['PZL_title'])
        log.note(f'   12 月凭证：插行前 记 {n0[0]} 张、转 {n0[1]} 张；插行后 记 {n1[0]} 张、转 {n1[1]} 张')
        log.check('插行后多一张记账凭证（资金台账那一行）、一张转账凭证（销售单那一行）', (n1[0] - n0[0], n1[1] - n0[1]), (1, 1))
        # ------------------------------------------------------------ ③ 删除
        log.note('③ 删除：删掉刚插的两行')
        e = o.open(P.entry, update=False)
        e.Sheets.getByName(XS).Rows.removeByIndex(R0 - 1, 1)
        e.Sheets.getByName(ZJ).Rows.removeByIndex(R0, 1)
        e.calculateAll()
        zj = e.Sheets.getByName(ZJ)
        log.check('删除后凭证号回到原来', [zj.getCellRangeByName(f'{Cz["vno"]}{r}').String for r in range(R0, R0 + 5)], vno_before)
        log.check('删除后余额回到原来', [zj.getCellRangeByName(f'{Cz["bal"]}{r}').Value for r in range(R0, R0 + 5)], bal_before)
        e.store()
        e.close(True)
        dele = P.report_values(o, {'12': (2026, 12)})['12']
        diff = [k for k in b12 if not k.startswith('_') and b12[k] != dele.get(k)]
        log.check('删除后报表每一格回到插行以前（不一样的格子）', diff, [])
        # ------------------------------------------------------------ ④ 整行复制
        log.note('④ 整行复制：把最后一行带公式的空行复制到预留区以外（中间留 5 行空的），录一笔，下面再留一行带公式的空白行')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        tx = last_formula_row(xs, Cx['tip'], R0, 3000)
        far = tx + 6
        copy_row(xs, tx, far)
        copy_row(xs, tx, far + 1)
        for k, v in (('date', D(2026, 12, 25)), ('emp', '乙'), ('prod', '应援棒'), ('qty', 5)):
            setv(xs, f'{Cx[k]}{far}', v)
        e.calculateAll()
        c = xs.getCellRangeByName(f'{Cx["emp"]}{far}')
        log.check('复制的行有下拉（员工）', c.Validation.Type.value, 'LIST')
        log.check('复制的行日期格式', xs.getCellRangeByName(f'{Cx["date"]}{far}').NumberFormat
                  == xs.getCellRangeByName(f'{Cx["date"]}{R0}').NumberFormat, True)
        log.check('复制的行隐藏栏有公式（有内容）', xs.getCellRangeByName(f'{Cx["flag"]}{far}').Formula.startswith('='), True)
        log.check('隐藏栏还是隐藏的', xs.Columns.getByName(Cx['flag']).IsVisible, False)
        log.check('复制的行单号', xs.getCellRangeByName(f'{Cx["no"]}{far}').String, 'XS261225-01')
        log.check('复制的行金额（淡绿默认 5×30）', xs.getCellRangeByName(f'{Cx["amt"]}{far}').Value, 150)
        log.check('复制的行没有红字', xs.getCellRangeByName(f'{Cx["tip"]}{far}').String, '')
        log.check('下面留的空白行有公式', xs.getCellRangeByName(f'{Cx["flag"]}{far + 1}').Formula.startswith('='), True)
        log.check('中间的空行没公式也不算（有内容＝空）', xs.getCellRangeByName(f'{Cx["flag"]}{tx + 3}').String, '')
        e.store()
        e.close(True)
        cp = P.report_values(o, {'12': (2026, 12)})['12']
        for k, want in (('LR2_m', 3150), ('YJ_乙_sales', 150), ('YJ_乙_comm', 7.5), ('LR19_m', 1850 + 150 - 90 - 7.5), ('BS_chk', 0),
                        ('HOME_销售单_nof', 0), ('HOME_销售单_cap', 0)):
            log.check(f'整行复制后 12 月 {k}', cp[k], want)
        # ------------------------------------------------------------ ⑤ 取数边界
        cap = CAP[XS]
        r_last, r_out = R0 + cap - 1, R0 + cap
        log.note(f'⑤ 取数边界：报表本销售单最多读 {cap} 行（录入本第 {R0}～{r_last} 行）；在第 {r_last} 行、第 {r_out} 行各录一笔')
        e = o.open(P.entry, update=False)
        xs = e.Sheets.getByName(XS)
        tx = last_formula_row(xs, Cx['tip'], R0, 3000)
        for rr, q in ((r_last, 2), (r_out, 3)):
            copy_row(xs, tx, rr)
            for k, v in (('date', D(2026, 12, 26)), ('emp', '乙'), ('prod', '应援棒'), ('qty', q)):
                setv(xs, f'{Cx[k]}{rr}', v)
        copy_row(xs, tx, r_out + 1)
        e.calculateAll()
        e.store()
        e.close(True)
        bd = P.report_values(o, {'12': (2026, 12)})['12']
        log.check('上限最后一行那笔算了、上限以外那笔没算（销售额 3150＋60）', bd['LR2_m'], 3210)
        log.check('首页提示超过取数上限 1 行', bd['HOME_销售单_cap'], 1)
        log.note('   照使用说明：报表本取消隐藏「销售镜像」，在「到这里为止」上面插入复制的行（加 10 行）')
        d = o.open(P.report, update=True)
        stable(o, d)
        mws = d.Sheets.getByName(MIRROR[XS])
        sent = cap + 2
        log.check('镜像最后一行是「到这里为止」', mws.getCellRangeByName(f'A{sent}').String.startswith('▲'), True)
        mws.Rows.insertByIndex(sent - 1, 10)
        for k in range(10):
            copy_row(mws, sent - 1, sent + k)
        log.check('「到这里为止」往下移了 10 行', mws.getCellRangeByName(f'A{sent + 10}').String.startswith('▲'), True)
        h = d.Sheets.getByName(HOME)
        h.getCellRangeByName('B4').Value = 2026
        h.getCellRangeByName('D4').Value = 12
        d.calculateAll()
        d.calculateAll()
        ext = read_report(d)
        log.check('加长以后上限以外那笔也算了（销售额 3150＋60＋90）', ext['LR2_m'], 3300)
        log.check('乙的业绩（5＋2＋3 支）', ext['YJ_乙_sales'], 300)
        log.check('乙的提成', ext['YJ_乙_comm'], 15)
        log.check('首页超过取数上限变 0', ext['HOME_销售单_cap'], 0)
        log.check('资产负债表核对', ext['BS_chk'], 0)
        d.store()
        d.close(True)
        # ------------------------------------------------------------ ⑥ 重开
        log.note('⑥ 两本都关掉，再从同一个资料夹打开报表本、更新链接')
        again = P.report_values(o, {'12': (2026, 12), '1': (2027, 1)})
        log.check('重开后 12 月跟加长以后一样（不一样的格子）', [k for k in ext if ext[k] != again['12'].get(k)], [])
        log.check('重开后 1 月资产负债表核对', again['1']['BS_chk'], 0)
        log.note(f'   报表本打开、更新链接 {again["_open_s"]} 秒')
    finally:
        o.close()
        log.save()
    print('FAILED', log.fail) if log.fail else print('ALL OK')
    return log.fail


if __name__ == '__main__':
    sys.exit(1 if main(sys.argv[1], sys.argv[2]) else 0)
