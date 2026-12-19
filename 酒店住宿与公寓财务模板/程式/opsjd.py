"""opsjd.py <暂存资料夹> <xlsx skill 的 recalc.py>
双表测试的「实际操作」：用 LibreOffice（UNO）真的打开两本，一步一步做，每一步关掉录入本、再打开报表本更新链接读数核对。
测试的账（开账 2026-12-01）：
  · 跨月住宿＋押金退还：王五 801 房 12-30 入住、2027-01-02 离店（3 晚×300），12-30 前台现金收房费 900、押金 500；
    离店那天小酒吧消费 100 用押金抵（往来调整），退押金 400。
  · 渠道订单：携程 802 房 12-20～12-22（2 晚×400，佣金 15%＝120），2027-01-10 携程结算 680 到公司银行。
  · 公寓预收后分月确认：张三 A101 12-01 起租、月租 3000、季付，12-01 收 9000（12～2 月）和押金 3000；
    2027-02-28 付电费 300（让报表算到 2 月）。
  ① 新增与跨年：查 2026-12、2027-01、2027-02、2026 年、2027 年：房费收入、公寓租金、其他收入、佣金、净利润，资金、应收、预收、押金，
     每个单位的往来余额，住宿订单、公寓租金两张表那一行，入住率和平均房价。
  ② 中间插行：住宿登记在第一行上面插一行（赵六 801 12-24～12-25），资金台账在第 1、2 笔中间插一行（收这晚房费 300），核对订单号、
     凭证号、余额、报表增量。
  ③ 删除：删掉刚插的两行，报表回到插行以前的数。
  ④ 整行复制：把住宿登记最后一行带公式的空行复制到预留区以外（中间留空行），录一个携程订单，下面再留一行空白；检查下拉、格式、隐藏栏、公式。
  ⑤ 取数边界：在报表取数上限的最后一行和上限以外各录一个订单，首页提示超过上限；照使用说明在报表本的住宿镜像「到这里为止」上面
     插入复制的行，上限以外那个也算进来。
  ⑥ 重开：两本都关掉，再从同一个资料夹打开报表本、更新链接，数一样。
资料夹里留下：ops.log（每一步的结果）。性能（预计一年的资料量）用 perfjd.py。"""
import datetime as dt
import json
import os
import re
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from linktest import Office, cell, refresh
from layoutjd import *
import buildjd
from rbasejd import ROWS, HOME, LR, BS, XL, KMB, PZL, WL, DD, GYZ, MIRROR

D = dt.datetime
EPOCH = D(1899, 12, 30)
serial = lambda d: (d - EPOCH).days


def fixture():
    return {
        'set': {'name': '明悦酒店公寓有限公司', 'open': D(2026, 12, 1)},
        'accounts': [('前台现金', '现金', 0, '前台收的现金'), ('公司银行', '银行', 10000, '对公账户')],
        'rooms': [dict(no='801', seg='酒店', type='大床房', rate=300), dict(no='802', seg='酒店', type='双床房', rate=400),
                  dict(no='A101', seg='公寓', type='一室一厅', rent=3000)],
        'units': [dict(name='散客', type='客户', note='前台散客'), dict(name='携程', type='渠道', comm=0.15),
                  dict(name='张三', type='租客')],
        'opening': [dict(item='实收资本', amt=10000)],
        'zs': [dict(din=D(2026, 12, 20), dout=D(2026, 12, 22), room='802', party='携程', guest='李四'),
               dict(din=D(2026, 12, 30), dout=D(2027, 1, 2), room='801', party='散客', guest='王五', oth=100)],
        'gy': [dict(tenant='张三', room='A101', start=D(2026, 12, 1), end=D(2027, 11, 30), cycle='季付', depo=3000)],
        'zj': [dict(date=D(2026, 12, 1), cat='收租金', party='张三', acct='公司银行', inc=9000, memo='收 12 月～2 月租金'),
               dict(date=D(2026, 12, 1), cat='押金', party='张三', acct='公司银行', inc=3000, memo='收租房押金'),
               dict(date=D(2026, 12, 30), cat='收房费', party='散客', ref='ZS261230-801', acct='前台现金', inc=900, memo='王五 801 房费'),
               dict(date=D(2026, 12, 30), cat='押金', party='散客', ref='ZS261230-801', acct='前台现金', inc=500, memo='王五 801 押金'),
               dict(date=D(2027, 1, 2), cat='押金', party='散客', ref='ZS261230-801', acct='前台现金', out=400,
                    memo='退王五押金（小酒吧 100 抵了）'),
               dict(date=D(2027, 1, 10), cat='收渠道结算款', party='携程', acct='公司银行', inc=680, memo='携程 12 月结算'),
               dict(date=D(2027, 2, 28), cat='水电燃气', acct='公司银行', out=300, memo='2 月电费')],
        'wt': [dict(date=D(2027, 1, 2), kind='押金抵房费租金', party='散客', ref='ZS261230-801', amt=100, note='王五 小酒吧消费')],
    }


class Log:
    def __init__(self, path):
        self.path = path
        self.items = []
        self.fail = 0

    def check(self, label, got, want, tol=0.005):
        num = lambda z: isinstance(z, (int, float)) and not isinstance(z, bool)
        ok = (abs(float(got) - float(want)) <= tol) if num(want) and num(got) else got == want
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
    m = re.search(r'记账凭证 (\d+) 张，转账凭证 (\d+) 张', title or '')
    return (int(m.group(1)), int(m.group(2))) if m else None


def block(d, sheet, r0, n, c0, c1):
    return d.Sheets.getByName(sheet).getCellRangeByName(f'{c0}{r0}:{c1}{r0 + n - 1}').getDataArray()


KP = ['av', 'sn', 'ld', 'occ', 'adr', 'revpar']


def read_report(d):
    g = lambda sh, ref: cell(d, sh, ref)
    lr = ROWS['lr']
    v = {f'LR{no}_m': g(LR, f'C{r}') for no, r in lr.items()}
    v.update({f'LR{no}_y': g(LR, f'D{r}') for no, r in lr.items()})
    for k, r in ROWS['bs_l'].items():
        if k:
            v[f'BS_{k}'] = g(BS, f'B{r}')
            v[f'BS_{k}_y0'] = g(BS, f'C{r}')
    for k, r in ROWS['bs_r'].items():
        if k:
            v[f'BS_{k}'] = g(BS, f'E{r}')
            v[f'BS_{k}_y0'] = g(BS, f'F{r}')
    v['BS_chk'] = g(BS, f'B{ROWS["bs_chk"]}')
    v['XL_end'] = g(XL, f'B{ROWS["xl"]["end"]}')
    v['XL_chk'] = g(XL, f'B{ROWS["xl"]["chk"]}')
    v['KMB_chk'] = g(KMB, 'E4')
    v['PZL_bad'] = g(PZL, 'E3')
    v['PZL_title'] = g(PZL, 'A3')
    r = ROWS['home_kp']
    for i, k in enumerate(KP):
        for col_, seg in zip('BCD', ('酒店', '公寓', '合计')):
            v[f'KP_{k}_{seg}'] = g(HOME, f'{col_}{r + i}')
    ha, hb = ROWS['home_chk']
    for rr in range(ha, hb + 1):
        nm_ = g(HOME, f'A{rr}')
        v[f'HOME_{nm_}_red'] = g(HOME, f'B{rr}')
        v[f'HOME_{nm_}_cap'] = g(HOME, f'E{rr}')
        v[f'HOME_{nm_}_nof'] = g(HOME, f'D{rr}')
    ca, cb = ROWS['home_checks']
    v['HOME_checks'] = [round(float(g(HOME, f'B{rr}') or 0), 2) for rr in range(ca, cb + 1)]
    # 往来余额：每个单位一行（A 名称，F 应收 G 预收 H 应付 I 预付 J 押金）
    for row in block(d, WL, ROWS['wl']['r0'], N_DW + 1, 'A', 'J'):
        if row[0]:
            for k, x in zip(('ar', 'adv', 'ap', 'pre', 'dep'), row[5:10]):
                v[f'WL_{row[0]}_{k}'] = x if x != '' else 0
    # 住宿订单：订单号 → 本月确认、应收合计、已收、未收、押金、状态
    for row in block(d, DD, ROWS['dd']['r0'], ROWS['dd']['n'], 'A', 'R'):
        if row[0]:
            for k, x in zip(('rvm', 'due', 'paid', 'unpaid', 'dep', 'state'), row[12:18]):
                v[f'DD_{row[0]}_{k}'] = x
    # 公寓租金：合同号 → 本月、本年、到那天已确认、该收、已收、欠租、预收、下次收租日、押金、状态
    for row in block(d, GYZ, ROWS['gyz']['r0'], ROWS['gyz']['n'], 'A', 'R'):
        if row[0]:
            for k, x in zip(('rvm', 'rvy', 'rec', 'due', 'paid', 'owe', 'adv', 'nx', 'dep', 'state'), row[8:18]):
                v[f'GY_{row[0]}_{k}'] = x
    return v


def main(tmp, recalc):
    os.makedirs(tmp, exist_ok=True)
    folder = os.path.join(tmp, 'pair')
    if os.path.exists(folder):
        shutil.rmtree(folder)
    log = Log(os.path.join(tmp, 'ops.log'))
    t0 = time.time()
    buildjd.main(folder, recalc, book=fixture(), merged_path=os.path.join(tmp, '_ops_merged.xlsx'))
    log.note(f'建好两本（测试的账），{round(time.time() - t0)} 秒')
    P = Pair(folder)
    o = Office(trusted=[folder])
    try:
        # ------------------------------------------------------------ ① 新增与跨年
        log.note('① 新增与跨年：打开报表本（录入本关着）、更新链接，查 2026-12、2027-01、2027-02、2026 年、2027 年')
        base = P.report_values(o, {'12': (2026, 12), '1': (2027, 1), '2': (2027, 2), 'y26': (2026, None), 'y27': (2027, None)})
        log.note(f'   报表本打开、更新链接 {base["_open_s"]} 秒')
        b12, b1, b2 = base['12'], base['1'], base['2']
        log.note('   跨月住宿：王五 12-30～01-02 三晚，12 月算 2 晚 600、1 月算 1 晚 300；小酒吧 100 算离店那个月（1 月）')
        for k, want in (('LR2_m', 1400), ('LR3_m', 0), ('LR4_m', 3000), ('LR5_m', 0), ('LR1_m', 4400), ('LR9_m', 120), ('LR8_m', 120),
                        ('LR6_m', 0), ('LR17_m', 4280), ('BS_cash', 23400), ('BS_ar', 680), ('BS_adv', 6300), ('BS_dep', 3500),
                        ('BS_opay', 3500), ('BS_cap', 10000), ('BS_re', 4280), ('BS_ta', 24080), ('BS_tle', 24080), ('BS_chk', 0),
                        ('XL_end', 23400), ('XL_chk', 0), ('KMB_chk', 0), ('PZL_bad', 0),
                        ('WL_散客_adv', 300), ('WL_散客_dep', 500), ('WL_携程_ar', 680), ('WL_张三_adv', 6000), ('WL_张三_dep', 3000),
                        ('DD_ZS261230-801_rvm', 600), ('DD_ZS261230-801_due', 1000), ('DD_ZS261220-802_rvm', 800),
                        ('DD_ZS261220-802_due', 680), ('GY_GY261201-A101_rvm', 3000), ('GY_GY261201-A101_rvy', 3000),
                        ('KP_av_酒店', 62), ('KP_sn_酒店', 4), ('KP_adr_酒店', 350), ('KP_av_公寓', 31), ('KP_ld_公寓', 31),
                        ('KP_occ_公寓', 1), ('HOME_checks', [0] * 6)):
            log.check(f'12 月 {k}', b12[k], want)
        log.check('12 月 酒店入住率（4 晚÷62 间夜）', round(b12['KP_occ_酒店'], 6), round(4 / 62, 6))
        log.check('12 月 公寓每间可售房收入（3000÷31）', round(b12['KP_revpar_公寓'], 4), round(3000 / 31, 4))
        log.note('   押金退还：1 月 2 日押金抵消费 100、退 400，散客押金 0；携程 1 月结算 680')
        for k, want in (('LR2_m', 300), ('LR4_m', 3000), ('LR5_m', 100), ('LR1_m', 3400), ('LR9_m', 0), ('LR17_m', 3400),
                        ('BS_cash', 23680), ('BS_ar', 0), ('BS_adv', 3000), ('BS_dep', 3000), ('BS_re', 7680), ('BS_chk', 0),
                        ('WL_散客_adv', 0), ('WL_散客_dep', 0), ('WL_携程_ar', 0), ('WL_张三_adv', 3000), ('WL_张三_dep', 3000),
                        ('DD_ZS261230-801_rvm', 300), ('DD_ZS261230-801_paid', 1000), ('DD_ZS261230-801_unpaid', 0),
                        ('DD_ZS261230-801_dep', 0), ('DD_ZS261230-801_state', '已离店'),
                        ('KP_sn_酒店', 1), ('KP_adr_酒店', 300), ('HOME_checks', [0] * 6)):
            log.check(f'1 月 {k}', b1[k], want)
        for k in ('cash', 'ar', 'adv', 'dep', 'ta', 're', 'tle'):
            log.check(f'1 月年初＝12 月月末 BS_{k}', b1[f'BS_{k}_y0'], b12[f'BS_{k}'])
        log.note('   公寓预收后分月确认：12-01 收 9000（12～2 月），每个月确认 3000，预收 6000 → 3000 → 0')
        for k, want in (('LR4_m', 3000), ('LR6_m', 300), ('LR1_m', 3000), ('LR17_m', 2700), ('LR17_y', 6100), ('BS_cash', 23380),
                        ('BS_adv', 0), ('BS_dep', 3000), ('BS_re', 10380), ('BS_chk', 0), ('WL_张三_adv', 0),
                        ('GY_GY261201-A101_rvm', 3000), ('GY_GY261201-A101_rvy', 6000), ('GY_GY261201-A101_rec', 9000),
                        ('GY_GY261201-A101_due', 9000), ('GY_GY261201-A101_paid', 9000), ('GY_GY261201-A101_owe', 0),
                        ('GY_GY261201-A101_adv', 0), ('GY_GY261201-A101_nx', serial(D(2027, 3, 1))), ('GY_GY261201-A101_dep', 3000),
                        ('KP_av_酒店', 56), ('KP_av_公寓', 28), ('KP_ld_公寓', 28), ('KP_occ_公寓', 1), ('HOME_checks', [0] * 6)):
            log.check(f'2 月 {k}', b2[k], want)
        log.check('2026 年（月份空着＝12 月）净利润本年', base['y26']['LR17_y'], 4280)
        log.check('2027 年（月份空着＝最后记账的 2 月）净利润本年', base['y27']['LR17_y'], 6100)
        log.check('2027 年（月份空着）本月＝2 月', base['y27']['LR17_m'], 2700)
        log.check('押金不算收入：12 月营业收入只有房费＋租金', b12['LR1_m'], 1400 + 3000)
        # ------------------------------------------------------------ ② 中间插行
        log.note('② 中间插行：住宿登记在第一行上面插一行（赵六 801 12-24～12-25），资金台账在第 1、2 笔中间插一行（收这晚房费 300）')
        e = o.open(P.entry, update=False)
        zs = e.Sheets.getByName(ZS)
        zj = e.Sheets.getByName(ZJ)
        Cs, Cz = ZSc, ZJc
        ts = last_formula_row(zs, Cs['tip'], R0, 9000)
        tz = last_formula_row(zj, Cz['tip'], R0, 9000)
        log.note(f'   住宿登记公式到第 {ts} 行、资金台账公式到第 {tz} 行（预留的空行）')
        no_before = zs.getCellRangeByName(f'{Cs["no"]}{R0}').String
        vno_before = [zj.getCellRangeByName(f'{Cz["vno"]}{r}').String for r in range(R0, R0 + 7)]
        bal_before = [zj.getCellRangeByName(f'{Cz["bal"]}{r}').Value for r in range(R0, R0 + 7)]
        insert_copied_row(zs, ts, R0)
        for k, v in (('din', D(2026, 12, 24)), ('dout', D(2026, 12, 25)), ('room', '801'), ('party', '散客'), ('guest', '赵六')):
            setv(zs, f'{Cs[k]}{R0}', v)
        insert_copied_row(zj, tz, R0 + 1)
        for k, v in (('date', D(2026, 12, 24)), ('cat', '收房费'), ('party', '散客'), ('acct', '前台现金'), ('inc', 300),
                     ('memo', '赵六 801 房费')):
            setv(zj, f'{Cz[k]}{R0 + 1}', v)
        setv(zj, f'{Cz["ref"]}{R0 + 1}', 'ZS261224-801')
        e.calculateAll()
        log.check('插的那一行订单号（淡绿：日期＋房号）', zs.getCellRangeByName(f'{Cs["no"]}{R0}').String, 'ZS261224-801')
        log.check('插的那一行房费（淡绿：1 晚×门市价 300）', zs.getCellRangeByName(f'{Cs["fee"]}{R0}').Value, 300)
        log.check('原来第一个订单往下移、订单号不变', zs.getCellRangeByName(f'{Cs["no"]}{R0 + 1}').String, no_before)
        log.check('插的住宿登记没有红字', zs.getCellRangeByName(f'{Cs["tip"]}{R0}').String, '')
        log.check('插的资金台账凭证号', zj.getCellRangeByName(f'{Cz["vno"]}{R0 + 1}').String, '记-002')
        log.check('后面一笔的凭证号往后编', zj.getCellRangeByName(f'{Cz["vno"]}{R0 + 2}').String, '记-003')
        log.check('插的那一行余额（前台现金 0＋300）', zj.getCellRangeByName(f'{Cz["bal"]}{R0 + 1}').Value, 300)
        log.check('后面前台现金收房费那一笔余额跟着加 300', zj.getCellRangeByName(f'{Cz["bal"]}{R0 + 3}').Value, bal_before[2] + 300)
        log.check('后面前台现金收押金那一笔余额跟着加 300', zj.getCellRangeByName(f'{Cz["bal"]}{R0 + 4}').Value, bal_before[3] + 300)
        log.check('插的资金台账没有红字', zj.getCellRangeByName(f'{Cz["tip"]}{R0 + 1}').String, '')
        e.store()
        e.close(True)
        ins = P.report_values(o, {'12': (2026, 12)})['12']
        for k, want in (('LR2_m', 1700), ('LR1_m', 4700), ('LR17_m', 4580), ('BS_cash', b12['BS_cash'] + 300), ('BS_adv', 6300),
                        ('KP_sn_酒店', 5), ('DD_ZS261224-801_rvm', 300), ('DD_ZS261224-801_paid', 300),
                        ('DD_ZS261224-801_unpaid', 0), ('BS_chk', 0), ('KMB_chk', 0), ('PZL_bad', 0), ('HOME_checks', [0] * 6)):
            log.check(f'插行后 12 月 {k}', ins[k], want)
        n0, n1 = vcount(b12['PZL_title']), vcount(ins['PZL_title'])
        log.note(f'   12 月凭证：插行前 记 {n0[0]} 张、转 {n0[1]} 张；插行后 记 {n1[0]} 张、转 {n1[1]} 张')
        log.check('插行后多一张记账凭证（资金台账那一行；住宿登记在月底的确认住宿收入里）', (n1[0] - n0[0], n1[1] - n0[1]), (1, 0))
        # ------------------------------------------------------------ ③ 删除
        log.note('③ 删除：删掉刚插的两行')
        e = o.open(P.entry, update=False)
        e.Sheets.getByName(ZS).Rows.removeByIndex(R0 - 1, 1)
        e.Sheets.getByName(ZJ).Rows.removeByIndex(R0, 1)
        e.calculateAll()
        zj = e.Sheets.getByName(ZJ)
        log.check('删除后凭证号回到原来', [zj.getCellRangeByName(f'{Cz["vno"]}{r}').String for r in range(R0, R0 + 7)], vno_before)
        log.check('删除后余额回到原来', [zj.getCellRangeByName(f'{Cz["bal"]}{r}').Value for r in range(R0, R0 + 7)], bal_before)
        e.store()
        e.close(True)
        dele = P.report_values(o, {'12': (2026, 12)})['12']
        diff = [k for k in b12 if not k.startswith('_') and b12[k] != dele.get(k)]
        log.check('删除后报表每一格回到插行以前（不一样的格子）', diff, [])
        # ------------------------------------------------------------ ④ 整行复制
        log.note('④ 整行复制：把最后一行带公式的空行复制到预留区以外（中间留 5 行空的），录一个携程订单，下面再留一行带公式的空白行')
        e = o.open(P.entry, update=False)
        zs = e.Sheets.getByName(ZS)
        ts = last_formula_row(zs, Cs['tip'], R0, 9000)
        far = ts + 6
        copy_row(zs, ts, far)
        copy_row(zs, ts, far + 1)
        for k, v in (('din', D(2026, 12, 26)), ('dout', D(2026, 12, 27)), ('room', '802'), ('party', '携程'), ('guest', '钱七')):
            setv(zs, f'{Cs[k]}{far}', v)
        e.calculateAll()
        log.check('复制的行有下拉（渠道、客户）', zs.getCellRangeByName(f'{Cs["party"]}{far}').Validation.Type.value, 'LIST')
        log.check('复制的行日期格式', zs.getCellRangeByName(f'{Cs["din"]}{far}').NumberFormat
                  == zs.getCellRangeByName(f'{Cs["din"]}{R0}').NumberFormat, True)
        log.check('复制的行隐藏栏有公式（有内容）', zs.getCellRangeByName(f'{Cs["flag"]}{far}').Formula.startswith('='), True)
        log.check('隐藏栏还是隐藏的', zs.Columns.getByName(Cs['flag']).IsVisible, False)
        log.check('复制的行订单号', zs.getCellRangeByName(f'{Cs["no"]}{far}').String, 'ZS261226-802')
        log.check('复制的行房费（淡绿 1 晚×400）', zs.getCellRangeByName(f'{Cs["fee"]}{far}').Value, 400)
        log.check('复制的行佣金（淡绿 400×15%）', zs.getCellRangeByName(f'{Cs["comm"]}{far}').Value, 60)
        log.check('复制的行没有红字', zs.getCellRangeByName(f'{Cs["tip"]}{far}').String, '')
        log.check('下面留的空白行有公式', zs.getCellRangeByName(f'{Cs["flag"]}{far + 1}').Formula.startswith('='), True)
        log.check('中间的空行没公式也不算（有内容＝空）', zs.getCellRangeByName(f'{Cs["flag"]}{ts + 3}').String, '')
        e.store()
        e.close(True)
        cp = P.report_values(o, {'12': (2026, 12), '1': (2027, 1)})
        for k, want in (('LR2_m', 1800), ('LR9_m', 180), ('LR17_m', 4280 + 400 - 60), ('WL_携程_ar', 680 + 340), ('KP_sn_酒店', 5),
                        ('BS_chk', 0), ('HOME_住宿登记_nof', 0), ('HOME_住宿登记_cap', 0), ('HOME_住宿登记_red', 0)):
            log.check(f'整行复制后 12 月 {k}', cp['12'][k], want)
        log.check('整行复制后 1 月 携程还欠 340（结算了 680）', cp['1']['WL_携程_ar'], 340)
        # ------------------------------------------------------------ ⑤ 取数边界
        cap = CAP[ZS]
        r_last, r_out = R0 + cap - 1, R0 + cap
        log.note(f'⑤ 取数边界：报表本住宿登记最多读 {cap} 行（录入本第 {R0}～{r_last} 行）；在第 {r_last} 行、第 {r_out} 行各录一个订单')
        e = o.open(P.entry, update=False)
        zs = e.Sheets.getByName(ZS)
        ts = last_formula_row(zs, Cs['tip'], R0, 9000)
        for rr, room, guest in ((r_last, '801', '孙八'), (r_out, '802', '周九')):
            copy_row(zs, ts, rr)
            for k, v in (('din', D(2026, 12, 28)), ('dout', D(2026, 12, 29)), ('room', room), ('party', '散客'), ('guest', guest)):
                setv(zs, f'{Cs[k]}{rr}', v)
        copy_row(zs, ts, r_out + 1)
        e.calculateAll()
        e.store()
        e.close(True)
        bd = P.report_values(o, {'12': (2026, 12)})['12']
        log.check('上限最后一行那个订单算了、上限以外那个没算（房费 1800＋300）', bd['LR2_m'], 2100)
        log.check('首页提示超过取数上限 1 行', bd['HOME_住宿登记_cap'], 1)
        log.note('   照使用说明：报表本取消隐藏「住宿镜像」，在「到这里为止」上面插入复制的行（加 10 行）')
        d = o.open(P.report, update=True)
        stable(o, d)
        mws = d.Sheets.getByName(MIRROR[ZS])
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
        log.check('加长以后上限以外那个也算了（房费 1800＋300＋400）', ext['LR2_m'], 2500)
        log.check('酒店已售间夜（4＋1＋1＋1）', ext['KP_sn_酒店'], 7)
        log.check('首页超过取数上限变 0', ext['HOME_住宿登记_cap'], 0)
        log.check('资产负债表核对', ext['BS_chk'], 0)
        log.check('首页核对都是 0', ext['HOME_checks'], [0] * 6)
        d.store()
        d.close(True)
        # ------------------------------------------------------------ ⑥ 重开
        log.note('⑥ 两本都关掉，再从同一个资料夹打开报表本、更新链接')
        again = P.report_values(o, {'12': (2026, 12), '2': (2027, 2)})
        log.check('重开后 12 月跟加长以后一样（不一样的格子）', [k for k in ext if ext[k] != again['12'].get(k)], [])
        log.check('重开后 2 月资产负债表核对', again['2']['BS_chk'], 0)
        log.note(f'   报表本打开、更新链接 {again["_open_s"]} 秒')
    finally:
        o.close()
        log.save()
    print('FAILED', log.fail) if log.fail else print('ALL OK')
    return log.fail


if __name__ == '__main__':
    sys.exit(1 if main(sys.argv[1], sys.argv[2]) else 0)
