"""A097: read 语荟's two uploaded workbooks (2026-12-02) into the plain data that tdata97.fill writes into the books:
《基础资料--银行日记账》 (凭证录入 = the 2026 journal of 语荟's accounts, 参数设置 = accounts with their 2026-01-01 balances and
the project list, 银行账户汇总 / 项目收支汇总 / 收入汇总表 / 支出汇总表 = her totals to check against) and
《基础数据--收款开票及核算产值》 (项目汇总 = one row per contract; the project sheets = dated receipts, invoices, 产值).
Only for that upload: sheet names, header rows and the totals are asserted.

load(folder) -> D (tdata97 shape) + D['src'] (her totals), D['notes'] (搬资料说明), D['comments'] ({(sheet, index, key): text})."""
import datetime as dt
import os
import re

from openpyxl import load_workbook

from layout97 import *

JOURNAL_FILE = '基础资料--银行日记账.xlsx'
PROJECT_FILE = '基础数据--收款开票及核算产值(1).xlsx'
OPEN = dt.date(2026, 1, 1)
YEAR = 2026

# 公司: 语荟 is the company of the journal; 罗铝、硕旻 signed some of the contracts in 项目汇总 (their own bank journals are not in
# this upload); the group's other companies are not named anywhere yet
COMPANIES = [
    ('语荟', None, '一般纳税人', 0.13, None, None, None, None, False),
    ('罗铝', None, '一般纳税人', 0.13, None, None, None, None, False),
    ('硕旻', None, None, 0.03, None, None, None, None, False),
]
CO_NOTES = {'语荟': '资金台帐就是语荟的账户（安徽语荟）；全称待确认', '罗铝': '上海罗铝（待确认全称）：签了南通、先声的材料合同，这套没有罗铝的银行流水',
            '硕旻': '上海硕旻（待确认全称）：签了南通、先声的劳务合同，这套没有硕旻的银行流水'}

ACC_TYPE = {'现金': '现金', '京东余额': '其他货币资金', '商业承兑汇票': '票据', '银行承兑汇票': '票据', '支票': '票据', '保理': '保理',
            '丁总农行': '个人卡', '勇峰-肖海静': '个人卡'}
ACC_NOTE = {'丁总农行': '丁总的私人卡（替公司收付）', '勇峰-肖海静': '私人卡（无为勇峰）', '保理': '保理融资款（收客户的保理款、付出去的保理款）',
            '银行承兑汇票': '承兑汇票（收票、背书）', '语荟建行01': '基本户', '语荟建行09': '一般户'}

# 往来单位 that are our own companies
OWN = {'安徽语荟': '语荟', '上海罗铝': '罗铝', '上海硕旻': '硕旻'}

PROJECT_CO = {'上海先声药业': '罗铝'}

# 项目汇总 row -> the journal's project name
PJ_MAP = {'燕子矶': '南京燕子矶', '桐乡': '桐乡万象汇', '南通': '南通华润云景', '闵行映江': '闵行映江润府', '先声一标': '上海先声药业',
          '先声二标': '上海先声药业', '先声二标劳务': '上海先声药业', '前滩2102': '上海前滩2102'}


def d(s):
    return dt.date.fromisoformat(s)


def money(v):
    return round(float(v), 2)


# ----------------------------------------------------------------------- contracts (项目汇总 + the project sheets)
# her 项目汇总 row (sheet row number) -> contract; dated items from the project sheets. Items before 2026-01-01 go into the contract's
# 开账前累计; 2026 items become 产值确认 rows, 销项发票 rows (迁移-xxx) and 往来调整 rows (代付劳务, 其他方式收款). Receipts of 语荟's
# contracts in 2026 are the journal's 销售商品收入 rows themselves.
def C(no, pj, party, co, sumrow, amt=None, settle=None, qamt=None, rate=None, basis=None, kind='材料', ov=0.0, oi=0.0, orc=0.0, cz=(),
      xx=(), tz=(), note='', state='执行中'):
    return dict(no=no, pj=pj, party=party, co=co, sumrow=sumrow, amt=amt, settle=settle, qamt=qamt, rate=rate, basis=basis, kind=kind,
                ov=ov, oi=oi, orc=orc, cz=list(cz), xx=list(xx), tz=list(tz), note=note, state=state)



CONTRACT_SPECS = [
    C('HT01', '南京燕子矶', '上海优高雅', '语荟', 3, amt=2560997.17, settle=2911022.82, qamt=87331.26, ov=2911022.82, oi=2911022.82,
      orc=2823691.56, kind='材料加安装', state='已结算',
      note='【燕子矶-优高雅】2023～2024 年的收款 2,823,691.56、开票 2,911,022.82 都在开账前；2026 年收的质保金在资金台帐（安徽尚云 87,330.68）'),
    C('HT02', '桐乡万象汇', '上海康业', '语荟', 4, amt=667951.32, settle=638000, ov=638000, oi=379000, orc=365959.39, kind='材料加安装',
      state='已结算', note='【桐乡】开账前收款＝179,000＋劳务代付记账 186,959.39；2026-02-15 的 200,000 在资金台帐'),
    C('HT03', '南通华润云景', '上海中远汇丽', '语荟', 5, amt=947493.2, settle=552560.56, ov=980793.15, oi=649274.88, orc=686674.88,
      xx=[('2026-01-05', 100215, '南通-中远 第7行')],
      note='【南通-中远】合同方在项目汇总叫上海中远；产值没有分月，全部放开账前；2026-01-29 收的 100,215 在资金台帐'),
    C('HT04', '闵行映江润府', '上海睿和腾', '语荟', 9, amt=2060440, qamt=61813.2, ov=3600000, oi=1950785, orc=2344145,
      xx=[('2026-02-04', 109620, '闵行映江 第9行')], tz=[('2026-02-28', '代付劳务', 475774, '闵行映江 第26行 26.2月 工人生活费')],
      note='【闵行映江】开账前收款＝收款 1,950,785＋2025 年代付劳务 393,360；产值 3,600,000 是项目汇总的估算（没有分月）'),
    C('HT05', '上海前滩2102', '承达创建', '语荟', 13, amt=8879999.06, qamt=266399.97, ov=3363162.90, oi=2000000, orc=2000000,
      cz=[('2026-04-30', 1849739.59), ('2026-05-31', 401142.54), ('2026-06-30', 1142624), ('2026-07-31', 1579164.39),
          ('2026-08-31', 386812.98), ('2026-09-30', 33764.66)],
      xx=[('2026-01-27', 200000, '前滩21-02 第4行'), ('2026-03-24', 450000, '前滩21-02 第5行'), ('2026-04-20', 1287500, '前滩21-02 第6行'),
          ('2026-05-11', 1000000, '前滩21-02 第7行'), ('2026-05-23', 54000, '前滩21-02 第8行'), ('2026-06-08', 622545.03, '前滩21-02 第9行'),
          ('2026-07-08', 1142624, '前滩21-02 第10行'), ('2026-08-03', 1579164.41, '前滩21-02 第11行'),
          ('2026-08-25', 381138.04, '前滩21-02 第12行'), ('2026-09-01', 5674.93, '前滩21-02 第13行')],
      tz=[('2026-10-26', '代付劳务', 33800, '前滩21-02 第13行 代付劳务')],
      note='【前滩21-02】开账前产值＝25 年 11、12 月 224,210.86＋3,138,952.04；2026 年的产值按月度数据；开账前开票、收款各 2,000,000（25.11.20、25.12.02）'),
    C('HT11', '南通华润云景', '南京巨名', '罗铝', 6, amt=5668750.54, qamt=115450.61, ov=5417232.61, oi=2730000, orc=3765000,
      kind='材料加安装',
      xx=[('2026-01-07', 200000, '南通-巨名 第6行'), ('2026-02-13', 145000, '南通-巨名 第18行（她的表是硕旻开的票，这里记在罗铝的合同上）')],
      tz=[('2026-01-08', '其他方式收款', 100000, '南通-巨名 第6行 罗铝建行'), ('2026-02-13', '其他方式收款', 450000, '南通-巨名 第20行 硕旻收的')],
      note='【南通-巨名】项目汇总这一行是罗铝材料合同 4,348,639.66＋硕旻劳务合同 1,320,110.88 合在一起，先照项目汇总记成罗铝一个合同（待确认）'),
    C('HT12', '南通华润云景', '深圳市卓艺', '罗铝', 7, amt=252340, settle=305575.29, ov=305575.29, oi=276795.93, orc=276795.92,
      xx=[('2026-02-04', 28779.36, '南通-卓艺 第5行')], tz=[('2026-02-11', '其他方式收款', 28779.36, '南通-卓艺 第5行 罗铝建行')],
      state='已结算', note='【南通-卓艺】'),
    C('HT13', '南通华润云景', '上海东徽', '罗铝', 8, amt=160600, settle=144347.31, qamt=4330.42, ov=144347.31, orc=100000,
      xx=[('2026-01-13', 100000, '南通-东徽 第3行')], note='【南通-东徽】材料结算产值 144,347.31；项目汇总把硕旻的劳务 42,018 合在一起'),
    C('HT17', '南通华润云景', '上海东徽', '硕旻', 8, settle=42018.91, kind='劳务', rate=0.03, ov=42018.91,
      xx=[('2026-01-13', 42018, '南通-东徽 第9行（硕旻）')], note='【南通-东徽】硕旻的劳务（劳务结算产值 42,018.91，还没收款）'),
    C('HT14', '上海先声药业', '江苏启安', '罗铝', 10, amt=1005682.65, settle=890000, qamt=26700, oi=301704.8, orc=301704.8,
      cz=[('2026-01-31', 789757.04), ('2026-02-28', 217745.85), ('2026-03-31', 68731.75), ('2026-04-30', -168036.70)],
      xx=[('2026-01-28', 500000, '先声 第4行'), ('2026-09-02', 88295.2, '先声 第5行')],
      tz=[('2026-02-09', '其他方式收款', 300000, '先声 第4行 上海罗铝'), ('2026-03-13', '其他方式收款', 200000, '先声 第5行 罗铝农行')],
      state='已结算', note='【先声一标】产值按一标的月度数据；合同方在她的表里写江苏启安&罗铝'),
    C('HT15', '上海先声药业', '上海天迹', '罗铝', 11, amt=1610000, oi=805000, orc=805000,
      cz=[('2026-01-31', round(2195607.2 - 380540.66, 2)), ('2026-02-28', 208979), ('2026-03-31', 75055.5), ('2026-04-30', -258085.35)],
      xx=[('2026-01-28', 500000, '先声 第17行'), ('2026-02-02', 100000, '先声 第18行'), ('2026-02-10', 205000, '先声 第20行'),
          ('2026-04-07', 25661.5, '先声 第19行')],
      tz=[('2026-01-30', '其他方式收款', 300000, '先声 第17行 罗铝农行'), ('2026-02-02', '其他方式收款', 300000, '先声 第18行 罗铝农行'),
          ('2026-02-13', '其他方式收款', 200000, '先声 第20行 罗铝农行'), ('2026-05-08', '其他方式收款', 25661.5, '先声 第19行 罗铝农行')],
      note='【先声二标】二标的月度产值含劳务 380,540.66（硕旻），1 月的产值扣掉了这一块（待确认）'),
    C('HT18', '上海先声药业', '上海天迹', '硕旻', 12, amt=380000, kind='劳务', rate=0.03, oi=190000, orc=190000,
      cz=[('2026-01-31', 380540.66)], xx=[('2026-02-10', 190000, '先声 第30行')],
      note='【先声二标劳务】产值 380,540.66 没有分月，先记在 2026 年 1 月（待确认）'),
]

# 语荟's 2026 receipts on projects without a row in 项目汇总: a contract per (项目, 付款人), 收入口径＝收款 (no amounts known)
AUTO_NOTE = '搬资料时按资金台帐的收款建的合同（她的项目汇总没有这个项目）：合同金额、产值、开票没有资料，收入口径先用收款'


def sheet_rows(ws):
    return list(ws.iter_rows(values_only=True))


def load(folder):
    jf, pf = os.path.join(folder, JOURNAL_FILE), os.path.join(folder, PROJECT_FILE)
    wj = load_workbook(jf, data_only=True)
    wp = load_workbook(pf, data_only=True)
    notes, comments = [], {}
    # ---------------------------------------------------------- journal (凭证录入)
    ws = wj['凭证录入']
    assert [c.value for c in ws[3]][:12] == ['月', '日', '对方名称', '账户名称', '项目名称', '明细科目', '摘要', '收入', '支出', '有无发票', '备注', '申请人']
    head_inc, head_exp = ws['H2'].value, ws['I2'].value
    rows = []
    for r in range(4, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 13)]
        if v[0] is None and v[1] is None and all(x is None for x in v[2:9]):
            continue
        rows.append((r, v))
    fj = []
    reclass = []
    for r, v in rows:
        m, day, party, acc, pj, cat, memo, inc, exp, inv, note, app = v
        date = dt.date(YEAR, int(m), int(day))
        cat0 = cat
        memo_s = str(memo or '')
        if cat == '应交税费':
            if '个税' in memo_s:
                cat = '个税'
            elif '所得税' in memo_s and '增值税' not in memo_s:
                cat = '企业所得税'
        if cat != cat0:
            reclass.append((r, cat0, cat, memo_s, (inc or 0) - (exp or 0)))
        x = dict(date=date, party=(str(party).strip() if party else None), acc=(str(acc).strip() if acc else None),
                 pj=(str(pj).strip() if pj else None), cat=cat, memo=memo, inc=inc, exp=exp, inv=inv, note=note, app=app, bad=False,
                 cat0=cat0, src_row=r)
        fj.append(x)
        com = f'凭证录入第 {r} 行'
        if cat != cat0:
            com += f'；明细科目原来是「{cat0}」，按摘要改成「{cat}」'
        comments[(FJ, len(fj) - 1, 'note')] = com
    tot_inc = round(sum(float(x['inc'] or 0) for x in fj), 2)
    tot_exp = round(sum(float(x['exp'] or 0) for x in fj), 2)
    assert abs(tot_inc - head_inc) < 0.01 and abs(tot_exp - head_exp) < 0.01, (tot_inc, head_inc, tot_exp, head_exp)
    nocat = [i for i, x in enumerate(fj) if not x['cat']]
    # ---------------------------------------------------------- accounts, projects (参数设置)
    ws = wj['参数设置']
    assert ws['D3'].value == '账户' and ws['E3'].value == '期初余额' and ws['I3'].value == '项目名称'
    accounts, projects_list = [], []
    for r in range(4, ws.max_row + 1):
        a, o = ws.cell(r, 4).value, ws.cell(r, 5).value
        if a:
            a = str(a).strip()
            typ = ACC_TYPE.get(a, '银行存款')
            state = '已注销' if a == '无为农商04' else '在用'
            accounts.append((a, '语荟', typ, money(o or 0), None, state, ACC_NOTE.get(a), False))
        p = ws.cell(r, 9).value
        if p:
            projects_list.append(str(p).strip())
    acc_names = [a[0] for a in accounts]
    for x in fj:
        assert x['acc'] in acc_names, x['acc']
    # 银行账户汇总: 期末余额 (her balances on 12.1 = after November)
    ws = wj['银行账户汇总']
    assert ws['B4'].value == '账户名称' and ws['F4'].value == '期末余额'
    bank_end = {}
    for r in range(5, 30):
        n = ws.cell(r, 2).value
        if n and n != '合 计' and isinstance(ws.cell(r, 6).value, (int, float)):
            bank_end[str(n).strip()] = money(ws.cell(r, 6).value)
    # 项目收支汇总
    ws = wj['项目收支汇总']
    hdr = [ws.cell(4, c).value for c in range(1, 18)]
    assert hdr[1] == '账户名称' and hdr[3] == '收款总额' and hdr[4] == '付款总额'
    proj_sum = {}
    for r in range(5, 40):
        n = ws.cell(r, 2).value
        if n and n != '合 计':
            proj_sum[str(n).strip()] = {hdr[c - 1]: (ws.cell(r, c).value or 0) for c in range(3, 17)}
    # 收入汇总表 / 支出汇总表: per category per month
    cat_month = {}
    for s in ('收入汇总表', '支出汇总表'):
        w_ = wj[s]
        for r in range(5, 40):
            n = w_.cell(r, 2).value
            if n and n not in ('合计',) and isinstance(w_.cell(r, 15).value, (int, float)):
                cat_month[(s, str(n).strip())] = [w_.cell(r, 2 + m).value or 0 for m in range(1, 13)]
    # ---------------------------------------------------------- 项目汇总
    ws = wp['项目汇总']
    assert ws['B1'].value == '项目名称' and ws['E1'].value == '合同总价' and ws['J1'].value == '已收款'
    summary = {}
    for r in range(3, 15):
        if ws.cell(r, 2).value:
            summary[r] = dict(pj=ws.cell(r, 2).value, party=ws.cell(r, 3).value, amt=ws.cell(r, 5).value or 0, mgr=ws.cell(r, 6).value,
                              v=ws.cell(r, 7).value or 0, settle=ws.cell(r, 8).value, i=ws.cell(r, 9).value or 0, c=ws.cell(r, 10).value or 0,
                              q=ws.cell(r, 14).value, done=ws.cell(r, 32).value, note=ws.cell(r, 34).value)
    assert len(summary) == 11, summary.keys()
    mgr_of = {}
    for r, s in summary.items():
        mgr_of.setdefault(PJ_MAP[s['pj']], s['mgr'])
    # ---------------------------------------------------------- contracts
    contracts, cz, xx, tz = [], [], [], []
    for spec in CONTRACT_SPECS:
        s = summary[spec['sumrow']]
        assert PJ_MAP[s['pj']] == spec['pj'], (spec['no'], s['pj'])
        h = dict(no=spec['no'], pj=spec['pj'], party=spec['party'], co=spec['co'], kind=spec['kind'], sign=None, amt=spec['amt'],
                 rate=spec['rate'], basis=spec['basis'], settle=spec['settle'], sdate=None, qr=None, qamt=spec['qamt'], qdue=None,
                 terms=None, ov=spec['ov'] or None, oi=spec['oi'] or None, orc=spec['orc'] or None, oc=None, state=spec['state'],
                 note=spec['note'][:60], bad=False)
        contracts.append(h)
        comments[(HT, len(contracts) - 1, 'note')] = (f'项目汇总第 {spec["sumrow"]} 行（{s["pj"]}／{s["party"]}）。' + spec['note'])
        for date, amt in spec['cz']:
            cz.append((d(date), spec['pj'], spec['party'], spec['no'], amt, '搬资料：月度产值', False))
            comments[(CZ, len(cz) - 1, 'note')] = f'{spec["no"]} {spec["pj"]}／{spec["party"]}：她的项目表的月度产值'
        for date, amt, src in spec['xx']:
            xx.append((d(date), spec, amt, src))
        for date, kind, amt, src in spec['tz']:
            tz.append((d(date), kind, spec['pj'], spec['party'], spec['no'], None, None, None, amt, f'搬资料：{src}', False))
            comments[(TZ, len(tz) - 1, 'memo')] = f'{spec["no"]}：{src}'
    # 语荟's receipts on projects without a contract
    have = {(h['pj'], h['co']) for h in contracts}
    rec = {}
    for x in fj:
        if x['cat'] == '销售商品收入' and x['pj'] and (x['pj'], '语荟') not in have:
            rec.setdefault((x['pj'], x['party']), 0)
            rec[(x['pj'], x['party'])] += float(x['inc'] or 0) - float(x['exp'] or 0)
    k = 6
    for (pj, party), amt in sorted(rec.items(), key=lambda t: -t[1]):
        no = f'HT{k:02d}'
        k += 1
        contracts.append(dict(no=no, pj=pj, party=party, co='语荟', kind=None, sign=None, amt=None, rate=None, basis='收款', settle=None,
                              sdate=None, qr=None, qamt=None, qdue=None, terms=None, ov=None, oi=None, orc=None, oc=None, state='执行中',
                              note='搬资料时按收款建的合同', bad=False))
        comments[(HT, len(contracts) - 1, 'note')] = AUTO_NOTE + f'（2026 年收款 {amt:,.2f}）'
    # 销项发票 rows (电子税务局 format, 基础信息; 数电发票号码 迁移-001…)
    from tdata97 import BASIC_HDR, basic
    xx_rows = [(['搬资料：她的项目表里 2026 年开的票（金额、税额按合同税率倒算；发票号码是「迁移-xxx」，以后贴电子税务局的真实导出时，先删掉这几行）'],
                None, None, None, False), (BASIC_HDR, None, None, None, False)]
    rate_of = {h['no']: (h['rate'] if h['rate'] is not None else dict((c[0], c[3]) for c in COMPANIES)[h['co']]) for h in contracts}
    for i, (date, spec, total, src) in enumerate(sorted(xx, key=lambda t: t[0])):
        rate = rate_of[spec['no']]
        amt = round(total / (1 + rate), 2)
        tax = round(total - amt, 2)
        row = basic(f'迁移-{i + 1:03d}', spec['co'], spec['party'], date.isoformat(), amt, tax, total=total)
        row[18] = f'{spec["no"]}：{src}'
        xx_rows.append((row, None, None, None, False))
    # ---------------------------------------------------------- units, projects
    units = []
    seen = set()

    def add_unit(name, typ, own=None, note=None):
        if not name or name in seen:
            return
        seen.add(name)
        units.append((name, None, typ, own, None, note, False))
    for n, co in OWN.items():
        add_unit(n, '关联公司', co, '我们自己的公司')
    for h in contracts:
        add_unit(h['party'], '客户')
    kinds = {}
    for x in fj:
        if x['party']:
            kinds.setdefault(x['party'], set()).add(x['cat'])
    for n in sorted(kinds, key=lambda t: -len(kinds[t])):
        cats = kinds[n]
        if n in ('国库',) or '税务' in n:
            typ = '税务'
        elif any(w in n for w in ('银行', '保理', '支付', '金网络', '通用盾')):
            typ = '银行'
        elif cats & {'销售商品收入'}:
            typ = '客户'
        elif cats & {'公司往来-收入', '公司往来-支出'}:
            typ = '其他'
        elif cats & {'个人往来-收入', '个人往来-支出', '员工工资', '备用金借款'}:
            typ = '个人'
        else:
            typ = '供应商'
        add_unit(n, typ)
    projects = []
    pj_names = list(projects_list)
    for x in fj:
        if x['pj'] and x['pj'] not in pj_names:
            pj_names.append(x['pj'])
    for h in contracts:
        if h['pj'] not in pj_names:
            pj_names.append(h['pj'])
    for p in pj_names:
        co = PROJECT_CO.get(p, '语荟')
        projects.append((p, co, mgr_of.get(p), None, None, None, None, None, False))
    data = dict(
        settings=dict(open=OPEN, basis='产值', taxmode='实缴', title=''),
        companies=COMPANIES, units=units, projects=projects, contracts=contracts, cz=cz, cb=[], tz=tz, qw=[], qy=[],
        accounts=accounts, cats=[], fj=fj, xx=xx_rows, jx=[],
        src=dict(head_inc=head_inc, head_exp=head_exp, bank_end=bank_end, proj_sum=proj_sum, cat_month=cat_month, summary=summary,
                 reclass=reclass, nocat=nocat, auto=rec, n_journal=len(fj)),
        comments=comments, notes=notes)
    return data


if __name__ == '__main__':
    import sys
    D = load(sys.argv[1])
    print('journal rows', len(D['fj']), 'accounts', len(D['accounts']), 'units', len(D['units']), 'projects', len(D['projects']),
          'contracts', len(D['contracts']), 'cz', len(D['cz']), 'xx', len(D['xx']) - 2, 'tz', len(D['tz']))
    print('auto contracts', D['src']['auto'])
    print('reclass', D['src']['reclass'])
    print('no category rows', [D['fj'][i] for i in D['src']['nocat']])
