"""2026-12-17 那次修改（只适用那次上传：她传来、已经在用的三本和《充电站运营明细_按月分表》，表名、表头、行数、合计都有 assert）。
照新的栏位（layout114）重新产生三本：
  录入本  她每一格自己填的（输入栏，和她盖掉的淡绿默认）照栏位 key 搬过去（layout1209_114 是她那本的栏位）；
          南康龙华双江土菜馆站 10 月电费单的五段电量照调整事项的截图填（尖 0、峰 628、平 1,752、谷 2,098、深谷 2,109）。
  订单本  【平台基础资料】她填的（站点对照、平台名称）照搬；2025-09～2026-11 每个月的表换成新的运营明细（一个站点一个月一行，原样从 A2 贴）。
  报表本  首页的年月照她选的。
要她确认的写进录入本【填写说明】最后一段（guide114.CONFIRM_EXTRA），资料格不写批注。
usage: python3 -I -B rev1217_114.py <她传的资料夹> <输出资料夹> <recalc.py> [--merged <合并验算档>] [--plan]
  --plan 只读她的档、印出要搬的和要确认的，不产生。"""
import datetime as dt
import os
import sys
import warnings

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
warnings.filterwarnings('ignore')
import openpyxl
from openpyxl.utils import column_index_from_string as CI
from openpyxl.utils.datetime import from_excel, to_excel
from openpyxl.worksheet.formula import ArrayFormula
import layout1209_114 as O
import layout114 as N
import guide114

ENTRY_IN, ORDER_IN, REPORT_IN = 'A114-2_录入本.xlsx', 'A114-1_平台导出订单.xlsx', 'A114-3_报表本.xlsx'
MONTHLY_IN = '充电站运营明细_按月分表(1).xlsx'
MONTHLY_HEAD = ['站点名称', '桩数', '枪数', '总充电电量_度', '电费_元', '服务费_元', '总收入_元', '尖电量_度', '峰电量_度', '平电量_度',
                '谷电量_度', '尖占比', '峰占比', '平占比', '谷占比', '订单数', '充电总时长_小时', '可用枪时_小时', '枪口利用率']
MONTHLY_SHEETS = [f'{y % 100:02d}-{m:02d}月' for y, m in [(2025, 9), (2025, 10), (2025, 11), (2025, 12)] + [(2026, k) for k in range(1, 12)]]
MONTHLY_TOTALS = dict(rows=80, kwh=188866.775, fe=141148.74, fs=44312.74, tot=185461.48, n=8739)
# 调整事项第 1 项的截图：南康龙华双江土菜馆站 2026 年 10 月的电费单（本期电量 6,587）
BILL5 = {('南康龙华双江土菜馆站', dt.date(2026, 10, 1), 6587): (0, 628, 1752, 2098, 2109)}
OPEN = dt.date(2025, 6, 1)
GW = '国网江西省电力有限公司'

SHEETS = [('ZD', O.ZD), ('DW', O.DW), ('ZJ', O.ZJ), ('GJ', O.GJ), ('SD', O.SD), ('ZC', O.ZC), ('QC', O.QC)]


def is_formula(v):
    return isinstance(v, ArrayFormula) or (isinstance(v, str) and v.startswith('='))


def as_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 20000:
        return from_excel(v).date()
    return None


def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


# ===================================================================== 读她的档
def collect(src_dir):
    out = {}
    wb = openpyxl.load_workbook(os.path.join(src_dir, ENTRY_IN))
    wv = openpyxl.load_workbook(os.path.join(src_dir, ENTRY_IN), data_only=True)
    # ---------------------------------------------------------------- 录入表（按栏位 key）
    for k, sh in SHEETS:
        ws = wb[sh]
        spec = getattr(O, f'{k}_SPEC')
        cols = O.cols_of(spec)
        allow = list(getattr(O, f'{k}_INPUT')) + list(getattr(O, f'{k}_CALC', []) or [])
        new_cols = getattr(N, f'{k}c')
        assert all(key in new_cols for key in allow), (k, [key for key in allow if key not in new_cols])
        last = getattr(O, f'{k}1')
        rows = {}
        for r in range(O.R0, last + 1):
            row = {}
            for key, _ in spec:
                v = ws[f'{cols[key]}{r}'].value
                if v is None or is_formula(v) or (isinstance(v, str) and not v.strip()):
                    continue
                if key in allow:
                    row[key] = v
                elif k == 'ZD' and key == 'no':
                    assert v == r - O.R0 + 1, (r, v)            # 序号是固定的
                else:
                    raise AssertionError(('她在自动栏填了数', sh, key, r, v))
            if row:
                rows[r] = row
        assert max(rows or [0]) <= getattr(N, f'{k}1'), k
        out[k] = rows
    # 她的资金台帐每一行的余额（WPS 算的），验算用
    ws = wv[O.ZJ]
    out['zj_bal'] = {r: ws[f'{O.ZJc["bal"]}{r}'].value for r in out['ZJ']}
    # ---------------------------------------------------------------- 基础资料
    ws = wb[O.JC]
    out['SET'] = {key: ws[f'B{row}'].value for key, row in O.SET.items() if ws[f'B{row}'].value is not None
                  and not is_formula(ws[f'B{row}'].value)}
    for blk, r0, r1, C in (('ACC', O.ACC0, O.ACC1, O.ACCc), ('CAT', O.CAT0, O.CAT1, O.CATc)):
        rows = {}
        for r in range(r0, r1 + 1):
            row = {key: ws[f'{col}{r}'].value for key, col in C.items() if key not in ('bal', 'tip')
                   and ws[f'{col}{r}'].value is not None and not is_formula(ws[f'{col}{r}'].value)}
            if row:
                rows[r] = row
        out[blk] = rows
    assert out['SET'].get('name') == '江西蔚嘉数字科技有限公司'
    assert as_date(out['SET'].get('open')) == OPEN, out['SET'].get('open')
    assert [out['ACC'][r]['name'] for r in sorted(out['ACC'])] == ['工商银行', '赣州银行', '现金']
    assert len(out['ZD']) == 27 and len(out['ZJ']) == 172 and len(out['GJ']) == 35 and len(out['ZC']) == 20, \
        (len(out['ZD']), len(out['ZJ']), len(out['GJ']), len(out['ZC']))
    assert not out['SD'] and not out['QC']
    # ---------------------------------------------------------------- 订单本：平台基础资料
    wo = openpyxl.load_workbook(os.path.join(src_dir, ORDER_IN))
    ws = wo[O.OJ]
    v = ws[f'B{O.OSET["plat"]}'].value
    out['plat'] = v if v is not None and not is_formula(v) else None
    smap = {}
    for i in range(O.N_ST):
        r = O.OB0 + i
        assert ws[f'{O.OBc["sno"]}{r}'].value in (i + 1, None), (r, ws[f'{O.OBc["sno"]}{r}'].value)
        row = {key: ws[f'{O.OBc[key]}{r}'].value for key in ('sname', 'sa1', 'sa2', 'snote')
               if ws[f'{O.OBc[key]}{r}'].value is not None and not is_formula(ws[f'{O.OBc[key]}{r}'].value)}
        if row:
            smap[i + 1] = row
    out['smap'] = smap
    # 站点对照要跟录入本的站点名称一样
    for r, row in out['ZD'].items():
        assert smap.get(r - O.R0 + 1, {}).get('sname') == row.get('name'), (r, row.get('name'))
    # 她原来贴的经营列表（一个桩一行），比对用：(年, 月) → (用电量, 总费用)
    old = {}
    for sh in wo.sheetnames:
        if len(sh) == 7 and sh[4] == '-':
            w = wo[sh]
            head = [w.cell(2, c).value for c in range(1, 12)]
            if head[0] != '充电桩名称':
                continue
            kwh = tot = 0.0
            for r in range(3, w.max_row + 1):
                if w.cell(r, 3).value:
                    kwh += num(w.cell(r, 7).value)
                    tot += num(w.cell(r, 8).value)
            old[(int(sh[:4]), int(sh[5:]))] = (round(kwh, 4), round(tot, 2))
    out['old_lists'] = old
    # ---------------------------------------------------------------- 新的运营明细
    wm = openpyxl.load_workbook(os.path.join(src_dir, MONTHLY_IN), data_only=True)
    assert wm.sheetnames == MONTHLY_SHEETS, wm.sheetnames
    months, n_rows = {}, 0
    tot = dict(kwh=0.0, fe=0.0, fs=0.0, tot=0.0, n=0.0)
    for sh in MONTHLY_SHEETS:
        w = wm[sh]
        assert [w.cell(1, c).value for c in range(1, 20)] == MONTHLY_HEAD, sh
        assert w.max_column == 19
        rows = [[w.cell(r, c).value for c in range(1, 20)] for r in range(1, w.max_row + 1)]
        assert all(x[0] for x in rows[1:]), sh
        y, m = 2000 + int(sh[:2]), int(sh[3:5])
        months[(y, m)] = rows
        for x in rows[1:]:
            n_rows += 1
            for key, j in (('kwh', 3), ('fe', 4), ('fs', 5), ('tot', 6), ('n', 15)):
                tot[key] += num(x[j])
    assert n_rows == MONTHLY_TOTALS['rows'], n_rows
    for key in ('kwh', 'fe', 'fs', 'tot', 'n'):
        assert abs(tot[key] - MONTHLY_TOTALS[key]) < 0.0005, (key, tot[key])
    out['months'] = months
    # 每个站点名称要对得上站点对照（站点名称或别名）
    names = {}
    for no, row in smap.items():
        for key in ('sname', 'sa1', 'sa2'):
            if row.get(key):
                names[str(row[key]).strip()] = no
    for (y, m), rows in months.items():
        for x in rows[1:]:
            assert str(x[0]).strip() in names, (y, m, x[0])
    out['names'] = names
    # ---------------------------------------------------------------- 报表本：首页选的年月
    wr = openpyxl.load_workbook(os.path.join(src_dir, REPORT_IN))
    ws = wr['首页']
    out['home'] = (ws['B4'].value, ws['D4'].value, ws['F4'].value)
    assert out['home'][:2] == (2026, 11), out['home']
    out['her_report'] = os.path.join(src_dir, REPORT_IN)
    return out


# ===================================================================== 写进新的三本
def _set(ws, r, col, v, fmt=None):
    c = ws.cell(r, CI(col))
    c.value = v
    if fmt:
        c.number_format = fmt
    return c


TEXT_KEYS = {'ZD': ('pile', 'meter'), 'DW': ('acno', 'phone'), 'ZJ': ('asset',), 'GJ': ('hh',), 'ZC': ('no',)}


def fill(wb, her):
    ws = wb[N.JC]
    for key, v in her['SET'].items():
        _set(ws, N.SET[key], 'B', v)
    for blk, C in (('ACC', N.ACCc), ('CAT', N.CATc)):
        for r, row in her[blk].items():
            for key, v in row.items():
                _set(ws, r, C[key], v)
    for k, sh in SHEETS:
        ws = wb[sh]
        C = getattr(N, f'{k}c')
        for r, row in her[k].items():
            for key, v in row.items():
                _set(ws, r, C[key], v, '@' if key in TEXT_KEYS.get(k, ()) and isinstance(v, str) else None)
    # 电费单的五段（截图）
    ws = wb[N.GJ]
    C = N.GJc
    hit = 0
    for r, row in her['GJ'].items():
        key = (str(row.get('st', '')).strip(), as_date(row.get('d1')), row.get('kwh'))
        if key in BILL5:
            for j, v in enumerate(BILL5[key], 1):
                _set(ws, r, C[f'j{j}'], v)
            hit += 1
    assert hit == len(BILL5), hit


def fill_order(wb, her):
    ws = wb[N.OJ]
    if her['plat']:
        _set(ws, N.OSET['plat'], 'B', her['plat'])
    for no, row in her['smap'].items():
        r = N.OB0 + no - 1
        for key, v in row.items():
            _set(ws, r, N.OBc[key], v)
    for (y, m), rows in her['months'].items():
        sh = wb[N.ob_sheet(y, m)]
        assert len(rows) + 1 <= N.OB_ROWS
        for i, x in enumerate(rows):
            for j, v in enumerate(x):
                if v is not None:
                    sh.cell(2 + i, 1 + j).value = v


def make_fill_report(her):
    y, m, per = her['home']

    def fill_report(wb):
        ws = wb['首页']
        ws['B4'].value = y
        ws['D4'].value = m
        if per:
            ws['F4'].value = per
    return fill_report


# ===================================================================== 要确认的（写进填写说明最后一段）
def facts(her):
    """numbers the confirm lines need, from her data only"""
    f = {}
    zd = her['ZD']
    dw = {row['name']: row.get('type') for row in her['DW'].values() if row.get('name')}
    st = {row['name']: row for row in zd.values() if row.get('name')}
    # 电费付给＝房东的站点：这些站点的电费单记欠房东，资金台帐付的是国网
    land = [n for n, row in st.items() if row.get('payee') and dw.get(row['payee']) == '房东' and not row.get('group')]
    bills = 0.0
    cnt = 0
    for row in her['GJ'].values():
        if str(row.get('st', '')).strip() in land:
            amt = row.get('amt')
            bills += num(amt) if amt is not None else num(row.get('fee')) + num(row.get('pf'))
            cnt += 1
    gw_paid = sum(num(row.get('out')) - num(row.get('inc')) for row in her['ZJ'].values() if row.get('party') == GW)
    f.update(land=land, land_bills=round(bills, 2), land_bill_n=cnt, gw_paid=round(gw_paid, 2))
    # 开账以后入账的站点资产、银行付的建站钱
    new_inv = sum(num(row.get('cost')) for row in her['ZC'].values() if row.get('st') and (as_date(row.get('book')) or OPEN) >= OPEN)
    build_paid = sum(num(row.get('out')) - num(row.get('inc')) for row in her['ZJ'].values()
                     if row.get('cat') == '购置资产' and not row.get('asset'))
    f.update(new_inv=round(new_inv, 2), build_paid=round(build_paid, 2))
    # 新的运营明细跟原来的经营列表比
    new_tot = {k: round(sum(num(x[6]) for x in rows[1:]), 2) for k, rows in her['months'].items()}
    new_kwh = {k: round(sum(num(x[3]) for x in rows[1:]), 4) for k, rows in her['months'].items()}
    d_tot = {k: round(new_tot[k] - her['old_lists'].get(k, (0, 0))[1], 2) for k in new_tot}
    d_kwh = {k: round(new_kwh[k] - her['old_lists'].get(k, (0, 0))[0], 4) for k in new_kwh}
    f.update(d_tot=d_tot, d_kwh=d_kwh, d_tot_sum=round(sum(d_tot.values()), 2))
    gap_n, gap = 0, 0.0
    zero_n = 0
    for rows in her['months'].values():
        for x in rows[1:]:
            seg = sum(num(v) for v in x[7:11])
            if abs(num(x[3]) - seg) > 0.0005:
                gap_n += 1
                gap += num(x[3]) - seg
            if num(x[3]) == 0:
                zero_n += 1
    f.update(gap_n=gap_n, gap=round(gap, 3), zero_n=zero_n)
    # 运营明细有电量、站点信息还没填竣工日期的
    seen = {}
    for (y, m), rows in sorted(her['months'].items()):
        for x in rows[1:]:
            no = her['names'][str(x[0]).strip()]
            if num(x[3]) > 0:
                seen.setdefault(no, (y, m))
    nodone = []
    for r, row in zd.items():
        no = r - O.R0 + 1
        if no in seen and not row.get('done'):
            nodone.append((row['name'], seen[no]))
    f['nodone'] = nodone
    # 她改的：站点、往来单位
    f['new_st'] = [row['name'] for r, row in sorted(zd.items()) if r - O.R0 + 1 > 23]
    f['wang_shen'] = [row for row in her['ZJ'].values() if row.get('party') in ('王龙生', '申鹍')]
    return f


def confirm_lines(her):
    f = facts(her)
    lines = []
    if f['land']:
        lines.append(
            f'【站点信息】「电费付给」{len(f["land"])} 个站点填的是房东（例如{f["land"][0]}付给{her_payee(her, f["land"][0])}），'
            f'这些站点的电费单（{f["land_bill_n"]} 张、{f["land_bills"]:,.2f} 元）都记成欠房东；资金台帐付的电费是付给国网（{GW}，'
            f'{f["gw_paid"]:,.2f} 元），所以报表上国网是预付、房东是应付（利润不受影响）。电费是付国网的，「电费付给」空着或填国网；'
            '是房东代收、我们付给房东的，就照现在的填，付钱时资金台帐的往来单位选房东。')
    lines.append(
        f'订单本的月份表换成新的运营明细（2025-09～2026-11，一个站点一个月一行）：总收入＝电费＋服务费，没有扣优惠，比原来经营列表的总费用（实收）'
        f'一共多 {f["d_tot_sum"]:,.2f} 元（{fmt_months(f["d_tot"])}），收入、平台待结算款跟着多这么多；平台导出有优惠或实收金额栏的，告诉我加一栏就会自动扣。')
    lines.append(
        f'运营明细有 {f["gap_n"]} 行（站点×月）尖峰平谷四段电量加起来跟总充电电量不一样（一共差 {f["gap"]:,.3f} 度），照原数，'
        '差的在【平台统计】【分时电量分析】【电费分析】③ 列成「未分时」，没有当成哪一段；请问平台这个差是什么（例如没有分时的订单）。')
    lines.append(
        '电费账单的尖、峰、平、谷、深谷五段：南康龙华双江土菜馆站 10 月那张照调整事项的截图填了（尖 0、峰 628、平 1,752、谷 2,098、深谷 2,109，'
        '跟平台对账时谷段＝谷＋深谷 4,207）；其他账单请照电费单补（空着＝没填，0＝真的是 0）。')
    lines.append(
        '设备在线率、故障次数平台的运营明细没有，【站点月度趋势】这两栏先空着；要看的话在录入本【运维登记】一个站点一个月填一行（备注写异动原因：调价、故障、竞品、活动）。')
    if f['nodone']:
        txt = '、'.join(f'{n}（{y}-{m:02d} 起有电量）' for n, (y, m) in f['nodone'])
        lines.append(f'{txt}【站点信息】还没填竣工日期：起租日期（淡绿＝竣工日期）是空的，租金不会计提，请补竣工日期。')
    rest = f['new_inv'] - f['build_paid']
    lines.append(
        f'站点投资成本（【资产登记】开账以后入账的站点资产 {f["new_inv"]:,.2f}）两家银行只付了线材、安装、挡车器、安防共 {f["build_paid"]:,.2f}'
        f'（资金台帐记「购置资产」、资产编号空着），其余 {rest:,.2f} 先记「应付资产款」；是老板个人付的，改记股东借款或投资款。')
    # 12-09 交付时写的，还没回的照抄（上犹东高速路口站的房东她改成杨宫发）
    lines += [
        '李斌荣转进工商银行的 480,000 元（含 2026-10-16 随行付的 100,000：核对备注写 7～10 月合并明细的对方是李斌荣）先记股东借款；是投资款的，类别改「股东投资款」。',
        '2026-11-26 随行付 149,100 和青岛智电智行的小额收款记「平台结算到账」（冲平台待结算款）；平台还没结算的余额看报表本【平台对账】，请跟平台对账。',
        '中科慧知平台软件款 4 笔共 140,000 当成一套软件（2025-06-25 入账，60 个月摊，记营业成本），南京易来特委托开发 38,000 也一样；阿里云两笔服务器费'
        '（20,449、27,966.42）按一年待摊。不对的在【资产登记】改。',
    ]
    if not f['wang_shen']:
        lines.append('王龙生（于都黄鳞公馆站）、申鹍（南康花香美林郡站）站点信息写已付租金 3,000，两家银行流水都没有，请补记是哪个账户付的；'
                     '赣州银行 11-27 付钟晓青的 3,000 当成钟恢珍（南康镜坝老屋柴院站）的租金，付杨官发的 3,000 当成杨宫发（上犹东高速路口站）的。')
    lines += [
        '江茂温泉度假酒店慢充站的电费分割单（38,518.98 度、32,741.13 元）没有所属期，先记 2026 年 8 月。',
        '站点信息里江茂两个站的电表表号都是 3650003873151，当成两个站共用一张账单：两个站的「合并电费账单名」填「江茂温泉酒店（电表3650003873151）」，'
        '这 4 张账单按每个月平台电量分到两个站；这个表只是兴国站的，就把两个站的合并电费账单名清掉、电费账单的站点改回兴国江茂温泉酒店站。'
        '两个站的电费都记欠江茂云珠酒店（10-30 付了 43,174.24），是付国网的要改「电费付给」。',
        '梅林古镇慢充站有房东（东宣物业）、没写合作方式，先当没有场地费；梅林古镇快充站按服务费的 30% 分成，江茂两个站 35%，'
        '信丰大塘埠万星村站、安远县重石乡版石高速路口站 30%。',
        '工资按摘要的「X 月份工资」记归属月份（没写的记发工资那个月）；交的税 5 笔都记税金及附加（有代扣员工个税的要分出来）；杨威伟付的认证费记商标认证费，'
        '服务器、验证组件、域名记平台软件服务费。',
    ]
    return lines


def her_payee(her, name):
    for row in her['ZD'].values():
        if row.get('name') == name:
            return row.get('payee')
    return ''


def fmt_months(d):
    items = [(k, v) for k, v in sorted(d.items()) if abs(v) >= 0.005]
    return '、'.join(f'{y}-{m:02d} {v:+,.2f}' for (y, m), v in items) or '每个月都一样'


# ===================================================================== 验算
def verify(src, her):
    """[(what, got, want)]"""
    from rbase114 import ROWS, YDD, ZDM, ZCB, D0 as RD0, LR
    from ledger114 import YC, MXC, mrow
    if 'zc_chk' not in ROWS:                       # ROWS is filled while the report is built
        import report114
        wb_ = openpyxl.Workbook()
        wb_.remove(wb_.active)
        report114.build_report(wb_, ext=True)
    out = []
    y = src[YDD]
    months = N.ob_months()
    for i, (yy, mm) in enumerate(months, 1):
        rows = her['months'].get((yy, mm))
        for key, j in (('ptot', 6), ('kwh', 3)):
            want = round(sum(num(x[j]) for x in rows[1:]), 4) if rows else 0
            got = y[f'{YC[key]}{RD0 + i - 1}'].value or 0
            out.append((f'平台{key} {yy}-{mm:02d}', round(got, 4), want))
    zm = src[ZDM]
    for i, (yy, mm) in enumerate(months, 1):
        rows = her['months'].get((yy, mm))
        if not rows:
            continue
        per = {}
        for x in rows[1:]:
            no = her['names'][str(x[0]).strip()]
            a = per.setdefault(no, [0.0] * 8)
            for t, j in enumerate((6, 3, 7, 8, 9, 10, 16, 17)):
                a[t] += num(x[j])
        for no, a in per.items():
            r = mrow(no, i)
            for t, key in enumerate(('tot', 'kwh', 'k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs')):
                got = zm[f'{MXC[key]}{r}'].value or 0
                out.append((f'站点{no} {yy}-{mm:02d} {key}', round(got, 4), round(a[t], 4)))
    # 资金台帐每一行的余额：照她的收支逐笔算（她 12-17 在第 173 行插了一行，WPS 存的第 174、175 行余额没算到这一行，所以不跟她存的比）
    zj = src[N.ZJ]
    acc = [her['ACC'][r]['name'] for r in sorted(her['ACC'])]
    run = {her['ACC'][r]['name']: num(her['ACC'][r].get('open')) for r in her['ACC']}
    for r in sorted(her['ZJ']):
        row = her['ZJ'][r]
        a = row.get('acct') or acc[0]
        run[a] = round(run[a] + num(row.get('inc')) - num(row.get('out')), 2)
        if row.get('peer'):
            run[row['peer']] = round(run[row['peer']] + num(row.get('out')) - num(row.get('inc')), 2)
        got = zj[f'{N.ZJc["bal"]}{r}'].value
        out.append((f'资金台帐第 {r} 行余额（{a}）', round(got or 0, 2), run[a]))
        her_bal = her['zj_bal'].get(r)
        if her_bal is not None and abs(her_bal - run[a]) > 0.005:
            print(f'   她存的第 {r} 行余额 {her_bal:,.2f}，逐笔算是 {run[a]:,.2f}')
    out.append(('工商银行余额', run['工商银行'], 49794.34))
    out.append(('赣州银行余额', run['赣州银行'], 66728.82))
    zb = src[ZCB]
    out.append(('资产负债表核对（期末）', zb[f'B{ROWS["zc_chk"]}'].value or 0, 0))
    out.append(('资产负债表核对（年初）', zb[f'C{ROWS["zc_chk"]}'].value or 0, 0))
    for sh, colk, r1 in ((N.ZJ, N.ZJc['tip'], N.ZJ1), (N.GJ, N.GJc['tip'], N.GJ1), (N.ZC, N.ZCc['tip'], N.ZC1), (N.ZD, N.ZDc['tip'], N.ZD1),
                         (N.DW, N.DWc['tip'], N.DW1), (N.YW, N.YWc['tip'], N.YW1)):
        ws = src[sh]
        red = [ws[f'{colk}{r}'].value for r in range(N.R0, r1 + 1)]
        red = [t for t in red if t and not str(t).startswith('注意') and not str(t).startswith('（')]
        out.append((f'{sh} 红字行数', len(red), 0))
    return out


def compare_report(src, her):
    """her report book (WPS cached values, 12-09 structure) against the new one: 利润表 and 资产负债表, same rows and columns"""
    from rbase114 import LR, ZCB
    old = openpyxl.load_workbook(her['her_report'], data_only=True)
    diffs = []
    for sh, cols in ((LR, 'BCDEFGHIJKLMNOP'), (ZCB, 'BC')):
        a, b = old[sh], src[sh]
        for r in range(5, 80):
            la, lb = a[f'A{r}'].value, b[f'A{r}'].value
            if not la and not lb:
                continue
            for c in cols:
                va, vb = a[f'{c}{r}'].value, b[f'{c}{r}'].value
                if isinstance(va, (int, float)) or isinstance(vb, (int, float)):
                    if abs(num(va) - num(vb)) > 0.005:
                        diffs.append((sh, r, lb or la, c, va, vb))
                if la != lb and c == cols[0]:
                    diffs.append((sh, r, 'label', la, lb, ''))
    return diffs


def main(src_dir, outdir, recalc, merged_path=None, plan=False):
    her = collect(src_dir)
    lines = confirm_lines(her)
    if plan:
        for k, _ in SHEETS:
            print(k, len(her[k]), 'rows')
        print('SET', her['SET'])
        print('home', her['home'], 'plat', her['plat'])
        print('months', {f'{y}-{m:02d}': len(r) - 1 for (y, m), r in sorted(her['months'].items())})
        print('old lists (kwh, tot)', {f'{y}-{m:02d}': v for (y, m), v in sorted(her['old_lists'].items())})
        for line in lines:
            print('-', line)
        return None
    guide114.CONFIRM_EXTRA[:] = lines
    import build114
    info = build114.main(outdir, recalc, lambda wb: fill(wb, her), make_fill_report(her), lambda wb: fill_order(wb, her),
                         merged_path=merged_path)
    res = verify(info['src'], her)
    bad = [(a, g, w) for a, g, w in res if g is None or abs((g or 0) - (w or 0)) > 0.005]
    print('verify', len(res) - len(bad), '/', len(res), 'ok')
    for a, g, w in bad[:60]:
        print('   ', a, 'got', g, 'want', w)
    diffs = compare_report(info['src'], her)
    print('her report vs new (利润表、资产负债表):', len(diffs), 'cells differ')
    for d in diffs[:80]:
        print('   ', d)
    return info


if __name__ == '__main__':
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    mp = sys.argv[sys.argv.index('--merged') + 1] if '--merged' in sys.argv else None
    if mp in args:
        args.remove(mp)
    if '--plan' in sys.argv:
        main(args[0], None, None, plan=True)
    else:
        main(args[0], args[1], args[2], merged_path=mp)
