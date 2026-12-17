"""A114-1_平台导出订单.xlsx（订单本）：订单说明、平台基础资料（① 设置 ② 站点对照）、平台统计（每个月一行）、开账月起 N_MON 张月份表
（平台导出的「充电站运营明细」（每个站点一行）或以前的「经营列表」（一个桩一行）整张贴在 A2 起）、订单汇总（隐藏）。这一本没有外部链接，
报表本用链接 [2] 读它的订单汇总和站点对照。

月份表里没有公式（贴的就是平台导出的原样）；订单汇总按每张月份表的表头找栏位（OB_FIELDS 的候选名称，前面的优先），用
SUMIFS(INDEX(那张表!A1:Z5000,0,第几栏), …) 加总：
  ① 月表（每个月一行）：表头在第几行、每个栏位在第几栏、几次表头、超过行数；行数、订单数、用电量、总费用、充电费用、服务费、离线；
     对上站点的（② 加起来）和对不上的；桩数、枪数、尖峰平谷电量、充电总时长、可用枪时（新的运营明细才有）；有没有一个站点贴了两行。
     站点名称是空的、是表头的字、是「合计」「总计」「小计」的行不算。
  ② 站点×月（站点对照每一行 × 每个月）：按站点名称和两个别名加：行数、订单数、用电量、总费用、充电费用、服务费、离线，再拆电费实收、服务费实收；
     桩数、枪数、尖峰平谷电量、充电总时长、可用枪时。
报表本读 ① ② 和站点对照（都是一格一格的直接参照）。"""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout114 import *
from calc114 import esc, tr, check_name
import guide114

D0 = 6                                   # 订单汇总：表头第 5 行，资料从第 6 行
MONTH_CN = 'yyyy"年"m"月"'
KWH = '#,##0.000;[Red]-#,##0.000;"-"'
GEN = 'General'
ONAMES = {}                              # defined names of the order book


def onm(name, ref):
    assert ONAMES.get(name, ref) == ref, (name, ONAMES[name], ref)
    check_name(name)
    ONAMES.setdefault(name, ref)
    return name


def qs(sheet):
    return f"'{sheet}'!"


# ---------------------------------------------------------------- 订单汇总的栏位
MEAS = ['rows', 'n', 'kwh', 'tot', 'fe', 'fs', 'off']
XMEAS = ['piles', 'guns', 'k1', 'k2', 'k3', 'k4', 'hrs', 'ghrs']     # 新的运营明细才有（桩数没有栏＝行数）
MKEYS = (['i', 'md', 'sheet'] + [f'h{r}' for r in range(1, OB_HMAX + 1)] + ['hr'] + [f'p_{k}' for k in OBF]
         + ['ok', 'hn', 'over'] + MEAS + [f'm_{k}' for k in MEAS] + [f'u_{k}' for k in MEAS] + ['has'] + XMEAS + ['tou', 'sfmt', 'dup'])
MC = cols_of([(k, k) for k in MKEYS])
SMEAS = ['rows', 'n', 'kwh', 'tot', 'fe', 'fs', 'off', 'rs', 're'] + XMEAS + ['dup']
HRS = '#,##0.0;[Red]-#,##0.0;"-"'
SKEYS = ['k', 'i', 'g'] + SMEAS + ['act']
SC = cols_of([(k, k) for k in SKEYS], start=len(MKEYS) + 3)


def m_row(i):
    return D0 + i - 1


def s_row(k, i):
    return D0 + (k - 1) * N_MON + i - 1


def RNG(sheet):
    return f"{qs(sheet)}$A$1:${OB_C1}${OB_ROWS}"


def colx(sheet, i, field):
    """the whole column of `field` in month sheet `sheet` (row i of ① has where it is)"""
    return f"INDEX({RNG(sheet)},0,${MC['p_' + field]}${m_row(i)})"


def pos(i, field):
    return f"${MC['p_' + field]}${m_row(i)}"


def valid_crit(site):
    """SUMIFS / COUNTIFS criteria: the rows that are data (site name filled, not a header, not a total line, not our 【说明】 in A1)"""
    out = [f'{site},"?*"'] + [f'{site},"<>{x}"' for x in OB_ANCHORS + OB_TOTAL] + [f'{site},"<>【*"']
    return ','.join(out)


# ===================================================================== workbook
def build_order(start=OB_START, wb=None):
    """the order book; wb given (merged test copy): its sheets and names go into that workbook"""
    ONAMES.clear()
    if wb is None:
        wb = Workbook()
        wb.remove(wb.active)
    months = ob_months(start)
    sheets = [ob_sheet(y, m) for y, m in months]
    g = wb.create_sheet(OG)
    j = wb.create_sheet(OJ)
    t = wb.create_sheet(OT)
    for (y, m), name in zip(months, sheets):
        _month_sheet(wb.create_sheet(name), y, m)
    h = wb.create_sheet(OH)
    h.sheet_state = 'hidden'
    _settings_and_lists(j, start)
    _hz(h, months, sheets, start)
    _stats(t, months, sheets)
    _guide(g, months, sheets)
    clash = set(ONAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in ONAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


def order_sheets(start=OB_START):
    return [OG, OJ, OT] + [ob_sheet(y, m) for y, m in ob_months(start)] + [OH]


# ===================================================================== 月份表
def _month_sheet(ws, y, m):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = ws['A1']
    c.value = (f'【说明】{y}年{m}月的平台数据：平台导出这个月的充电站运营明细（一个站点一行），整张（含表头）贴在 A2 起；重贴先把第 2 行以下清空，'
               f'一个站点一个月只贴一行。栏位顺序变了、多了栏都没关系（按表头认；以前一个桩一行的经营列表也认）。这张表最多 {OB_ROWS} 行。')
    c.font = F_WARN
    ws.row_dimensions[1].height = 18
    ws.freeze_panes = 'A3'
    for col_ in range(1, CI(OB_C1) + 1):
        ws.column_dimensions[CL(col_)].width = 13
    ws.column_dimensions['B'].width = 20          # 充电桩编号（14 位以上的数字）
    ws.column_dimensions['C'].width = 26


# ===================================================================== 平台基础资料（① 设置 ② 站点对照）
def _settings_and_lists(ws, start):
    ws.sheet_properties.tabColor = TAB_GRAY
    C = OBc
    title(ws, f'{CO} 充电站 · 平台基础资料（订单本）', C['stip'])
    note(ws, '① 设置：起始月份跟录入本的开账月份一样（建档时定的，要改得重新产生订单本）。② 站点对照：序号跟录入本【站点信息】的序号一样（固定的），'
             '站点名称照录入本填；平台运营明细里这个站点叫的名字不一样（例如改过名），填在「平台上的别名」（最多两个）。每个月的运营明细按站点名称或别名加到站点，'
             '对不上的行【平台统计】会提醒（照样算收入，报表本算公共）。名字里不要有 * ? ~。右边累计的电量、电费、服务费、总收入、尖峰平谷电量是这个站点'
             '所有月份加起来的，枪口利用率＝累计充电总时长÷累计可用枪时（核对用）。',
         C['stip'], height=72)
    # ① 设置
    section(ws, 3, '① 设置', 'A')
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '值')
    ws.row_dimensions[4].height = 30
    for k, row in OSET.items():
        plain(ws, row, 'A', OSET_LABELS[k])
        if k == 'start':
            auto(ws, row, 'B', _dt.datetime(start[0], start[1], 1), MONTH_CN)
        elif k == 'rows':
            auto(ws, row, 'B', OB_ROWS, '#,##0')
        else:
            inp(ws, row, 'B', OSET_DEFAULTS.get(k))
    onm('ob_start', f"{qs(ws.title)}$B${OSET['start']}")
    widths(ws, {'A': 30, 'B': 18, 'C': 3})
    # ② 站点对照
    section(ws, 3, '② 站点对照（站点序号 → 平台上的站点名称）', C['sno'])
    heads_ = [('sno', '序号\n（＝录入本\n站点信息的）'), ('sname', '站点名称★\n（跟录入本\n站点信息一样）'), ('sa1', '平台上的别名 1\n（运营明细里叫的\n名字不一样才填）'),
              ('sa2', '平台上的别名 2'), ('snote', '备注'), ('skwh', '累计用电量\n（所有月份）'), ('sfe', '累计电费\n（充电费用）'),
              ('sfs', '累计服务费'), ('samt', '累计总收入\n（电费＋服务费）'), ('sj1', '累计尖段\n电量'), ('sj2', '累计峰段\n电量'),
              ('sj3', '累计平段\n电量'), ('sj4', '累计谷段\n电量'), ('sutil', '枪口利用率\n（累计）'), ('stip', '提示')]
    for k, t_ in heads_:
        head(ws, 4, C[k], t_)
    for k in ('sk0', 'sk1', 'sk2', 'sok', 'sbad'):
        head(ws, 4, C[k], k, helper=True)
    names_rng = f'${C["sk0"]}${OB0}:${C["sk2"]}${OB_S1}'
    for r in range(OB0, OB_S1 + 1):
        k = r - OB0 + 1
        c = lambda kk: f'{C[kk]}{r}'
        auto(ws, r, C['sno'], k, INT)
        for kk in ('sname', 'sa1', 'sa2', 'snote'):
            inp(ws, r, C[kk])
        for src, dst in (('sname', 'sk0'), ('sa1', 'sk1'), ('sa2', 'sk2')):
            helper(ws, r, C[dst], f'={tr(c(src))}', GEN)
        wild = lambda x: f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'
        dup = '+'.join(f'IF({c(x)}="",0,IF(COUNTIF({names_rng},{c(x)})>1,1,0))' for x in ('sk0', 'sk1', 'sk2'))
        helper(ws, r, C['sbad'], f'=IF(OR({wild(c("sk0"))},{wild(c("sk1"))},{wild(c("sk2"))}),1,IF({dup}>0,2,0))', INT)
        helper(ws, r, C['sok'], f'=IF(AND({c("sbad")}=0,OR({c("sk0")}<>"",{c("sk1")}<>"",{c("sk2")}<>"")),1,0)', INT)
        cum = lambda x: f'SUMIF(ob_s_k,{k},ob_s_{x})'
        auto(ws, r, C['skwh'], f'=IF({c("sok")}=0,"",{cum("kwh")})', KWH)
        auto(ws, r, C['sfe'], f'=IF({c("sok")}=0,"",{cum("fe")})', MONEY)
        auto(ws, r, C['sfs'], f'=IF({c("sok")}=0,"",{cum("fs")})', MONEY)
        auto(ws, r, C['samt'], f'=IF({c("sok")}=0,"",{cum("tot")})', MONEY)
        for j in range(1, 5):
            auto(ws, r, C[f'sj{j}'], f'=IF({c("sok")}=0,"",{cum(f"k{j}")})', KWH)
        auto(ws, r, C['sutil'], f'=IF({c("sok")}=0,"",IF({cum("ghrs")}>0,{cum("hrs")}/{cum("ghrs")},""))', '0.00%;[Red]-0.00%;"-"')
        tip = (f'=IF(AND({c("sk0")}="",{c("sk1")}="",{c("sk2")}=""),"",IF({c("sbad")}=1,"名字里不能有 * ? ~（Excel 当通配符）",'
               f'IF({c("sbad")}=2,"有名字跟别的站点（或这一行）重复了（这个站点先不算，平台统计算对不上）",'
               f'IF({c("sk0")}="","注意：没填站点名称（只按别名对）",""))))')
        auto(ws, r, C['stip'], tip)
    cf_bad(ws, f'{C["stip"]}{OB0}:{C["stip"]}{OB_S1}', f'AND(${C["stip"]}{OB0}<>"",LEFT(${C["stip"]}{OB0},2)<>"注意")')
    cf_remind(ws, f'{C["stip"]}{OB0}:{C["stip"]}{OB_S1}', f'LEFT(${C["stip"]}{OB0},2)="注意"')
    for kk in ('sname', 'sk0', 'sk1', 'sk2', 'sok'):
        onm(f'ob_{kk}', f"{qs(ws.title)}${C[kk]}${OB0}:${C[kk]}${OB_S1}")
    widths(ws, {C['sno']: 8, C['sname']: 26, C['sa1']: 26, C['sa2']: 22, C['snote']: 24, C['skwh']: 14, C['sfe']: 14, C['sfs']: 13,
                C['samt']: 15, C['sj1']: 12, C['sj2']: 12, C['sj3']: 12, C['sj4']: 12, C['sutil']: 11, C['stip']: 40})
    for kk in ('sk0', 'sk1', 'sk2', 'sok', 'sbad'):
        ws.column_dimensions[C[kk]].hidden = True
    ws.freeze_panes = 'E5'
    ws.row_dimensions[4].height = 58


# ===================================================================== 订单汇总（隐藏）
def _hz(ws, months, sheets, start):
    ws['A1'] = '订单汇总（隐藏）：① 每个月一行（表头、栏位、行数、订单数、电量、金额…，对上站点的、对不上的） ② 站点×月（报表本读）'
    for keys, cmap in ((MKEYS, MC), (SKEYS, SC)):
        for k in keys:
            head(ws, 5, cmap[k], k, helper=True)
    J = qs(OJ)
    # ---------------------------------------------------------------- ① 月表
    for i, ((y, m), sh) in enumerate(zip(months, sheets), 1):
        rr = m_row(i)
        c = lambda k: f'{MC[k]}{rr}'
        md = _dt.datetime(y, m, 1)
        f = {'i': i, 'md': md, 'sheet': sh}
        for r in range(1, OB_HMAX + 1):
            f[f'h{r}'] = '=' + '+'.join(f'COUNTIF({qs(sh)}$A${r}:${OB_C1}${r},"{x}")' for x in OB_ANCHORS)
        hr = '0'
        for r in range(OB_HMAX, 0, -1):
            hr = f'IF({c("h" + str(r))}>0,{r},{hr})'
        f['hr'] = '=' + hr
        hrow = f'INDEX({qs(sh)}$A$1:${OB_C1}${OB_HMAX},{c("hr")},0)'
        for key, _lab, cands in OB_FIELDS:
            e = '0'
            for cand in reversed(cands):
                e = f'IFERROR(MATCH("{cand}",{hrow},0),{e})'
            f['p_' + key] = f'=IF({c("hr")}=0,0,{e})'
        need = ','.join(f'{c("p_" + k)}>0' for k in OB_NEED)
        f['ok'] = f'=IF(AND({c("hr")}>0,{need}),1,0)'
        ok = c('ok')
        col_ = lambda k: colx(sh, i, k)
        vc = valid_crit(col_('site'))
        Gp = lambda k, body: f'=IF(OR({ok}=0,{pos(i, k)}=0),0,{body})'
        f['hn'] = f'=IF({ok}=0,0,' + '+'.join(f'COUNTIF({col_("site")},"{x}")' for x in OB_ANCHORS) + ')'
        f['over'] = f'=IF({ok}=0,0,COUNTA(INDEX({qs(sh)}$A${OB_ROWS + 1}:${OB_C1}${OB_ROWS + 1000},0,{pos(i, "site")})))'
        f['rows'] = f'=IF({ok}=0,0,COUNTIFS({vc}))'
        f['n'] = f'=IF({ok}=0,0,IF({pos(i, "n")}>0,SUMIFS({col_("n")},{vc}),{c("rows")}))'
        for k in ('kwh', 'tot', 'fe', 'fs'):
            f[k] = Gp(k, f'SUMIFS({col_(k)},{vc})')
        f['off'] = Gp('stat', f'COUNTIFS({vc},{col_("stat")},"{OFFLINE}")')
        for k in MEAS:
            f[f'm_{k}'] = f'=SUMIF(ob_s_i,{i},ob_s_{k})'
            f[f'u_{k}'] = f'=ROUND({c(k)}-{c("m_" + k)},4)'
        f['has'] = f'=IF(AND({ok}=1,{c("rows")}>0),1,0)'
        f['piles'] = f'=IF({ok}=0,0,IF({pos(i, "piles")}>0,SUMIFS({col_("piles")},{vc}),{c("rows")}))'
        for k in XMEAS[1:]:
            f[k] = Gp(k, f'SUMIFS({col_(k)},{vc})')
        f['tou'] = f'=IF({ok}=0,0,IF(OR({",".join(pos(i, f"k{j}") + ">0" for j in range(1, 5))}),1,0))'
        f['sfmt'] = f'=IF({ok}=0,0,IF({pos(i, "piles")}>0,1,0))'
        f['dup'] = f'=SUMIF(ob_s_i,{i},ob_s_dup)'
        assert set(f) == set(MKEYS), set(MKEYS) ^ set(f)
        for k, v in f.items():
            fmt = (MONTH_CN if k == 'md' else GEN if k == 'sheet' else KWH if (k.endswith('kwh') or k in ('k1', 'k2', 'k3', 'k4')) else
                   HRS if k in ('hrs', 'ghrs') else MONEY if k.split('_')[-1] in ('tot', 'fe', 'fs') else INT)
            helper(ws, rr, MC[k], v, fmt)
    for k in MKEYS:
        onm(f'ob_m_{k}', f"{qs(ws.title)}${MC[k]}${D0}:${MC[k]}${D0 + N_MON - 1}")
    # ---------------------------------------------------------------- ② 站点×月
    ns_rows = N_ST * N_MON
    for k in range(1, N_ST + 1):
        jr = OB0 + k - 1
        keys = [f'{J}${OBc[x]}${jr}' for x in ('sk0', 'sk1', 'sk2')]
        for i in range(1, N_MON + 1):
            sh = sheets[i - 1]
            rr = s_row(k, i)
            c = lambda kk: f'{SC[kk]}{rr}'
            col_ = lambda f_: colx(sh, i, f_)
            okm = f'${MC["has"]}${m_row(i)}'
            site = col_('site')
            gg = c('g')

            def per_name(body):
                """body(name) summed over the station name and its two aliases (empty names add nothing)"""
                return '+'.join(f'IF({x}="",0,{body(x)})' for x in keys)
            f = {'k': k, 'i': i, 'g': f'=IF(AND({okm}=1,{J}${OBc["sok"]}${jr}=1),1,0)'}
            f['rows'] = f'=IF({gg}=0,0,{per_name(lambda x: f"COUNTIFS({site},{x})")})'
            ncol, statcol = col_('n'), col_('stat')
            f['n'] = (f'=IF(OR({gg}=0,{c("rows")}=0),0,IF({pos(i, "n")}>0,{per_name(lambda x: f"SUMIFS({ncol},{site},{x})")},'
                      f'{c("rows")}))')
            for kk in ('kwh', 'tot', 'fe', 'fs'):
                f[kk] = f'=IF(OR({c("rows")}=0,{pos(i, kk)}=0),0,{per_name(lambda x, kk=kk: f"SUMIFS({col_(kk)},{site},{x})")})'
            off_q = f'"{OFFLINE}"'
            f['off'] = (f'=IF(OR({c("rows")}=0,{pos(i, "stat")}=0),0,'
                        f'{per_name(lambda x: f"COUNTIFS({site},{x},{statcol},{off_q})")})')
            disc = f'MAX(0,{c("fe")}+{c("fs")}-{c("tot")})'
            f['rs'] = f'=IF({pos(i, "fs")}=0,0,MAX(0,MIN({c("tot")},ROUND({c("fs")}-{disc},2))))'
            f['re'] = f'=ROUND({c("tot")}-{c("rs")},2)'
            pcol = col_('piles')
            f['piles'] = (f'=IF({c("rows")}=0,0,IF({pos(i, "piles")}>0,{per_name(lambda x: f"SUMIFS({pcol},{site},{x})")},'
                          f'{c("rows")}))')
            for kk in XMEAS[1:]:
                f[kk] = f'=IF(OR({c("rows")}=0,{pos(i, kk)}=0),0,{per_name(lambda x, kk=kk: f"SUMIFS({col_(kk)},{site},{x})")})'
            f['dup'] = f'=IF(AND(${MC["sfmt"]}${m_row(i)}=1,{c("rows")}>1),1,0)'
            f['act'] = f'=IF(OR({c("rows")}>0,ABS({c("tot")})>0.005),1,0)'
            assert set(f) == set(SKEYS), set(SKEYS) ^ set(f)
            for kk, v in f.items():
                helper(ws, rr, SC[kk], v, KWH if kk in ('kwh', 'k1', 'k2', 'k3', 'k4') else HRS if kk in ('hrs', 'ghrs') else
                       MONEY if kk in ('tot', 'fe', 'fs', 'rs', 're') else INT)
    for kk in SKEYS:
        onm(f'ob_s_{kk}', f"{qs(ws.title)}${SC[kk]}${D0}:${SC[kk]}${D0 + ns_rows - 1}")


# ===================================================================== 平台统计（每个月一行，看得到）
ST_SPEC = [('md', '月份'), ('go', '运营明细'), ('piles', '桩数'), ('guns', '枪数'), ('n', '订单数量'), ('kwh', '用电量\n（度）'),
           ('fe', '电费\n（充电费用）'), ('fs', '服务费'), ('tot', '总收入\n（电费＋服务费，\n实收）'), ('disc', '优惠\n（电费＋服务费\n－总收入）'),
           ('k1', '尖段电量'), ('k2', '峰段电量'), ('k3', '平段电量'), ('k4', '谷段电量'), ('kgap', '未分时\n（总电量－\n四段）'),
           ('hrs', '充电总时长\n（小时）'), ('ghrs', '可用枪时\n（小时）'), ('util', '枪口利用率\n（充电总时长\n÷可用枪时）'),
           ('off', '离线\n桩数'), ('ukwh', '对不上站点的\n用电量'), ('utot', '对不上站点的\n总收入'), ('chk', '平台账单\n总收入\n（可填，核对用）'),
           ('dif', '差额\n（总收入－\n平台账单）'), ('tip', '问题提示')]
STc = cols_of(ST_SPEC)


def _stats(ws, months, sheets):
    ws.sheet_properties.tabColor = TAB_GREEN
    C = STc
    last = C['tip']
    title(ws, f'{CO} 充电站 · 平台统计（每个月的运营明细汇总，自动算）', last)
    note(ws, '每张月份表贴好以后，这里自动算那个月：桩数、枪数、订单数量、用电量、电费、服务费、总收入（实收）、优惠、尖峰平谷四段电量和未分时（总电量－四段，'
             '平台给的四段加起来常常跟总电量不一样，照原数，不当成哪一段）、充电总时长、可用枪时、枪口利用率（多个月合计也是充电总时长÷可用枪时），'
             '和对不上站点的用电量、总收入（站点名称在【平台基础资料】② 站点对照里找不到；照样算收入，报表本算公共）。以前一个桩一行的经营列表：桩数＝行数，'
             '离线＝运行状态是离线的。「平台账单总收入」可以照平台的账单填，差额不是 0 就是没贴全或贴重了。点「运营明细」跳到那个月的表。', last, height=72)
    for k, h in ST_SPEC:
        head(ws, 4, C[k], h)
    ws.row_dimensions[4].height = 58
    ws.freeze_panes = 'C5'
    M = lambda k, i: f"{qs(OH)}${MC[k]}${m_row(i)}"
    for i, sh in enumerate(sheets, 1):
        r = OB0 + i - 1
        auto(ws, r, C['md'], f'={M("md", i)}', MONTH_CN)
        cg = ws.cell(r, CI(C['go']), f'去贴 {sh}')
        cg.hyperlink = f"#'{sh}'!A2"
        cg.font = F_LINK
        cg.border = BORDER
        has = M('has', i)
        z = lambda e: f'=IF({has}=0,"",{e})'
        auto(ws, r, C['piles'], z(M('piles', i)), '#,##0')
        auto(ws, r, C['guns'], z(f'IF({M("p_guns", i)}=0,"",{M("guns", i)})'), '#,##0')
        auto(ws, r, C['n'], z(M('n', i)), '#,##0')
        auto(ws, r, C['kwh'], z(M('kwh', i)), KWH)
        for k in ('tot', 'fe', 'fs'):
            auto(ws, r, C[k], z(M(k, i)), MONEY)
        auto(ws, r, C['disc'], z(f'ROUND({M("fe", i)}+{M("fs", i)}-{M("tot", i)},2)'), MONEY)
        tou = M('tou', i)
        for j in range(1, 5):
            auto(ws, r, C[f'k{j}'], z(f'IF({tou}=0,"",{M(f"k{j}", i)})'), KWH)
        ksum = '+'.join(M(f'k{j}', i) for j in range(1, 5))
        auto(ws, r, C['kgap'], z(f'IF({tou}=0,"",ROUND({M("kwh", i)}-({ksum}),4))'), KWH)
        for k in ('hrs', 'ghrs'):
            auto(ws, r, C[k], z(f'IF({M("p_" + k, i)}=0,"",{M(k, i)})'), HRS)
        auto(ws, r, C['util'], z(f'IF(N({M("ghrs", i)})>0,{M("hrs", i)}/{M("ghrs", i)},"")'), '0.00%;[Red]-0.00%;"-"')
        auto(ws, r, C['off'], z(f'IF({M("p_stat", i)}=0,"",{M("off", i)})'), '#,##0')
        auto(ws, r, C['ukwh'], z(f'IF(ABS({M("u_kwh", i)})<0.0005,"",{M("u_kwh", i)})'), KWH)
        auto(ws, r, C['utot'], z(f'IF(ABS({M("u_tot", i)})<0.005,"",{M("u_tot", i)})'), MONEY)
        inp(ws, r, C['chk'], None, MONEY)
        auto(ws, r, C['dif'], f'=IF(OR({has}=0,NOT(ISNUMBER({C["chk"]}{r}))),"",ROUND(N({C["tot"]}{r})-{C["chk"]}{r},2))', MONEY)
        nonempty = f'COUNTA({qs(sh)}$A$2:${OB_C1}$30)>0'
        tips = [
            (f'AND({M("hr", i)}=0,{nonempty})', f'"表头没找到（第 1～{OB_HMAX} 行要有「站点名称」；从 A2 起整张贴）"'),
            (f'AND({M("hr", i)}>0,{M("ok", i)}=0)', '"表头缺栏位（要有站点名称、用电量（总充电电量）、总收入（总费用））"'),
            (f'{M("over", i)}>0', f'"超过 {OB_ROWS} 行，后面的没算"'),
            (f'{M("hn", i)}>1', '"贴了 "&' + M('hn', i) + '&" 次表头（可能贴重了，确认没有重复）"'),
            (f'{M("u_rows", i)}>0', '"有 "&' + M('u_rows', i) + '&" 行的站点名称对不上站点对照（到【平台基础资料】② 加上；照样算收入）"'),
            (f'{M("dup", i)}>0', '"有 "&' + M('dup', i) + '&" 个站点这个月不止一行（新的运营明细一个站点一个月一行，可能贴重了）"'),
            (f'AND(ISNUMBER({C["chk"]}{r}),ABS(N({C["dif"]}{r}))>0.005)', '"注意：跟平台账单的总收入不一样"'),
            (f'AND({has}=1,{M("off", i)}>0)', '"注意：有 "&' + M('off', i) + '&" 个桩离线"'),
            (f'AND({has}=1,{tou}=1,ABS(N({C["kgap"]}{r}))>0.0005)', '"注意：四段电量加起来跟总电量差 "&TEXT(' + C['kgap'] + str(r)
             + ',"#,##0.000")&" 度（照原数，报表算未分时）"'),
        ]
        e = '""'
        for cond, msg in reversed(tips):
            e = f'IF({cond},{msg},{e})'
        auto(ws, r, C['tip'], '=' + e)
    r1 = OB0 + len(sheets) - 1
    cf_bad(ws, f'{C["tip"]}{OB0}:{C["tip"]}{r1}', f'AND(${C["tip"]}{OB0}<>"",LEFT(${C["tip"]}{OB0},2)<>"注意")')
    cf_remind(ws, f'{C["tip"]}{OB0}:{C["tip"]}{r1}', f'LEFT(${C["tip"]}{OB0},2)="注意"')
    rt = r1 + 1
    total(ws, rt, C['md'], '合计')
    total(ws, rt, C['go'], '')
    for k in ('n', 'kwh', 'tot', 'fe', 'fs', 'disc', 'k1', 'k2', 'k3', 'k4', 'kgap', 'hrs', 'ghrs', 'ukwh', 'utot', 'chk', 'dif'):
        total(ws, rt, C[k], f'=SUM({C[k]}{OB0}:{C[k]}{r1})', '#,##0' if k == 'n' else KWH if (k.endswith('kwh') or k[0] == 'k') else
              HRS if k in ('hrs', 'ghrs') else MONEY)
    total(ws, rt, C['util'], f'=IF(N({C["ghrs"]}{rt})>0,{C["hrs"]}{rt}/{C["ghrs"]}{rt},"")', '0.00%;[Red]-0.00%;"-"')
    for k in ('piles', 'guns', 'off'):
        total(ws, rt, C[k], '')
    total(ws, rt, C['tip'], f'=IF(COUNTIF({C["tip"]}{OB0}:{C["tip"]}{r1},"?*")=0,"","有 "&COUNTIF({C["tip"]}{OB0}:{C["tip"]}{r1},"?*")&" 个月有提示")')
    widths(ws, {C['md']: 11, C['go']: 12, C['piles']: 7, C['guns']: 7, C['n']: 10, C['kwh']: 14, C['tot']: 15, C['fe']: 14, C['fs']: 13,
                C['disc']: 13, C['k1']: 12, C['k2']: 12, C['k3']: 13, C['k4']: 13, C['kgap']: 12, C['hrs']: 11, C['ghrs']: 11, C['util']: 11,
                C['off']: 7, C['ukwh']: 13, C['utot']: 13, C['chk']: 14, C['dif']: 12, C['tip']: 62})
    ws.print_title_rows = '4:4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 订单说明
def _guide(ws, months, sheets):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 充电站 · 平台导出订单（订单本）说明', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for h_, body in guide114.ORDER_GUIDE:
        section(ws, x, h_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    section(ws, x, '五、每个月的表')
    x += 1
    c_ = ws.cell(x, 2, f'表名＝年-月，从 {sheets[0]} 到 {sheets[-1]}（{len(sheets)} 个月）。在【平台统计】每个月那一行点「去贴 年-月」就跳到那张表。')
    c_.alignment, c_.font = A_TOPWRAP, F_PLAIN
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
