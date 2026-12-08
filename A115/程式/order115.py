"""A115-1_平台充电订单.xlsx（订单本）：订单说明、平台基础资料（① 设置 ② 客户绑定 ③ 充电枪）、平台统计（每个月一行）、
开账月起 N_MON 张月份表（平台「充电订单」导出的整张贴在 A2 起）、订单汇总（隐藏）。这一本没有外部链接，报表本用链接 [2] 读它的订单汇总。

月份表里没有公式（贴的就是平台导出的原样）；订单汇总按每张月份表的表头找栏位（OB_FIELDS 的候选名称，前面的优先），用
SUMIFS(INDEX(那张表!A1:BZ20000,0,第几栏), …) 加总，只算订单状态＝完成的：
  ① 月表（每个月一行）：表头在第几行、每个栏位在第几栏、几次表头、超过行数；订单数、电量（含尖峰平谷深谷）、订单金额、优惠、电费、服务费、
     授信、微信分开，微信的充电账单实收、手续费（每天的实收×费率四舍五入到分，再加起来）；不是这个月的订单数；没绑定的授信、其他支付方式、
     没登记的充电枪。
  ② 日表（每天一行）：微信实收、笔数、手续费（微信对账用）。
  ③ 客户×月（客户绑定每一行＋「散客（没有集团名称）」× 每个月）：授信、微信的订单数、金额、电量、服务费；有订单的编进 ⑤ 客户长表。
  ④ 充电枪×月（充电枪表每一行 × 每个月）：订单数、电量、金额、服务费、充电时长；有订单的编进 ⑥ 充电枪长表。
报表本读 ① ② ⑤ ⑥ 和绑定、充电枪两张表（都是一格一格的直接参照）。"""
import datetime as _dt
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from common import *
from layout115 import *
from calc115 import esc, tr, check_name, rate_of

D0 = 6                                   # 订单汇总：表头第 5 行，资料从第 6 行
MONTH_CN = 'yyyy"年"m"月"'
DATE_CN = 'yyyy"年"m"月"d"日"'
KWH = '#,##0.00;[Red]-#,##0.00;"-"'
GEN = 'General'
FILL_CALC = fill('FFE2EFDA')
ONAMES = {}                              # defined names of the order book


def onm(name, ref):
    assert ONAMES.get(name, ref) == ref, (name, ONAMES[name], ref)
    check_name(name)
    ONAMES.setdefault(name, ref)
    return name


def qs(sheet):
    return f"'{sheet}'!"


# ---------------------------------------------------------------- 订单汇总的栏位
MKEYS = (['i', 'md', 'me', 'sheet'] + [f'h{r}' for r in range(1, OB_HMAX + 1)] + ['hr'] + [f'p_{k}' for k in OBF]
         + ['ok', 'hn', 'over', 'nall', 'nsx', 'nwx', 'inm', 'other',
            'amt', 'disc', 'fe', 'fs', 'kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'mins',
            'amt_sx', 'disc_sx', 'fe_sx', 'fs_sx', 'kwh_sx', 'amt_wx', 'disc_wx', 'fe_wx', 'fs_wx', 'kwh_wx', 'paid_wx', 'fee',
            'b_n', 'b_amt', 'b_disc', 'b_fe', 'b_fs', 'b_kwh', 'ub_n', 'ub_amt', 'ub_disc', 'ub_fe', 'ub_fs', 'ub_kwh',
            'g_n', 'g_kwh', 'g_amt', 'ug_n', 'ug_kwh', 'ug_amt', 'oth_n', 'oth_amt', 'has'])
MC = cols_of([(k, k) for k in MKEYS])
DKEYS = ['d', 'i', 'g', 'wx', 'nwx', 'fee']
DC = cols_of([(k, k) for k in DKEYS], start=len(MKEYS) + 3)
# 客户×月：b（绑定第几行，N_BIND+1＝散客），i（第几个月）
BMEAS = ['n_sx', 'amt_sx', 'disc_sx', 'fe_sx', 'fs_sx', 'kwh_sx', 'n_wx', 'amt_wx', 'disc_wx', 'fs_wx', 'kwh_wx', 'paid_wx']
BKEYS = ['b', 'i', 'g'] + BMEAS + ['act', 'cum']
BC = cols_of([(k, k) for k in BKEYS], start=len(MKEYS) + len(DKEYS) + 5)
GMEAS = ['n', 'kwh', 'amt', 'fs', 'mins']
GKEYS = ['gi', 'i', 'g'] + GMEAS + ['act', 'cum']
GC = cols_of([(k, k) for k in GKEYS], start=len(MKEYS) + len(DKEYS) + len(BKEYS) + 7)
CLKEYS = ['k', 'x', 'b', 'i', 'md', 'name'] + BMEAS
CLC = cols_of([(k, k) for k in CLKEYS], start=len(MKEYS) + len(DKEYS) + len(BKEYS) + len(GKEYS) + 9)
GLKEYS = ['k', 'x', 'gi', 'i', 'md', 'no'] + GMEAS
GLC = cols_of([(k, k) for k in GLKEYS], start=len(MKEYS) + len(DKEYS) + len(BKEYS) + len(GKEYS) + len(CLKEYS) + 11)
N_B = N_BIND + 1                         # 客户绑定的行 + 散客
N_G = N_GUN                              # 充电枪表的行（没登记的枪在 ① 月表）


def n_days(start=OB_START):
    y, m = start
    yy, mm = divmod(m - 1 + N_MON, 12)
    return (_dt.date(y + yy, mm + 1, 1) - _dt.date(y, m, 1)).days


def m_row(i):
    return D0 + i - 1


def b_row(b, i):
    return D0 + (b - 1) * N_MON + i - 1


def g_row(g, i):
    return D0 + (g - 1) * N_MON + i - 1


def RNG(sheet):
    return f"{qs(sheet)}$A$1:${OB_C1}${OB_ROWS}"


def colx(sheet, i, field):
    """the whole column of `field` in month sheet `sheet` (row i of ① has where it is)"""
    return f"INDEX({RNG(sheet)},0,${MC['p_' + field]}${m_row(i)})"


def pos(i, field):
    return f"${MC['p_' + field]}${m_row(i)}"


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
    c.value = (f'{y}年{m}月的平台充电订单：充电平台「充电订单」按结算时间导出这个月的，整张（含表头）贴在 A2 起；重贴先把第 2 行以下清空。'
               f'栏位顺序变了、多了栏都没关系（按表头认）。这张表最多 {OB_ROWS} 行。')
    c.font = F_WARN
    ws.row_dimensions[1].height = 18
    ws.freeze_panes = 'A3'
    for col_ in range(1, CI(OB_C1) + 1):
        ws.column_dimensions[CL(col_)].width = 13
    ws.column_dimensions['B'].width = 34


# ===================================================================== 平台基础资料（① 设置 ② 客户绑定 ③ 充电枪）
def _settings_and_lists(ws, start):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 绿意达鑫充电站 · 平台基础资料（订单本）', OBc['gtip'])
    note(ws, '① 设置：起始月份跟录入本的开账月份一样（建档时定的，要改得重新产生订单本）；微信手续费率按公户到账算（每笔 0.54%），'
             '微信的钱记到的往来单位要在录入本【往来单位】有。② 客户绑定：平台订单的「集团名称」→ 银行收款单位（录入本【往来单位】的名称），对账以银行收款单位为准；'
             '几个集团名称可以绑定同一个单位（例如渌沣3、陕西渌沣运输2 都绑定 陕西渌沣运输有限公司）。新的集团名称出现了，【平台统计】会提醒「有授信订单没绑定」，'
             '在这里加一行。没有集团名称的订单算「散客」。③ 充电枪：枪编号照订单的「充电枪编号」，桩号、类型、功率（报表本算利用率用）。',
         OBc['gtip'], height=78)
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
        elif k == 'rate':
            inp(ws, row, 'B', OSET_DEFAULTS['rate'], '0.00%')
        else:
            inp(ws, row, 'B', OSET_DEFAULTS.get(k))
    onm('ob_start', f"{qs(ws.title)}$B${OSET['start']}")
    onm('ob_rate', f"{qs(ws.title)}$B${OSET['rate']}")
    onm('ob_wxunit', f"{qs(ws.title)}$B${OSET['wxunit']}")
    helper(ws, 3, 'B', f'=IF(TRIM(B{OSET["rate"]}&"")="",{OSET_DEFAULTS["rate"]},{rate_of("B" + str(OSET["rate"]))})', '0.0000%')
    onm('ob_rate_u', f"{qs(ws.title)}$B$3")
    widths(ws, {'A': 34, 'B': 24, 'C': 3})
    # ② 客户绑定
    C = OBc
    section(ws, 3, '② 客户绑定（平台集团名称 → 银行收款单位）', C['bname'])
    heads_ = [('bname', '平台集团名称★\n（订单的「集团名称」）'), ('bunit', '往来单位★\n（银行收款单位，\n录入本【往来单位】的名称）'),
              ('bnote', '备注'), ('bsx', '累计授信\n订单金额'), ('bwx', '累计微信\n订单金额'), ('btip', '提示')]
    for k, t_ in heads_:
        head(ws, 4, C[k], t_)
    for k in ('bkey', 'bfirst', 'bok'):
        head(ws, 4, C[k], k, helper=True)
    for r in range(OB0, OB_B1 + 1):
        b = r - OB0 + 1
        c = lambda k: f'{C[k]}{r}'
        inp(ws, r, C['bname'])
        inp(ws, r, C['bunit'])
        inp(ws, r, C['bnote'])
        nm_ = tr(c('bname'))
        helper(ws, r, C['bkey'], f'=IF({nm_}="","",{esc(nm_)})', GEN)
        helper(ws, r, C['bfirst'], (f'=IF({nm_}="",0,IF(COUNTIF(${C["bname"]}${OB0}:{C["bname"]}{r},{esc(nm_)})=1,1,0))'), INT)
        helper(ws, r, C['bok'], f'=IF(AND({c("bfirst")}=1,{tr(c("bunit"))}<>""),1,0)', INT)
        auto(ws, r, C['bsx'], f'=IF({c("bfirst")}=0,"",SUMIF(ob_b_b,{b},ob_b_amt_sx)-SUMIF(ob_b_b,{b},ob_b_disc_sx))', MONEY)
        auto(ws, r, C['bwx'], f'=IF({c("bfirst")}=0,"",SUMIF(ob_b_b,{b},ob_b_paid_wx))', MONEY)
        tip = (f'=IF(AND({nm_}="",{tr(c("bunit"))}=""),"",IF({nm_}="","没填平台集团名称",'
               f'IF({c("bfirst")}=0,"集团名称重复（只认上面那一行）",IF({tr(c("bunit"))}="","没填往来单位（这个集团的授信订单记到待查）",'
               f'IF(OR(ISNUMBER(FIND("*",{nm_})),ISNUMBER(FIND("?",{nm_}))),"注意：名称里有 * 或 ?（照样按名称对）","")))))')
        auto(ws, r, C['btip'], tip)
    cf_bad(ws, f'{C["btip"]}{OB0}:{C["btip"]}{OB_B1}', f'AND(${C["btip"]}{OB0}<>"",LEFT(${C["btip"]}{OB0},2)<>"注意")')
    cf_remind(ws, f'{C["btip"]}{OB0}:{C["btip"]}{OB_B1}', f'LEFT(${C["btip"]}{OB0},2)="注意"')
    onm('ob_bname', f"{qs(ws.title)}${C['bname']}${OB0}:${C['bname']}${OB_B1}")
    onm('ob_bunit', f"{qs(ws.title)}${C['bunit']}${OB0}:${C['bunit']}${OB_B1}")
    onm('ob_bkey', f"{qs(ws.title)}${C['bkey']}${OB0}:${C['bkey']}${OB_B1}")
    onm('ob_bfirst', f"{qs(ws.title)}${C['bfirst']}${OB0}:${C['bfirst']}${OB_B1}")
    onm('ob_bok', f"{qs(ws.title)}${C['bok']}${OB0}:${C['bok']}${OB_B1}")
    # ③ 充电枪
    section(ws, 3, '③ 充电枪', C['gno'])
    gheads = [('gno', '充电枪编号★\n（订单的\n「充电枪编号」）'), ('gname', '桩号／名称\n（例如 1号桩A枪）'), ('gtype', '类型\n（超充／快充）'),
              ('gkw', '功率\n（千瓦）'), ('gnote', '备注'), ('gkwh', '累计电量\n（度）'), ('gtip', '提示')]
    for k, t_ in gheads:
        head(ws, 4, C[k], t_)
    for k in ('gkey', 'gfirst', 'gok'):
        head(ws, 4, C[k], k, helper=True)
    for r in range(OB0, OB_G1 + 1):
        gi = r - OB0 + 1
        c = lambda k: f'{C[k]}{r}'
        inp(ws, r, C['gno'], None, '@')
        inp(ws, r, C['gname'])
        inp(ws, r, C['gtype'])
        inp(ws, r, C['gkw'], None, '#,##0')
        inp(ws, r, C['gnote'])
        no = tr(c('gno'))
        helper(ws, r, C['gkey'], f'=IF({no}="","",{no})', GEN)
        helper(ws, r, C['gfirst'], f'=IF({no}="",0,IF(SUMPRODUCT(--(${C["gkey"]}${OB0}:{C["gkey"]}{r}={no}))=1,1,0))', INT)   # 按文字比（编号像数字）
        helper(ws, r, C['gok'], f'={c("gfirst")}', INT)
        auto(ws, r, C['gkwh'], f'=IF({c("gfirst")}=0,"",SUMIF(ob_g_gi,{gi},ob_g_kwh))', KWH)
        tip = (f'=IF({no}="",IF(OR({tr(c("gname"))}<>"",{tr(c("gtype"))}<>""),"没填充电枪编号",""),IF({c("gfirst")}=0,"充电枪编号重复（只认上面那一行）",'
               f'IF(AND({tr(c("gtype"))}<>"",' + '+'.join(f'({tr(c("gtype"))}="{x}")' for x in GUN_TYPES) + '=0),"注意：类型不是超充、快充、慢充",'
               f'IF(AND({tr(c("gkw"))}<>"",NOT(ISNUMBER({c("gkw")}))),"功率要填数字",""))))')
        auto(ws, r, C['gtip'], tip)
    cf_bad(ws, f'{C["gtip"]}{OB0}:{C["gtip"]}{OB_G1}', f'AND(${C["gtip"]}{OB0}<>"",LEFT(${C["gtip"]}{OB0},2)<>"注意")')
    cf_remind(ws, f'{C["gtip"]}{OB0}:{C["gtip"]}{OB_G1}', f'LEFT(${C["gtip"]}{OB0},2)="注意"')
    dv_list(ws, ','.join(GUN_TYPES), f'{C["gtype"]}{OB0}:{C["gtype"]}{OB_G1}')
    for k in ('gno', 'gname', 'gtype', 'gkw', 'gkey', 'gok'):
        onm(f'ob_g{k[1:] if k.startswith("g") else k}', f"{qs(ws.title)}${C[k]}${OB0}:${C[k]}${OB_G1}")
    widths(ws, {C['bname']: 26, C['bunit']: 30, C['bnote']: 36, C['bsx']: 14, C['bwx']: 14, C['btip']: 30, C['gno']: 22, C['gname']: 14,
                C['gtype']: 9, C['gkw']: 9, C['gnote']: 22, C['gkwh']: 13, C['gtip']: 30, 'M': 3})
    for k in ('bkey', 'bfirst', 'bok', 'gkey', 'gfirst', 'gok'):
        ws.column_dimensions[C[k]].hidden = True
    ws.freeze_panes = 'A5'
    ws.row_dimensions[4].height = 58


# ===================================================================== 订单汇总（隐藏）
def _hz(ws, months, sheets, start):
    ws['A1'] = ('订单汇总（隐藏）：① 每个月一行（表头、栏位、订单数、电量、金额…） ② 每天一行（微信） ③ 客户×月 ④ 充电枪×月 '
                '⑤ 客户长表 ⑥ 充电枪长表（③ ④ 有订单的编进来，报表本读）')
    for keys, cmap in ((MKEYS, MC), (DKEYS, DC), (BKEYS, BC), (GKEYS, GC), (CLKEYS, CLC), (GLKEYS, GLC)):
        for k in keys:
            head(ws, 5, cmap[k], k, helper=True)
    rate = 'ob_rate_u'
    # ---------------------------------------------------------------- ① 月表
    for i, ((y, m), sh) in enumerate(zip(months, sheets), 1):
        rr = m_row(i)
        c = lambda k: f'{MC[k]}{rr}'
        md = _dt.datetime(y, m, 1)
        f = {'i': i, 'md': md, 'me': f'=EOMONTH({c("md")},0)', 'sheet': sh}
        for r in range(1, OB_HMAX + 1):
            f[f'h{r}'] = f'=COUNTIF({qs(sh)}$A${r}:${OB_C1}${r},"{OB_ANCHOR}")'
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
        st = f'{col_("st")},"{ST_DONE}"'
        sx = f'{col_("pay")},"{PAY_SX}"'
        wx = f'{col_("pay")},"{PAY_WX}"'
        G = lambda body: f'=IF({ok}=0,0,{body})'
        Gp = lambda k, body: f'=IF(OR({ok}=0,{pos(i, k)}=0),0,{body})'
        f['hn'] = f'=IF({ok}=0,0,COUNTIF({col_("ono")},"{OB_ANCHOR}"))'
        f['over'] = f'=IF({ok}=0,0,COUNTA(INDEX({qs(sh)}$A${OB_ROWS + 1}:${OB_C1}${OB_ROWS + 3000},0,{pos(i, "ono")})))'
        f['nall'] = G(f'COUNTIFS({st})')
        f['nsx'] = G(f'COUNTIFS({st},{sx})')
        f['nwx'] = G(f'COUNTIFS({st},{wx})')
        txt = f'"{y}-{m:02d}*"'
        # 文字的结算时间按「年-月*」，真的日期时间按数字范围；「>=!」只对得上文字格（LibreOffice 会拿日期格式化后的字串去比通配符，不加会算两次）
        f['inm'] = G(f'COUNTIFS({st},{col_("tm")},{txt},{col_("tm")},">=!")+COUNTIFS({st},{col_("tm")},">="&{c("md")},{col_("tm")},"<"&({c("me")}+1))')
        f['other'] = f'={c("nall")}-{c("inm")}'
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'mins'):
            f[k] = Gp(k, f'SUMIFS({col_(k)},{st})')
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh'):
            f[f'{k}_sx'] = Gp(k, f'SUMIFS({col_(k)},{st},{sx})')
            f[f'{k}_wx'] = Gp(k, f'SUMIFS({col_(k)},{st},{wx})')
        f['paid_wx'] = Gp('paid', f'SUMIFS({col_("paid")},{st},{wx})')
        f['fee'] = f'=SUMIF(ob_d_i,{i},ob_d_fee)'
        # 绑定了的（客户×月加起来）、没绑定的授信
        for k, src in (('n', 'n_sx'), ('amt', 'amt_sx'), ('disc', 'disc_sx'), ('fe', 'fe_sx'), ('fs', 'fs_sx'), ('kwh', 'kwh_sx')):
            f[f'b_{k}'] = f'=SUMIFS(ob_b_{src},ob_b_i,{i},ob_b_b,"<="&{N_BIND})'
        f['ub_n'] = f'={c("nsx")}-{c("b_n")}'
        for k in ('amt', 'disc', 'fe', 'fs', 'kwh'):
            f[f'ub_{k}'] = f'=ROUND({c(k + "_sx")}-{c("b_" + k)},4)'
        for k, src in (('n', 'n'), ('kwh', 'kwh'), ('amt', 'amt')):
            f[f'g_{k}'] = f'=SUMIF(ob_g_i,{i},ob_g_{src})'
        f['ug_n'] = f'={c("nall")}-{c("g_n")}'
        f['ug_kwh'] = f'=ROUND({c("kwh")}-{c("g_kwh")},4)'
        f['ug_amt'] = f'=ROUND({c("amt")}-{c("g_amt")},2)'
        f['oth_n'] = f'={c("nall")}-{c("nsx")}-{c("nwx")}'
        f['oth_amt'] = f'=ROUND({c("amt")}-{c("amt_sx")}-{c("amt_wx")},2)'
        f['has'] = f'=IF(AND({ok}=1,{c("nall")}>0),1,0)'
        assert set(f) == set(MKEYS), set(MKEYS) ^ set(f)
        for k, v in f.items():
            fmt = (MONTH_CN if k in ('md',) else DATE if k == 'me' else GEN if k == 'sheet' else
                   KWH if k in ('kwh', 'kj', 'kp', 'kf', 'kv', 'kd', 'kwh_sx', 'kwh_wx', 'b_kwh', 'ub_kwh', 'g_kwh', 'ug_kwh') else
                   INT if k in ('i', 'hr', 'ok', 'hn', 'over', 'nall', 'nsx', 'nwx', 'inm', 'other', 'b_n', 'ub_n', 'g_n', 'ug_n', 'oth_n', 'has')
                   or k.startswith('h') or k.startswith('p_') else MONEY)
            helper(ws, rr, MC[k], v, fmt)
    for k in MKEYS:
        onm(f'ob_m_{k}', f"{qs(ws.title)}${MC[k]}${D0}:${MC[k]}${D0 + N_MON - 1}")
    # ---------------------------------------------------------------- ② 日表
    nd = n_days(start)
    d0 = _dt.date(*start, 1)
    for k in range(nd):
        d = d0 + _dt.timedelta(days=k)
        i = (d.year - start[0]) * 12 + d.month - start[1] + 1
        sh = sheets[i - 1]
        rr = D0 + k
        c = lambda kk: f'{DC[kk]}{rr}'
        okm = f'${MC["has"]}${m_row(i)}'
        col_ = lambda f_: colx(sh, i, f_)
        st = f'{col_("st")},"{ST_DONE}",{col_("pay")},"{PAY_WX}"'
        helper(ws, rr, DC['d'], _dt.datetime(d.year, d.month, d.day), DATE)
        helper(ws, rr, DC['i'], i, INT)
        helper(ws, rr, DC['g'], f'=IF(AND({okm}=1,{pos(i, "paid")}>0),1,0)', INT)
        tday = f'"{d.isoformat()}*"'
        helper(ws, rr, DC['wx'], (f'=IF({c("g")}=0,0,SUMIFS({col_("paid")},{st},{col_("tm")},{tday},{col_("tm")},">=!")'
                                  f'+SUMIFS({col_("paid")},{st},{col_("tm")},">="&{c("d")},{col_("tm")},"<"&({c("d")}+1)))'), MONEY)
        helper(ws, rr, DC['nwx'], (f'=IF({c("g")}=0,0,COUNTIFS({st},{col_("tm")},{tday},{col_("tm")},">=!")'
                                   f'+COUNTIFS({st},{col_("tm")},">="&{c("d")},{col_("tm")},"<"&({c("d")}+1)))'), INT)
        helper(ws, rr, DC['fee'], f'=ROUND({c("wx")}*{rate},2)', MONEY)
    for k in DKEYS:
        onm(f'ob_d_{k}', f"{qs(ws.title)}${DC[k]}${D0}:${DC[k]}${D0 + nd - 1}")
    # ---------------------------------------------------------------- ③ 客户×月
    J = qs(OJ)
    nb_rows = N_B * N_MON
    for b in range(1, N_B + 1):
        jr = OB0 + b - 1
        for i in range(1, N_MON + 1):
            sh = sheets[i - 1]
            rr = b_row(b, i)
            c = lambda kk: f'{BC[kk]}{rr}'
            col_ = lambda f_: colx(sh, i, f_)
            okm = f'${MC["has"]}${m_row(i)}'
            if b <= N_BIND:
                gate = f'AND({okm}=1,{J}${OBc["bfirst"]}${jr}=1,{pos(i, "grp")}>0)'
                gcrit = f'{col_("grp")},{J}${OBc["bkey"]}${jr}'
            else:                                  # 散客：没有集团名称（没有集团名称那一栏＝全部算散客）
                gate = f'{okm}=1'
                gcrit = None
            st = f'{col_("st")},"{ST_DONE}"'

            def cnt(pay):
                if gcrit:
                    return f'COUNTIFS({st},{col_("pay")},"{pay}",{gcrit})'
                return (f'IF({pos(i, "grp")}=0,COUNTIFS({st},{col_("pay")},"{pay}"),'
                        f'COUNTIFS({st},{col_("pay")},"{pay}",{col_("grp")},""))')

            def sm(k, pay):
                if gcrit:
                    body = f'SUMIFS({col_(k)},{st},{col_("pay")},"{pay}",{gcrit})'
                else:
                    body = (f'IF({pos(i, "grp")}=0,SUMIFS({col_(k)},{st},{col_("pay")},"{pay}"),'
                            f'SUMIFS({col_(k)},{st},{col_("pay")},"{pay}",{col_("grp")},""))')
                return f'IF({pos(i, k)}=0,0,{body})'
            f = {'b': b, 'i': i, 'g': f'=IF({gate},1,0)'}
            gg = c('g')
            f['n_sx'] = f'=IF({gg}=0,0,{cnt(PAY_SX)})'
            f['n_wx'] = f'=IF({gg}=0,0,{cnt(PAY_WX)})'
            for k, src, pay in (('amt_sx', 'amt', PAY_SX), ('disc_sx', 'disc', PAY_SX), ('fe_sx', 'fe', PAY_SX), ('fs_sx', 'fs', PAY_SX),
                                ('kwh_sx', 'kwh', PAY_SX), ('amt_wx', 'amt', PAY_WX), ('disc_wx', 'disc', PAY_WX), ('fs_wx', 'fs', PAY_WX),
                                ('kwh_wx', 'kwh', PAY_WX), ('paid_wx', 'paid', PAY_WX)):
                nn = 'n_sx' if pay == PAY_SX else 'n_wx'
                f[k] = f'=IF({c(nn)}=0,0,{sm(src, pay)})'
            f['act'] = f'=IF({c("n_sx")}+{c("n_wx")}>0,1,0)'
            f['cum'] = f'={c("act")}' if rr == D0 else f'={BC["cum"]}{rr - 1}+{c("act")}'
            for k, v in f.items():
                helper(ws, rr, BC[k], v, KWH if k.startswith('kwh') else INT if k in ('b', 'i', 'g', 'n_sx', 'n_wx', 'act', 'cum') else MONEY)
    for k in BKEYS:
        onm(f'ob_b_{k}', f"{qs(ws.title)}${BC[k]}${D0}:${BC[k]}${D0 + nb_rows - 1}")
    # ---------------------------------------------------------------- ④ 充电枪×月
    ng_rows = N_G * N_MON
    for gi in range(1, N_G + 1):
        jr = OB0 + gi - 1
        for i in range(1, N_MON + 1):
            sh = sheets[i - 1]
            rr = g_row(gi, i)
            c = lambda kk: f'{GC[kk]}{rr}'
            col_ = lambda f_: colx(sh, i, f_)
            okm = f'${MC["has"]}${m_row(i)}'
            # 枪编号是 18 位数字的文字：Excel、WPS 的 COUNTIFS 把像数字的文字当数字比（只看前 15 位，24 把枪都一样）。
            # 「编号*」再排除「编号?*」＝按文字一模一样比
            gk = f'{J}${OBc["gkey"]}${jr}'
            gcrit = f'{col_("st")},"{ST_DONE}",{col_("gun")},{gk}&"*",{col_("gun")},"<>"&{gk}&"?*"'
            f = {'gi': gi, 'i': i, 'g': f'=IF(AND({okm}=1,{J}${OBc["gfirst"]}${jr}=1,{pos(i, "gun")}>0),1,0)'}
            gg = c('g')
            f['n'] = f'=IF({gg}=0,0,COUNTIFS({gcrit}))'
            for k in ('kwh', 'amt', 'fs', 'mins'):
                f[k] = f'=IF(OR({c("n")}=0,{pos(i, k)}=0),0,SUMIFS({col_(k)},{gcrit}))'
            f['act'] = f'=IF({c("n")}>0,1,0)'
            f['cum'] = f'={c("act")}' if rr == D0 else f'={GC["cum"]}{rr - 1}+{c("act")}'
            for k, v in f.items():
                helper(ws, rr, GC[k], v, KWH if k == 'kwh' else INT if k in ('gi', 'i', 'g', 'n', 'act', 'cum', 'mins') else MONEY)
    for k in GKEYS:
        onm(f'ob_g_{k}', f"{qs(ws.title)}${GC[k]}${D0}:${GC[k]}${D0 + ng_rows - 1}")
    # ---------------------------------------------------------------- ⑤ 客户长表
    for k_ in range(1, N_CL + 1):
        rr = D0 + k_ - 1
        c = lambda kk: f'{CLC[kk]}{rr}'
        x = c('x')
        f = {'k': k_, 'x': f'=IF({k_}>ob_cl_need,0,IFERROR(MATCH({k_}-0.5,ob_b_cum,1),0)+1)',          # 累计个数是递增的：二分查找
             'b': f'=IF({x}=0,0,INDEX(ob_b_b,{x}))', 'i': f'=IF({x}=0,0,INDEX(ob_b_i,{x}))',
             'md': f'=IF({x}=0,"",INDEX(ob_m_md,{c("i")}))',
             'name': f'=IF({x}=0,"",IF({c("b")}>{N_BIND},"散客（没有集团名称）",INDEX(ob_bname,{c("b")})&""))'}
        for k in BMEAS:
            f[k] = f'=IF({x}=0,0,INDEX(ob_b_{k},{x}))'
        for k, v in f.items():
            helper(ws, rr, CLC[k], v, MONTH_CN if k == 'md' else GEN if k == 'name' else KWH if k.startswith('kwh') else
                   INT if k in ('k', 'x', 'b', 'i', 'n_sx', 'n_wx') else MONEY)
    for k in CLKEYS:
        onm(f'ob_cl_{k}', f"{qs(ws.title)}${CLC[k]}${D0}:${CLC[k]}${D0 + N_CL - 1}")
    helper(ws, 3, CLC['k'], f'=MAX(ob_b_cum)', INT)               # 客户长表要几行（超过 N_CL 有提示）
    onm('ob_cl_need', f"{qs(ws.title)}${CLC['k']}$3")
    # ---------------------------------------------------------------- ⑥ 充电枪长表
    for k_ in range(1, N_GL + 1):
        rr = D0 + k_ - 1
        c = lambda kk: f'{GLC[kk]}{rr}'
        x = c('x')
        f = {'k': k_, 'x': f'=IF({k_}>ob_gl_need,0,IFERROR(MATCH({k_}-0.5,ob_g_cum,1),0)+1)',
             'gi': f'=IF({x}=0,0,INDEX(ob_g_gi,{x}))', 'i': f'=IF({x}=0,0,INDEX(ob_g_i,{x}))',
             'md': f'=IF({x}=0,"",INDEX(ob_m_md,{c("i")}))',
             'no': f'=IF({x}=0,"",INDEX(ob_gno,{c("gi")})&"")'}
        for k in GMEAS:
            f[k] = f'=IF({x}=0,0,INDEX(ob_g_{k},{x}))'
        for k, v in f.items():
            helper(ws, rr, GLC[k], v, MONTH_CN if k == 'md' else GEN if k == 'no' else KWH if k == 'kwh' else
                   INT if k in ('k', 'x', 'gi', 'i', 'n', 'mins') else MONEY)
    for k in GLKEYS:
        onm(f'ob_gl_{k}', f"{qs(ws.title)}${GLC[k]}${D0}:${GLC[k]}${D0 + N_GL - 1}")
    helper(ws, 3, GLC['k'], f'=MAX(ob_g_cum)', INT)
    onm('ob_gl_need', f"{qs(ws.title)}${GLC['k']}$3")


# ===================================================================== 平台统计（每个月一行，看得到）
ST_SPEC = [('md', '月份'), ('go', '订单表'), ('n', '订单数\n（完成）'), ('kj', '尖峰电量\n（度）'), ('kp', '峰电量'), ('kf', '平电量'),
           ('kv', '谷电量'), ('kd', '深谷电量'), ('kwh', '充电量合计\n（度）'), ('fe', '充电电费\n（原价）'), ('fs', '充电服务费\n（原价）'),
           ('disc', '优惠'), ('amt', '订单金额\n（扣优惠）'), ('sx', '其中授信\n（客户预存）'), ('wx', '其中微信\n（散客现收）'),
           ('paid', '微信\n充电账单实收'), ('fee', '微信手续费\n（按费率）'), ('net', '微信应到账\n（实收－手续费）'),
           ('chk', '平台对账单\n订单金额\n（可填，核对用）'), ('dif', '差额\n（订单－对账单）'), ('ub', '没绑定的\n授信金额'), ('tip', '问题提示')]
STc = cols_of(ST_SPEC)


def _stats(ws, months, sheets):
    ws.sheet_properties.tabColor = TAB_GREEN
    C = STc
    last = C['tip']
    title(ws, f'{CO} 绿意达鑫充电站 · 平台统计（每个月的订单汇总，自动算）', last)
    note(ws, '每张月份表贴好以后，这里自动算那个月：订单数（只算订单状态＝完成）、分时电量（尖峰、峰、平、谷、深谷）、电费、服务费、优惠，'
             '授信（客户预存的钱）、微信（散客现收，次日扣手续费到公户）。「平台对账单订单金额」可以照平台对账单填，差额不是 0 就是订单没贴全或贴重了。'
             '问题提示：表头没找到、有不是这个月的订单（贴错表了）、贴了两次表头、超过行数、授信订单的集团没绑定（到【平台基础资料】绑定）、'
             '有别的支付方式、充电枪没登记。点「订单表」跳到那个月的表。', last, height=66)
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
        auto(ws, r, C['n'], z(M('nall', i)), '#,##0')
        for k in ('kj', 'kp', 'kf', 'kv', 'kd', 'kwh'):
            auto(ws, r, C[k], z(M(k, i)), KWH)
        for k in ('fe', 'fs', 'disc'):
            auto(ws, r, C[k], z(M(k, i)), MONEY)
        auto(ws, r, C['amt'], z(f'ROUND({M("amt", i)}-{M("disc", i)},2)'), MONEY)
        auto(ws, r, C['sx'], z(f'ROUND({M("amt_sx", i)}-{M("disc_sx", i)},2)'), MONEY)
        auto(ws, r, C['wx'], z(f'ROUND({M("amt_wx", i)}-{M("disc_wx", i)},2)'), MONEY)
        auto(ws, r, C['paid'], z(M('paid_wx', i)), MONEY)
        auto(ws, r, C['fee'], z(M('fee', i)), MONEY)
        auto(ws, r, C['net'], z(f'ROUND({M("paid_wx", i)}-{M("fee", i)},2)'), MONEY)
        inp(ws, r, C['chk'], None, MONEY)
        auto(ws, r, C['dif'], f'=IF(OR({has}=0,NOT(ISNUMBER({C["chk"]}{r}))),"",ROUND({C["amt"]}{r}-{C["chk"]}{r},2))', MONEY)
        auto(ws, r, C['ub'], z(f'IF(ABS({M("ub_amt", i)}-{M("ub_disc", i)})<0.005,"",ROUND({M("ub_amt", i)}-{M("ub_disc", i)},2))'), MONEY)
        nonempty = f'COUNTA({qs(sh)}$A$2:${OB_C1}$30)>0'
        tips = [
            (f'AND({M("hr", i)}=0,{nonempty})', f'"表头没找到（第 1～{OB_HMAX} 行要有「{OB_ANCHOR}」；从 A2 起整张贴）"'),
            (f'AND({M("hr", i)}>0,{M("ok", i)}=0)', '"表头缺栏位（要有订单号、支付方式、结算时间、订单状态、订单金额、电量）"'),
            (f'{M("over", i)}>0', f'"超过 {OB_ROWS} 行，后面的没算"'),
            (f'{M("hn", i)}>1', '"贴了 "&' + M('hn', i) + '&" 次表头（可能贴重了，确认订单没有重复）"'),
            (f'{M("other", i)}>0', '"有 "&' + M('other', i) + '&" 笔订单的结算时间不是这个月（贴错表了？）"'),
            (f'{M("ub_n", i)}>0', '"有 "&' + M('ub_n', i) + '&" 笔授信订单的集团没绑定往来单位（到【平台基础资料】②）"'),
            (f'{M("oth_n", i)}>0', '"注意：有 "&' + M('oth_n', i) + '&" 笔不是授信、微信的支付方式（记到待查）"'),
            (f'AND({M("has", i)}=1,{M("ug_n", i)}>0)', '"注意：有 "&' + M('ug_n', i) + '&" 笔订单的充电枪没登记（【平台基础资料】③）"'),
            (f'AND(ISNUMBER({C["chk"]}{r}),ABS(N({C["dif"]}{r}))>0.005)', '"注意：跟平台对账单的订单金额不一样"'),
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
    for k in ('n', 'kj', 'kp', 'kf', 'kv', 'kd', 'kwh', 'fe', 'fs', 'disc', 'amt', 'sx', 'wx', 'paid', 'fee', 'net', 'chk', 'dif', 'ub'):
        total(ws, rt, C[k], f'=SUM({C[k]}{OB0}:{C[k]}{r1})', '#,##0' if k == 'n' else KWH if k.startswith('k') else MONEY)
    total(ws, rt, C['tip'], f'=IF(COUNTIF({C["tip"]}{OB0}:{C["tip"]}{r1},"?*")=0,"","有 "&COUNTIF({C["tip"]}{OB0}:{C["tip"]}{r1},"?*")&" 个月有提示")')
    widths(ws, {C['md']: 11, C['go']: 12, C['n']: 9, C['kj']: 11, C['kp']: 11, C['kf']: 11, C['kv']: 12, C['kd']: 10, C['kwh']: 13,
                C['fe']: 13, C['fs']: 13, C['disc']: 10, C['amt']: 13, C['sx']: 13, C['wx']: 13, C['paid']: 13, C['fee']: 11, C['net']: 13,
                C['chk']: 14, C['dif']: 12, C['ub']: 12, C['tip']: 62})
    ws.print_title_rows = '4:4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 订单说明
GUIDE = [
    ('一、这一本是做什么的', [
        '平台的充电订单量大，单独放在这一本（A115-1_平台充电订单.xlsx），录入本、报表本才不会卡。三本放在同一个资料夹，档名不要改：'
        '报表本（A115-3）用链接读这一本的【订单汇总】和录入本（A115-2）。',
        '这一本只管订单：每个月把平台导出的「充电订单」整张贴到那个月的表；客户绑定、充电枪在【平台基础资料】。钱（公户收款、付款）记在录入本的资金台帐。']),
    ('二、每个月怎么贴', [
        '1. 在充电平台按「结算时间」导出这个月的充电订单（全部支付方式、全部状态都可以，只算订单状态＝完成的）。',
        '2. 打开那个月的表（表名是年-月，例如 2026-11；【平台统计】每个月那一行的「订单表」可以点过去），从 A2 起整张贴上（含第一行表头）。'
        '重贴之前先把第 2 行以下清空，不要贴两次。',
        '3. 看【平台统计】那个月的问题提示：表头没找到、有订单不是这个月的（贴错表了）、贴了两次表头、超过 20000 行、有授信订单的集团没绑定、'
        '有别的支付方式、充电枪没登记。没有提示就好了。',
        '4. 新的集团名称（授信客户）：到【平台基础资料】② 加一行，填平台的集团名称和银行收款单位（录入本【往来单位】的名称；没有就先在往来单位加）。',
        '5. 存档。再打开报表本（会问要不要更新链接，选更新），报表就是新的。']),
    ('三、怎么算', [
        '只算订单状态＝完成的订单；月份按贴在哪张表（结算时间要在那个月，不是的有提示）。',
        '授信支付＝客户在公户预存的钱（报表本：借预收账款—那个客户，贷主营业务收入）；客户是按「集团名称」绑定的银行收款单位。没绑定的记待查。',
        '微信支付＝散客现收：借应收账款—微信小程序（财付通）；次日到公户（录入本资金台帐记收款，往来单位选微信小程序（财付通）），'
        '手续费按【平台基础资料】的费率（每天的微信实收×0.54%，四舍五入到分）记财务费用。月底最后一天的钱下个月才到，报表本的微信对账表一天一天对。',
        '收入：订单金额－优惠（优惠先冲服务费），分电费、服务费；电量和尖峰、峰、平、谷、深谷电量照订单加起来。',
        '没有集团名称的订单算「散客」（大多是微信）；有集团名称的微信订单，报表本的客户分析算在那个集团，钱还是算微信。']),
    ('四、注意', [
        '月份表里不要加公式、不要改表头的名字；栏位顺序、多出来的栏没关系。数字栏要是数字（从平台导出的 xlsx 直接复制贴上就是）。',
        '一张月份表最多 20000 行；起始月份跟录入本的开账月份一样，一共 60 个月（5 年）。',
        '集团名称、充电枪编号是按文字对的，前后多了空格、换了字就对不上（平台统计会提醒没绑定、没登记）。']),
]


def _guide(ws, months, sheets):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 绿意达鑫充电站 · 平台充电订单（订单本）说明', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for h_, body in GUIDE:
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
