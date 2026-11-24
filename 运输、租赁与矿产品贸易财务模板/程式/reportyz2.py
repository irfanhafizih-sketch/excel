"""Report book, part 2: 车辆设备分析, 应收账款, 应付账款, 往来对账单, 承兑汇票, 资金汇总, 费用明细, 进销存, 折旧明细, 使用说明, and the selector
names of 项目明细 / 往来对账单."""
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from rbaseyz import *
from calcyz import esc as _esc
import ledgeryz2 as LB_
import guideyz


def _r():
    import reportyz
    return reportyz


def top(ws, text, last, note_text=None, note_h=40):
    _r().top(ws, text, last, note_text, note_h)


def lined(ws, rng_, flag):
    _r().lined(ws, rng_, flag)


def _dv(ws, ref, cell):
    d = DataValidation(type='list', formula1=ref, allow_blank=True)
    d.errorStyle = 'warning'
    d.error = '不在清单里（报表找不到它）'
    ws.add_data_validation(d)
    d.add(cell)


def bkn(i):
    """版块 name of a 版块码 cell"""
    return f'IF({i}<1,"",CHOOSE({i},版块名1,版块名2,版块名3,版块名4,"{PUB_NAME}"))'


# ===================================================================== selector names
def selector_names(s, r):
    x, d = s[XMX], s[DZ]
    items = [
        ('明_项目序', f"=IF(TRIM('{XMX}'!$B$3&\"\")=\"\",N(INDEX(lb_xmi,1)),IFERROR(INDEX(lb_xmi,MATCH({_esc(f'TRIM({chr(39)}{XMX}{chr(39)}!$B$3&{chr(34)}{chr(34)})')},lb_xm,0)),0))", INT),
        ('明_名称', f"=IF(明_项目序=0,IF(TRIM('{XMX}'!$B$3&\"\")=\"\",\"还没有项目\",TRIM('{XMX}'!$B$3&\"\")&\"：不在项目表\"),INDEX({r.xm('name')},明_项目序)&\"\")", None),
        ('明_起', f"=IF(ISNUMBER('{XMX}'!$D$3),INT('{XMX}'!$D$3),年初)", DATE),
        ('明_止', f"=IF(ISNUMBER('{XMX}'!$F$3),INT('{XMX}'!$F$3),月末)", DATE),
    ]
    hidden_names(x, items, 'Y', 'Z')
    items = [
        ('对_单位序', f"=IF(TRIM('{DZ}'!$B$3&\"\")=\"\",N(INDEX(lb_dwi,1)),IFERROR(INDEX(lb_dwi,MATCH({_esc(f'TRIM({chr(39)}{DZ}{chr(39)}!$B$3&{chr(34)}{chr(34)})')},lb_dw,0)),0))", INT),
        ('对_名称', f"=IF(对_单位序=0,IF(TRIM('{DZ}'!$B$3&\"\")=\"\",\"还没有往来单位\",TRIM('{DZ}'!$B$3&\"\")&\"：不在往来单位表\"),INDEX({r.dw('name')},对_单位序)&\"\")", None),
        ('对_起', f"=IF(ISNUMBER('{DZ}'!$D$3),INT('{DZ}'!$D$3),年初)", DATE),
        ('对_止', f"=IF(ISNUMBER('{DZ}'!$F$3),INT('{DZ}'!$F$3),月末)", DATE),
        ('对_类型', f'=IF(对_单位序=0,0,N(INDEX({r.dw("type_i")},对_单位序)))', INT),
        ('对_视角', f"=IF(TRIM('{DZ}'!$H$3&\"\")=\"应收\",1,IF(TRIM('{DZ}'!$H$3&\"\")=\"应付\",2,IF(OR(对_类型=1,对_类型=3),1,2)))", INT),
    ]
    hidden_names(d, items, 'Y', 'Z')


def balance_at(r, X):
    """货款余额（正＝对方欠我们）of the selected 对账单 unit just before the 对账键 X (date×100000): 开账 + every row before it"""
    u = '对_单位序'
    rg = lambda sk: f'{sk},">0",{sk},"<"&{X}'
    parts = [f'SUMIFS({r.sr("amt")},{r.sr("p_i")},{u},{rg(r.sr("sk"))})',
             f'SUMIFS({r.xs("amt")},{r.xs("p_i")},{u},{rg(r.xs("sk"))})',
             f'-SUMIFS({r.xs("fee")},{r.xs("fp_i")},{u},{rg(r.xs("fsk"))})',
             f'SUMIFS({r.cg("hd")},{r.cg("p_i")},{u},{rg(r.cg("sk"))})',
             f'-SUMIFS({r.cg("fee")},{r.cg("fp_u")},{u},{rg(r.cg("fsk"))})',
             f'-SUMIFS({r.fy("tot")},{r.fy("p_i")},{u},{rg(r.fy("sk"))})',
             f'SUMIFS({r.tz("dh")},{r.tz("p_i")},{u},{rg(r.tz("sk"))})',
             f'SUMIFS({r.tz("dq")},{r.tz("q_i")},{u},{rg(r.tz("qsk"))})',
             f'SUMIFS({r.pj("hg")},{r.pj("f_i")},{u},{rg(r.pj("gsk"))})',
             f'SUMIFS({r.pj("ho")},{r.pj("ho_i")},{u},{rg(r.pj("osk"))})',
             f'-SUMIFS({r.zj("net")},{r.zj("hu")},{u},{rg(r.zj("sk"))})']
    flags = [f'dz_f{n}' for n in range(1, len(parts) + 1)]
    body = '+'.join(f'IF({fl}=1,{p},0)' for fl, p in zip(flags, parts))
    return f'IF({u}=0,0,N(INDEX(wlg_h0,{u}))+{body})'


def build_all(s, r):
    build_clf(s[CLF], r)
    build_ys(s[YS], r)
    build_yf(s[YF], r)
    build_dz(s[DZ], r)
    build_pjh(s[PJH], r)
    build_zjh(s[ZJH], r)
    build_fym(s[FYM], r)
    build_jxc(s[JXC], r)
    build_zjm(s[ZJM], r)
    build_sm(s[SM], r)


def print_list(ws, last, r0, n, cum):
    """print from A1 to the last listed row of a table whose rows come from the running count `cum`"""
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${r0 + n},MAX({r0 + 1},{r0}+MAX({cum})))"


def table(ws, r0, cols, n, cum, hc, total_row=True):
    """header on r0, a listing of n rows below (k-th row = the 底稿 row whose running count `cum` reaches k), a 合计 row above the header
    when total_row; cols: (header, width, fn(i) → body | None, fmt, sum?)"""
    for i, (h, w, fn, fmt, sm) in enumerate(cols):
        head(ws, r0, 1 + i, h)
        if w:
            ws.column_dimensions[CL(1 + i)].width = w
    ws.row_dimensions[r0].height = 36
    specs = [(CL(1 + i), fn, fmt) for i, (h, w, fn, fmt, sm) in enumerate(cols) if fn]
    listing(ws, r0 + 1, n, cum, hc, specs)
    last = CL(len(cols))
    lined(ws, f'A{r0 + 1}:{last}{r0 + n}', f'$A{r0 + 1}<>""')
    if total_row:
        tr = r0 - 1
        total(ws, tr, 'A', '合计')
        for i, (h, w, fn, fmt, sm) in enumerate(cols):
            if sm:
                c_ = CL(1 + i)
                total(ws, tr, c_, f'=SUM({c_}{r0 + 1}:{c_}{r0 + n})', fmt)
    return last


# ===================================================================== 车辆设备分析
def build_clf(ws, r):
    n = min(N_CL, LB_.N_LIST)
    I = lambda k: lambda i: f'INDEX(cld_{k},{i})'
    cols = ([('编号／车牌', 12, I('no'), GEN, False), ('名称型号', 14, I('name'), GEN, False), ('类型', 8, I('kind'), GEN, False),
             ('版块', 11, lambda i: bkn(f'INDEX(cld_bk,{i})'), GEN, False), ('司机／操作手', 10, I('drv'), GEN, False),
             ('本月收入', 13, I('incM'), MONEY, True), ('本月数量', 10, I('qtyM'), NUM, True)]
            + [(f'本月{n_}', 12, I(f'g{g}M'), MONEY, True) for g, n_ in enumerate(VG_NAMES, 1)]
            + [('本月成本合计', 13, I('costM'), MONEY, True), ('本月利润', 13, I('pfM'), MONEY, True),
               ('本年收入', 14, I('incY'), MONEY, True), ('本年成本', 14, I('costY'), MONEY, True), ('本年利润', 14, I('pfY'), MONEY, True)])
    last = CL(len(cols))
    top(ws, '车辆设备分析', last, '每台车辆设备：收入＝收入登记填了这台车辆设备的（含内部服务）；费用＝资金台帐、费用登记填了这台车辆设备的（按收支类别的性质分组：燃油、维修配件、'
                             '路桥费、保险、人工，别的算其他）＋折旧（自有的）。没填车辆设备的收入、费用不在这里（在版块利润）。数量＝收入登记的数量（吨、趟、台班…）。', note_h=46)
    table(ws, 5, cols, n, 'cld_kk', 'AZ')
    ROWS['clf_L0'] = 6
    ws.freeze_panes = 'C6'
    landscape(ws)
    print_list(ws, last, 5, n, 'cld_kk')


# ===================================================================== 应收账款
def build_ys(ws, r):
    n = min(N_DW, LB_.N_LIST)
    I = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    types = lambda i: f'CHOOSE(MAX(1,INDEX(wlg_type_i,{i})),{",".join(chr(34) + t + chr(34) for t in DW_TYPES)})'
    cols = [('客户', 22, I('name'), GEN, False), ('类型', 9, types, GEN, False), ('账期（天）', 7, I('days'), INT, False),
            ('年初余额', 14, I('hs'), MONEY, True), ('本年应收增加', 14, I('billY'), MONEY, True),
            ('本年收回\n（收款＋票据）', 14, lambda i: f'INDEX(wlg_cashY,{i})+INDEX(wlg_pinY,{i})', MONEY, True),
            ('本年调整\n及其他', 13, lambda i: (f'INDEX(wlg_he,{i})-INDEX(wlg_hs,{i})-INDEX(wlg_billY,{i})+INDEX(wlg_cashY,{i})'
                                            f'+INDEX(wlg_pinY,{i})'), MONEY, True),
            ('月末余额\n（正＝欠我们）', 15, I('he'), MONEY, True), ('本月增加', 13, I('billM'), MONEY, True),
            ('本月收回', 13, lambda i: f'INDEX(wlg_cashM,{i})+INDEX(wlg_pinM,{i})', MONEY, True),
            ('30天以内', 13, I('a1'), MONEY, True), ('31～60天', 13, I('a2'), MONEY, True), ('61～90天', 13, I('a3'), MONEY, True),
            ('91～180天', 13, I('a4'), MONEY, True), ('180天以上', 13, I('a5'), MONEY, True), ('超过账期', 13, I('due'), MONEY, True)]
    last = CL(len(cols))
    top(ws, '应收账款', last, '客户（类型是客户、客户兼供应商的）：年初余额＋本年应收增加（收入登记、销售出库）－本年收回（收款、收到的承兑汇票，退回的票加回）＋调整及其他'
                         '（折让、坏账、往来抵账，客户兼供应商的采购、付款）＝月末余额（负数＝预收）。账龄：月末余额按先欠先还算是哪一段时间发生的；'
                         '超过账期＝月末余额里超过这个客户账期还没收的。', note_h=58)
    table(ws, 5, cols, n, 'wlg_kc', 'AZ')
    ROWS['ys_L0'] = 6
    ws.freeze_panes = 'B6'
    landscape(ws)
    print_list(ws, last, 5, n, 'wlg_kc')


# ===================================================================== 应付账款
def build_yf(ws, r):
    n = min(N_DW, LB_.N_LIST)
    I = lambda k: lambda i: f'INDEX(wlg_{k},{i})'
    types = lambda i: f'CHOOSE(MAX(1,INDEX(wlg_type_i,{i})),{",".join(chr(34) + t + chr(34) for t in DW_TYPES)})'
    pay = lambda p: lambda i: f'-INDEX(wlg_cash{p},{i})+INDEX(wlg_pout{p},{i})'
    cols = [('单位', 22, I('name'), GEN, False), ('类型', 9, types, GEN, False),
            ('年初应付\n（负数＝预付）', 14, lambda i: f'-INDEX(wlg_hs,{i})', MONEY, True), ('本年应付增加', 14, I('buyY'), MONEY, True),
            ('本年付款\n（付款＋票据）', 14, pay('Y'), MONEY, True),
            ('本年调整\n及其他', 13, lambda i: (f'INDEX(wlg_hs,{i})-INDEX(wlg_he,{i})-INDEX(wlg_buyY,{i})-INDEX(wlg_cashY,{i})'
                                            f'+INDEX(wlg_poutY,{i})'), MONEY, True),
            ('月末应付\n（负数＝预付）', 15, lambda i: f'-INDEX(wlg_he,{i})', MONEY, True), ('本月增加', 13, I('buyM'), MONEY, True),
            ('本月付款', 13, pay('M'), MONEY, True), ('其他往来余额\n（押金借支；\n正＝对方欠我们）', 15, I('oe'), MONEY, True)]
    last = CL(len(cols))
    top(ws, '应付账款', last, '供应商、员工、个人、其他（不是客户的）：年初应付＋本年应付增加（采购入库、运费、费用登记）－本年付款（付款、背书和开出的承兑汇票）＋调整及其他'
                         '（折让、往来抵账…）＝月末应付（负数＝预付；员工的应付＝欠的工资）。', note_h=46)
    table(ws, 5, cols, n, 'wlg_ks', 'AZ')
    ROWS['yf_L0'] = 6
    ws.freeze_panes = 'B6'
    landscape(ws)
    print_list(ws, last, 5, n, 'wlg_ks')


# ===================================================================== 往来对账单
DZ_SRC = ['收入登记', '销售出库', '送货运费', '采购入库', '采购运费', '费用登记', '往来调整', '往来抵账', '承兑汇票', '承兑汇票', '资金台帐']


def build_dz(ws, r):
    last = 'I'
    title(ws, '=公司名&" · 往来对账单（"&对_名称&"）"', last)
    note(ws, 'B3 选单位（空着＝第一个），D3、F3 起止日期（空着＝首页那年 1 月 1 日到选的月底），H3 看应收还是应付（空着＝客户、客户兼供应商看应收，别的看应付）。'
             '列出这个单位每一笔：收入登记、销售出库、采购、运费、费用登记、往来调整、承兑汇票、资金台帐的收付款，最后一栏是记到这一行的余额。', last, height=46)
    widths(ws, {'A': 12, 'B': 22, 'C': 12, 'D': 12, 'E': 30, 'F': 11, 'G': 15, 'H': 15, 'I': 16})
    plain(ws, 3, 'A', '单位')
    inp(ws, 3, 'B', None)
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE)
    plain(ws, 3, 'G', '看（应收／应付）')
    inp(ws, 3, 'H', None)
    _dv(ws, 'L_报单位', 'B3')
    d = DataValidation(type='list', formula1='"应收,应付"', allow_blank=True)
    ws.add_data_validation(d)
    d.add('H3')
    # 汇总（第 4、5 行）
    nm('对_期初', f"'{ws.title}'!$Z$20")
    helper(ws, 20, 'Y', '期初（货款余额）')
    helper(ws, 20, 'Z', '=' + balance_at(r, '对_起*100000'), MONEY)
    nm('对_期末算', f"'{ws.title}'!$Z$21")
    helper(ws, 21, 'Y', '期末（直接算）')
    helper(ws, 21, 'Z', '=' + balance_at(r, '(对_止+1)*100000'), MONEY)
    sg = 'IF(对_视角=1,1,-1)'
    L0 = 9
    n = LB_.N_DZ
    total(ws, 4, 'A', '="期初"&IF(对_视角=1,"应收","应付")')
    total(ws, 4, 'B', f'={sg}*对_期初', MONEY)
    total(ws, 4, 'C', '="本期增加"')
    total(ws, 4, 'D', f'=SUM(G{L0}:G{L0 + n - 1})', MONEY)
    total(ws, 4, 'E', '="本期"&IF(对_视角=1,"收回","付款")')
    total(ws, 4, 'F', f'=SUM(H{L0}:H{L0 + n - 1})', MONEY)
    total(ws, 4, 'G', '="期末"&IF(对_视角=1,"应收","应付")')
    total(ws, 4, 'H', f'=B4+D4-F4', MONEY)
    auto(ws, 4, 'I', f'=IF(ABS(H4-{sg}*对_期末算)>0.005,"还有没列出来的（最多 {n} 行）","")', None)
    plain(ws, 5, 'A', '大写')
    auto(ws, 5, 'B', '=' + cn_upper('H4'), None)
    ws.merge_cells('B5:F5')
    plain(ws, 6, 'A', '对方单位（签章）：')
    plain(ws, 6, 'E', '我方单位（签章）：')
    plain(ws, 6, 'H', '日期：')
    heads(ws, 8, 'A', ['日期', '来源', '单号', '数量', '内容', '单价', '', '', ''], height=30)
    head(ws, 8, 'D', '数量')
    head(ws, 8, 'G', '=IF(对_视角=1,"应收增加","应付增加")')
    head(ws, 8, 'H', '=IF(对_视角=1,"收回","付款")')
    head(ws, 8, 'I', '=IF(对_视角=1,"应收余额","应付余额")')
    for k in range(1, n + 1):
        x = L0 + k - 1
        helper(ws, x, 'K', f'=INDEX(dzd_src,{k})', INT)
        helper(ws, x, 'L', f'=INDEX(dzd_row,{k})', INT)
        S, W = f'$K{x}', f'$L{x}'
        I = lambda t, col_: f'INDEX({getattr(r, t)(col_)},{W})'
        dirtxt = f'IF(N({I("pj", "dir_i")})=2,"开出承兑汇票","收到承兑汇票")'
        outtxt = f'IF(N({I("pj", "out_i")})=4,"退回承兑汇票","背书承兑汇票")'
        src = (f'CHOOSE({S},"收入登记","销售出库","送货运费","采购入库","采购运费","费用登记","往来调整","往来抵账",{dirtxt},{outtxt},'
               f'{I("zj", "cat")}&"")')
        auto(ws, x, 'A', f'=IF({S}=0,"",INT(INDEX(dzd_key,{k})/100000))', DATE)
        auto(ws, x, 'B', f'=IF({S}=0,"",{src})', GEN)
        no = (f'CHOOSE({S},{I("sr", "no")}&"",{I("xs", "no")}&"",{I("xs", "no")}&"",{I("cg", "no")}&"",{I("cg", "no")}&"","","","",'
              f'{I("pj", "no")}&"",{I("pj", "no")}&"","")')
        auto(ws, x, 'C', f'=IF({S}=0,"",{no})', GEN)
        qty = (f'CHOOSE({S},{I("sr", "qty")},{I("xs", "qty")},"",{I("cg", "qty")},"","","","","","","")')
        auto(ws, x, 'D', f'=IF({S}=0,"",{qty})', NUM)
        memo = (f'CHOOSE({S},{I("sr", "memo")}&IF({I("sr", "proj")}&""<>"","（"&{I("sr", "proj")}&"）",""),'
                f'{I("xs", "item")}&" "&{I("xs", "memo")},"运费："&{I("xs", "item")}&" "&{I("xs", "party")},'
                f'{I("cg", "item")}&" "&{I("cg", "memo")},"运费："&{I("cg", "item")}&" "&{I("cg", "party")},'
                f'{I("fy", "cat")}&" "&{I("fy", "memo")},{I("tz", "type")}&" "&{I("tz", "memo")},"往来抵账："&{I("tz", "party")}&" "&{I("tz", "memo")},'
                f'"到期 "&TEXT({I("pj", "due")},"yyyy-mm-dd"),"到期 "&TEXT({I("pj", "due")},"yyyy-mm-dd"),{I("zj", "memo")}&"")')
        auto(ws, x, 'E', f'=IF({S}=0,"",TRIM({memo}))', GEN)
        price = f'CHOOSE({S},{I("sr", "price")},{I("xs", "price")},"",{I("cg", "price")},"","","","","","","")'
        auto(ws, x, 'F', f'=IF({S}=0,"",{price})', MONEY)
        dh = (f'CHOOSE({S},N({I("sr", "amt")}),N({I("xs", "amt")}),-N({I("xs", "fee")}),N({I("cg", "hd")}),-N({I("cg", "fee")}),'
              f'-N({I("fy", "tot")}),N({I("tz", "dh")}),N({I("tz", "dq")}),N({I("pj", "hg")}),N({I("pj", "ho")}),-N({I("zj", "net")}))')
        helper(ws, x, 'M', f'=IF({S}=0,0,{dh})', MONEY)
        auto(ws, x, 'G', f'=IF(OR({S}=0,{S}>6),"",{sg}*$M{x})', MONEY)
        auto(ws, x, 'H', f'=IF({S}<7,"",-{sg}*$M{x})', MONEY)
        prev = 'B4' if k == 1 else f'I{x - 1}'
        auto(ws, x, 'I', f'=IF({S}=0,"",N({prev})+{sg}*$M{x})', MONEY)
    for c_ in ('K', 'L', 'M'):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{L0}:{last}{L0 + n - 1}', f'$A{L0}<>""')
    ROWS['dz_L0'] = L0
    ws.freeze_panes = f'A{L0}'
    landscape(ws)
    last_row = f'MAX({L0},{L0}-1+COUNTIF(dzd_key,">0"))'
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!${last}$1:${last}${L0 + n - 1},{last_row})"


# ===================================================================== 承兑汇票
def build_pjh(ws, r):
    last = 'N'
    top(ws, '承兑汇票', last, '① 本月、本年：收到的票（期初在手＋收到－背书－贴现－托收－退回＝期末在手）、开出的票（期初未兑付＋开出－兑付＝期末）、贴现托收的钱（期初在途＋'
                         '贴现托收（票面－利息）－到账＝期末在途）。② 月底手上的票、③ 开出没兑付的、④ 贴现托收还没到账的，按到期日排；快到期（离月底不到提醒天数）、'
                         '已经到期的标红。⑤ 选的年份每个月。', note_h=58)
    widths(ws, {'A': 26, 'B': 15, 'C': 15, 'D': 13, 'E': 13, 'F': 16, 'G': 16, 'H': 15, 'I': 16, 'J': 14, 'K': 14, 'L': 14, 'M': 14, 'N': 15})
    section(ws, 3, '① 汇总', 'A')
    heads(ws, 4, 'A', ['项目', '本月', '本年'], height=24)
    pj = r.pj
    per = {'M': ('本月序', '本月序'), 'Y': ('年起序', '末序')}

    def S(cond, amt='amt'):
        return lambda lo, hi: f'SUMIFS({pj(amt)},{pj("ok")},1,{cond(lo, hi)})'
    got = S(lambda lo, hi: f'{pj("dir_i")},1,{pj("open")},0,{mrange(pj("mg"), lo, hi)}')
    out = lambda o: S(lambda lo, hi: f'{pj("out_i")},{o},{mrange(pj("mo"), lo, hi)}')
    iss = S(lambda lo, hi: f'{pj("dir_i")},2,{pj("open")},0,{mrange(pj("mg"), lo, hi)}')
    fee = S(lambda lo, hi: f'{pj("out_i")},2,{mrange(pj("mo"), lo, hi)}', 'fee')
    trn = lambda lo, hi: f'SUMIFS({pj("tr")},{mrange(pj("mo"), lo, hi)})'
    zj = lambda eff, sgn: lambda lo, hi: f'{sgn}SUMIFS({r.zj("net")},{r.zj("eff")},{eff},{mrange(r.zj("mi"), lo, hi)})'
    rows = [('收到的票：期初在手', ('SUM(pjd_hb)', 'SUM(pjd_hs)')), ('　本期收到', got), ('　本期背书转让', out(1)), ('　本期贴现', out(2)),
            ('　本期托收', out(3)), ('　本期退回', out(4)), ('　期末在手', ('SUM(pjd_he)', 'SUM(pjd_he)')),
            ('开出的票：期初未兑付', ('SUM(pjd_isb)', 'SUM(pjd_iss)')), ('　本期开出', iss), ('　本期兑付', zj(CT['票据兑付'], '-')),
            ('　期末未兑付', ('SUM(pjd_ise)', 'SUM(pjd_ise)')),
            ('贴现、托收：期初在途', ('SUM(pjd_trb)', 'SUM(pjd_trs)')), ('　本期贴现托收（票面－利息）', trn), ('　本期到账', zj(CT['票据兑现'], '')),
            ('　期末在途', ('SUM(pjd_tre)', 'SUM(pjd_tre)')), ('贴现利息（财务费用）', fee)]
    x = 5
    for lab, fn in rows:
        (total if not lab.startswith('　') else plain)(ws, x, 'A', lab)
        for col_, p in (('B', 'M'), ('C', 'Y')):
            body = fn[0 if p == 'M' else 1] if isinstance(fn, tuple) else fn(*per[p])
            auto(ws, x, col_, '=' + body, MONEY)
        ROWS[f'pjh_{lab.strip()}'] = x
        x += 1
    x += 1
    n = min(N_PJ, 30 if SMALL else 100)
    # 直接读录入本的格子：空格子在合并验算是 0、两个档案分开开（外部连结）是空白，所以数字包 N()、文字接 &""、日期用算好的那一栏
    D = lambda k: lambda i: f'N(INDEX({pj(k)},{i}))'
    T = lambda k: lambda i: f'INDEX({pj(k)},{i})&""'
    days = lambda i: f'INDEX(pjd_due,{i})-月末'

    def lst(r0, keyname, cols_, label):
        section(ws, r0, label, 'A')
        heads(ws, r0 + 1, 'A', [h for h, _, _ in cols_], height=30)
        specs = [(CL(1 + j), fn, fmt) for j, (h, fn, fmt) in enumerate(cols_)]
        small_list(ws, r0 + 2, n, None, CL(20 + r0 % 3), specs, keyname)
        lc = CL(len(cols_))
        lined(ws, f'A{r0 + 2}:{lc}{r0 + 1 + n}', f'$A{r0 + 2}<>""')
        return r0 + 2
    hand_cols = [('票据号码', T('no'), GEN), ('票面金额', D('amt'), MONEY), ('到期日期', D('due'), DATE), ('离月底天数', days, '0;[Red]-0;0'),
                 ('出票人', T('drawer'), GEN), ('承兑人', T('acceptor'), GEN), ('收到日期', D('got_u'), DATE), ('从谁收到', T('from'), GEN),
                 ('提醒', lambda i: f'IF({days(i)}<0,"已经到期",IF({days(i)}<=报_提醒天数,"快到期",""))', GEN)]
    L2 = lst(x, 'pjd_hk', hand_cols, '② 月底手上的票（按到期日排）')
    cf_bad(ws, f'I{L2}:I{L2 + n - 1}', f'$I{L2}<>""')
    x = L2 + n + 1
    iss_cols = [('票据号码', T('no'), GEN), ('票面金额', D('amt'), MONEY), ('到期日期', D('due'), DATE), ('离月底天数', days, '0;[Red]-0;0'),
                ('已兑付', lambda i: f'INDEX(pjd_pde,{i})', MONEY), ('没兑付', lambda i: f'INDEX(pjd_ise,{i})', MONEY),
                ('开给谁', T('from'), GEN), ('开出日期', D('got_u'), DATE),
                ('提醒', lambda i: f'IF({days(i)}<0,"已经到期",IF({days(i)}<=报_提醒天数,"快到期",""))', GEN)]
    L3 = lst(x, 'pjd_ik', iss_cols, '③ 开出没兑付的（月底，按到期日排）')
    cf_bad(ws, f'I{L3}:I{L3 + n - 1}', f'$I{L3}<>""')
    x = L3 + n + 1
    tr_cols = [('票据号码', T('no'), GEN), ('去向', T('out'), GEN), ('去向日期', D('outd_u'), DATE), ('票面金额', D('amt'), MONEY),
               ('贴现利息', lambda i: f'IF(INDEX({pj("out_i")},{i})=2,N(INDEX({pj("fee")},{i})),0)', MONEY),
               ('应到账', lambda i: f'INDEX(pjd_tr,{i})', MONEY),
               ('已到账（月底）', lambda i: f'INDEX(pjd_cse,{i})', MONEY), ('还没到', lambda i: f'INDEX(pjd_tre,{i})', MONEY)]
    L4 = lst(x, 'pjd_tk', tr_cols, '④ 贴现、托收还没到账的（月底）')
    x = L4 + n + 1
    section(ws, x, '⑤ 每个月（选的年份）', 'A')
    heads(ws, x + 1, 'A', ['项目'], height=24)
    for j in range(12):
        head(ws, x + 1, 2 + j, f'{j + 1}月')
    head(ws, x + 1, 14, '本年')
    mrows = [('收到', got), ('背书转让', out(1)), ('贴现', out(2)), ('托收', out(3)), ('退回', out(4)), ('贴现托收到账', zj(CT['票据兑现'], '')),
             ('开出', iss), ('开出的兑付', zj(CT['票据兑付'], '-'))]
    y = x + 2
    for lab, fn in mrows:
        plain(ws, y, 'A', lab)
        for j in range(12):
            m = ym(j + 1)
            auto(ws, y, CL(2 + j), '=' + fn(m, m), MONEY)
        auto(ws, y, 'N', f'=SUM(B{y}:M{y})', MONEY)
        y += 1
    ROWS['pjh'] = dict(L2=L2, L3=L3, L4=L4, M0=x + 2)
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{y - 1}'


# ===================================================================== 资金汇总
def build_zjh(ws, r):
    last = 'K'
    top(ws, '资金汇总', last, '① 每个资金账户：年初、月初、本月收入支出、内部转入转出、月末，本年收入支出（内部转账不算收入支出）。② 每个收支类别本月、本年的收入、支出'
                         '（按资金台帐，红字待查的也算）。③ 选的年份每个月的收入、支出、月末所有账户的余额。', note_h=46)
    n = min(N_ACC, 20)
    I = lambda k: lambda i: f'INDEX(zhd_{k},{i})'
    types = lambda i: f'CHOOSE(MAX(1,INDEX(zhd_type_i,{i})),{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)})'
    cols = [('账户', 16, I('name'), GEN, False), ('类型', 8, types, GEN, False), ('年初余额', 15, I('bs'), MONEY, True),
            ('月初余额', 15, I('bb'), MONEY, True), ('本月收入', 14, I('inm'), MONEY, True), ('本月支出', 14, I('outm'), MONEY, True),
            ('本月转入', 13, I('tim'), MONEY, True), ('本月转出', 13, I('tom'), MONEY, True), ('月末余额', 15, I('be'), MONEY, True),
            ('本年收入', 15, I('iny'), MONEY, True), ('本年支出', 15, I('outy'), MONEY, True)]
    section(ws, 3, '① 账户', 'A')
    table(ws, 5, cols, n, 'zhd_kk', 'AZ')
    x = 5 + n + 2
    section(ws, x, '② 收支类别', 'A')
    heads(ws, x + 1, 'A', ['收支类别', '类型', '本月收入', '本月支出', '本年收入', '本年支出'], height=30)
    # 右边隐藏的计算块（每个收支类别一行）
    H0 = 'AB'
    hc = {k: CL(CI(H0) + i) for i, k in enumerate(('c', 'inm', 'outm', 'iny', 'outy', 'act', 'kk'))}
    for k, col_ in hc.items():
        head(ws, 5, col_, k, helper=True)
    for c in range(1, N_CAT + 1):
        rr = 5 + c
        zsum = lambda sign, lo, hi: (f'SUMIFS({r.zj("net")},{r.zj("cat_i")},{c},{r.zj("ok")},1,{r.zj("net")},"{sign}0",'
                                     f'{mrange(r.zj("mi"), lo, hi)})')
        helper(ws, rr, hc['c'], c, INT)
        helper(ws, rr, hc['inm'], '=' + zsum('>', '本月序', '本月序'), MONEY)
        helper(ws, rr, hc['outm'], '=-' + zsum('<', '本月序', '本月序'), MONEY)
        helper(ws, rr, hc['iny'], '=' + zsum('>', '年起序', '末序'), MONEY)
        helper(ws, rr, hc['outy'], '=-' + zsum('<', '年起序', '末序'), MONEY)
        helper(ws, rr, hc['act'], f'=IF(OR(ABS({hc["iny"]}{rr})>0.005,ABS({hc["outy"]}{rr})>0.005),1,0)', INT)
        helper(ws, rr, hc['kk'], f'={"0" if c == 1 else hc["kk"] + str(rr - 1)}+{hc["act"]}{rr}', INT)
    for col_ in hc.values():
        ws.column_dimensions[col_].hidden = True
    kk = loc(ws.title, hc['kk'], 6, 5 + N_CAT)
    nm('zjh_kk', kk)
    for k in ('inm', 'outm', 'iny', 'outy'):
        nm(f'zjh_{k}', loc(ws.title, hc[k], 6, 5 + N_CAT))
    nc = min(N_CAT, 60)
    L2 = x + 2
    cat_types = lambda i: f'CHOOSE(MAX(1,INDEX({r.cat("type_i")},{i})),{",".join(chr(34) + t + chr(34) for t in CAT_TYPES)})'
    specs = [('A', lambda i: f'INDEX({r.cat("name")},{i})&""', GEN), ('B', cat_types, GEN),
             ('C', lambda i: f'INDEX(zjh_inm,{i})', MONEY), ('D', lambda i: f'INDEX(zjh_outm,{i})', MONEY),
             ('E', lambda i: f'INDEX(zjh_iny,{i})', MONEY), ('F', lambda i: f'INDEX(zjh_outy,{i})', MONEY)]
    listing(ws, L2, nc, 'zjh_kk', 'AY', specs)
    lined(ws, f'A{L2}:F{L2 + nc - 1}', f'$A{L2}<>""')
    total(ws, x, 'B', '合计')
    for col_ in 'CDEF':
        total(ws, x, col_, f'=SUM({col_}{L2}:{col_}{L2 + nc - 1})', MONEY)
    ROWS['zjh_L2'] = L2
    y = L2 + nc + 1
    section(ws, y, '③ 每个月（选的年份）', 'A')
    heads(ws, y + 1, 'A', ['项目'], height=24)
    for j in range(12):
        head(ws, y + 1, 2 + j, f'{j + 1}月')
    T = CT['内部转账']
    y += 2
    ROWS['zjh_M0'] = y
    for lab, kind in (('收入（不含内部转账）', 'in'), ('支出（不含内部转账）', 'out'), ('净流入', 'net'), ('月末所有账户余额', 'bal')):
        plain(ws, y, 'A', lab)
        for j in range(12):
            m = ym(j + 1)
            if kind == 'in':
                body = f'SUMIFS({r.zj("net")},{r.zj("ok")},1,{r.zj("net")},">0",{r.zj("eff")},"<>{T}",{r.zj("mi")},{m})'
            elif kind == 'out':
                body = f'-SUMIFS({r.zj("net")},{r.zj("ok")},1,{r.zj("net")},"<0",{r.zj("eff")},"<>{T}",{r.zj("mi")},{m})'
            elif kind == 'net':
                body = f'{CL(2 + j)}{y - 2}-{CL(2 + j)}{y - 1}'
            else:
                mm = f'MAX(0,MIN({N_MON},{m}))'
                body = (f'IF({m}<0,"",SUM(zhd_open)+SUMIFS({r.zj("net")},{upto(r.zj("mi"), mm)})'
                        f'-SUMIFS({r.zj("net")},{r.zj("eff")},{T},{upto(r.zj("mi"), mm)}))')
            auto(ws, y, CL(2 + j), '=' + body, MONEY)
        y += 1
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:M{y - 1}'


# ===================================================================== 费用明细
def build_fym(ws, r):
    last = 'N'
    top(ws, '费用明细', last, '每个费用类收支类别（资金台帐当场付的＋费用登记摊到这个月的）和折旧：本月、本年，本年按版块分；② 是选的年份每个月。'
                         '矿产品的销售成本、存货盘亏、内部服务成本不是收支类别，不在这里（看版块利润）。', note_h=46)
    widths(ws, {'A': 22, 'B': 14})
    H0 = 'AB'
    keys = ['c', 'm', 'y'] + [f'b{b}' for b in BKS] + [f'm{j}' for j in range(1, 13)] + ['act', 'kk']
    hc = {k: CL(CI(H0) + i) for i, k in enumerate(keys)}
    for k, col_ in hc.items():
        head(ws, 4, col_, k, helper=True)
    zk = lambda c, lo, hi: krange(r.zj('ck'), c, lo, hi)
    for c in range(1, N_CAT + 1):
        rr = 4 + c
        isexp = f'N(INDEX({r.cat("type_i")},{c}))={CT["费用"]}'
        g = lambda body: f'=IF({isexp},{body},0)'
        helper(ws, rr, hc['c'], c, INT)
        helper(ws, rr, hc['m'], g(f'SUMIFS({r.zj("amt")},{zk(c, "本月序", "本月序")})+SUMIFS(fyd_recM,fyd_cat,{c})'), MONEY)
        helper(ws, rr, hc['y'], g(f'SUMIFS({r.zj("amt")},{zk(c, "年起序", "末序")})+SUMIFS(fyd_recY,fyd_cat,{c})'), MONEY)
        for b in BKS:
            helper(ws, rr, hc[f'b{b}'], g(f'SUMIFS({r.zj("amt")},{zk(c, "年起序", "末序")},{r.zj("bk_u")},{b})+SUMIFS(fyd_recY,fyd_cat,{c},fyd_bk,{b})'),
                   MONEY)
        for j in range(1, 13):
            m = ym(j)
            fy_m = (f'IF(OR({m}<1,{m}>最后月序号),0,SUMIFS({r.fy("mamt_u")},{r.fy("cat_i")},{c},{r.fy("ok")},1,{r.fy("s")},"<="&{m},{r.fy("e")},">"&{m})'
                    f'+SUMIFS({r.fy("lamt")},{r.fy("cat_i")},{c},{r.fy("ok")},1,{r.fy("e")},{m}))')
            helper(ws, rr, hc[f'm{j}'], g(f'SUMIF({r.zj("ck")},{c}*100+{m},{r.zj("amt")})+{fy_m}'), MONEY)
        helper(ws, rr, hc['act'], (f'=IF(AND({isexp},OR(ABS({hc["y"]}{rr})>0.005,ABS({hc["m"]}{rr})>0.005,'
                                   + ','.join(f'ABS({hc[f"m{j}"]}{rr})>0.005' for j in range(1, 13)) + ')),1,0)'), INT)
        helper(ws, rr, hc['kk'], f'={"0" if c == 1 else hc["kk"] + str(rr - 1)}+{hc["act"]}{rr}', INT)
    for col_ in hc.values():
        ws.column_dimensions[col_].hidden = True
    for k in keys:
        nm(f'fym_{k}', loc(ws.title, hc[k], 5, 4 + N_CAT))
    nc = min(N_CAT, 60)
    gs_txt = lambda i: f'INDEX({r.cat("gs")},{i})&""'
    section(ws, 3, '① 本月、本年（本年按版块分）', 'A')
    heads(ws, 5, 'A', ['收支类别', '利润表项目', '本月', '本年'] + [''] * PUB, height=36)
    for b in BKS:
        head(ws, 5, 4 + b, f'="本年·"&{bkname(b)}')
    L1 = 7
    specs = ([('A', lambda i: f'INDEX({r.cat("name")},{i})&""', GEN), ('B', gs_txt, GEN), ('C', lambda i: f'INDEX(fym_m,{i})', MONEY),
              ('D', lambda i: f'INDEX(fym_y,{i})', MONEY)] + [(CL(4 + b), (lambda bb: lambda i: f'INDEX(fym_b{bb},{i})')(b), MONEY) for b in BKS])
    listing(ws, L1, nc, 'fym_kk', 'AA', specs)
    dep_row = L1 + nc
    plain(ws, dep_row, 'A', '折旧（车辆设备）')
    plain(ws, dep_row, 'B', '营业成本／管理费用')
    auto(ws, dep_row, 'C', '=SUM(zcd_depm)', MONEY)
    auto(ws, dep_row, 'D', '=SUM(zcd_depy)', MONEY)
    for b in BKS:
        auto(ws, dep_row, CL(4 + b), f'=SUMIFS(zcd_depy,zcd_bk,{b})', MONEY)
    total(ws, 6, 'A', '合计')
    for col_ in ['C', 'D'] + [CL(4 + b) for b in BKS]:
        total(ws, 6, col_, f'=SUM({col_}{L1}:{col_}{dep_row})', MONEY)
    lined(ws, f'A{L1}:I{dep_row}', f'$A{L1}<>""')
    ROWS['fym_L1'] = L1
    ROWS['fym_dep'] = dep_row
    x = dep_row + 2
    section(ws, x, '② 每个月（选的年份）', 'A')
    heads(ws, x + 1, 'A', ['收支类别'], height=24)
    for j in range(12):
        head(ws, x + 1, 2 + j, f'{j + 1}月')
    head(ws, x + 1, 14, '本年')
    L2 = x + 2
    specs2 = ([('A', lambda i: f'INDEX({r.cat("name")},{i})&""', GEN)]
              + [(CL(1 + j), (lambda jj: lambda i: f'INDEX(fym_m{jj},{i})')(j), MONEY) for j in range(1, 13)]
              + [('N', lambda i: '+'.join(f'INDEX(fym_m{j},{i})' for j in range(1, 13)), MONEY)])
    listing(ws, L2, nc, 'fym_kk', 'AZ', specs2)
    dep2 = L2 + nc
    plain(ws, dep2, 'A', '折旧（车辆设备）')
    for j in range(12):
        m = ym(j + 1)
        auto(ws, dep2, CL(2 + j), (f'=IF(OR({m}<1,{m}>最后月序号),0,SUMIFS({r.cl("mdep")},{r.cl("s1")},"<="&{m},{r.cl("end")},">="&{m})'
                                    f'+SUMIF({r.cl("adjm")},{m},{r.cl("adj")}))'), MONEY)
    auto(ws, dep2, 'N', f'=SUM(B{dep2}:M{dep2})', MONEY)
    lined(ws, f'A{L2}:N{dep2}', f'$A{L2}<>""')
    ROWS['fym_L2'] = L2
    ROWS['fym_dep2'] = dep2
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:{last}{dep2}'


# ===================================================================== 进销存
def build_jxc(ws, r):
    n = min(N_ML, LB_.N_LIST)
    I = lambda k: lambda i: f'INDEX(wld_{k},{i})'
    cols = [('品种', 14, I('name'), GEN, False), ('单位', 6, I('unit'), GEN, False),
            ('月初数量', 12, I('qb'), QTY, True), ('月初金额', 14, I('ab'), MONEY, True),
            ('本月入库数量', 12, I('pq'), QTY, True), ('本月入库金额', 14, I('pa'), MONEY, True),
            ('本月出库数量', 12, I('sq'), QTY, True), ('本月出库成本', 14, I('sc'), MONEY, True),
            ('本月盘亏数量', 11, I('lq'), QTY, True), ('本月盘亏成本', 13, I('lc'), MONEY, True),
            ('月末数量', 12, I('qe'), QTY, True), ('月末金额', 14, I('ae'), MONEY, True), ('月末单价', 11, I('ue'), UPRICE, False),
            ('本月销售收入', 14, I('rv'), MONEY, True), ('本月毛利', 13, lambda i: f'INDEX(wld_rv,{i})-INDEX(wld_sc,{i})', MONEY, True),
            ('本年出库数量', 12, I('sqy'), QTY, True), ('本年出库成本', 14, I('scy'), MONEY, True), ('本年销售收入', 14, I('rvy'), MONEY, True),
            ('本年毛利', 14, lambda i: f'INDEX(wld_rvy,{i})-INDEX(wld_scy,{i})', MONEY, True)]
    last = CL(len(cols))
    top(ws, '进销存', last, '每个品种每月一次加权平均：本月单价＝(月初金额＋本月入库金额)÷(月初数量＋本月入库数量)；入库金额＝货款＋外雇车的运费；出库成本＝出库数量×本月单价；'
                         '盘了的月份 盘亏＝月初＋入库－出库－实盘（实盘多是负数）。月末数量是负数的标红（卖的比进的多，查采购入库有没有漏记）。毛利＝销售收入－出库成本'
                         '（送货运费不算在这里）。', note_h=58)
    table(ws, 5, cols, n, 'wld_kk', 'AZ')
    cf_bad(ws, f'K6:K{5 + n}', 'AND(ISNUMBER($K6),$K6<-0.0001)')
    ROWS['jxc_L0'] = 6
    ws.freeze_panes = 'C6'
    landscape(ws)
    print_list(ws, last, 5, n, 'wld_kk')


# ===================================================================== 折旧明细
def build_zjm(ws, r):
    n = min(N_CL, LB_.N_LIST)
    I = lambda k: lambda i: f'INDEX(zcd_{k},{i})'
    cols = [('编号／车牌', 12, I('no'), GEN, False), ('名称型号', 16, I('name'), GEN, False), ('类型', 8, I('kind'), GEN, False),
            ('版块', 11, lambda i: bkn(f'INDEX(zcd_bk,{i})'), GEN, False), ('原值', 14, I('cost'), MONEY, True),
            ('月折旧额', 12, I('mdep'), MONEY, False), ('本月折旧', 13, I('depm'), MONEY, True), ('本年折旧', 13, I('depy'), MONEY, True),
            ('累计折旧（月底）', 14, lambda i: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_acce,{i}),0)', MONEY, True),
            ('净值（月底）', 14, lambda i: f'IF(INDEX(zcd_ine,{i})=1,INDEX(zcd_cost,{i})-INDEX(zcd_acce,{i}),0)', MONEY, True),
            ('本年处置损益', 13, I('gy'), MONEY, True), ('状态', 9, I('state'), GEN, False)]
    last = CL(len(cols))
    top(ws, '折旧明细', last, '车辆设备表里自有的、填了原值的：购置的下个月开始提，提满为止（最后一个月补尾差）；业务版块的记营业成本「折旧」，公共的记管理费用。'
                         '累计折旧、净值是月底还在账上的（已处置、还没买的不算）。没填原值的（挂靠、租入）只在车辆设备分析。', note_h=46)
    table(ws, 5, cols, n, 'zcd_kk', 'AZ')
    ROWS['zjm_L0'] = 6
    ws.freeze_panes = 'C6'
    landscape(ws)
    print_list(ws, last, 5, n, 'zcd_kk')


# ===================================================================== 使用说明
def build_sm(ws, r):
    title(ws, f'{CO} · 使用说明（报表本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guideyz.REPORT_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            units = sum(2 if ord(ch) > 255 else 1 for ch in line)
            ws.row_dimensions[x].height = 16 * (-(-units // 100)) + 4
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
