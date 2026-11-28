"""A093 报表本：首页、供应商汇总、供应商明细（对账单）、月度汇总、使用说明，隐藏的列表（一家供应商一行）。
ext=True：外部链接 '[1]表名'!；ext=False：本地参照（合并验算）。
报表本对录入本的范围只用 COUNTIFS／SUMIFS／SMALL／INDEX（数字键），不用 COUNTIF 通配符、INDEX(…):INDEX(…)、MATCH(esc(名称), 录入本范围)。"""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from rbase93 import *
from calc93 import cn_upper
import guide93

F_TOT_FILL = fill('FFFCE4D6')
CENTER = Alignment(horizontal='center', vertical='center')
RIGHT = Alignment(horizontal='right', vertical='center')
SEL_FILL = fill('FFFFFF00')


def pos_of(sheet, ref):
    return f"'{sheet}'!${ref[0]}${ref[1:]}"


# ───────────────────────────── 列表（隐藏）：一家供应商一行
LBc = dict(i='A', name='B', item='C', tax='D', way='E', payee='F', acct='G', bank='H', any='I',
           nh='J', ph='K', gh='L', mh='M', th='N',
           nz='O', pz='P', gz='Q', mz='R', tz='S', dmin='T', dmax='U', sz='V', cz='W',
           ny='X', sy='Y', cy='Z', has='AA', ch='AB', lname='AC', xm='AE', xmh='AF', xmc='AG', xml='AH')


def sheet_lb(ws, r):
    ws.sheet_state = 'hidden'
    c = LBc
    hdr = dict(i='序', name='供应商', item='项目', tax='税点', way='结算方式', payee='收款单位', acct='账号', bank='开户行', any='有明细',
               nh='首页笔数', ph='首页来货', gh='首页退货', mh='首页对账', th='首页税额',
               nz='汇总笔数', pz='汇总来货', gz='汇总退货', mz='汇总对账', tz='汇总税额', dmin='最早', dmax='最近', sz='汇总列', cz='汇总累计',
               ny='本年笔数', sy='月度列', cy='月度累计', has='有名称', ch='名称累计', lname='下拉：供应商', xm='项目', xmh='有', xmc='累计',
               xml='下拉：项目')
    for k, t in hdr.items():
        head(ws, L0 - 1, c[k], t, helper=True)
    key, amt, du = r.jh('key'), r.jh('amt'), r.jh('du')
    for i in range(1, N_GY + 1):
        rr = L0 + i - 1
        er = R0 + i - 1
        C = lambda k: f'${c[k]}{rr}'
        g = lambda k: r.cell(GY, GYc[k], er)
        ws[f'A{rr}'] = i
        ws[C('name')[1:]] = f'=IF(N({g("ok")})=1,{g("key")}&"","")'
        for k in ('item', 'way', 'payee', 'acct', 'bank'):
            ws[C(k)[1:]] = f'=IF({C("name")}="","",TRIM({g(k)}&""))'
        ws[C('tax')[1:]] = f'=IF({C("name")}="",0,N({g("taxv")}))'
        s0 = f'$A{rr}*{KEY_S}'
        ws[C('any')[1:]] = f'=IF({C("name")}="",0,IF(COUNTIFS({key},">="&{s0},{key},"<"&($A{rr}+1)*{KEY_S})>0,1,0))'
        for (n_, p_, g_, m_, t_), a, b in ((('nh', 'ph', 'gh', 'mh', 'th'), '报_首页起', '报_首页止'),
                                           (('nz', 'pz', 'gz', 'mz', 'tz'), '报_汇总起', '报_汇总止')):
            lo, hi = f'{s0}+{a}*{KEY_D}', f'{s0}+({b}+1)*{KEY_D}'
            crit = f'{key},">="&{lo},{key},"<"&{hi}'
            ws[C(n_)[1:]] = f'=IF({C("any")}=0,0,COUNTIFS({crit}))'
            ws[C(p_)[1:]] = f'=IF({C(n_)}=0,0,SUMIFS({amt},{crit},{amt},">0"))'
            ws[C(g_)[1:]] = f'=IF({C(n_)}=0,0,SUMIFS({amt},{crit},{amt},"<0"))'
            ws[C(m_)[1:]] = f'={C(p_)}+{C(g_)}'
            ws[C(t_)[1:]] = f'=ROUND({C(m_)}*{C("tax")},2)'
            if n_ == 'nz':
                ws[C('dmin')[1:]] = f'=IF({C("nz")}=0,0,_xlfn.MINIFS({du},{crit}))'
                ws[C('dmax')[1:]] = f'=IF({C("nz")}=0,0,_xlfn.MAXIFS({du},{crit}))'
        ws[C('sz')[1:]] = (f'=IF(AND({C("name")}<>"",OR({C("nz")}>0,报_汇总全部=1),OR(报_汇总项目="",{C("item")}=报_汇总项目)),1,0)')
        prev = lambda k: f'+{c[k]}{rr - 1}' if i > 1 else ''
        ws[C('cz')[1:]] = f'={C("sz")}{prev("cz")}'
        y0, y1 = f'{s0}+DATE(报_选年,1,1)*{KEY_D}', f'{s0}+DATE(报_选年+1,1,1)*{KEY_D}'
        ws[C('ny')[1:]] = f'=IF({C("any")}=0,0,COUNTIFS({key},">="&{y0},{key},"<"&{y1}))'
        ws[C('sy')[1:]] = f'=IF(AND({C("ny")}>0,OR(报_月度项目="",{C("item")}=报_月度项目)),1,0)'
        ws[C('cy')[1:]] = f'={C("sy")}{prev("cy")}'
        ws[C('has')[1:]] = f'=IF({C("name")}<>"",1,0)'
        ws[C('ch')[1:]] = f'={C("has")}{prev("ch")}'
        ws[C('lname')[1:]] = f'=IFERROR(INDEX({lb(c["name"])},MATCH({i},{lb(c["ch"])},0))&"","")'
    for j in range(1, N_XM + 1):
        rr = L0 + j - 1
        C = lambda k: f'${c[k]}{rr}'
        ws[C('xm')[1:]] = f'=TRIM({r.item(j)}&"")'
        ws[C('xmh')[1:]] = f'=IF({C("xm")}<>"",1,0)'
        ws[C('xmc')[1:]] = f'={C("xmh")}' + (f'+{c["xmc"]}{rr - 1}' if j > 1 else '')
        xr = f"'{LB}'!${c['xm']}${L0}:${c['xm']}${L0 + N_XM - 1}"
        xc = f"'{LB}'!${c['xmc']}${L0}:${c['xmc']}${L0 + N_XM - 1}"
        ws[C('xml')[1:]] = f'=IFERROR(INDEX({xr},MATCH({j},{xc},0))&"","")'
    helper(ws, L0 - 2, c['lname'], f'=MAX({lb(c["ch"])})', INT)
    helper(ws, L0 - 2, c['xml'], f"=MAX('{LB}'!${c['xmc']}${L0}:${c['xmc']}${L0 + N_XM - 1})", INT)
    nm('报_供应商下拉', f"OFFSET('{LB}'!${c['lname']}${L0},0,0,MAX(1,'{LB}'!${c['lname']}${L0 - 2}),1)")
    nm('报_项目下拉', f"OFFSET('{LB}'!${c['xml']}${L0},0,0,MAX(1,'{LB}'!${c['xml']}${L0 - 2}),1)")
    ROWS['lb'] = dict(c)


# ───────────────────────────── 首页
def sheet_home(ws, r):
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 26, 'B': 9, 'C': 9, 'D': 16, 'E': 16, 'F': 16, 'G': 14, 'H': 16, 'I': 3, 'J': 28, 'K': 12})
    ws.merge_cells('A1:K1')
    t = ws['A1']
    t.value = '=IF(报_公司="","",报_公司&"  ")&"供应商来货对账"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 28
    note(ws, '选起止日期（空着＝最后一笔来货那个月的 1 号到月底；只填起始＝到最后一笔那个月的月底），下面是这段期间的合计和按项目汇总。'
             '【供应商汇总】看每一家，【供应商明细】出对账单，【月度汇总】看每个月。数字都从录入本【进货明细】来（红字的行不算）。', 'K', height=36)
    label(ws, 'A4', '起始日期')
    sel(ws, 'B4', DATE)
    ws.merge_cells('B4:C4')
    label(ws, 'D4', '截止日期')
    sel(ws, 'E4', DATE)
    ws.merge_cells('F4:K4')
    p = ws['F4']
    p.value = ('=IF(报_首页起=0,"录入本【进货明细】还没有算得进来的行",'
               '"这段期间："&TEXT(报_首页起,"yyyy-mm-dd")&" 至 "&TEXT(报_首页止,"yyyy-mm-dd")'
               '&IF(AND(NOT(ISNUMBER($B$4)),NOT(ISNUMBER($E$4))),"（空着＝最后一笔来货那个月）",""))')
    p.font, p.alignment = F_TOTAL, A_VC
    section(ws, 6, '① 这段期间')
    key = r.jh('key')
    items = [('有来货的供应商（家）', f'=COUNTIF({lb("J")},">0")', INT),
             ('来货笔数', f'=SUM({lb("J")})', INT),
             ('来货金额（正数加起来）', f'=SUM({lb("K")})', MONEY),
             ('退货、扣款（负数加起来）', f'=SUM({lb("L")})', MONEY),
             ('对账金额', f'=SUM({lb("M")})', MONEY),
             ('税额（对账金额×各家的税点）', f'=SUM({lb("N")})', MONEY),
             ('含税金额', '=D11+D12', MONEY),
             ('核对（应该是 0）', f'=ROUND(D11-SUMIFS({r.jh("amt")},{r.jh("du")},">="&报_首页起,{r.jh("du")},"<="&报_首页止,'
                               f'{r.jh("ok")},1),2)', MONEY)]
    for n_, (lab, f, fmt) in enumerate(items):
        rr = 7 + n_
        plain(ws, rr, 'A', lab)
        cell = total(ws, rr, 'D', f, fmt) if lab in ('对账金额', '含税金额') else auto(ws, rr, 'D', f, fmt)
    ROWS['home'] = dict(n=7, cnt=8, pos=9, neg=10, net=11, tax=12, gross=13, chk=14)
    cf_bad(ws, 'D14', 'ABS($D$14)>=0.005')
    ws.merge_cells('F6:H6')
    section(ws, 6, '③ 录入本检查', 'F')
    chk = [('进货明细算进报表的笔数', '=报_笔数', INT, None), ('进货明细红字的行（不算）', '=报_红字', INT, 'bad'),
           ('进货明细「注意」的行', '=报_注意', INT, 'remind'), ('供应商（家）', '=报_供应商家数', INT, None),
           ('供应商红字的行', '=报_供应商红字', INT, 'bad'), ('最早来货日期', '=IF(报_最早日=0,"",报_最早日)', DATE, None),
           ('最后来货日期', '=IF(报_最后日=0,"",报_最后日)', DATE, None)]
    for n_, (lab, f, fmt, kind) in enumerate(chk):
        rr = 7 + n_
        ws.merge_cells(f'F{rr}:G{rr}')
        plain(ws, rr, 'F', lab)
        auto(ws, rr, 'H', f, fmt)
        if kind == 'bad':
            cf_bad(ws, f'H{rr}', f'N($H${rr})>0')
        elif kind == 'remind':
            cf_remind(ws, f'H{rr}', f'N($H${rr})>0')
    ROWS['chk'] = dict(cnt=7, red=8, warn=9, gy=10, gyred=11, dmin=12, dmax=13)
    section(ws, 6, '去', 'J')
    for n_, (text, target) in enumerate([('→ 供应商汇总', HZ), ('→ 供应商明细（对账单）', MX), ('→ 月度汇总', YD), ('→ 使用说明', SM)]):
        jump(ws, 7 + n_, 'J', text, f"'{target}'!A1")
    section(ws, 15, '② 按项目（项目在录入本【基础资料】② 设，【供应商】选）')
    heads(ws, 16, 'A', ['项目', '家数', '笔数', '来货金额', '退货、扣款', '对账金额', '税额', '含税金额'], height=24)
    cols = dict(n='B', cnt='C', pos='D', neg='E', net='F', tax='G', gross='H')
    src = dict(cnt='J', pos='K', neg='L', net='M', tax='N')
    xl = f"'{LB}'!${LBc['xml']}${L0}:${LBc['xml']}${L0 + N_XM - 1}"
    for k, rr in (('合计', 17), ('其他', 18)):
        total(ws, rr, 'A', '合计' if k == '合计' else '其他（没填项目，或者不在【基础资料】的清单里）')
        ws.cell(rr, 1).alignment = A_WRAP
    for kk, cl in cols.items():
        fmt = INT if kk in ('n', 'cnt') else MONEY
        if kk == 'n':
            total(ws, 17, cl, f'=COUNTIF({lb("J")},">0")', fmt)
        elif kk == 'gross':
            total(ws, 17, cl, '=F17+G17', fmt)
        else:
            total(ws, 17, cl, f'=SUM({lb(src[kk])})', fmt)
        total(ws, 18, cl, f'=ROUND({cl}17-SUM({cl}{XM_R0}:{cl}{XM_R0 + N_XM - 1}),2)', fmt)
    ws.row_dimensions[18].height = 30
    for j in range(1, N_XM + 1):
        rr = XM_R0 + j - 1
        nm_ = f'$A{rr}'
        ws[f'A{rr}'] = f'=INDEX({xl},{j})&""'
        crit = f'{lb("C")},{esc(nm_)}'
        ws[f'B{rr}'] = f'=IF({nm_}="","",COUNTIFS({crit},{lb("J")},">0"))'
        for kk in ('cnt', 'pos', 'neg', 'net', 'tax'):
            ws[f'{cols[kk]}{rr}'] = f'=IF({nm_}="","",SUMIF({crit},{lb(src[kk])}))'
        ws[f'H{rr}'] = f'=IF({nm_}="","",F{rr}+G{rr})'
        for cl in 'BC':
            ws[f'{cl}{rr}'].number_format = INT
        for cl in 'DEFGH':
            ws[f'{cl}{rr}'].number_format = MONEY
        for cl in 'ABCDEFGH':
            ws[f'{cl}{rr}'].font = F_PLAIN
    lined(ws, f'A{XM_R0}:H{XM_R0 + N_XM - 1}', f'$A{XM_R0}<>""')
    ROWS['home_xm'] = dict(r_tot=17, r_oth=18, r0=XM_R0, cols=cols)
    ws.freeze_panes = 'A5'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    # 隐藏的名称格（Y:Z）
    s = lambda k: r.setting(k)
    hp = lambda k: r.helper(k)
    items = [('报_公司', f'=TRIM({s("name")}&"")', GEN), ('报_制单', f'=TRIM({s("maker")}&"")', GEN),
             ('报_说明', f'=TRIM({s("foot")}&"")', GEN),
             ('报_最后日', f'=N({hp("最后记录日")})', DATE), ('报_最早日', f'=N({hp("最早记录日")})', DATE),
             ('报_笔数', f'=N({hp("进货笔数")})', INT), ('报_红字', f'=N({hp("进货红字")})', INT), ('报_注意', f'=N({hp("进货注意")})', INT),
             ('报_供应商红字', f'=N({hp("供应商红字")})', INT), ('报_供应商家数', f'=N({hp("供应商家数")})', INT),
             ('报_首页起', '=IF(ISNUMBER($B$4),INT($B$4),IF(报_最后日>0,DATE(YEAR(报_最后日),MONTH(报_最后日),1),0))', DATE),
             ('报_首页止', '=IF(ISNUMBER($E$4),INT($E$4),IF(报_最后日>0,MAX(报_首页起,EOMONTH(报_最后日,0)),报_首页起))', DATE)]
    hidden_names(ws, items, 'Y', 'Z')


# ───────────────────────────── 供应商汇总
HZc = dict(seq='A', item='B', name='C', n='D', pos='E', neg='F', net='G', rate='H', tax='I', gross='J', dmin='K', dmax='L', way='M',
           payee='N', acct='O', bank='P', i='R')
HZ_SEL = dict(a='C3', b='F3', item='H3', all='K3')


def sheet_hz(ws, r):
    ws.sheet_properties.tabColor = TAB_BLUE
    c = HZc
    widths(ws, {'A': 6, 'B': 16, 'C': 22, 'D': 7, 'E': 15, 'F': 14, 'G': 15, 'H': 8, 'I': 13, 'J': 15, 'K': 11, 'L': 11, 'M': 11,
                'N': 32, 'O': 25, 'P': 34, 'Q': 2, 'R': 6})
    ws.merge_cells('A1:P1')
    t = ws['A1']
    t.value = '=IF(报_公司="","",报_公司&"  ")&"供应商对账汇总"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 28
    note(ws, '黄格可以另选：起止日期（空着＝首页的期间）、项目（空着＝全部）、列出（空着＝只列有来货的；选「全部供应商」连这段期间没来货的也列）。'
             '对账金额＝来货＋退货扣款；税额＝对账金额×【供应商】的税点（四舍五入到分）；含税金额＝对账金额＋税额。', 'P', height=36)
    label(ws, 'B3', '起始日期')
    sel(ws, HZ_SEL['a'], DATE)
    ws.merge_cells('D3:E3')
    label(ws, 'D3', '截止日期')
    sel(ws, HZ_SEL['b'], DATE)
    label(ws, 'G3', '项目')
    sel(ws, HZ_SEL['item'])
    ws.merge_cells('H3:I3')
    label(ws, 'J3', '列出')
    sel(ws, HZ_SEL['all'])
    ws.merge_cells('K3:L3')
    ws.merge_cells('M3:P3')
    p = ws['M3']
    p.value = ('=IF(报_汇总起=0,"","期间："&TEXT(报_汇总起,"yyyy-mm-dd")&" 至 "&TEXT(报_汇总止,"yyyy-mm-dd")'
               '&"，共 "&MAX('f"{lb(LBc['cz'])}"')&" 家")')
    p.font, p.alignment = F_TOTAL, A_VC
    dv_list(ws, '=报_项目下拉', HZ_SEL['item'], allow_blank=True)
    dv_list(ws, '有来货的,全部供应商', HZ_SEL['all'])
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
    heads(ws, 4, 'A', ['序号', '项目', '供应商名称', '笔数', '来货金额', '退货、扣款', '对账金额', '税点', '税额', '含税金额', '最早来货',
                       '最近来货', '结算方式', '收款单位', '账号', '开户行'], height=30)
    head(ws, 4, c['i'], '序', helper=True)
    # 第 5 列合计
    total(ws, 5, c['name'], f'="合计（"&MAX({lb(LBc["cz"])})&" 家）"')
    for k in ('n', 'pos', 'neg', 'net', 'tax', 'gross'):
        cl = c[k]
        total(ws, 5, cl, f'=SUM({cl}{H0}:{cl}{H1})', INT if k == 'n' else MONEY)
    for k in ('seq', 'item', 'rate', 'dmin', 'dmax', 'way', 'payee', 'acct', 'bank'):
        total(ws, 5, c[k])
    srcs = dict(item='item', name='name', n='nz', pos='pz', neg='gz', net='mz', rate='tax', tax='tz', dmin='dmin', dmax='dmax',
                way='way', payee='payee', acct='acct', bank='bank')
    fmts = dict(n=INT, pos=MONEY, neg=MONEY, net=MONEY, rate=RATE, tax=MONEY, gross=MONEY, dmin=DATE, dmax=DATE)
    for k_ in range(1, N_GY + 1):
        rr = H0 + k_ - 1
        I = f'${c["i"]}{rr}'
        helper(ws, rr, c['i'], f'=IFERROR(MATCH({k_},{lb(LBc["cz"])},0),0)', INT)
        ws[f'{c["seq"]}{rr}'] = f'=IF({I}=0,"",{k_})'
        for k, sk in srcs.items():
            v = f'INDEX({lb(LBc[sk])},{I})'
            if k in ('dmin', 'dmax'):
                v = f'IF({v}=0,"",{v})'
            ws[f'{c[k]}{rr}'] = f'=IF({I}=0,"",{v})'
        ws[f'{c["gross"]}{rr}'] = f'=IF({I}=0,"",{c["net"]}{rr}+{c["tax"]}{rr})'
        for k, fmt in fmts.items():
            ws[f'{c[k]}{rr}'].number_format = fmt
        for k in c:
            if k != 'i':
                ws[f'{c[k]}{rr}'].font = F_PLAIN
    lined(ws, f'A{H0}:P{H1}', f'${c["i"]}{H0}>0')
    cf_bad(ws, f'{c["net"]}{H0}:{c["net"]}{H1}', f'AND(${c["i"]}{H0}>0,${c["net"]}{H0}<0)')
    ws.column_dimensions[c['i']].hidden = True
    ws.freeze_panes = f'D{H0}'
    ws.auto_filter.ref = f'A4:P{H1}'
    helper(ws, 2, 'T', f'=MAX({H0 - 1},{H0 - 1}+MAX({lb(LBc["cz"])}))', INT)
    ws.column_dimensions['T'].hidden = True
    PRINT[HZ] = f"'{HZ}'!$A$1:INDEX('{HZ}'!$P$1:$P${H1},'{HZ}'!$T$2)"
    ws.print_title_rows = '4:5'
    setup_print(ws)
    items = [('报_汇总起', f"=IF(ISNUMBER({pos_of(HZ, HZ_SEL['a'])}),INT({pos_of(HZ, HZ_SEL['a'])}),报_首页起)", DATE),
             ('报_汇总止', f"=IF(ISNUMBER({pos_of(HZ, HZ_SEL['b'])}),INT({pos_of(HZ, HZ_SEL['b'])}),"
                         f"IF(ISNUMBER({pos_of(HZ, HZ_SEL['a'])}),MAX(报_汇总起,报_首页止),报_首页止))", DATE),
             ('报_汇总项目', f"=TRIM({pos_of(HZ, HZ_SEL['item'])}&\"\")", GEN),
             ('报_汇总全部', f"=IF(TRIM({pos_of(HZ, HZ_SEL['all'])}&\"\")=\"全部供应商\",1,0)", INT),
             ('报_汇总首', f'=IFERROR(MATCH(1,{lb(LBc["cz"])},0),0)', INT)]
    hidden_names(ws, items, 'V', 'W')
    ROWS['hz'] = dict(c=c, sel=HZ_SEL)


def setup_print(ws, landscape=True):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


# ───────────────────────────── 月度汇总
YDc = dict(seq='A', item='B', name='C', y='P', n='Q', i='S')
YD_SEL = dict(year='C3', item='F3')


def sheet_yd(ws, r):
    ws.sheet_properties.tabColor = TAB_PURPLE
    c = YDc
    widths(ws, {'A': 6, 'B': 16, 'C': 22, **{CL(4 + m): 14 for m in range(12)}, 'P': 15, 'Q': 7, 'R': 2, 'S': 6})
    ws.merge_cells('A1:Q1')
    t = ws['A1']
    t.value = '=IF(报_公司="","",报_公司&"  ")&"供应商月度汇总（"&报_选年&"年）"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[1].height = 28
    note(ws, '黄格：年份（空着＝最后一笔来货那年）、项目（空着＝全部）。每一家每个月的对账金额（来货＋退货扣款，不含税），只列这一年有来货的。', 'Q',
         height=30)
    label(ws, 'B3', '年份')
    sel(ws, YD_SEL['year'], '0"年"')
    ws.merge_cells('D3:E3')
    label(ws, 'D3', '项目')
    sel(ws, YD_SEL['item'])
    ws.merge_cells('F3:H3')
    ws.merge_cells('I3:Q3')
    p = ws['I3']
    p.value = f'=报_选年&"年，共 "&MAX({lb(LBc["cy"])})&" 家"'
    p.font, p.alignment = F_TOTAL, A_VC
    dv_list(ws, '=报_项目下拉', YD_SEL['item'])
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
    heads(ws, 4, 'A', ['序号', '项目', '供应商名称'] + [f'{m}月' for m in range(1, 13)] + ['全年合计', '笔数'], height=26)
    head(ws, 4, c['i'], '序', helper=True)
    total(ws, 5, c['name'], f'="合计（"&MAX({lb(LBc["cy"])})&" 家）"')
    total(ws, 5, 'A')
    total(ws, 5, 'B')
    for m in range(1, 14):
        cl = CL(3 + m)
        total(ws, 5, cl, f'=SUM({cl}{H0}:{cl}{H1})', MONEY)
    total(ws, 5, c['n'], f'=SUM({c["n"]}{H0}:{c["n"]}{H1})', INT)
    mk, amt = r.jh('mk'), r.jh('amt')
    for k_ in range(1, N_GY + 1):
        rr = H0 + k_ - 1
        I = f'${c["i"]}{rr}'
        helper(ws, rr, c['i'], f'=IFERROR(MATCH({k_},{lb(LBc["cy"])},0),0)', INT)
        ws[f'A{rr}'] = f'=IF({I}=0,"",{k_})'
        ws[f'B{rr}'] = f'=IF({I}=0,"",INDEX({lb(LBc["item"])},{I}))'
        ws[f'C{rr}'] = f'=IF({I}=0,"",INDEX({lb(LBc["name"])},{I}))'
        for m in range(1, 13):
            cl = CL(3 + m)
            ws[f'{cl}{rr}'] = f'=IF({I}=0,"",SUMIF({mk},{I}*1000000+报_选年*100+{m},{amt}))'
            ws[f'{cl}{rr}'].number_format = MONEYZ
        ws[f'P{rr}'] = f'=IF({I}=0,"",SUM(D{rr}:O{rr}))'
        ws[f'P{rr}'].number_format = MONEYZ
        ws[f'Q{rr}'] = f'=IF({I}=0,"",INDEX({lb(LBc["ny"])},{I}))'
        ws[f'Q{rr}'].number_format = INT
        for cl in ['A', 'B', 'C'] + [CL(3 + m) for m in range(1, 15)]:
            ws[f'{cl}{rr}'].font = F_PLAIN
    lined(ws, f'A{H0}:Q{H1}', f'${c["i"]}{H0}>0')
    ws.column_dimensions[c['i']].hidden = True
    ws.freeze_panes = f'D{H0}'
    ws.auto_filter.ref = f'A4:Q{H1}'
    helper(ws, 2, 'U', f'=MAX({H0 - 1},{H0 - 1}+MAX({lb(LBc["cy"])}))', INT)
    ws.column_dimensions['U'].hidden = True
    PRINT[YD] = f"'{YD}'!$A$1:INDEX('{YD}'!$Q$1:$Q${H1},'{YD}'!$U$2)"
    ws.print_title_rows = '4:5'
    setup_print(ws)
    items = [('报_选年', f"=IF(ISNUMBER({pos_of(YD, YD_SEL['year'])}),INT({pos_of(YD, YD_SEL['year'])}),"
                       f"IF(报_最后日>0,YEAR(报_最后日),{2026}))", INT),
             ('报_月度项目', f"=TRIM({pos_of(YD, YD_SEL['item'])}&\"\")", GEN)]
    hidden_names(ws, items, 'W', 'X')
    ROWS['yd'] = dict(c=c, sel=YD_SEL)


# ───────────────────────────── 供应商明细（对账单）
MXc = dict(seq='A', date='B', doc='C', style='D', name='E', color='F', pcs='G', qty='H', sqty='I', unit='J', price='K', amt='L', note='M',
           k='O', seg='P', key='Q', ridx='R')
MX_SEL = dict(sup='B3', a='F3', b='H3')
SEG = dict(none=0, line=1, tot=2, part=3, tax=4, gross=5, upper=6, blank=7, sign=8)


def sheet_mx(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = MXc
    widths(ws, {'A': 10, 'B': 11, 'C': 19, 'D': 11, 'E': 34, 'F': 13, 'G': 9, 'H': 12, 'I': 11, 'J': 6, 'K': 9, 'L': 15, 'M': 26,
                'N': 2, 'O': 6, 'P': 5, 'Q': 16, 'R': 7})
    ws.merge_cells('A1:M1')
    t = ws['A1']
    t.value = '=IF(报_公司="","",报_公司&"  ")&"供应商对账单"'
    t.font, t.fill, t.alignment = F_TITLE, FILL_TITLE, Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    note(ws, f'黄格：供应商（空着＝【供应商汇总】的第一家）、起止日期（空着＝首页的期间）。按日期排，同一天按录的先后；最多列 {N_MX:,} 笔。'
             '下面是合计、税额、含税合计、大写和签字栏，可以直接打印（只印到签字那一行）。', 'M', height=30)
    label(ws, 'A3', '供应商')
    sel(ws, MX_SEL['sup'])
    ws.merge_cells('B3:D3')
    label(ws, 'E3', '起止日期')
    sel(ws, MX_SEL['a'], DATE)
    ws['G3'] = '至'
    ws['G3'].alignment = CENTER
    sel(ws, MX_SEL['b'], DATE)
    ws.merge_cells('H3:I3')
    ws.merge_cells('J3:M3')
    h = ws['J3']
    h.value = (f'=IF(报_明细序=-1,"供应商不在【供应商】表里（名称要一模一样）",IF(报_明细序=0,"还没有供应商",'
               f'"共 "&报_明细笔数&" 笔"&IF(报_明细笔数>{N_MX},"，只列前 {N_MX:,} 笔（缩短日期再看）","")))')
    h.font, h.alignment = F_WARN, A_VC
    dv_list(ws, '=报_供应商下拉', MX_SEL['sup'])
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
        d_.error = '不在【供应商】表里'
    LB_ = lambda k: f'IF(报_明细序>0,INDEX({lb(LBc[k])},报_明细序),"")'
    info = [(4, [('A', '供应商：', None), ('B', f'={LB_("name")}', 'B4:E4'), ('F', '项目：', None), ('G', f'={LB_("item")}', 'G4:H4'),
                 ('I', '结算方式：', None), ('J', f'={LB_("way")}', 'J4:K4'), ('L', '税点：', None),
                 ('M', '=IF(报_明细序<=0,"",IF(报_明细税点>0,ROUND(报_明细税点*100,4)&"%","（不加税）"))', None)]),
            (5, [('A', '收款单位：', None), ('B', f'={LB_("payee")}', 'B5:E5'), ('F', '账号：', None), ('G', f'={LB_("acct")}', 'G5:H5'),
                 ('I', '开户行：', None), ('J', f'={LB_("bank")}', 'J5:M5')]),
            (6, [('A', '对账期间：', None), ('B', '=IF(报_明细序<=0,"",TEXT(报_明细起,"yyyy-mm-dd")&" 至 "&TEXT(报_明细止,"yyyy-mm-dd"))', 'B6:E6'),
                 ('F', '说明：', None), ('G', '=报_说明', 'G6:M6')])]
    for rr, cells in info:
        for cl, v, merge in cells:
            cell = ws[f'{cl}{rr}']
            cell.value = v
            if v.startswith('='):
                cell.font, cell.alignment = F_TOTAL, Alignment(vertical='center', wrap_text=True, shrink_to_fit=False)
            else:
                cell.font, cell.alignment = F_PLAIN, RIGHT
            if merge:
                ws.merge_cells(merge)
        ws.row_dimensions[rr].height = 20
    ws['G5'].alignment = Alignment(vertical='center', shrink_to_fit=True)
    ws.row_dimensions[6].height = 30
    heads(ws, MX_HEAD, 'A', ['序号', '日期', '单号', '款号', '品名 / 规格', '颜色 / 色号', '条数', '数量', '结算数量', '单位', '单价', '金额',
                             '备注'], height=24)
    for k, t_ in (('k', 'k'), ('seg', '段'), ('key', '键'), ('ridx', '行')):
        head(ws, MX_HEAD, c[k], t_, helper=True)
    key = r.jh('key')
    J = lambda k: r.jh(k)
    nlist = '报_明细列'
    tt = '报_明细t'
    for kk in range(1, N_MX + MX_TAIL + 1):
        rr = MX0 + kk - 1
        K, P, Q, Rr = (f'${c[x]}{rr}' for x in ('k', 'seg', 'key', 'ridx'))
        helper(ws, rr, c['k'], kk, INT)
        helper(ws, rr, c['seg'], f'=IF(报_明细序<=0,0,IF({K}<={nlist},1,IF({K}={nlist}+1,2,IF({K}={nlist}+2,3,'
                                 f'IF(AND({tt}>0,{K}={nlist}+3),4,IF(AND({tt}>0,{K}={nlist}+4),5,IF({K}={nlist}+3+{tt},6,'
                                 f'IF({K}={nlist}+4+{tt},7,IF({K}={nlist}+5+{tt},8,0)))))))))', INT)
        helper(ws, rr, c['key'], f'=IF({P}=1,SMALL({key},报_明细零+{K}),0)', '0')
        helper(ws, rr, c['ridx'], f'=IF({Q}>0,{Q}-INT({Q}/{KEY_D})*{KEY_D},0)', INT)
        ix = f'MAX(1,{Rr})'
        T = lambda k: f'INDEX({J(k)},{ix})&""'
        Nn = lambda k: f'IF(INDEX({J(k)},{ix})&""="","",N(INDEX({J(k)},{ix})))'
        ch = lambda *v: f'=CHOOSE({P}+1,' + ','.join(v) + ')'
        E_ = '""'
        body = {
            'seq': ch(E_, K, '"合计"', '"其中"', '"税额"', '"含税合计"', '"大写"', E_, '"制单："'),
            'date': ch(E_, f'INDEX({J("du")},{ix})', E_, '"来货"', '"税点"', E_, f'IF({tt}>0,"含税合计","对账金额")', E_, '报_制单'),
            'doc': ch(E_, T('doc'), E_, '报_明细来货', 'ROUND(报_明细税点*100,4)&"%"', E_, E_, E_, E_),
            'style': ch(E_, T('style'), E_, '"退货、扣款"', E_, E_, E_, E_, '"审核："'),
            'name': ch(E_, T('name'), E_, '报_明细退货', E_, E_, '报_明细大写', E_, '"供应商确认（签字盖章）："'),
            'color': ch(E_, T('color'), E_, E_, E_, E_, E_, E_, E_),
            'pcs': ch(E_, Nn('pcs'), '报_明细条数', E_, E_, E_, E_, E_, E_),
            'qty': ch(E_, Nn('qty'), '报_明细数量', E_, E_, E_, E_, E_, E_),
            'sqty': ch(E_, Nn('sqty'), '报_明细结算', E_, E_, E_, E_, E_, E_),
            'unit': ch(E_, T('unit'), E_, E_, E_, E_, E_, E_, E_),
            'price': ch(E_, Nn('price'), E_, E_, E_, E_, E_, E_, E_),
            'amt': ch(E_, f'N(INDEX({J("amt")},{ix}))', '报_明细金额', E_, '报_明细税额', '报_明细含税', E_, E_, '"日期："'),
            'note': ch(E_, T('note'), E_, E_, E_, E_, E_, E_, E_)}
        fm = dict(seq=GEN, date=DATE, doc=MONEY, style=GEN, name=MONEY, color=GEN, pcs=NUM, qty=NUM, sqty=NUM, unit=GEN, price=NUM,
                  amt=MONEY, note=GEN)
        for k, f in body.items():
            cell = ws[f'{c[k]}{rr}']
            cell.value = f
            cell.number_format = fm[k]
            cell.font = F_PLAIN
            cell.alignment = A_VC
    rng_ = f'A{MX0}:M{MX1}'
    Pa = f'${c["seg"]}{MX0}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({Pa}=2,{Pa}=5)'], border=BORDER, fill=F_TOT_FILL,
                                                    font=Font(name=FONT, bold=True)))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({Pa}=3,{Pa}=4)'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=6'], font=Font(name=FONT, bold=True)))
    for k in ('k', 'seg', 'key', 'ridx'):
        ws.column_dimensions[c[k]].hidden = True
    ws.freeze_panes = f'A{MX0}'
    helper(ws, 2, 'T', f'=IF(报_明细序<=0,{MX_HEAD},{MX0 - 1}+报_明细列+5+报_明细t)', INT)
    ws.column_dimensions['T'].hidden = True
    PRINT[MX] = f"'{MX}'!$A$1:INDEX('{MX}'!$M$1:$M${MX1},'{MX}'!$T$2)"
    ws.print_title_rows = f'{MX_HEAD}:{MX_HEAD}'
    setup_print(ws)
    lo, hi = '报_明细lo', '报_明细hi'
    crit = f'{key},">="&{lo},{key},"<"&{hi}'
    sup = pos_of(MX, MX_SEL['sup'])
    a, b = pos_of(MX, MX_SEL['a']), pos_of(MX, MX_SEL['b'])
    items = [('报_明细序', f'=IF(TRIM({sup}&"")="",IF(报_汇总首>0,报_汇总首,IFERROR(MATCH(1,{lb(LBc["any"])},0),0)),'
                         f'IFERROR(MATCH({esc(tr(sup))},{lb(LBc["name"])},0),-1))', INT),
             ('报_明细起', f'=IF(ISNUMBER({a}),INT({a}),报_首页起)', DATE),
             ('报_明细止', f'=IF(ISNUMBER({b}),INT({b}),IF(ISNUMBER({a}),MAX(报_明细起,报_首页止),报_首页止))', DATE),
             ('报_明细lo', f'=IF(报_明细序>0,报_明细序*{KEY_S}+报_明细起*{KEY_D},0)', '0'),
             ('报_明细hi', f'=IF(报_明细序>0,报_明细序*{KEY_S}+(报_明细止+1)*{KEY_D},0)', '0'),
             ('报_明细笔数', f'=IF(报_明细序>0,COUNTIFS({crit}),0)', INT),
             ('报_明细列', f'=MIN(报_明细笔数,{N_MX})', INT),
             ('报_明细零', f'=IF(报_明细序>0,COUNTIF({key},"<"&{lo}),0)', INT),
             ('报_明细来货', f'=IF(报_明细笔数=0,0,SUMIFS({r.jh("amt")},{crit},{r.jh("amt")},">0"))', MONEY),
             ('报_明细退货', f'=IF(报_明细笔数=0,0,SUMIFS({r.jh("amt")},{crit},{r.jh("amt")},"<0"))', MONEY),
             ('报_明细金额', '=报_明细来货+报_明细退货', MONEY),
             ('报_明细税点', f'=IF(报_明细序>0,INDEX({lb(LBc["tax"])},报_明细序),0)', '0.0000'),
             ('报_明细税额', '=ROUND(报_明细金额*报_明细税点,2)', MONEY),
             ('报_明细含税', '=报_明细金额+报_明细税额', MONEY),
             ('报_明细t', '=IF(报_明细税点>0,2,0)', INT),
             ('报_明细条数', f'=IF(报_明细笔数=0,0,SUMIFS({r.jh("pcs")},{crit}))', NUM),
             ('报_明细数量', f'=IF(报_明细笔数=0,0,SUMIFS({r.jh("qty")},{crit}))', NUM),
             ('报_明细结算', f'=IF(报_明细笔数=0,0,SUMIFS({r.jh("sqty")},{crit}))', NUM),
             ('报_明细大写', f'={cn_upper("IF(报_明细t>0,报_明细含税,报_明细金额)")}', GEN)]
    hidden_names(ws, items, 'V', 'W')
    ROWS['mx'] = dict(c=c, sel=MX_SEL)


def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '使用说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    rr = 3
    for kind, text in guide93.REPORT_GUIDE:
        cell = ws.cell(rr, 2, text)
        if kind == 'h':
            cell.font = F_SECTION
            ws.row_dimensions[rr].height = 22
        else:
            cell.font = F_PLAIN
            cell.alignment = A_WRAP
            ws.row_dimensions[rr].height = max(18, 16 * (1 + len(text) // 62))
        rr += 1


def build_report(wb, ext=True):
    NAMES.clear()
    ROWS.clear()
    PRINT.clear()
    r = R(ext)
    for s in REPORT_SHEETS:
        wb.create_sheet(s)
    sheet_home(wb[HOME], r)
    sheet_hz(wb[HZ], r)
    sheet_mx(wb[MX], r)
    sheet_yd(wb[YD], r)
    sheet_sm(wb[SM])
    sheet_lb(wb[LB], r)
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(HOME)
    return wb
