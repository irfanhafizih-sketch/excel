"""Build A088-1_录入本.xlsx (entry book) for a builder who takes on works by affiliating with other companies (挂靠):
填写说明, 基础资料 (settings, 20 own accounts, 收支类别, 成本分类), 挂靠单位 (each one is also an 账户 of the 资金台帐: the money it
holds for us; fee and tax rates), 工地, 合同台账 (site, 挂靠单位, 业主, retentions, opening amounts), 往来单位, 资金台帐 (every account
mixed, running balance), 应付登记, 产值确认, 往来调整, 借款, and the two invoice sheets that take the 电子税务局 export pasted as it is.
The report book (A088-2) works out every report for the year / month picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase088 import *
from calc088 import esc, tr, idx, mkey, midx, pct, rate_of, code_of
from presets088 import *
import entry088a
import entry088b
import entry088c
import guide088


class CheckedDict(dict):
    """a dict that refuses to overwrite a key (two defined names with the same name would silently clash)"""
    def __setitem__(self, k, v):
        assert k.lower() not in {x.lower() for x in self}, f'name {k} defined twice'
        super().__setitem__(k, v)

    def update(self, other):
        for k, v in other.items():
            self[k] = v


def dyn(sh, c, r0, r1):
    """drop-down list: the column from r0 down to its last filled cell"""
    a = f'{q(sh)}${c}${r0}:${c}${r1}'
    return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,SUMPRODUCT(MAX((LEN({a})>0)*ROW({a})))-{r0 - 1}),1)'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _guide(s[SM_E])
    _jc(s[JC])
    _gk(s[GK])
    _gd(s[GD])
    entry088a.build_ht(s[HT])
    entry088a.build_dw(s[DW])
    entry088a.build_jk(s[JK])
    entry088b.build_zj(s[ZJ])
    entry088b.build_yf(s[YF])
    entry088b.build_cz(s[CZ])
    entry088b.build_wt(s[WT])
    entry088c.build_xx(s[XX])
    entry088c.build_jx(s[JX])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    assert len(MSGS) < 399, len(MSGS)
    names = CheckedDict({'提示': f"{q(MSG)}$A$2:$A$400"})
    for n_, row in HROW.items():
        names[n_] = f"{q(JC)}${HC}${row}"
    names.update({
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '全部账户': rng(JC, HX['all_name'], 5, 4 + NA + NH), '全部账户期初': rng(JC, HX['all_open'], 5, 4 + NA + NH),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, HX['cat_t'], CAT0, CAT1),
        '类别成本分类序': rng(JC, HX['cat_k'], CAT0, CAT1), '类型首个类别': rng(JC, HX['first_cat'], 5, 4 + len(CAT_TYPES)),
        '成本分类': rng(JC, KCc['name'], KC0, KC1), '成本分类类型码': rng(JC, HX['kc_t'], KC0, KC1),
    })
    for k, n_ in (('name', '挂靠单位'), ('nm_u', '挂靠开票名'), ('open', '挂靠期初'), ('vat_u', '挂靠税率'), ('vmc', '挂靠扣法码'),
                  ('fj_u', '挂靠附加'), ('yh_u', '挂靠印花'), ('qs_u', '挂靠所得税'), ('yj_u', '挂靠预缴'), ('sl_u', '挂靠水利'),
                  ('gl_u', '挂靠管理费率'), ('qt_u', '挂靠其他费率'), ('bc', '挂靠基数码'), ('su', '挂靠唯一工地')):
        names[n_] = rng(GK, GKc[k], R0, GK1)
    for k, n_ in (('name', '工地'), ('owner', '工地甲方')):
        names[n_] = rng(GD, GDc[k], R0, GD1)
    for k, n_ in (('name', '合同简称'), ('key', '合同键'), ('first', '合同首个'), ('site_i', '合同工地序'), ('own_i', '合同业主序'),
                  ('host_i', '合同挂靠序'), ('vat_u', '合同税率'), ('gl_u', '合同管理费率'), ('rp1', '合同安全比例'), ('rp2', '合同保留比例'),
                  ('rp3', '合同质量比例'), ('rp4', '合同农民工比例'), ('oh', '合同业主挂靠键')):
        names[n_] = rng(HT, HTc[k], R0, HT1)
    for k, n_ in (('name', '往来单位'), ('nm_u', '往来单位开票名'), ('tc', '往来单位类型码'), ('site_i', '往来单位默认工地序'),
                  ('cost_i', '往来单位默认成本分类序'), ('need_u', '往来单位要票'), ('term_u', '往来单位账期')):
        names[n_] = rng(DW, DWc[k], R0, DW1)
    for k, n_ in (('key', '借款键'), ('u_i', '借款单位序'), ('tc', '借款类型码')):
        names[n_] = rng(JK, JKc[k], R0, JK1)
    names.update({
        'L_账户': f'OFFSET({q(JC)}${HX["comp"]}$5,0,0,MAX(1,MAX({rng(JC, HX["cum"], 5, 4 + NA + NH)})),1)',
        'L_类别': dyn(JC, CATc['name'], CAT0, CAT1), 'L_成本分类': dyn(JC, KCc['name'], KC0, KC1),
        'L_挂靠单位': dyn(GK, GKc['name'], R0, GK1), 'L_工地': dyn(GD, GDc['name'], R0, GD1), 'L_合同': dyn(HT, HTc['name'], R0, HT1),
        'L_往来单位': dyn(DW, DWc['name'], R0, DW1), 'L_借款': dyn(JK, JKc['no'], R0, JK1),
    })
    low = [k.lower() for k in names]
    assert len(low) == len(set(low)), 'duplicate name'
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 填写说明
def _guide(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, f'{CO} · 填写说明（录入本：挂靠承接工程的账）', 'B')
    widths(ws, {'A': 4, 'B': 124})
    x = 3
    for head_, body in guide088.GUIDE_E:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 72))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'P')
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（录入本右边的余额、欠款算到这一天）。'
             '资金账户填自己的账户（公司户、个人户、微信、现金……）和开账那天的余额；挂靠单位不填在这里，填在【挂靠单位】表，资金台帐的「账户」'
             '一样可以选它（它代收、代付的钱都记在它名下）。下面「挂靠单位默认」是每家挂靠单位的费率默认值，每家可以在【挂靠单位】改。'
             '收支类别的「类型」决定资金台帐那一笔怎么算；成本分类的「类型」：工地成本、税费算工地的成本，公司费用是公司自己的开销。', 'P', height=66)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 46, 'B': 20, 'C': 2, 'D': 17, 'E': 9, 'F': 12, 'G': 15, 'H': 18, 'I': 15, 'J': 30, 'K': 2, 'L': 21, 'M': 15,
                'N': 15, 'O': 44, 'P': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, f'资金账户（自己的，最多 {NA} 个）', 'D')
    section(ws, 3, f'收支类别（资金台帐分类用，最多 {NCAT} 个）', 'L')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in RATE_KEYS:
            c.number_format = PCT2
        elif k == 'cap0':
            c.number_format = MONEY
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, NEEDS, f'B{SET["need"]}')
    dv(ws, ','.join(VMODES), f'B{SET["vmode"]}')
    dv(ws, ','.join(BASES), f'B{SET["base"]}')
    b = lambda k: f'$B${SET[k]}'
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    last_dates = ','.join(f'MAX({rng(sh, C["date_u"], R0, r1)})' for sh, C, r1 in
                          ((ZJ, ZJc, ZJ1), (YF, YFc, YF1), (CZ, CZc, CZ1), (WT, WTc, WT1), (XX, XXc, XX1), (JX, JXc, JX1)))
    helpers = [f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))',
               f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())',
               f'=IF(AND(ISNUMBER({b("term")}),N({b("term")})>=0),{b("term")},30)',
               f'=IF({tr(b("need"))}="不要",0,1)',
               f'=IF(AND(ISNUMBER({b("remind")}),N({b("remind")})>=0),{b("remind")},30)',
               f'=N({b("cap0")})',
               f'=MAX({HC}5-1,{last_dates})']
    fmts = [DATE, DATE, INT, INT, INT, MONEY, DATE]
    helper(ws, 4, HC, '自动（别改）')
    for i, (f, fm) in enumerate(zip(helpers, fmts)):
        helper(ws, 5 + i, HC, f, fm)
    tip_row = SET['base'] + 2
    plain(ws, tip_row, 'A', '设置的提示').font = F_TOTAL
    rates = [b(k) for k in RATE_KEYS]
    vm, bs, nd = tr(b('vmode')), tr(b('base')), tr(b('need'))
    auto(ws, tip_row + 1, 'A', codechain([
        (f'NOT(ISNUMBER({b("open")}))', '开账日期没填（先按 2026-01-01 算）'),
        (f'AND({tr(b("asof"))}<>"",NOT(ISNUMBER({b("asof")})))', '截止日期要填日期（空着＝今天）'),
        (f'AND({nd}<>"",{nd}<>"要",{nd}<>"不要")', '默认要发票只填 要 或 不要'),
        ('OR(' + ','.join(f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))' for x in rates + [b('term'), b('remind'), b('cap0')]) + ')',
         '费率、天数、金额要填数字'),
        (f'AND({vm}<>"",{code_of(b("vmode"), VMODES)}=0)', '增值税怎么扣只选 按发票税额、按税率、不扣'),
        (f'AND({bs}<>"",{bs}<>"含税",{bs}<>"不含税")', '开票额只选 含税 或 不含税'),
    ]))
    ws[f'A{tip_row + 1}'].alignment = A_WRAP
    ws.row_dimensions[tip_row + 1].height = 30
    tip_rules(ws, 'A', tip_row + 1, tip_row + 1)
    # 资金账户
    heads(ws, 4, ACCc['name'], ['账户名称', '类型', '所属\n（公司或人）', '期初余额\n（开账那天）', '备注', '当前余额\n（到截止日）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 5
        for k, v in zip(['name', 'type', 'owner', 'open', 'note'], p):
            inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(tr(a))})>1', '账户名称重复（台帐只算在第一个）'),
            (f'COUNTIF(挂靠单位,{esc(tr(a))})>0', '跟挂靠单位同名（资金台帐分不出是哪个，改一个名字）'),
            (f'AND({ACCc["open"]}{i}<>"",NOT(ISNUMBER({ACCc["open"]}{i})))', '期初余额要填数字'),
            (f'{tr(ACCc["type"] + str(i))}=""', '注意：类型没选'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}', stop=False)
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # combined account list (own accounts 1..NA, then the 挂靠单位) and the compact list for the drop-down
    helper(ws, 4, HX['all_name'], '全部账户')
    helper(ws, 4, HX['all_open'], '期初')
    helper(ws, 4, HX['comp'], '下拉')
    helper(ws, 4, HX['cum'], '累计')
    gk = lambda k: rng(GK, GKc[k], R0, GK1)
    for k in range(1, NA + NH + 1):
        rr = 4 + k
        if k <= NA:
            helper(ws, rr, HX['all_name'], f'={tr(ACCc["name"] + str(ACC0 + k - 1))}', None)
            helper(ws, rr, HX['all_open'], f'=N({ACCc["open"]}{ACC0 + k - 1})', MONEY)
        else:
            h = k - NA
            helper(ws, rr, HX['all_name'], f'=TRIM(INDEX({gk("name")},{h})&"")', None)
            helper(ws, rr, HX['all_open'], f'=N(INDEX({gk("open")},{h}))', MONEY)
        prev = '0' if k == 1 else f'{HX["cum"]}{rr - 1}'
        helper(ws, rr, HX['cum'], f'={prev}+IF({HX["all_name"]}{rr}<>"",1,0)', INT)
        cr = f'${HX["cum"]}$5:${HX["cum"]}${4 + NA + NH}'
        helper(ws, rr, HX['comp'], f'=IFERROR(INDEX(${HX["all_name"]}$5:${HX["all_name"]}${4 + NA + NH},MATCH({k},{cr},0))&"","")', None)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '默认成本分类', '说明', '提示'], height=36)
    helper(ws, 4, HX['cat_t'], '类型码')
    helper(ws, 4, HX['cat_k'], '成本分类序')
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(['name', 'type', 'cost', 'note'], p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t = f'{HX["cat_t"]}{i}'
        helper(ws, i, HX['cat_t'], f'=IF({tr(a)}="",0,{code_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, HX['cat_k'], '=' + idx(f'{CATc["cost"]}{i}', '成本分类'), INT)
        kc = f'{CATc["cost"]}{i}'
        auto(ws, i, CATc['tip'], codechain([
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(tr(a))})>1', '类别重复（只认第一个）'),
            (f'{t}=0', '类型要选（收工程款、付供应商款、工地费用、公司费用、挂靠费税（实扣）、内部转账、借出款……）'),
            (f'AND({tr(kc)}<>"",{HX["cat_k"]}{i}=0)', '默认成本分类不在下面的成本分类表'),
            (f'AND({tr(kc)}<>"",{t}<>3,{t}<>4)', '注意：只有工地费用、公司费用用得到默认成本分类'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, '=L_成本分类', f'{CATc["cost"]}{CAT0}:{CATc["cost"]}{CAT1}', warn=True)
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    helper(ws, 4, HX['first_cat'], '各类型第一个类别')
    for t in range(1, len(CAT_TYPES) + 1):
        helper(ws, 4 + t, HX['first_cat'], f'=IFERROR(INDEX(类别,MATCH({t},类别类型码,0))&"","")', None)
    # 成本分类
    section(ws, KC0 - 2, f'成本分类（工地成本、税费、公司费用；最多 {NK} 个）', 'L')
    heads(ws, KC0 - 1, KCc['name'], ['成本分类', '类型', '说明', '', '提示'], height=30)
    ws.merge_cells(f'N{KC0 - 1}:O{KC0 - 1}')
    helper(ws, KC0 - 1, HX['kc_t'], '类型码')
    for i in range(KC0, KC1 + 1):
        p = COSTS[i - KC0] if i - KC0 < len(COSTS) else (None,) * 3
        for k, v in zip(['name', 'type', 'note'], p):
            inp(ws, i, KCc[k], v)
        inp(ws, i, 'O')
        ws.merge_cells(f'N{i}:O{i}')
        a = f'{KCc["name"]}{i}'
        t = f'{HX["kc_t"]}{i}'
        typ = tr(KCc['type'] + str(i))
        helper(ws, i, HX['kc_t'], f'=IF({tr(a)}="",0,IF({typ}="",1,{code_of(KCc["type"] + str(i), COST_KINDS)}))', INT)
        auto(ws, i, KCc['tip'], codechain([
            (f'COUNTIF(${KCc["name"]}${KC0}:${KCc["name"]}${KC1},{esc(tr(a))})>1', '成本分类重复（只认第一个）'),
            (f'{t}=0', '类型只选 工地成本、税费、公司费用'),
            (f'{typ}=""', '注意：类型没选（算工地成本）'),
        ], empty_if=f'{tr(a)}=""'))
    dv(ws, ','.join(COST_KINDS), f'{KCc["type"]}{KC0}:{KCc["type"]}{KC1}')
    tip_rules(ws, KCc['tip'], KC0, KC1)
    for c in (HC, HX['cat_t'], HX['cat_k'], HX['kc_t'], HX['all_name'], HX['all_open'], HX['comp'], HX['cum'], HX['first_cat']):
        ws.column_dimensions[c].hidden = True
    # rows high enough for the longest wrapped text in them (the 设置 labels, the 收支类别 notes)
    lines = {}
    for k, row in SET.items():
        lines[row] = max(lines.get(row, 1), -(-len(SET_LABELS[k]) // 23))
    for i, p in enumerate(CATS):
        if p[3]:
            lines[CAT0 + i] = max(lines.get(CAT0 + i, 1), -(-len(p[3]) // 22))
    for row, n in lines.items():
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 16 if n <= 1 else 15 * n + 2)
    for i, p in enumerate(COSTS):
        if p[2] and len(p[2]) > 28:
            ws.row_dimensions[KC0 + i].height = 30


# ===================================================================== 挂靠单位
def _gk(ws):
    C = GKc
    last = list_sheet(ws, GK_SPEC, C, GK_INPUT, GK_HIDDEN, GK1, f'{CO} · 挂靠单位（我们挂靠的公司：一家一行）',
                      '每一家挂靠的公司一行（名称用平常叫的简称，开票名称填它开发票的全称：贴进来的销项发票按销方名称对它）。它也是资金台帐的一个「账户」：'
                      '业主付给它的工程款、我们打给它的钱记收入，它替我们付的供应商款、扣的管理费税费、转回给我们的钱记支出，右边的账上余额就是它手上还有我们多少钱。'
                      '管理费、税费按开票额算，每家标准不一样：淡绿格是【基础资料】的默认，这家不一样就直接改（13% 填 13% 或 0.13 都可以）。'
                      '增值税：按发票税额＝发票上的税额；按税率＝价税合计÷(1＋合同的税率)×税率；不扣＝0。附加税按增值税算，其他按开票额（含税或不含税）算。'
                      '应扣未扣＝按开票算应该扣的－它已经扣的；还欠我们＝账上余额－应扣未扣。',
                      {'name': 16, 'inv_name': 26, 'vat': 8, 'vmode': 14, 'fj': 8, 'yh': 8, 'qs': 9, 'yj': 9, 'sl': 9, 'gl': 8, 'qt': 8,
                       'base': 10, 'open': 15, 'contact': 9, 'note': 16, 'bal': 14, 'due': 14, 'ded': 13, 'undue': 13, 'net': 15,
                       'nct': 7, 'tip': 36},
                      'B4', TAB_GRAY, note_h=78, hdr_h=76, fmts={'open': MONEY})
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    xx = lambda k: rng(XX, XXc[k], R0, XX1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    upto = lambda rg: f'{rg},"<="&截止'
    for r in range(R0, GK1 + 1):
        c = lambda k: f'{C[k]}{r}'
        h = r - R0 + 1
        n = c('name')
        used = f'{tr(n)}<>""'
        for k, setk in (('vat', 'vat'), ('fj', 'fj'), ('yh', 'yh'), ('qs', 'qs'), ('yj', 'yj'), ('sl', 'sl'), ('gl', 'gl'), ('qt', 'qt')):
            calc_cell(ws, r, C[k], f"=IF({used},'{JC}'!$B${SET[setk]},\"\")", PCT2)
        calc_cell(ws, r, C['vmode'], f"=IF({used},'{JC}'!$B${SET['vmode']}&\"\",\"\")", GEN)
        calc_cell(ws, r, C['base'], f"=IF({used},'{JC}'!$B${SET['base']}&\"\",\"\")", GEN)
        f = {
            'nm_u': f'=IF({tr(n)}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))',
            'len': f'=LEN({tr(n)})',
            'vat_u': f'=IF(ISNUMBER({rate_of(c("vat"))}),{rate_of(c("vat"))},0)',
            'vmc': f'=IF({code_of(c("vmode"), VMODES)}=0,1,{code_of(c("vmode"), VMODES)})',
            'bc': f'=IF({tr(c("base"))}="不含税",2,1)',
            's1': f'=IFERROR(INDEX(合同工地序,MATCH({h},合同挂靠序,0)),0)',
            'su': f'=IF({c("s1")}=0,0,IF(COUNTIFS(合同挂靠序,{h},合同首个,1,合同工地序,"<>"&{c("s1")})=0,{c("s1")},0))',
            'bal': (f'=IF({tr(n)}="","",ROUND(N({c("open")})+SUMIFS({zj("net")},{zj("acct_i")},{HOFF + h},{upto(zj("date_u"))})'
                    f'-SUMIFS({zj("net")},{zj("peer_i")},{HOFF + h},{upto(zj("date_u"))}),2))'),
            'due': (f'=IF({tr(n)}="","",ROUND(SUMIFS({xx("fee")},{xx("ch")},{h},{xx("use")},1,{upto(xx("date_u"))})'
                    f'+SUMIFS({wt("e_fee")},{wt("ch")},{h},{upto(wt("date_u"))}),2))'),
            'ded': f'=IF({tr(n)}="","",ROUND(-SUMIFS({zj("net")},{zj("cls")},5,{zj("gh")},{h},{upto(zj("date_u"))}),2))',
            'undue': f'=IF({tr(n)}="","",ROUND({c("due")}-{c("ded")},2))',
            'net': f'=IF({tr(n)}="","",ROUND({c("bal")}-{c("undue")},2))',
            'nct': f'=IF({tr(n)}="","",COUNTIFS(合同挂靠序,{h},合同首个,1))',
        }
        for k in ('fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt'):
            f[k + '_u'] = f'={pct(c(k))}'
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${GK1}'
        bad_rate = 'OR(' + ','.join(f'AND({tr(c(k))}<>"",NOT(ISNUMBER({c(k)})))' for k in ('fj', 'yh', 'qs', 'yj', 'sl', 'gl', 'qt')) + ')'
        f['tip'] = codechain([
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '名称重复（只认第一个）'),
            (f'COUNTIF(账户,{esc(tr(n))})>0', '跟【基础资料】的资金账户同名（资金台帐分不出是哪个，改一个名字）'),
            (f'AND({tr(c("vat"))}<>"",NOT(ISNUMBER({rate_of(c("vat"))})))', '增值税率要填数字（9% 这样）'),
            (bad_rate, '费率要填数字（1% 这样）'),
            (f'AND({tr(c("vmode"))}<>"",{code_of(c("vmode"), VMODES)}=0)', '增值税怎么扣只选 按发票税额、按税率、不扣'),
            (f'AND({tr(c("base"))}<>"",{tr(c("base"))}<>"含税",{tr(c("base"))}<>"不含税")', '开票额只选 含税 或 不含税'),
            (f'AND({c("open")}<>"",NOT(ISNUMBER({c("open")})))', '期初余额要填数字'),
            (wild(n), WILD_NOTE),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', '注意：开票名称跟别的挂靠单位一样（发票只认第一个）'),
            (f'{c("nct")}=0', '注意：还没有合同（【合同台账】的挂靠单位选它）'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, GK_HIDDEN, {'nm_u': None, 'vat_u': PCT2, 'fj_u': PCT2, 'yh_u': PCT2, 'qs_u': PCT2, 'yj_u': PCT2, 'sl_u': PCT2,
                                    'gl_u': PCT2, 'qt_u': PCT2, 'bal': MONEY, 'due': MONEY, 'ded': MONEY, 'undue': MONEY, 'net': MONEY,
                                    'nct': INT})
    finish(ws, C, GK_HIDDEN, C['tip'], GK1, last)
    print_to_last(ws, [C['name']], C['len'], last, GK1)
    dv(ws, ','.join(VMODES), f'{C["vmode"]}{R0}:{C["vmode"]}{GK1}')
    dv(ws, ','.join(BASES), f'{C["base"]}{R0}:{C["base"]}{GK1}')
    cf_bad(ws, f'{C["net"]}{R0}:{C["net"]}{GK1}', f'N(${C["net"]}{R0})<-0.005')


# ===================================================================== 工地
def _gd(ws):
    C = GDc
    last = list_sheet(ws, GD_SPEC, C, GD_INPUT, GD_HIDDEN, GD1, f'{CO} · 工地（一个工地一行）',
                      '每个工地一行，名称用平常叫的简称（合同台账、资金台帐、应付登记都选它）。甲方填业主在【往来单位】的名称：这个工地的合同，业主默认就是它。'
                      '开账以前就开工的，「开账前累计成本」可以填开账以前已经花的成本（报表本算「开工累计毛利」用）。一个工地可以有好几份合同、挂靠不同的公司，'
                      '合同都登在【合同台账】。右边灰格是到截止日期的（开票、收款含开账以前的；成本费用含挂靠单位按开票额算的管理费税费）。',
                      {'name': 16, 'full': 30, 'owner': 16, 'start': 13, 'status': 8, 'cost0': 14, 'note': 18, 'nct': 7, 'camt': 15,
                       'inv': 15, 'rcv': 15, 'cost': 15, 'gp': 15, 'tip': 36},
                      'B4', TAB_GRAY, note_h=64, hdr_h=48, fmts={'start': DATE_CN, 'cost0': MONEY})
    yf = lambda k: rng(YF, YFc[k], R0, YF1)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    wt = lambda k: rng(WT, WTc[k], R0, WT1)
    xx = lambda k: rng(XX, XXc[k], R0, XX1)
    ht = lambda k: rng(HT, HTc[k], R0, HT1)
    upto = lambda rg: f'{rg},"<="&截止'
    for r in range(R0, GD1 + 1):
        c = lambda k: f'{C[k]}{r}'
        s = r - R0 + 1
        n = c('name')
        cost = (f'SUMIFS({yf("amt_u")},{yf("s_i")},{s},{upto(yf("date_u"))})-SUMIFS({zj("net")},{zj("cls")},3,{zj("s_i")},{s},{upto(zj("date_u"))})'
                f'+SUMIFS({wt("e_cost")},{wt("s_i")},{s},{upto(wt("date_u"))})+SUMIFS({xx("fee")},{xx("s_i")},{s},{xx("use")},1,{upto(xx("date_u"))})'
                f'+SUMIFS({wt("e_fee")},{wt("s_i")},{s},{upto(wt("date_u"))})')
        f = {
            'own_i': '=' + idx(c('owner'), '往来单位'),
            'len': f'=LEN({tr(n)})',
            'nct': f'=IF({tr(n)}="","",COUNTIFS(合同工地序,{s},合同首个,1))',
            'camt': f'=IF({tr(n)}="","",SUMIFS({ht("amt")},{ht("site_i")},{s},{ht("first")},1))',
            'inv': f'=IF({tr(n)}="","",SUMIFS({ht("inv")},{ht("site_i")},{s},{ht("first")},1))',
            'rcv': f'=IF({tr(n)}="","",SUMIFS({ht("rcv")},{ht("site_i")},{s},{ht("first")},1))',
            'cost': f'=IF({tr(n)}="","",ROUND({cost},2))',
            'gp': f'=IF({tr(n)}="","",ROUND({c("inv")}-SUMIFS({ht("i0")},{ht("site_i")},{s},{ht("first")},1)-{c("cost")},2))',
        }
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${GD1}'
        st = tr(c('status'))
        f['tip'] = codechain([
            (f'COUNTIF({rr("name")},{esc(tr(n))})>1', '工地名称重复（只认第一个）'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '开工日期不对（要填真的日期）'),
            (f'AND({st}<>"",{code_of(c("status"), SITE_STATES)}=0)', '状态只选 在建、完工、停工'),
            (f'AND({c("cost0")}<>"",NOT(ISNUMBER({c("cost0")})))', '开账前累计成本要填数字'),
            (f'AND({tr(c("owner"))}<>"",{c("own_i")}=0)', '注意：甲方不在【往来单位】（合同的业主带不出来）'),
            (f'AND({c("own_i")}>0,INDEX(往来单位类型码,MAX(1,{c("own_i")}))<>1)', '注意：甲方在【往来单位】的类型不是业主'),
            (f'{c("nct")}=0', '注意：还没有合同（【合同台账】的工地选它）'),
        ], empty_if=f'{tr(n)}=""')
        put(ws, r, C, f, GD_HIDDEN, {'nct': INT, 'camt': MONEY, 'inv': MONEY, 'rcv': MONEY, 'cost': MONEY, 'gp': MONEY})
    finish(ws, C, GD_HIDDEN, C['tip'], GD1, last)
    print_to_last(ws, [C['name']], C['len'], last, GD1)
    dv(ws, ','.join(SITE_STATES), f'{C["status"]}{R0}:{C["status"]}{GD1}')
    dv(ws, '=L_往来单位', f'{C["owner"]}{R0}:{C["owner"]}{GD1}', warn=True)
