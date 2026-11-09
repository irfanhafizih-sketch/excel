"""A102 甲公司 report book: 往来对账单 and 加工对账 (both printable, only the rows used are printed).
往来对账单: pick a 往来单位 and the dates (空＝首页的期间); every row that moves its 货款 (销售、采购、运费、加工费、费用登记) and every
            收付款 in date order with the running balance; a customer is shown as 应收 (正＝客户欠我们), every other party as 应付
            (正＝我们欠他).
加工对账:   pick a 加工厂 and the dates; ① each 委外加工 batch (投料、产出、损耗、出成率、加工费), ② the stone and sand of ours at its
            yard (期初、进场、产出、投料、发货、盘点、期末 in tons), ③ 应付加工费: 上期结转, 本期加工费, 费用登记, 其他往来, every payment,
            期末应付 and the 大写, signature lines."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from rbase102j import *
from ledger102j import ZD_SRC, ZD_OFF, ZK, h_parts, h_delta

LMAX = 300               # lines on one 往来对账单
LINE0 = 13               # first line row (row 11 header, row 12 上期结转)
F_BIG_TITLE = Font(name=FONT, size=16, bold=True)
A_CENTER = Alignment(horizontal='center', vertical='center')
A_RIGHT = Alignment(horizontal='right', vertical='center')


def val(rng, i):
    """the entry cell as it is (number or text); "" when it is empty"""
    return f'IF(INDEX({rng},{i})&""="","",INDEX({rng},{i}))'


def boxes_row(ws, boxes, row=7):
    for label, f, a, b, fm in boxes:
        for cc in range(CI(a), CI(b) + 1):
            head(ws, row, cc, None)
            total(ws, row + 1, cc, None, fm)
        head(ws, row, a, label)
        c_ = total(ws, row + 1, a, '=' + f, fm)
        c_.alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
        if a != b:
            ws.merge_cells(f'{a}{row}:{b}{row}')
            ws.merge_cells(f'{a}{row + 1}:{b}{row + 1}')
    ws.row_dimensions[row].height = 30
    ws.row_dimensions[row + 1].height = 22


def print_setup(ws, title_rows=None):
    if title_rows:
        ws.print_title_rows = title_rows
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def pick_row(ws, label, dd_name, last):
    c_ = plain(ws, 3, 'A', label)
    c_.font = F_TOTAL
    c_.alignment = Alignment(vertical='center', shrink_to_fit=True)
    ws.merge_cells('B3:C3')
    inp(ws, 3, 'B')
    plain(ws, 3, 'D', '起始日').font = F_TOTAL
    inp(ws, 3, 'E', None, DATE_CN)
    plain(ws, 3, 'F', '截止日').font = F_TOTAL
    inp(ws, 3, 'G', None, DATE_CN)
    ws.merge_cells(f'H3:{last}3')
    plain(ws, 3, 'H', '（日期空着＝【首页】的期间）').font = F_HELPER
    dv_list(ws, f'={dd_name}', 'B3')


# ===================================================================================== 往来对账单
def build_dz(ws, r):
    sel, d0, d1 = '选单位序', '对账起', '对账止'
    last = 'J'
    hc = ['L', 'M', 'N', 'O']            # key, src (1..7), i, seg
    lab, valc = 'Q', 'R'
    title(ws, '往来对账单（选单位和起止日期，打印给对方核对）', last)
    note(ws, '黄格选往来单位（下拉）和起止日期：单位空着＝应收账款的第一个客户，日期空着＝【首页】的期间。客户按应收看（余额正数＝客户欠我们，负数＝预收）；'
             '矿场、加工厂、车队等按应付看（余额正数＝我们欠他，负数＝我们预付）。明细按日期排：销售、采购、运费、加工费、费用登记是「本期发生」，'
             '资金台帐的收款、付款是「收付款」，右边是记到这一行的余额。直接打印：只打用到的行（每页重复表头）。', last, height=52)
    pick_row(ws, '往来单位', 'wd_list_all', last)
    g = lambda body: f'=IF({sel}=0,0,{body})'
    pre = h_parts(r, sel, lambda rng_: before(rng_, d0))
    cur = h_parts(r, sel, lambda rng_: per(rng_, d0, d1))
    goods = f'({cur["sale"]}+{cur["fyr"]}-({cur["buy"]}+{cur["bfrt"]}+{cur["sfrt"]}+{cur["fee"]}+{cur["fyp"]}))'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,wd_k_ar,0),IFERROR(MATCH(1,wd_k_ap,0),0)),IFERROR(MATCH({esc(tr("$B$3"))},wd_name,0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),起日)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),止日)', DATE),
        ('对账名称', f'=IF({sel}=0,"",INDEX(wd_name,{sel}))', None),
        ('对账全称', f'=IF({sel}=0,"",INDEX(wd_full,{sel}))', None),
        ('对账视角', f'=IF({sel}=0,1,IF(INDEX(wd_type_i,{sel})=1,1,-1))', INT),
        ('对账期初', g(f'对账视角*ROUND(INDEX(wd_h0,{sel})+{h_delta(pre)},2)'), MONEY),
        ('对账发生', g(f'对账视角*ROUND({goods},2)'), MONEY),
        ('对账收付', g(f'-对账视角*ROUND({cur["cash"]},2)'), MONEY),
        ('对账期末', '=ROUND(对账期初+对账发生-对账收付,2)', MONEY),
        ('对账吨数', g(f'SUMIFS({r.xs("qty_u")},{r.xs("cus_i")},{sel},{per(r.xs("date_u"), d0, d1)})'
                       f'+SUMIFS({r.cg("qty_u")},{r.cg("sup_i")},{sel},{per(r.cg("date_u"), d0, d1)})'), TONF),
        ('对账笔数', '=COUNT(zd_key)', INT),
        ('对账列数', f'=MIN(对账笔数,{LMAX})', INT),
        ('对账打印止', f'={LINE0 - 1}+对账列数+4', INT),
    ]
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['dz'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有往来：先在录入本记销售、采购、收付款）","✘ 选的单位不在【往来单位】"),'
                           f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(对账笔数>{LMAX},"⚠ 这段期间有 "&对账笔数&" 笔，只列前 {LMAX} 笔'
                           f'（合计、期末是对的）：把期间缩短，分几张打",IF({tr("$B$3")}="","（单位空着：先显示应收账款的第一个客户，在 B3 下拉选别的）",""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　往来对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:E6')
    ws.cell(6, 1, '="往来单位："&对账名称&IF(AND(对账全称<>"",对账全称<>对账名称),"（"&对账全称&"）","")').font = F_TOTAL
    ws.merge_cells(f'F6:{last}6')
    c_ = ws.cell(6, 6, f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    side = lambda a, b: f'IF(对账视角=1,"{a}","{b}")'
    boxes_row(ws, [(f'上期结转', '对账期初', 'A', 'B', MONEY), ('本期发生（货款、运费、加工费、费用）', '对账发生', 'C', 'D', MONEY),
                   ('本期吨数', '对账吨数', 'E', 'E', TONF), ('本期收付款', '对账收付', 'F', 'G', MONEY), ('期末余额', '对账期末', 'H', 'H', MONEY),
                   ('期末（大写）', f'IF(对账期末<0,{side("（预收）", "（预付）")},"")&{upper("对账期末")}', 'I', 'J', None)])
    ws.merge_cells(f'A9:{last}9')
    c_ = ws.cell(9, 1, f'={side("余额正数＝贵方欠我方，负数＝贵方预付。", "余额正数＝我方欠贵方，负数＝我方预付。")}&对账说明'
                       f'&IF(联系人&电话="","","　联系人："&联系人&" "&电话)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.merge_cells(f'A10:{last}10')
    c_ = ws.cell(10, 1, '=IF(OR(对账视角<>1,收款账户=""),"","收款账户："&收款账户)')
    c_.font, c_.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[9].height = 30
    heads(ws, 11, 'A', ['序号', '日期', '品种／摘要', '车号／单号', '吨数', '单价', '本期发生', '收付款', '余额', '备注'], height=22)
    for c in 'ABCDEFGHIJ':
        plain(ws, 12, c)
    plain(ws, 12, 'B', '上期结转')
    plain(ws, 12, 'C', f'="（"&TEXT({d0},"yyyy年m月d日")&" 以前）"')
    plain(ws, 12, 'I', '=对账期初', MONEY)
    for c, w in zip('ABCDEFGHIJ', [5, 11, 24, 18, 9, 9, 13, 13, 14, 24]):
        ws.column_dimensions[c].width = w
    # per source: (C 品种／摘要, D 车号／单号, E 吨数, F 单价, G 本期发生 (sign = 对账视角), H 收付款, J 备注)
    xs, cg, jg, fy, zj = r.xs, r.cg, r.jg, r.fy, r.zj
    pzn = lambda rng_: f'INDEX({r.pz("name")},MAX(1,INDEX({rng_},{{i}})))&""'
    trk = lambda R_: f'TRIM(INDEX({R_("truck")},{{i}})&" "&INDEX({R_("no")},{{i}})&"")'
    S = {
        1: (pzn(xs('pz_i')), trk(xs), val(xs('qty'), '{i}'), f'IF(ISNUMBER(INDEX({xs("qty")},{{i}})),{val(xs("price"), "{i}")},"")',
            f'对账视角*INDEX({xs("amt_u")},{{i}})', '""',
            f'INDEX({xs("note")},{{i}})&""'),
        2: (pzn(cg('pz_i')), trk(cg), val(cg('qty'), '{i}'), f'IF(ISNUMBER(INDEX({cg("qty")},{{i}})),{val(cg("price"), "{i}")},"")',
            f'-对账视角*INDEX({cg("amt_u")},{{i}})', '""',
            f'INDEX({cg("note")},{{i}})&""'),
        3: (f'"运费（"&{pzn(cg("pz_i"))}&"）"', trk(cg), val(cg('qty'), '{i}'), val(cg('fprice'), '{i}'),
            f'-对账视角*INDEX({cg("famt_u")},{{i}})', '""', f'INDEX({r.dw("name")},MAX(1,INDEX({cg("sup_i")},{{i}})))&""'),
        4: (f'"送货运费（"&{pzn(xs("pz_i"))}&"）"', trk(xs), val(xs('qty'), '{i}'), val(xs('fprice'), '{i}'),
            f'-对账视角*INDEX({xs("famt_u")},{{i}})', '""', f'"送 "&INDEX({r.dw("name")},MAX(1,INDEX({xs("cus_i")},{{i}})))&""'),
        5: (f'"加工费"&IF(INDEX({jg("no")},{{i}})&""="",""," "&INDEX({jg("no")},{{i}}))', '""', val(jg('qin'), '{i}'), '""',
            f'-对账视角*INDEX({jg("fee_u")},{{i}})', '""', f'INDEX({jg("note")},{{i}})&""'),
        6: (f'IF(INDEX({fy("memo")},{{i}})&""="",INDEX({fy("cat")},{{i}})&"",INDEX({fy("memo")},{{i}})&"")', '""', '""', '""',
            f'对账视角*INDEX({fy("h")},{{i}})', '""', f'INDEX({fy("note")},{{i}})&""'),
        7: (f'IF(-对账视角*INDEX({zj("h")},{{i}})<0,"退款",{side("收款", "付款")})&IF(INDEX({zj("memo")},{{i}})&""="","","："&INDEX({zj("memo")},{{i}}))',
            f'INDEX({r.acc("name")},MAX(1,INDEX({zj("acct_i")},{{i}})))&""', '""', '""', '""', f'-对账视角*INDEX({zj("h")},{{i}})',
            f'INDEX({zj("note")},{{i}})&""'),
    }
    end = LINE0 + LMAX + 3
    offs = [ZD_OFF[k] for k, _ in ZD_SRC]
    for k in range(1, LMAX + 5):
        x = LINE0 + k - 1
        key, src, ii, sg = (f'${h}{x}' for h in hc)
        helper(ws, x, hc[3], f'=IF({k}<=对账列数,1,IF({k}=对账列数+1,2,IF({k}=对账列数+3,3,IF({k}=对账列数+4,4,0))))', INT)
        helper(ws, x, hc[0], f'=IF({sg}=1,SMALL(zd_key,{k}),0)', '0')
        # src: the last block whose offset is below the number
        chain = '0'
        for n_ in range(1, len(offs) + 1):
            chain = f'IF(MOD({key},{ZK})>{offs[n_ - 1]},{n_},{chain})'
        helper(ws, x, hc[1], f'=IF({key}=0,0,{chain})', INT)
        helper(ws, x, hc[2], f'=IF({key}=0,0,MOD({key},{ZK})-CHOOSE({src},{",".join(str(o) for o in offs)}))', INT)
        pick = lambda pos: '""' if all(S[s_][pos] == '""' for s_ in S) else \
            'CHOOSE(' + src + ',' + ','.join(S[s_][pos].replace('{i}', ii) for s_ in range(1, 8)) + ')'
        line = {'A': str(k), 'B': f'INT({key}/{ZK})', 'C': pick(0), 'D': pick(1), 'E': pick(2), 'F': pick(3), 'G': pick(4), 'H': pick(5),
                'I': f'ROUND(N(I{x - 1})+N(G{x})-N(H{x}),2)', 'J': pick(6)}
        tot = {'B': '"本期合计"', 'G': '对账发生', 'H': '对账收付', 'I': '对账期末'}
        sig = {'B': f'{side("客户签章：", "对方签章：")}', 'F': '"本公司签章："'}
        dat = {'B': '"日期："', 'F': '"日期："'}
        for colx in 'ABCDEFGHIJ':
            f = f'=IF({sg}=1,{line[colx]},IF({sg}=2,{tot.get(colx, chr(34) * 2)},IF({sg}=3,{sig.get(colx, chr(34) * 2)},' \
                f'IF({sg}=4,{dat.get(colx, chr(34) * 2)},""))))'
            c_ = ws.cell(x, CI(colx), f)
            c_.font = F_PLAIN
            c_.number_format = {'B': DATE, 'E': TONF, 'F': UNIT, 'G': MONEY, 'H': MONEY, 'I': MONEY}.get(colx, 'General')
    rng_ = f'A{LINE0}:{last}{end}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'${hc[3]}{LINE0}=2'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    for h in hc + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A12'
    print_setup(ws, '11:11')
    PRINT[DZ] = f"'{DZ}'!$A$5:INDEX('{DZ}'!${last}$1:${last}${end},'{DZ}'!${valc}${ROWS['dz']['对账打印止']})"
    ROWS['dz_cols'] = dict(val=valc, hc=hc, last=last, end=end, line0=LINE0)


# ===================================================================================== 加工对账
NB, NK, NY, NP = 80, 40, 30, 40          # most batches, 品种, 费用 lines, payments on one statement
JL0 = 12                                 # first segment row
SEGS = ['H1', 'B', 'BS', 'E1', 'H2', 'K', 'E2', 'H3', 'M0', 'MF', 'MY', 'MO', 'MP', 'ME', 'E3', 'S1', 'S2']
SEG = {s: i + 1 for i, s in enumerate(SEGS)}


def build_jd(ws, r):
    sel, d0, d1 = '选加工厂序', '加工起', '加工止'
    last = 'J'
    hcs = ['L', 'M', 'N']                # seg, k, key / index
    lab, valc = 'P', 'Q'
    title(ws, '加工对账（跟加工厂对：加工了多少、库存还有多少、加工费欠多少）', last)
    note(ws, '黄格选加工厂（下拉）和起止日期：加工厂空着＝第一个，日期空着＝【首页】的期间。① 加工明细：【委外加工】这段期间每一批的投料、产出、损耗、'
             '出成率、加工费。② 我们放在加工厂的原石、成品（吨）：期初＋进场（原石采购送到这里的）＋产出－投料－发货（销售）±盘点＝期末，跟加工厂报的库存对。'
             '③ 应付加工费：上期结转＋本期加工费＋费用登记（场地费、装车费等）＋其他往来－付款＝期末应付（正数＝我们欠加工厂）。'
             '直接打印：只打用到的行。', last, height=60)
    pick_row(ws, '加工厂', 'wd_list_yard', last)
    pre = h_parts(r, sel, lambda rng_: before(rng_, d0))
    cur = h_parts(r, sel, lambda rng_: per(rng_, d0, d1))
    g = lambda body: f'=IF({sel}=0,0,{body})'
    jgp = lambda k: f'SUMIFS({r.jg(k)},{r.jg("yard_i")},{sel},{r.jg("ok")},1,{per(r.jg("date_u"), d0, d1)})'
    T = lambda n_: f'加T{n_}'
    items = [
        (sel, f'=IF({tr("$B$3")}="",IFERROR(MATCH(1,wd_kj,0),0),IFERROR(IF(INDEX(wd_type_i,MATCH({esc(tr("$B$3"))},wd_name,0))=3,'
              f'MATCH({esc(tr("$B$3"))},wd_name,0),0),0))', INT),
        (d0, '=IF(ISNUMBER($E$3),INT($E$3),起日)', DATE),
        (d1, '=IF(ISNUMBER($G$3),INT($G$3),止日)', DATE),
        ('加工厂名称', f'=IF({sel}=0,"",INDEX(wd_name,{sel}))', None),
        ('加工厂全称', f'=IF({sel}=0,"",INDEX(wd_full,{sel}))', None),
        ('加工投料', g(jgp('qin_u')), TONF),
        ('加工产出', g(jgp('qout_u')), TONF),
        ('加工损耗', '=加工投料-加工产出', TONF),
        ('加工出成率', '=IF(加工投料=0,"",加工产出/加工投料)', PCT),
        ('加工费合计', g(cur['fee']), MONEY),
        ('加工期初', g(f'-ROUND(INDEX(wd_h0,{sel})+{h_delta(pre)},2)'), MONEY),
        ('加工费用', g(f'{cur["fyp"]}-{cur["fyr"]}'), MONEY),
        ('加工其他', g(f'ROUND({cur["buy"]}+{cur["bfrt"]}+{cur["sfrt"]}-{cur["sale"]},2)'), MONEY),
        ('加工付款', g(cur['cash']), MONEY),
        ('加工期末', '=ROUND(加工期初+加工费合计+加工费用+加工其他-加工付款,2)', MONEY),
        ('加工批数', '=COUNT(jdd_jg)', INT),
        ('加工品种数', '=MAX(jds_k)', INT),
        ('加工费用数', '=COUNT(jdd_fy)', INT),
        ('加工付款数', '=COUNT(jdd_pay)', INT),
    ]
    counts = {'H1': '1', 'B': f'MIN(加工批数,{NB})', 'BS': '1', 'E1': '1', 'H2': '1', 'K': f'MIN(加工品种数,{NK})', 'E2': '1', 'H3': '1',
              'M0': '1', 'MF': '1', 'MY': f'MIN(加工费用数,{NY})', 'MO': 'IF(ABS(加工其他)>0.005,1,0)', 'MP': f'MIN(加工付款数,{NP})',
              'ME': '1', 'E3': '1', 'S1': '1', 'S2': '1'}
    for n_, s_ in enumerate(SEGS, 1):
        items.append((T(n_), f'={"" if n_ == 1 else T(n_ - 1) + "+"}{counts[s_]}', INT))
    items.append(('加工打印止', f'={JL0 - 1}+{T(len(SEGS))}', INT))
    hidden_names(ws, items, lab, valc, row0=3)
    ROWS['jd'] = {name: 3 + i for i, (name, _, _) in enumerate(items)}
    ws.merge_cells(f'A4:{last}4')
    c_ = plain(ws, 4, 'A', f'=IF({sel}=0,IF({tr("$B$3")}="","（还没有加工厂：先在【往来单位】加，类型选加工厂）","✘ 选的不是【往来单位】里的加工厂"),'
                           f'IF({d0}>{d1},"✘ 起始日比截止日晚",IF(OR(加工批数>{NB},加工费用数>{NY},加工付款数>{NP}),'
                           f'"⚠ 行数太多，只列前面的（合计、期末是对的）：把期间缩短",IF(加工费合计=0,IF(加工批数>0,"注意：这段期间的加工单没有加工费（到【加工价格】填单价）",""),""))))')
    c_.border = Border()
    cf_bad(ws, 'A4', 'OR(LEFT($A$4,1)="✘",LEFT($A$4,1)="⚠")')
    cf_remind(ws, 'A4', 'LEFT($A$4,2)="注意"')
    ws.merge_cells(f'A5:{last}5')
    c_ = ws.cell(5, 1, '=公司名&"　委托加工对账单"')
    c_.font, c_.alignment = F_BIG_TITLE, A_CENTER
    ws.row_dimensions[5].height = 30
    ws.merge_cells('A6:E6')
    ws.cell(6, 1, '="加工厂："&加工厂名称&IF(AND(加工厂全称<>"",加工厂全称<>加工厂名称),"（"&加工厂全称&"）","")').font = F_TOTAL
    ws.merge_cells(f'F6:{last}6')
    c_ = ws.cell(6, 6, f'="对账期间："&TEXT({d0},"yyyy年m月d日")&" 至 "&TEXT({d1},"yyyy年m月d日")')
    c_.font, c_.alignment = F_TOTAL, A_RIGHT
    boxes_row(ws, [('投料（吨）', '加工投料', 'A', 'B', TONF), ('产出（吨）', '加工产出', 'C', 'C', TONF), ('损耗（吨）', '加工损耗', 'D', 'D', TONF),
                   ('出成率', '加工出成率', 'E', 'E', PCT), ('本期加工费', '加工费合计', 'F', 'G', MONEY), ('本期付款', '加工付款', 'H', 'H', MONEY),
                   ('期末应付', '加工期末', 'I', 'J', MONEY)])
    ws.merge_cells(f'A9:{last}9')
    c_ = ws.cell(9, 1, '="期末应付（大写）："&IF(加工期末<0,"（预付）","")&' + upper('加工期末') +
                 '&"　　正数＝我们欠加工厂，负数＝我们预付。"&对账说明')
    c_.font, c_.alignment = F_TOTAL, A_WRAP
    ws.row_dimensions[9].height = 30
    for c, w in zip('ABCDEFGHIJ', [6, 13, 13, 12, 11, 11, 11, 11, 12, 13]):
        ws.column_dimensions[c].width = w
    end = JL0 + NB + NK + NY + NP + len(SEGS) - 4 - 1
    jg = r.jg
    tlist = ','.join(T(n_) for n_ in range(1, len(SEGS)))
    S_ = SEG
    for x_ in range(1, end - JL0 + 2):
        x = JL0 + x_ - 1
        sg, kk, key = (f'${h}{x}' for h in hcs)
        nested = '0'
        for n_ in range(len(SEGS), 0, -1):
            nested = f'IF({x_}<={T(n_)},{n_},{nested})'
        helper(ws, x, hcs[0], f'={nested}', INT)
        helper(ws, x, hcs[1], f'=IF({sg}=0,0,{x_}-CHOOSE({sg},0,{tlist}))', INT)
        helper(ws, x, hcs[2], (f'=IF({sg}={S_["B"]},MOD(SMALL(jdd_jg,{kk}),1000),IF({sg}={S_["K"]},MATCH({kk},jds_k,0),'
                               f'IF({sg}={S_["MY"]},MOD(SMALL(jdd_fy,{kk}),10000),IF({sg}={S_["MP"]},MOD(SMALL(jdd_pay,{kk}),10000),0))))'), INT)
        J = lambda k: f'INDEX({jg(k)},{key})'
        K = lambda k: f'INDEX(jds_{k},{key})'
        cells = {
            'A': [(S_['H1'], '"序号"'), (S_['B'], kk), (S_['BS'], '""'), (S_['H2'], '"序号"'), (S_['K'], kk), (S_['H3'], '"序号"'),
                  (S_['MY'], kk), (S_['MP'], kk)],
            'B': [(S_['H1'], '"日期"'), (S_['B'], f'INDEX({jg("date_u")},{key})'), (S_['BS'], '"合计"'), (S_['H2'], '"品种／规格"'),
                  (S_['K'], K('name')), (S_['H3'], '"日期"'), (S_['M0'], '""'),
                  (S_['MY'], f'INDEX({r.fy("date_u")},{key})'), (S_['MP'], f'INDEX({r.zj("date_u")},{key})'),
                  (S_['S1'], '"加工厂签章："'), (S_['S2'], '"日期："')],
            'C': [(S_['H1'], '"加工单号"'), (S_['B'], f'{J("no")}&""'), (S_['H2'], '"类别"'), (S_['K'], f'IF({K("cat")}=1,"原石","成品")'),
                  (S_['H3'], '"摘要"'), (S_['M0'], '"上期结转"'), (S_['MF'], '"本期加工费"'),
                  (S_['MY'], f'IF(INDEX({r.fy("memo")},{key})&""="",INDEX({r.fy("cat")},{key})&"",INDEX({r.fy("memo")},{key})&"")'),
                  (S_['MO'], '"其他往来"'),
                  (S_['MP'], f'IF(INDEX({r.zj("h")},{key})<0,"退款（","付款（")&INDEX({r.acc("name")},MAX(1,INDEX({r.zj("acct_i")},{key})))&"）"'),
                  (S_['ME'], '"期末应付"')],
            'D': [(S_['H1'], '"原石品种"'), (S_['B'], f'IF({J("qin_u")}=0,"",INDEX({r.pz("name")},MAX(1,{J("raw_i")}))&"")'),
                  (S_['H2'], '"期初（吨）"'), (S_['K'], K('qo')), (S_['H3'], '"说明"'), (S_['M0'], f'TEXT({d0}-1,"yyyy-mm-dd")&" 欠的"'),
                  (S_['MF'], '"上面的加工明细"'), (S_['MY'], f'INDEX({r.fy("note")},{key})&""'), (S_['MO'], '"原石采购、运费等"'),
                  (S_['MP'], f'INDEX({r.zj("memo")},{key})&""'), (S_['ME'], '"负数＝我们预付"')],
            'E': [(S_['H1'], '"投料（吨）"'), (S_['B'], J('qin_u')), (S_['BS'], '加工投料'), (S_['H2'], '"进场（吨）"'), (S_['K'], K('q1'))],
            'F': [(S_['H1'], '"产出（吨）"'), (S_['B'], J('qout_u')), (S_['BS'], '加工产出'), (S_['H2'], '"产出（吨）"'), (S_['K'], K('q3')),
                  (S_['S1'], '"本公司签章："'), (S_['S2'], '"日期："')],
            'G': [(S_['H1'], '"损耗（吨）"'), (S_['B'], f'{J("qin_u")}-{J("qout_u")}'), (S_['BS'], '加工损耗'), (S_['H2'], '"投料（吨）"'),
                  (S_['K'], K('q2'))],
            'H': [(S_['H1'], '"出成率"'), (S_['B'], f'IF({J("qin_u")}=0,"",TEXT({J("qout_u")}/{J("qin_u")},"0.0%"))'),
                  (S_['BS'], 'IF(加工投料=0,"",TEXT(加工出成率,"0.0%"))'),
                  (S_['H2'], '"发货（吨）"'), (S_['K'], K('q4'))],
            'I': [(S_['H1'], '"每吨加工费"'), (S_['B'], f'IF({J("qin_u")}=0,"",{J("fee_u")}/{J("qin_u")})'),
                  (S_['BS'], 'IF(加工投料=0,"",加工费合计/加工投料)'), (S_['H2'], '"盘盈盘亏"'), (S_['K'], K('q5'))],
            'J': [(S_['H1'], '"加工费"'), (S_['B'], J('fee_u')), (S_['BS'], '加工费合计'), (S_['H2'], '"期末（吨）"'), (S_['K'], K('qc')),
                  (S_['H3'], '"金额"'), (S_['M0'], '加工期初'), (S_['MF'], '加工费合计'), (S_['MY'], f'-INDEX({r.fy("h")},{key})'),
                  (S_['MO'], '加工其他'), (S_['MP'], f'-INDEX({r.zj("h")},{key})'), (S_['ME'], '加工期末')],
        }
        fmts = {'B': DATE, 'D': TONF, 'E': TONF, 'F': TONF, 'G': TONF, 'H': TONF, 'I': UNIT, 'J': MONEY}
        for colx, pairs in cells.items():
            f = '""'
            for s_, e_ in reversed(pairs):
                f = f'IF({sg}={s_},{e_},{f})'
            c_ = ws.cell(x, CI(colx), '=' + f)
            c_.font = F_PLAIN
            if colx in fmts:
                c_.number_format = fmts[colx]
            if colx in 'CD':
                c_.alignment = Alignment(vertical='center', shrink_to_fit=True)
            elif colx == 'H':
                c_.alignment = Alignment(horizontal='right', vertical='center')
    rng_ = f'A{JL0}:{last}{end}'
    heads_ = ','.join(f'${hcs[0]}{JL0}={S_[s]}' for s in ('H1', 'H2', 'H3'))
    lines = ','.join(f'${hcs[0]}{JL0}={S_[s]}' for s in ('B', 'K', 'M0', 'MF', 'MY', 'MO', 'MP'))
    tots = ','.join(f'${hcs[0]}{JL0}={S_[s]}' for s in ('BS', 'ME'))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({heads_})'], border=BORDER, fill=FILL_HEAD,
                                                    font=Font(bold=True, color='FFFFFFFF')))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({lines})'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({tots})'], border=BORDER, fill=FILL_TOTAL, font=Font(bold=True)))
    for h in hcs + [lab, valc]:
        ws.column_dimensions[h].hidden = True
    ws.freeze_panes = 'A10'
    print_setup(ws)
    PRINT[JD] = f"'{JD}'!$A$5:INDEX('{JD}'!${last}$1:${last}${end},'{JD}'!${valc}${ROWS['jd']['加工打印止']})"
    ROWS['jd_cols'] = dict(val=valc, hcs=hcs, last=last, end=end, line0=JL0)
