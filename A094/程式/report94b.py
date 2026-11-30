"""A094 报表本（二）：应收汇总、应付汇总、供应商对账单、预订跟踪、返货明细、结转、使用说明，和 build_report。"""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Alignment, Font
from openpyxl.formatting.rule import FormulaRule
from rbase94 import *
from ledger94 import *
from report94 import (sheet_home, sheet_kc, sheet_mxz, sheet_xm, sheet_lr, put, hdrs, note_line, ix_at, qv, XS_T, JH_T,
                      CENTER, RIGHT)
import guide94

YG_SHOW = ['未完成', '全部', '未订货', '已订货待到货', '部分到货', '已到货待出库', '已完成', '作废', '逾期']


# ───────────────────────────── 应收汇总、应付汇总
def sheet_party(ws, r, kind):
    ys = kind == 'ys'
    ws.sheet_properties.tabColor = TAB_PURPLE
    who = '客户' if ys else '供应商'
    if ys:
        heads_ = ['序号', '客户', '期初未收', '本期销货金额', '销货时已收', '预订定金', '后来收款', '期末未收', '最近销货日']
        note_t = ('黄格选起止日期（空着＝开账到最后一笔）。每个客户：期初未收（起始日期以前还欠的，含开账时的期初应收）＋本期销货金额（退货、退款是负的）'
                  '－销货时已收－预订定金－后来收款（收款登记）＝期末未收；负数＝预收（他多付的）。不在【客户】表里的客户算在合计下面那一行「其他客户」。表头可以筛选。')
    else:
        heads_ = ['序号', '供应商', '期初未付', '本期进货金额', '进货时已付', '后来付款', '期末未付', '最近进货日']
        note_t = ('黄格选起止日期（空着＝开账到最后一笔）。每个供应商：期初未付（含开账时的期初应付）＋本期进货金额（退货、退款是负的）－进货时已付'
                  '－后来付款（付款登记）＝期末未付；负数＝预付。不在【供应商】表里的算在合计下面那一行「其他供应商」。表头可以筛选。')
    last = CL(len(heads_))
    sheet_title(ws, '应收汇总（按客户）' if ys else '应付汇总（按供应商）', last)
    note_line(ws, note_t, last, height=44)
    label(ws, 'A3', '起始日期')
    sel(ws, 'B3', DATE)
    label(ws, 'C3', '截止日期')
    sel(ws, 'D3', DATE)
    pre = '收' if ys else '付'
    put(ws, 'E3', f'=TEXT({pre}_起,"yyyy-mm-dd")&" 至 "&TEXT({pre}_止,"yyyy-mm-dd")', font=F_TOTAL)
    ws.merge_cells(f'E3:{last}3')
    hdrs(ws, 5, 'A', heads_)
    n = N_KH if ys else N_GY
    R6 = 7
    rows_ = n + 1
    tot = 6
    total(ws, tot, 'A', '合计')
    total(ws, tot, 'B', '')
    nums = heads_[2:-1]
    for j in range(len(nums)):
        cl = CL(3 + j)
        total(ws, tot, cl, f'=SUM({cl}{R6}:{cl}{R6 + rows_ - 1})', MONEYZ)
    total(ws, tot, last, '')
    a, b = f'{pre}_起', f'{pre}_止'
    act_col = CL(len(heads_) + 2)
    head(ws, 5, act_col, 'act', helper=True)
    for i in range(0, n + 1):
        x = R6 + i                     # 「其他」（i＝0）在合计下面第一行，下面接着每个客户（供应商）
        ii = i
        okc = f'INDEX(khm_ok,{i})' if ys else f'INDEX(gym_ok,{i})'
        if ys:
            cnt = f'COUNTIF(xsm_ci,{i})+COUNTIF(skm_ci,{i})+COUNTIF(ydm_ci,{i})'
            opn = f'INDEX(khm_open,{i})'
        else:
            cnt = f'COUNTIF(jhm_si,{i})+COUNTIF(fkm_si,{i})'
            opn = f'INDEX(gym_open,{i})'
        if i == 0:
            helper(ws, x, act_col, f'=IF({cnt.replace("(xsm_ci,0)", "(xsm_ci,0)")}>0,1,0)' if False else '=1', INT)
        else:
            helper(ws, x, act_col, f'=IF({okc}=1,IF(OR({opn}<>0,{cnt}>0),1,0),0)', INT)
        act = f'${act_col}{x}'
        okrow = '1' if i == 0 else okc
        g = lambda body: f'=IF({okrow}<>1,"",IF({act}=1,{body},0))'
        plain(ws, x, 'A', f'=IF({okrow}<>1,"",{i if i else chr(34) + chr(34)})' if i else '=""', INT)
        plain(ws, x, 'B', (f'=IF({okc}=1,INDEX(khm_name,{i}),"")' if ys else f'=IF({okc}=1,INDEX(gym_name,{i}),"")') if i else
              f'="其他{who}（不在【{who}】表里）"')
        op0 = '0' if i == 0 else opn
        if ys:
            pre_ = (f'{op0}+SUMIFS(xsm_net,xsm_ci,{ii},xsm_ok,1,xsm_du,"<"&{a})-SUMIFS(skm_amt,skm_ci,{ii},skm_ok,1,skm_du,"<"&{a})'
                    f'-SUMIFS(ydm_dp,ydm_ci,{ii},ydm_du,"<"&{a})')
            per = lambda col_, rng: f'SUMIFS({col_},{rng}_ci,{ii},{rng}_ok,1,{rng}_du,">="&{a},{rng}_du,"<="&{b})'
            body = [pre_, per('xsm_a', 'xsm'), per('xsm_rv', 'xsm'), f'SUMIFS(ydm_dp,ydm_ci,{ii},ydm_du,">="&{a},ydm_du,"<="&{b})',
                    per('skm_amt', 'skm')]
            for j, f in enumerate(body):
                plain(ws, x, CL(3 + j), g(f), MONEYZ)
            plain(ws, x, 'H', g(f'C{x}+D{x}-E{x}-F{x}-G{x}'), MONEYZ)
            plain(ws, x, 'I', f'=IF({okrow}<>1,"",IF({act}=1,IFERROR(_xlfn.MAXIFS(xsm_du,xsm_ci,{ii},xsm_ok,1),0),0))', DATE)
        else:
            pre_ = f'{op0}+SUMIFS(jhm_net,jhm_si,{ii},jhm_ok,1,jhm_du,"<"&{a})-SUMIFS(fkm_amt,fkm_si,{ii},fkm_ok,1,fkm_du,"<"&{a})'
            per = lambda col_, rng: f'SUMIFS({col_},{rng}_si,{ii},{rng}_ok,1,{rng}_du,">="&{a},{rng}_du,"<="&{b})'
            body = [pre_, per('jhm_a', 'jhm'), per('jhm_pd', 'jhm'), per('fkm_amt', 'fkm')]
            for j, f in enumerate(body):
                plain(ws, x, CL(3 + j), g(f), MONEYZ)
            plain(ws, x, 'G', g(f'C{x}+D{x}-E{x}-F{x}'), MONEYZ)
            plain(ws, x, 'H', f'=IF({okrow}<>1,"",IF({act}=1,IFERROR(_xlfn.MAXIFS(jhm_du,jhm_si,{ii},jhm_ok,1),0),0))', DATE)
    cf_bad_b(ws, f'{CL(len(heads_) - 1)}{R6}:{CL(len(heads_) - 1)}{R6 + n}', f'N(${CL(len(heads_) - 1)}{R6})<0')
    for cl_ in (last,):
        for x in range(R6, R6 + n + 1):
            ws[f'{cl_}{x}'].number_format = 'yyyy-mm-dd;;""'
    lined(ws, f'A{R6}:{last}{R6 + n}', f'$B{R6}<>""')
    ws.column_dimensions[act_col].hidden = True
    nm(f'{kind}_act', loc(ws.title, act_col, R6 + 1, R6 + n))
    widths(ws, {'A': 9, 'B': 30, **{CL(3 + j): 14 for j in range(len(nums))}, last: 12})
    ws.freeze_panes = f'C{R6}'
    ws.auto_filter.ref = f'A5:{last}{R6 + n}'
    PRINT[ws.title] = f"'{ws.title}'!$A$1:${last}${R6 + n}"
    ws.print_title_rows = '5:5'
    setup_print(ws, landscape=False)
    items = [(f'{pre}_起', f'=IF(ISNUMBER(B3),INT(B3),MAX(1,首_开账))', DATE),
             (f'{pre}_止', f'=IF(ISNUMBER(D3),INT(D3),MAX({pre}_起,首_最后))', DATE)]
    hidden_names(ws, items, 'N', 'O')


# ───────────────────────────── 供应商对账单
DZ_COLS = ['date', 'no', 'memo', 'code', 'name', 'spec', 'unit', 'qty', 'price', 'amt', 'paid', 'bal', 'note']
DZ_HEAD = ['日期', '单据编号', '摘要', '产品编码', '品名', '规格', '单位', '数量', '单价', '进货金额', '付款金额', '未付余额', '备注']
DZc = {k: CL(i + 1) for i, k in enumerate(DZ_COLS)}
DZc.update({'k': 'R', 'seg': 'S', 'key': 'T', 'part': 'U', 'bal_': 'V'})
DZH = 5
DZR0 = DZH + 1
DZ_TAIL = 7


def sheet_dz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    c = DZc
    widths(ws, {'A': 11, 'B': 22, 'C': 12, 'D': 11, 'E': 20, 'F': 12, 'G': 6, 'H': 9, 'I': 10, 'J': 13, 'K': 13, 'L': 13, 'M': 16,
                'N': 2, 'O': 10, 'P': 22, 'Q': 30})
    ws.merge_cells('A1:M1')
    t = ws['A1']
    t.value = '=IF(报_公司="","",报_公司&"  ")&"供应商对账单"'
    t.font, t.alignment = Font(name=FONT, size=16, bold=True), Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    for rg, f in (('A2:F2', '="供应商："&对账_供应商'), ('G2:M2', '=IF(对账_序>0,"联系人："&INDEX(gym_contact_d,对账_序)&"  电话："&INDEX(gym_phone_d,对账_序),"")'),
                  ('A3:F3', '="对账期间："&TEXT(对账_起,"yyyy-mm-dd")&" 至 "&TEXT(对账_止,"yyyy-mm-dd")'),
                  ('G3:M3', '="期初未付："&TEXT(对账_期初,"#,##0.00")&"    本期进货："&TEXT(对账_进,"#,##0.00")&"    本期付款："&TEXT(对账_付,"#,##0.00")')):
        ws.merge_cells(rg)
        cell = ws[rg.split(':')[0]]
        cell.value, cell.font, cell.alignment = f, F_PLAIN, Alignment(horizontal='left', vertical='center', shrink_to_fit=True)
    for rr in (2, 3):
        ws.row_dimensions[rr].height = 20
    for k, h in zip(DZ_COLS, DZ_HEAD):
        head(ws, DZH, c[k], h)
    ws.row_dimensions[DZH].height = 22
    for k in ('k', 'seg', 'key', 'part', 'bal_'):
        head(ws, DZH, c[k], k, helper=True)
    # 右边：选择（不印）
    put(ws, 'O2', '选择（黄格）', font=F_SECTION)
    for ref, lab in (('O3', '供应商'), ('O4', '起始日期'), ('O5', '截止日期')):
        label(ws, ref, lab)
    sel(ws, 'P3')
    sel(ws, 'P4', DATE)
    sel(ws, 'P5', DATE)
    dv_list(ws, '=报_供应商下拉', 'P3')
    for d_ in ws.data_validations.dataValidation:
        d_.errorStyle = 'warning'
        d_.error = '不在【供应商】表里（照样可以选，要跟进货登记填的一样）'
    for i, txt in enumerate(['供应商空着＝【应付汇总】第一个有往来的；日期空着＝开账到最后一笔。',
                             '按日期排，同一天先进货、再付款；未付余额＝上一行＋进货金额－付款金额。',
                             f'最多列 {N_DZ:,} 笔（只印到签字那一行）。']):
        cc = ws[f'Q{3 + i}']
        cc.value, cc.font, cc.alignment = txt, F_NOTE, A_WRAP
    put(ws, 'O7', f'="共 "&对账_数&" 笔"&IF(对账_数>{N_DZ},"（只列前 {N_DZ:,} 笔，缩短日期再印）","")', font=F_WARN)
    nlist = f'MIN(对账_数,{N_DZ})'
    E = lambda sh_k, k_, ix: f'INDEX({sh_k(k_)},{ix})'
    for kk in range(1, N_DZ + DZ_TAIL + 1):
        x = DZR0 + kk - 1
        K, P, Q, U, V = (f'${c[k]}{x}' for k in ('k', 'seg', 'key', 'part', 'bal_'))
        helper(ws, x, c['k'], kk, INT)
        helper(ws, x, c['seg'], f'=IF(对账_有=0,0,IF({K}<={nlist},1,IF({K}={nlist}+1,2,IF({K}={nlist}+2,3,IF({K}={nlist}+3,4,'
                                f'IF({K}={nlist}+4,5,IF({K}={nlist}+5,6,IF({K}={nlist}+6,7,0))))))))', INT)
        helper(ws, x, c['key'], f'=IF({P}=1,SMALL(dz_key,{K}),0)', '0')
        helper(ws, x, c['part'], f'=IF({Q}>0,{Q}-INT({Q}/{KEY_S})*{KEY_S},0)', INT)
        pay = f'({U}>=50000)'
        ii = f'MAX(1,{U})'
        jj = f'MAX(1,{U}-50000)'
        prev = '对账_期初' if kk == 1 else f'${c["bal_"]}{x - 1}'
        helper(ws, x, c['bal_'], f'=IF({P}=1,{prev}+IF({pay},-INDEX(fkm_amt,{jj}),INDEX(jhm_a,{ii})-INDEX(jhm_pd,{ii})),{prev})', MONEY)
        ch = lambda *v: f'=CHOOSE({P}+1,' + ','.join(v) + ')'
        E_ = '""'
        J = lambda k_: f'INDEX({r.jh(k_)},{ii})'
        line = {
            'date': f'IF({pay},INDEX(fkm_du,{jj}),INDEX(jhm_du,{ii}))',
            'no': f'IF({pay},INDEX({r.fk("ref")},{jj})&"",{J("bn")}&"")',
            'memo': f'IF({pay},"付款"&IF(INDEX({r.fk("way")},{jj})&""<>"","（"&INDEX({r.fk("way")},{jj})&"）",""),'
                    f'CHOOSE(MAX(1,INDEX(jhm_tc,{ii})),{JH_T}))',
            'code': f'IF({pay},"",{J("code")}&"")', 'name': f'IF({pay},"",{J("name")}&"")', 'spec': f'IF({pay},"",{J("spec")}&"")',
            'unit': f'IF({pay},"",{J("unit")}&"")',
            'qty': f'IF({pay},"",IF(INDEX(jhm_q,{ii})=0,"",INDEX(jhm_q,{ii})))',
            'price': f'IF({pay},"",IF(ISNUMBER({J("price")}),{J("price")},""))',
            'amt': f'IF({pay},"",INDEX(jhm_a,{ii}))',
            'paid': f'IF({pay},INDEX(fkm_amt,{jj}),IF(INDEX(jhm_pd,{ii})=0,"",INDEX(jhm_pd,{ii})))',
            'bal': V,
            'note': f'IF({pay},INDEX({r.fk("note")},{jj})&"",{J("note")}&"")'}
        body = {
            'date': ch(E_, line['date'], '"本期合计"', '"期末未付"', '"大写"', E_, E_, E_),
            'no': ch(E_, line['no'], E_, E_, '对账_大写', E_, '"我方（盖章）："', '"日期："'),
            'memo': ch(E_, line['memo'], E_, E_, E_, E_, E_, E_),
            'code': ch(E_, line['code'], E_, E_, E_, E_, E_, E_),
            'name': ch(E_, line['name'], E_, E_, E_, E_, E_, E_),
            'spec': ch(E_, line['spec'], E_, E_, E_, E_, E_, E_),
            'unit': ch(E_, line['unit'], E_, E_, E_, E_, E_, E_),
            'qty': ch(E_, line['qty'], E_, E_, E_, E_, E_, E_),
            'price': ch(E_, line['price'], E_, E_, E_, E_, E_, E_),
            'amt': ch(E_, line['amt'], '对账_进', E_, E_, E_, '"供应商确认："', '"日期："'),
            'paid': ch(E_, line['paid'], '对账_付', E_, E_, E_, E_, E_),
            'bal': ch(E_, line['bal'], E_, '对账_期末', E_, E_, E_, E_),
            'note': ch(E_, line['note'], E_, E_, E_, E_, E_, E_)}
        fm = dict(date=DATE, no=GEN, memo=GEN, code=GEN, name=GEN, spec=GEN, unit=GEN, qty=NUM, price=PRICE, amt=MONEY, paid=MONEY,
                  bal=MONEY, note=GEN)
        for k, f in body.items():
            cell = ws[f'{c[k]}{x}']
            cell.value = f
            cell.number_format = fm[k]
            cell.font = F_PLAIN
            cell.alignment = Alignment(vertical='center', shrink_to_fit=k in ('no', 'name', 'note', 'memo'))
    rng_ = f'A{DZR0}:M{DZR0 + N_DZ + DZ_TAIL - 1}'
    Pa = f'${c["seg"]}{DZR0}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({Pa}=2,{Pa}=3)'], border=BORDER, fill=fill('FFFCE4D6'),
                                                    font=Font(name=FONT, bold=True)))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=1'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{Pa}=4'], font=Font(name=FONT, bold=True)))
    for k in ('k', 'seg', 'key', 'part', 'bal_'):
        ws.column_dimensions[c[k]].hidden = True
    ws.freeze_panes = f'A{DZR0}'
    helper(ws, 1, 'X', f'=IF(对账_有=0,{DZH},{DZR0 - 1}+{nlist}+7)', INT)
    ws.column_dimensions['X'].hidden = True
    PRINT[DZ] = f"'{DZ}'!$A$1:INDEX('{DZ}'!$M$1:$M${DZR0 + N_DZ + DZ_TAIL - 1},'{DZ}'!$X$1)"
    ws.print_title_rows = f'{DZH}:{DZH}'
    setup_print(ws)
    ws.sheet_view.showGridLines = False
    items = [('对账_供应商', f'=IF(TRIM(P3&"")<>"",TRIM(P3&""),IFERROR(INDEX(gym_name,MATCH(1,yf_act,0)),""))', GEN),
             ('对账_起', '=IF(ISNUMBER(P4),INT(P4),MAX(1,首_开账))', DATE),
             ('对账_止', '=IF(ISNUMBER(P5),INT(P5),MAX(对账_起,首_最后))', DATE),
             ('对账_序', f'=IF(对账_供应商="",0,IFERROR(MATCH({esc("对账_供应商")},gym_name,0),0))', INT),
             ('对账_有', '=IF(对账_供应商="",0,1)', INT),
             ('对账_期初', '=IF(对账_序>0,IF(INDEX(gym_ok,对账_序)=1,INDEX(gym_open,对账_序),0),0)+SUMIFS(jhm_net,jhm_sm,1,jhm_du,"<"&对账_起)'
                         '-SUMIFS(fkm_amt,fkm_sm,1,fkm_du,"<"&对账_起)', MONEY),
             ('对账_进', '=SUMIFS(jhm_a,jhm_sm,1,jhm_du,">="&对账_起,jhm_du,"<="&对账_止)', MONEY),
             ('对账_付', '=SUMIFS(jhm_pd,jhm_sm,1,jhm_du,">="&对账_起,jhm_du,"<="&对账_止)+SUMIFS(fkm_amt,fkm_sm,1,fkm_du,">="&对账_起,fkm_du,"<="&对账_止)',
              MONEY),
             ('对账_期末', '=对账_期初+对账_进-对账_付', MONEY),
             ('对账_大写', f'={cn_upper("对账_期末")}', GEN),
             ('对账_数', '=COUNT(dz_key)', INT)]
    hidden_names(ws, items, 'Z', 'AA')


# ───────────────────────────── 预订跟踪
YG_COLS = ['seq', 'date', 'no', 'cust', 'phone', 'code', 'name', 'spec', 'qty', 'price', 'amt', 'dep', 'sup', 'od', 'dd', 'arr', 'adt',
           'dlv', 'odt', 'st', 'note']
YG_HEAD = ['序号', '预订日期', '预订单号', '客户名称', '电话', '产品编码', '产品名称', '规格型号', '预订数量', '单价', '金额', '定金', '供应商',
           '向厂家\n订货日期', '约定交货\n日期', '到货数量', '入库日期', '出库数量', '出库日期', '状态', '备注']
YGc = {k: CL(i + 1) for i, k in enumerate(YG_COLS)}
YGc.update({'key': 'W'})
YG0 = 7


def sheet_yg(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    c = YGc
    last = c['note']
    sheet_title(ws, '预订跟踪（自动核销）', last)
    note_line(ws, '每一行＝【预订登记】的一行。到货：厂家来货在进货登记填了这个客户（「预订客户」；只有一个客户预订这个产品的不填也算），先预订的先核；'
                  '出库：卖给这个客户同一个产品。到货、出库都够了＝已完成。黄格：显示（空着＝未完成）、客户（空着＝全部）、今天（空着＝电脑的今天，'
                  '用来看有没有过了约定交货日期）。逾期＝过了约定交货日期还没完成（状态后面有「逾期」，红字）。', last, height=44)
    label(ws, 'A3', '显示')
    sel(ws, 'B3')
    ws.merge_cells('B3:C3')
    label(ws, 'D3', '客户')
    sel(ws, 'E3')
    ws.merge_cells('E3:F3')
    label(ws, 'G3', '今天')
    sel(ws, 'H3', DATE)
    dv_list(ws, ','.join(YG_SHOW), 'B3')
    dv_list(ws, '=报_客户下拉', 'E3')
    for d_ in ws.data_validations.dataValidation:
        if d_.formula1 == '报_客户下拉':
            d_.errorStyle = 'warning'
            d_.error = '不在【客户】表里（照样可以选）'
    put(ws, 'J3', f'="列出 "&跟踪_行数&" 张"', font=F_TOTAL)
    cnts = [('未订货', '=COUNTIF(ydm_st,1)'), ('已订货待到货', '=COUNTIF(ydm_st,2)'), ('部分到货', '=COUNTIF(ydm_st,3)'),
            ('已到货待出库', '=COUNTIF(ydm_st,4)'), ('已完成', '=COUNTIF(ydm_st,5)'), ('作废', '=COUNTIF(ydm_st,6)'),
            ('逾期', '=COUNTIF(ydm_ov,1)')]
    for i, (lab, f) in enumerate(cnts):
        col_ = CL(1 + i * 3)
        label(ws, f'{col_}4', lab, bold=True)
        put(ws, f'{CL(2 + i * 3)}4', f, INT, F_BIG)
    for k, h in zip(YG_COLS, YG_HEAD):
        head(ws, 6, c[k], h)
    head(ws, 6, c['key'], 'key', helper=True)
    ws.row_dimensions[6].height = 32
    for k in range(1, N_YG + 1):
        x = YG0 + k - 1
        key = f'${c["key"]}{x}'
        helper(ws, x, c['key'], f'=IF({k}<=跟踪_行数,SMALL(ydm_yk,{k}),0)', INT)
        ii = f'MAX(1,{key})'
        Y = lambda k_: f'INDEX(ydm_{k_},{ii})'
        E = lambda k_: f'INDEX({r.yd(k_)},{ii})'
        g = lambda body: f'=IF({key}>0,{body},"")'
        dz = lambda v: g(f'IF({v}>0,{v},"")')
        f = {'seq': g(k), 'date': g(Y('du')), 'no': g(f'{E("no")}&""'), 'cust': g(Y('cu')), 'phone': g(f'{E("phone")}&""'),
             'code': g(f'{E("code")}&""'), 'name': g(f'{E("name")}&""'), 'spec': g(f'{E("spec")}&""'), 'qty': g(Y('qty')),
             'price': g(f'IF(ISNUMBER({E("price")}),{E("price")},"")'), 'amt': g(f'IF(ISNUMBER({E("amt")}),{E("amt")},"")'),
             'dep': g(f'IF({Y("dp")}=0,"",{Y("dp")})'), 'sup': g(f'{E("sup")}&""'), 'od': dz(Y('od')), 'dd': dz(Y('dd')),
             'arr': g(Y('arr')), 'adt': dz(Y('adt')), 'dlv': g(Y('dlv')), 'odt': dz(Y('odt')),
             'st': g(f'CHOOSE({Y("st")},{",".join(chr(34) + t + chr(34) for t in ST_NAMES)})&IF({Y("ov")}=1,"（逾期）","")'),
             'note': g(f'{E("note")}&""')}
        fm = {'date': DATE, 'qty': NUM, 'price': PRICE, 'amt': MONEY, 'dep': MONEY, 'od': DATE, 'dd': DATE, 'arr': NUM, 'adt': DATE,
              'dlv': NUM, 'odt': DATE, 'seq': INT}
        for k_, v in f.items():
            plain(ws, x, c[k_], v, fm.get(k_))
    rng_ = f'A{YG0}:{last}{YG0 + N_YG - 1}'
    stc = f'{c["st"]}{YG0}:{c["st"]}{YG0 + N_YG - 1}'
    s0 = f'${c["st"]}{YG0}'
    cf_bad_b(ws, stc, f'ISNUMBER(FIND("逾期",{s0}))')
    ws.conditional_formatting.add(stc, FormulaRule(formula=[f'{s0}="已完成"'], fill=GOOD_FILL, font=GOOD_FONT, border=BORDER))
    cf_remind_b(ws, stc, f'{s0}="已到货待出库"')
    lined(ws, rng_, f'${c["key"]}{YG0}>0')
    ws.column_dimensions[c['key']].hidden = True
    widths(ws, {'A': 6, 'B': 12, 'C': 21, 'D': 18, 'E': 13, 'F': 12, 'G': 20, 'H': 12, 'I': 9, 'J': 10, 'K': 12, 'L': 11, 'M': 16,
                'N': 12, 'O': 12, 'P': 9, 'Q': 12, 'R': 9, 'S': 12, 'T': 21, 'U': 20})
    ws.freeze_panes = f'E{YG0}'
    helper(ws, 2, 'Y', f'={YG0 - 1}+跟踪_行数', INT)
    PRINT[YG] = f"'{YG}'!$A$1:INDEX('{YG}'!${last}$1:${last}${YG0 + N_YG - 1},'{YG}'!$Y$2)"
    ws.print_title_rows = '6:6'
    setup_print(ws)
    lst = '{' + ','.join(f'"{t}"' for t in YG_SHOW) + '}'
    items = [('跟踪_显示', f'=IF(TRIM(B3&"")="",1,IFERROR(MATCH(TRIM(B3&""),{lst},0),1))', INT),
             ('跟踪_客户', '=TRIM(E3&"")', GEN),
             ('跟踪_今天', '=IF(ISNUMBER(H3),INT(H3),TODAY())', DATE),
             ('跟踪_行数', '=COUNT(ydm_yk)', INT)]
    hidden_names(ws, items, 'AA', 'AB')


# ───────────────────────────── 返货明细
FH_COLS = ['seq', 'date', 'no', 'code', 'name', 'spec', 'qty', 'price', 'amt', 'sup', 'cust', 'note']
FH_HEAD = ['序号', '返货日期\n（入库）', '单据编号', '产品编码', '产品名称', '规格型号', '返货数量\n（核销的）', '单价', '金额', '供应商',
           '客户名称', '备注']
FHc = {k: CL(i + 1) for i, k in enumerate(FH_COLS)}
FHc.update({'key': 'N', 'i': 'O'})
FH0 = 6


def sheet_fh(ws, r):
    ws.sheet_properties.tabColor = TAB_ORANGE
    c = FHc
    last = c['note']
    sheet_title(ws, '返货明细（核销了预订的来货）', last)
    note_line(ws, '【进货登记】里对上客户预订的来货（填了预订客户，或这个产品只有一个客户预订）：返货数量＝这一行核掉的预订数量（来的比预订的多，'
                  '多的算一般库存），金额＝返货数量×单价。黄格选起止日期（空着＝全部）。', last, height=36)
    label(ws, 'A3', '起始日期')
    sel(ws, 'B3', DATE)
    label(ws, 'C3', '截止日期')
    sel(ws, 'D3', DATE)
    put(ws, 'F3', '="共 "&返货_行数&" 行"&IF(返货_行数>' + str(N_FH) + ',"（只列前 ' + f'{N_FH:,}' + ' 行）","")', font=F_TOTAL)
    for k, h in zip(FH_COLS, FH_HEAD):
        head(ws, 5, c[k], h)
    for k in ('key', 'i'):
        head(ws, 5, c[k], k, helper=True)
    ws.row_dimensions[5].height = 32
    for k in range(1, N_FH + 1):
        x = FH0 + k - 1
        key, ix = f'${c["key"]}{x}', f'${c["i"]}{x}'
        helper(ws, x, c['key'], f'=IF({k}<=MIN(返货_行数,{N_FH}),SMALL(jhm_fk,{k}),0)', '0')
        helper(ws, x, c['i'], f'=IF({key}>0,{key}-INT({key}/{KEY_S})*{KEY_S},0)', INT)
        ii = f'MAX(1,{ix})'
        Jm = lambda k_: f'INDEX(jhm_{k_},{ii})'
        E = lambda k_: f'INDEX({r.jh(k_)},{ii})'
        g = lambda body: f'=IF({ix}>0,{body},"")'
        f = {'seq': g(k), 'date': g(Jm('du')), 'no': g(f'{E("bn")}&""'), 'code': g(f'{E("code")}&""'), 'name': g(f'{E("name")}&""'),
             'spec': g(f'{E("spec")}&""'), 'qty': g(Jm('mq')), 'price': g(f'IF(ISNUMBER({E("price")}),{E("price")},"")'),
             'amt': g(f'IF({Jm("q")}=0,0,ROUND({Jm("a")}*{Jm("mq")}/{Jm("q")},2))'), 'sup': g(Jm('su')),
             'cust': g(f'INDEX(ydm_cu,MAX(1,{Jm("g")}))'), 'note': g(f'{E("note")}&""')}
        fm = {'date': DATE, 'qty': NUM, 'price': PRICE, 'amt': MONEY, 'seq': INT}
        for k_, v in f.items():
            plain(ws, x, c[k_], v, fm.get(k_))
    lined(ws, f'A{FH0}:{last}{FH0 + N_FH - 1}', f'${c["i"]}{FH0}>0')
    for k in ('key', 'i'):
        ws.column_dimensions[c[k]].hidden = True
    widths(ws, {'A': 9, 'B': 14, 'C': 22, 'D': 12, 'E': 20, 'F': 12, 'G': 12, 'H': 10, 'I': 12, 'J': 18, 'K': 18, 'L': 20})
    ws.freeze_panes = f'A{FH0}'
    helper(ws, 2, 'Q', f'={FH0 - 1}+MIN(返货_行数,{N_FH})', INT)
    PRINT[FH] = f"'{FH}'!$A$1:INDEX('{FH}'!${last}$1:${last}${FH0 + N_FH - 1},'{FH}'!$Q$2)"
    ws.print_title_rows = '5:5'
    setup_print(ws)
    items = [('返货_起', '=IF(ISNUMBER(B3),INT(B3),1)', DATE),
             ('返货_止', f'=IF(ISNUMBER(D3),INT(D3),{D_MAX})', DATE),
             ('返货_行数', '=COUNT(jhm_fk)', INT)]
    hidden_names(ws, items, 'S', 'T')


# ───────────────────────────── 结转
JZ_P0 = 7
JZ_K0 = JZ_P0 + N_SP + 3
JZ_G0 = JZ_K0 + N_KH + 1 + 3


def sheet_jz(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    sheet_title(ws, '结转（开新的一套时的期初）', 'H')
    note_line(ws, '表格快用完了、或想每年一套：截止日期（空着＝最后一笔）那天结束时的数，照着填进新一套录入本的期初——① 商品资料的期初数量、期初金额，'
                  '② 客户的期初应收，③ 供应商的期初应付；新一套【基础资料】的开账日期＝截止日期的下一天。还没完成的预订看【预订跟踪】（未完成），'
                  '照样抄到新一套的预订登记（定金已经收了的，新一套不要再填定金，在客户的期初应收里扣掉了）。', 'H', height=56)
    label(ws, 'A3', '截止日期')
    sel(ws, 'B3', DATE)
    put(ws, 'C3', '="截至 "&TEXT(结_止,"yyyy-mm-dd")&"；新一套开账日期 "&TEXT(结_止+1,"yyyy-mm-dd")', font=F_TOTAL)
    ws.merge_cells('C3:H3')
    jump(ws, 4, 'A', '→ ① 商品', f"'{JZ}'!A{JZ_P0 - 2}")
    jump(ws, 4, 'C', '→ ② 客户', f"'{JZ}'!A{JZ_K0 - 2}")
    jump(ws, 4, 'E', '→ ③ 供应商', f"'{JZ}'!A{JZ_G0 - 2}")
    section(ws, JZ_P0 - 2, '① 商品（期初数量、期初金额）', 'A')
    hdrs(ws, JZ_P0 - 1, 'A', ['产品编码', '品名', '规格型号', '单位', '结存数量', '平均成本', '结存金额'], height=22)
    head(ws, JZ_P0 - 1, 'J', 'ix', helper=True)
    for i in range(1, N_SP + 1):
        x = JZ_P0 + i - 1
        ok = f'INDEX(spm_ok,{i})'
        g = lambda body: f'=IF({ok}=1,{body},"")'
        helper(ws, x, 'J', f'=IF({ok}=1,{ix_at(i, "结_止")},0)', INT)
        j = f'$J{x}'
        plain(ws, x, 'A', g(f'INDEX(spm_code,{i})'))
        plain(ws, x, 'B', g(f'INDEX(spm_name,{i})'))
        plain(ws, x, 'C', g(f'INDEX(spm_spec,{i})'))
        plain(ws, x, 'D', g(f'INDEX(spm_unit,{i})'))
        plain(ws, x, 'E', g(qv('qa', i, j)), NUM)
        plain(ws, x, 'F', g(f'IF(E{x}>{EPS},G{x}/E{x},"")'), PRICE)
        plain(ws, x, 'G', g(qv('va', i, j)), MONEY)
    lined(ws, f'A{JZ_P0}:G{JZ_P0 + N_SP - 1}', f'$A{JZ_P0}<>""')
    ws.column_dimensions['J'].hidden = True
    for title_, r0, n, nmcol, okcol, opn, kind in (('② 客户（期初应收）', JZ_K0, N_KH, 'khm_name', 'khm_ok', 'khm_open', 'ys'),
                                                    ('③ 供应商（期初应付）', JZ_G0, N_GY, 'gym_name', 'gym_ok', 'gym_open', 'yf')):
        section(ws, r0 - 2, title_, 'A')
        hdrs(ws, r0 - 1, 'A', ['名称', '未收' if kind == 'ys' else '未付'], height=22)
        for i in range(0, n + 1):
            x = r0 + i - 1 if i > 0 else r0 + n
            ok = '1' if i == 0 else f'INDEX({okcol},{i})'
            op0 = '0' if i == 0 else f'INDEX({opn},{i})'
            if kind == 'ys':
                bal = (f'{op0}+SUMIFS(xsm_net,xsm_ci,{i},xsm_ok,1,xsm_du,"<="&结_止)-SUMIFS(skm_amt,skm_ci,{i},skm_ok,1,skm_du,"<="&结_止)'
                       f'-SUMIFS(ydm_dp,ydm_ci,{i},ydm_du,"<="&结_止)')
            else:
                bal = f'{op0}+SUMIFS(jhm_net,jhm_si,{i},jhm_ok,1,jhm_du,"<="&结_止)-SUMIFS(fkm_amt,fkm_si,{i},fkm_ok,1,fkm_du,"<="&结_止)'
            who = '客户' if kind == 'ys' else '供应商'
            plain(ws, x, 'A', f'=IF({ok}=1,INDEX({nmcol},{i}),"")' if i else f'="其他{who}（不在【{who}】表里，新一套要先加进去）"')
            plain(ws, x, 'B', f'=IF({ok}=1,{bal},"")', MONEY)
        lined(ws, f'A{r0}:B{r0 + n}', f'$A{r0}<>""')
    widths(ws, {'A': 30, 'B': 22, 'C': 16, 'D': 8, 'E': 12, 'F': 12, 'G': 14, 'H': 10})
    ws.freeze_panes = 'A5'
    PRINT[JZ] = f"'{JZ}'!$A$1:$H${JZ_G0 + N_GY}"
    setup_print(ws, landscape=False)
    items = [('结_止', '=IF(ISNUMBER(B3),INT(B3),IF(首_最后>0,首_最后,首_基准))', DATE)]
    hidden_names(ws, items, 'L', 'M')


def sheet_sm(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '使用说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    rr = 3
    for kind, text in guide94.REPORT_GUIDE:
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
    build_ledgers(wb, r)
    # contact / phone of the suppliers for the statement header (display only: read from the entry book)
    nm('gym_contact_d', r.c(GY, GYc['contact'], R0, GY1))
    nm('gym_phone_d', r.c(GY, GYc['phone'], R0, GY1))
    sheet_home(wb[HOME], r)
    sheet_kc(wb[KC], r)
    sheet_mxz(wb[MXZ], r)
    sheet_xm(wb[XM], r)
    sheet_lr(wb[LR], r)
    sheet_party(wb[YS], r, 'ys')
    sheet_party(wb[YF], r, 'yf')
    sheet_dz(wb[DZ], r)
    sheet_yg(wb[YG], r)
    sheet_fh(wb[FH], r)
    sheet_jz(wb[JZ], r)
    sheet_sm(wb[SM])
    clash = set(NAMES) & set(wb.defined_names.keys())
    assert not clash, clash
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(HOME)
    return wb
