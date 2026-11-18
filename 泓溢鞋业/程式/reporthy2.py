"""泓溢鞋业 report book: the declaration side — 报关单利润 (every declaration of the year), 单张报关单 (one declaration in full),
应收账款 (美元: by customer, by declaration, 收汇记录), 报关差异, 运杂费分摊, 合同清单."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.worksheet.datavalidation import DataValidation
from rbasehy import *
from calchy import esc
import ledgerhy as L
import ledgerhy2 as L2
from reporthy import landscape, lined, nz_date, period_line, listing, print_rows

MONTHS = list(range(1, 13))
DZB_LINES, DZB_GRP, DZB_FRT, DZB_KK, DZB_RC, DZB_DD = (40, 10, 20, 10, 10, 10) if SMALL else (80, 15, 40, 20, 20, 20)


def _dropdown(ws, cell, name, src_rng, count_f):
    """a dropdown in `cell` listing the non-empty values of a local range"""
    helper(ws, 2, 'Z', count_f, INT)
    ws.column_dimensions['Z'].hidden = True
    nm(name, f"OFFSET({src_rng.split(':')[0]},0,0,MAX(1,'{ws.title}'!$Z$2),1)")
    dvv = DataValidation(type='list', formula1=name, allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add(cell)


# ===================================================================================== 报关单利润
def build_bgl(ws, r):
    B = lambda key: (lambda i, x: f'INDEX(bg_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '装柜日期', 11, DATE, B('load')), ('C', '报关单号', 19, None, B('dno')),
            ('D', '出口合同号', 10, None, B('cno')), ('E', '客户', 10, None, B('cname')),
            ('F', '报关金额\n（美元）', 12, MONEY, B('da')), ('G', '实际金额\n（美元）', 12, MONEY, B('au')),
            ('H', '报关差异\n（美元）', 10, MONEY, B('dif')), ('I', '汇率', 7, FXF, B('rate')),
            ('J', '收入\n（人民币）', 13, MONEY, B('rev')), ('K', '采购成本', 13, MONEY, B('cost')),
            ('L', '供应商扣款\n（抵货款）', 10, MONEY, B('sd1')), ('M', '供应商退回\n（多开票、\n退私账）', 10, MONEY, B('sd2')),
            ('N', '客户扣款\n（人民币）', 10, MONEY, lambda i, x: f'INDEX(bg_kded,{i})+INDEX(bg_kfee,{i})'),
            ('O', '直接运杂费\n（海运费等）', 11, MONEY, B('fa')), ('P', '分摊的月结\n运杂费', 10, MONEY, B('fm')),
            ('Q', '代垫运费\n收回', 9, MONEY, B('adv')), ('R', '手工调整', 9, MONEY, B('adj')), ('S', '毛利', 12, MONEY, B('gp')),
            ('T', '预计退税', 11, MONEY, B('reb')), ('U', '合同利润', 12, MONEY, B('cp')), ('V', '分摊的\n期间费用', 10, MONEY, B('mexp')),
            ('W', '管理净利', 12, MONEY, B('np')), ('X', '利润率\n（合同利润÷收入）', 9, PCT, B('mg')),
            ('Y', '已收汇\n（美元）', 12, MONEY, B('recv')), ('Z', '未收汇\n（美元）', 12, MONEY, B('left')),
            ('AA', '应付未付\n（人民币）', 12, MONEY, B('apl'))]
    last_col = 'AA'
    title(ws, '报关单利润（一张报关单＝一份出口合同：收入、成本、运杂费、扣款、退税、利润；年份、月份在【首页】改）', last_col)
    note(ws, '列出这一年到选的月末报关入账的每一张报关单。收入＝实际金额（美元）×汇率；采购成本＝【出口明细】的采购金额（含税，开票数量×采购单价）；'
             '供应商那边的都冲减成本：「供应商扣款（抵货款）」＝扣款后才开票、少付货款的（预计退税也按扣款后的金额算，跟着少），「供应商退回」＝按原价开票、'
             '公账付全额、差额退回私账的（多开票差额、扣款退私账或现金退回，退税按发票不变）；客户扣款冲减收入（机票等费用也算在这张单）；直接运杂费＝填了出口合同号（或按合同分配、同一个柜号、同一天装柜）的海运费等；月结运杂费（国内运费、'
             '订舱费、报关费…）按归属月份的报关单分摊（分摊依据在【基础资料】，默认按实际货值）；代垫运费收回冲减运杂费。毛利＋预计退税（采购÷(1＋增值税率)'
             '×退税率）＝合同利润；再减按当月出口货值分摊的期间费用（管理、财务、税金及其他销售费用）＝管理净利。运杂费、扣款按登记的全部算（包括以后才付的）；'
             '已收汇、未收汇算到选的月末（指定的先算，没指定的按入账先后冲）；应付未付按付款批次算到月末。', last_col, height=78)
    period_line(ws, 3, last_col, '="期间："&选年&"年 1～"&选月&"月入账的报关单"')
    ws.merge_cells(f'A4:{last_col}4')
    plain(ws, 4, 'A', ('="共 "&COUNTIFS(bg_yl,1)&" 张；实际金额 "&TEXT(SUMIFS(bg_au,bg_yl,1),"#,##0.00")&" 美元，收入 "&'
                       'TEXT(SUMIFS(bg_rev,bg_yl,1),"#,##0.00")&" 元，合同利润 "&TEXT(SUMIFS(bg_cp,bg_yl,1),"#,##0.00")&" 元；没收汇 "&'
                       'TEXT(SUMIFS(bg_left,bg_yl,1),"#,##0.00")&" 美元"')).font = F_PLAIN
    ws['A4'].border = Border()
    last = listing(ws, 5, L_BG, 'bg_rc', cols, 'AC', height=58, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for c_ in 'CDEI':
        total(ws, 6, c_)
    for c_, k in (('F', 'da'), ('G', 'au'), ('H', 'dif'), ('J', 'rev'), ('K', 'cost'), ('L', 'sd1'), ('M', 'sd2'), ('O', 'fa'),
                  ('P', 'fm'), ('Q', 'adv'), ('R', 'adj'), ('S', 'gp'), ('T', 'reb'), ('U', 'cp'), ('V', 'mexp'), ('W', 'np'),
                  ('Y', 'recv'), ('Z', 'left'), ('AA', 'apl')):
        total(ws, 6, c_, f'=ROUND(SUMIFS(bg_{k},bg_yl,1),2)', MONEY)
    total(ws, 6, 'N', '=ROUND(SUMIFS(bg_kded,bg_yl,1)+SUMIFS(bg_kfee,bg_yl,1),2)', MONEY)
    total(ws, 6, 'X', '=IF(J6=0,"",U6/J6)', PCT)
    cf_remind(ws, f'Z7:Z{last}', 'N(Z7)>0.005')
    cf_bad(ws, f'S7:W{last}', 'AND(ISNUMBER(S7),S7<0)')
    ws.freeze_panes = 'E7'
    ws.auto_filter.ref = f'A5:{last_col}{last}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'AD', 6, 'bg_rc', last_col, last)
    ROWS['bgl'] = dict(list0=7, tot=6, last=last)


# ===================================================================================== 单张报关单
def build_dzb(ws, r):
    ck, kk, zj, dd, fp = r.ck, r.kk, r.zj, r.dd, r.fp
    ws.sheet_view.showGridLines = False
    title(ws, '单张报关单核算（B3 选出口合同号：货物、供应商、运杂费、扣款、收汇、退税、利润）', 'Q')
    note(ws, 'B3 选出口合同号（下拉，或者直接打；空着＝选的月末以前最后入账的一张）。上面是这张报关单的利润和收汇，下面依次列货物明细、内销合同（每家供应商一份）、'
             '算进这张单的运杂费（每一笔分到多少）、扣款、收汇、代垫运费。预计退税＝货物明细每一行的退税加起来，再减抵货款的扣款少退的（扣款后才开票，'
             '少退＝扣款÷(1＋增值税率)×退税率）；多开票差额、退私账的按原发票退税，不减。', 'Q', height=52)
    plain(ws, 3, 'A', '出口合同号').font = F_TOTAL
    inp(ws, 3, 'B', None)
    widths(ws, {'A': 16, 'B': 16, 'C': 13, 'D': 17, 'E': 13, 'F': 12, 'G': 20, 'H': 14, 'I': 12, 'J': 17, 'K': 14, 'L': 12, 'M': 17,
                'N': 14, 'O': 12, 'P': 14, 'Q': 22})
    k = 'sel_k'
    bg = lambda key: f'IF({k}=0,"",INDEX(bg_{key},{k}))'
    ws.cell(4, 1, f'=IF({k}=0,"（没有这张报关单）","出口合同号 "&INDEX(bg_cno,{k})&"　报关单号 "&INDEX(bg_dno,{k})&"　客户 "&INDEX(bg_cname,{k}))').font = F_SECTION
    ws.merge_cells('A4:Q4')
    # ---- ① 基本、利润、收汇 (label / value pairs in A:B, D:E, G:H, J:K)
    pairs = [
        [('装柜日期', bg('load'), DATE), ('入账日期', bg('post'), DATE), ('合同签订日期', f'IF(sel_d=0,"",INDEX({ck("cdate")},sel_d))', DATE),
         ('汇率', bg('rate'), FXF), ('柜号', f'IF(sel_d=0,"",INDEX({ck("box")},sel_d)&"")', None)],
        [('报关数量（双）', bg('dq'), QTY), ('实际数量（双）', bg('aq'), QTY), ('报关金额（美元）', bg('da'), MONEY), ('实际金额（美元）', bg('au'), MONEY),
         ('报关差异（美元）', bg('dif'), MONEY)],
        [('收入（人民币）', bg('rev'), MONEY), ('采购成本', bg('cost'), MONEY), ('客户扣款（元）', f'IF({k}=0,"",INDEX(bg_kded,{k})+INDEX(bg_kfee,{k}))', MONEY),
         ('供应商扣款（抵货款）', bg('sd1'), MONEY), ('供应商退回（退私账）', bg('sd2'), MONEY), ('直接运杂费', bg('fa'), MONEY),
         ('月结运杂费', bg('fm'), MONEY), ('代垫运费收回', bg('adv'), MONEY), ('手工调整', bg('adj'), MONEY)],
        [('毛利', bg('gp'), MONEY), ('预计退税', bg('reb'), MONEY), ('其中抵货款少退的', bg('rbk'), MONEY), ('合同利润', bg('cp'), MONEY),
         ('分摊的期间费用', bg('mexp'), MONEY), ('管理净利', bg('np'), MONEY), ('利润率', bg('mg'), PCT), ('应付未付（元）', bg('apl'), MONEY)],
        [('应收（美元）', bg('ar'), MONEY), ('指定收汇（美元）', bg('spec'), MONEY), ('先收先抵（美元）', bg('fifo'), MONEY),
         ('已收汇（美元）', bg('recv'), MONEY), ('未收汇（美元）', bg('left'), MONEY), ('入账天数', bg('days'), INT)],
    ]
    cols_ = [('A', 'B'), ('D', 'E'), ('G', 'H'), ('J', 'K'), ('M', 'N')]
    for (lc, vc), block in zip(cols_, pairs):
        for n, (lab, f, fm) in enumerate(block):
            plain(ws, 6 + n, lc, lab).font = F_TOTAL
            plain(ws, 6 + n, vc, f'={f}', fm)
    section(ws, 5, '① 这张报关单')
    row = 6 + max(len(b) for b in pairs) + 1
    ROWS['dzb'] = {'head': 6}
    # ---- ② 货物明细
    section(ws, row, '② 货物明细（出口明细）')
    hd = ['序号', '供应商订单号', '货号', '产品名称', '规格', '报关数量', '报关单价', '报关金额', '实际数量', '实际单价', '实际金额', '供应商',
          '开票数量', '采购单价', '采购金额', '预计退税', '备注']
    heads(ws, row + 1, 'A', hd, height=30)
    ROWS['dzb']['lines'] = row + 2
    for x in range(1, DZB_LINES + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IF(sel_d=0,0,IFERROR(MATCH(sel_d*1000+{x},{ck("lno")},0),0))', INT)
        p = f'$R{rr}'
        e = lambda key: f'INDEX({ck(key)},{p})'
        vals = [str(x), f'{e("ord")}&""', f'{e("item")}&""', f'{e("prod")}&""', f'{e("spec")}&""', f'N({e("qty")})', f'N({e("price")})',
                f'N({e("amt")})', e('aqty_u'), f'IF(ISNUMBER({e("aprice")}),{e("aprice")},N({e("price")}))', e('aamt_u'), f'{e("sup")}&""',
                e('iqty_u'), f'N({e("bprice")})', e('bamt_u'), e('reb_u'), f'{e("note")}&""']
        fms = [INT, None, None, None, None, QTY, '0.00##', MONEY, QTY, '0.00##', MONEY, None, QTY, '0.00##', MONEY, MONEY, None]
        for n, (v, fm) in enumerate(zip(vals, fms)):
            plain(ws, rr, CL(1 + n), f'=IF({p}=0,"",{v})', fm).border = Border()
    end = row + 1 + DZB_LINES
    lined(ws, f'A{row + 2}:Q{end}', f'$R{row + 2}>0')
    row = end + 2
    # ---- ③ 内销合同
    section(ws, row, '③ 内销合同（每家供应商一份；付款按批次）')
    heads(ws, row + 1, 'A', ['序号', '内销合同号', '签订日期', '供应商', '数量（双）', '采购金额', '付款批次', '到期日', '批次未付（按比例）'], height=30)
    ROWS['dzb']['groups'] = row + 2
    for x in range(1, DZB_GRP + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IF(sel_d=0,0,IFERROR(MATCH(sel_d*100+{x},{ck("gkey")},0),0))', INT)
        helper(ws, rr, 'S', f'=IF($R{rr}=0,0,IFERROR(MATCH(INDEX({ck("gid")},$R{rr}),nx_gid,0),0))', INT)
        p, q = f'$R{rr}', f'$S{rr}'
        e = lambda key: f'INDEX({ck(key)},{p})'
        n_ = lambda key: f'INDEX(nx_{key},{q})'
        vals = [(str(x), INT), (f'{e("sno")}&""', None), (e('sdate_u'), DATE), (f'{e("sup")}&""', None), (n_('qty'), QTY),
                (e('gcost'), MONEY), (n_('label'), None), (f'IF({n_("bkey")}=0,"",{batch_due("MOD(" + n_("bkey") + ",10000000)")})', DATE),
                (n_('left'), MONEY)]
        for n, (v, fm) in enumerate(vals):
            plain(ws, rr, CL(1 + n), f'=IF(OR({p}=0,{q}=0),"",{v})', fm).border = Border()
    end = row + 1 + DZB_GRP
    lined(ws, f'A{row + 2}:I{end}', f'$R{row + 2}>0')
    row = end + 2
    # ---- ④ 运杂费
    section(ws, row, '④ 运杂费（资金台帐里分到这张报关单的；月结的按归属月份分摊）')
    heads(ws, row + 1, 'A', ['序号', '日期', '收款方', '收支类别', '金额（人民币）', '分摊方式', '归属月份', '本单分到', '摘要'], height=30)
    ROWS['dzb']['frt'] = row + 2
    modes = '"指定合同","同一柜号","同一天装柜","按月分摊","没分出去"'
    for x in range(1, DZB_FRT + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IFERROR(MATCH({x},dz_dsc,0),0)', INT)
        p = f'$R{rr}'
        z = lambda key: f'INDEX({zj(key)},{p})'
        vals = [(str(x), INT), (z('date_u'), DATE), (f'{z("party")}&""', None), (f'{z("cat")}&""', None), (f'-{z("gross")}*{z("rate_u")}', MONEY),
                (f'IF(SUMIFS({fp("cny")},{fp("zrow")},{p})<>0,"按合同分配"&IF({z("fmode")}>0,"＋"&CHOOSE({z("fmode")},{modes}),""),'
                 f'IF({z("fmode")}=0,"",CHOOSE({z("fmode")},{modes})))', None),
                (f'DATE(INT({z("aym")}/100),MOD({z("aym")},100),1)', MONTH_CN), (f'INDEX(dz_ds,{p})', MONEY), (f'{z("memo")}&""', None)]
        for n, (v, fm) in enumerate(vals):
            plain(ws, rr, CL(1 + n), f'=IF({p}=0,"",{v})', fm).border = Border()
    end = row + 1 + DZB_FRT
    lined(ws, f'A{row + 2}:I{end}', f'$R{row + 2}>0')
    total(ws, row, 'G', '合计')
    total(ws, row, 'H', f'=ROUND(SUM(H{row + 2}:H{end}),2)', MONEY)
    row = end + 2
    # ---- ⑤ 扣款
    section(ws, row, '⑤ 扣款（扣款登记）')
    heads(ws, row + 1, 'A', ['序号', '日期', '类型', '客户扣款（美元）', '客户扣款（人民币）', '供应商', '供应商扣款、多开票', '处理方式', '备注',
                             '少退的退税（抵货款）'], height=30)
    ROWS['dzb']['kk'] = row + 2
    for x in range(1, DZB_KK + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IFERROR(MATCH({x},dz_kdc,0),0)', INT)
        p = f'$R{rr}'
        q_ = lambda key: f'INDEX({kk(key)},{p})'
        vals = [(str(x), INT), (q_('date_u'), DATE), (f'{q_("type")}&""', None), (q_('cusd_u'), MONEY), (q_('v1'), MONEY),
                (f'{q_("sup")}&""', None), (q_('scny_u'), MONEY), (f'IF({q_("scny_u")}=0,"",CHOOSE({q_("mode_i")},"抵货款","退私账","现金退回"))', None),
                (f'{q_("note")}&""', None), (f'IF({q_("rr")}=0,"",{q_("rr")})', MONEY)]
        for n, (v, fm) in enumerate(vals):
            plain(ws, rr, CL(1 + n), f'=IF({p}=0,"",{v})', fm).border = Border()
    end = row + 1 + DZB_KK
    lined(ws, f'A{row + 2}:J{end}', f'$R{row + 2}>0')
    row = end + 2
    # ---- ⑥ 收汇
    section(ws, row, '⑥ 收汇（指定这张单的；没指定的按先后冲，见上面「先收先抵分到的」）')
    heads(ws, row + 1, 'A', ['序号', '日期', '单号', '账户', '这一笔（美元）', '分到本单（美元）', '摘要'], height=30)
    ROWS['dzb']['rc'] = row + 2
    for x in range(1, DZB_RC + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IFERROR(MATCH({x},dz_drc,0),0)', INT)
        p = f'$R{rr}'
        z = lambda key: f'INDEX({zj(key)},{p})'
        vals = [(str(x), INT), (z('date_u'), DATE), (f'{z("ref")}&""', None), (f'INDEX({r.acc("name")},{z("acct_i")})&""', None),
                (z('rusd'), MONEY), (f'INDEX(dz_dr,{p})', MONEY), (f'{z("memo")}&""', None)]
        for n, (v, fm) in enumerate(vals):
            plain(ws, rr, CL(1 + n), f'=IF({p}=0,"",{v})', fm).border = Border()
    end = row + 1 + DZB_RC
    lined(ws, f'A{row + 2}:G{end}', f'$R{row + 2}>0')
    row = end + 2
    # ---- ⑦ 代垫运费
    section(ws, row, '⑦ 代垫运费（替供应商垫的柜运费，冲减运杂费）')
    heads(ws, row + 1, 'A', ['序号', '出货日期', '供应商', '方数', '单价', '金额', '本单分到', '备注'], height=30)
    ROWS['dzb']['dd'] = row + 2
    for x in range(1, DZB_DD + 1):
        rr = row + 1 + x
        helper(ws, rr, 'R', f'=IFERROR(MATCH({x},dz_ddzc,0),0)', INT)
        p = f'$R{rr}'
        d_ = lambda key: f'INDEX({dd(key)},{p})'
        vals = [(str(x), INT), (d_('date_u'), DATE), (f'{d_("sup")}&""', None), (f'N({d_("cbm")})', '0.00'), (f'N({d_("price")})', '0.00'),
                (d_('amt_u'), MONEY), (f'INDEX(dz_ddz,{p})', MONEY), (f'{d_("note")}&""', None)]
        for n, (v, fm) in enumerate(vals):
            plain(ws, rr, CL(1 + n), f'=IF({p}=0,"",{v})', fm).border = Border()
    end = row + 1 + DZB_DD
    lined(ws, f'A{row + 2}:H{end}', f'$R{row + 2}>0')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    # B3 dropdown: a local copy of the 出口合同号 list
    _dropdown(ws, 'B3', 'L_报关单', f"'{BG}'!${L2.BGc['cno']}${D0}:${L2.BGc['cno']}${L2.BG_LAST}",
              f"=COUNTIF('{BG}'!${L2.BGc['cno']}${D0}:${L2.BGc['cno']}${L2.BG_LAST},\"?*\")")
    ws.freeze_panes = 'A5'
    landscape(ws)
    ws.print_area = f'A1:Q{end}'


# ===================================================================================== 应收账款
def build_ys(ws, r):
    zj, fp = r.zj, r.fp
    W = lambda key: (lambda i, x: f'INDEX(wd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '客户', 14, None, W('name')),
            ('C', '年初余额\n（美元）', 13, MONEY, W('y0b')), ('D', '本年出货\n（实际金额）', 13, MONEY, W('ship')),
            ('E', '本年扣款', 11, MONEY, W('ded')), ('F', '本年收汇\n（到账＋手续费）', 13, MONEY, W('rec')),
            ('G', '月末余额（美元）\n（负数＝预收）', 14, MONEY, W('bM')), ('H', '月末汇率', 8, FXF, W('rM')),
            ('I', '折人民币\n（账面）', 14, MONEY, W('kM')), ('J', '入账 30 天内', 12, MONEY, W('a30')),
            ('K', '31～60 天', 12, MONEY, W('a60')), ('L', '61～90 天', 12, MONEY, W('a90')), ('M', '90 天以上', 12, MONEY, W('a90p')),
            ('N', '其他（期初、预收）', 12, MONEY, W('aoth')), ('O', '最近收汇日', 11, DATE, lambda i, x: nz_date(f'INDEX(wd_lastr,{i})'))]
    last_col = 'O'
    title(ws, '应收账款（美元；按客户、按报关单、收汇记录；年份、月份在【首页】改）', last_col)
    note(ws, '应收按美元记：报关入账那天按实际金额记应收，客户扣款冲减，收汇（到账＋银行手续费）冲减。一笔收汇冲哪几张报关单：资金台帐填了出口合同号的冲那一张，'
             '【按合同分配】分了的按分的，剩下的按入账先后冲最早没收的（先收先抵）。账龄按入账日期到选的月末的天数。折人民币＝月末按月末汇率调过汇的账面数，'
             '跟资产负债表一致。下面第二块是每张报关单（今年入账的，加上以前还没收清的），第三块是今年的收汇记录。D4 选客户（空着＝全部客户）：'
             '四块都只列这个客户的，合计也只算这个客户。每个月的出货和收汇看【应收月表】。', last_col, height=64)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）"')
    from stmthy import pick_row
    pick_row(ws, '客户（空着＝全部）：', 'ys_c', L_SUP, flag='wd_rc')
    top = 5
    last = listing(ws, top, L_SUP, 'wd_rcf', cols, 'Q', height=44, skip=1)
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '="合计（"&IF(ys_c=0,"全部客户",IF(ys_c<0,"没有这个客户",INDEX(wd_name,ys_c)))&"）"')
    for c_, k in (('C', 'y0b'), ('D', 'ship'), ('E', 'ded'), ('F', 'rec'), ('G', 'bM'), ('I', 'kM'), ('J', 'a30'), ('K', 'a60'),
                  ('L', 'a90'), ('M', 'a90p'), ('N', 'aoth')):
        total(ws, top + 1, c_, f'=ROUND(SUMIFS(wd_{k},wd_lcf,1),2)', MONEY)
    for c_ in 'HO':
        total(ws, top + 1, c_)
    cf_remind(ws, f'M{top + 2}:M{last}', 'N(M7)>0.005')
    # ---- 每张报关单
    b0 = last + 2
    section(ws, b0, '每张报关单（今年入账的，加上以前还没收清的；美元）')
    Bc = lambda key: (lambda i, x: f'INDEX(bg_{key},{i})')
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '出口合同号', 14, None, Bc('cno')), ('C', '报关单号', 13, None, Bc('dno')),
             ('D', '装柜日期', 13, DATE, Bc('load')), ('E', '入账日期', 11, DATE, Bc('post')), ('F', '客户', 13, None, Bc('cname')),
             ('G', '应收（实际金额\n减客户扣款）', 13, MONEY, Bc('ar')), ('H', '指定收汇', 13, MONEY, Bc('spec')),
             ('I', '先收先抵', 14, MONEY, Bc('fifo')), ('J', '已收汇', 12, MONEY, Bc('recv')), ('K', '未收汇', 12, MONEY, Bc('left')),
             ('L', '入账天数', 12, INT, Bc('days')),
             ('M', '状态', 12, None, lambda i, x: (f'IF(ABS(INDEX(bg_left,{i}))<0.005,"已收清",IF(INDEX(bg_left,{i})<0,"多收了",'
                                                   f'IF(INDEX(bg_recv,{i})>0.005,"部分收汇","未收汇")))')),
             ('N', '最近收汇日', 11, DATE, lambda i, x: nz_date(f'INDEX(bg_lastr,{i})'))]
    last2 = listing(ws, b0 + 1, L_BG, 'bg_arcf', cols2, 'R', height=36, skip=1)
    total(ws, b0 + 2, 'A')
    total(ws, b0 + 2, 'B', '合计')
    for c_, k in (('G', 'ar'), ('H', 'spec'), ('I', 'fifo'), ('J', 'recv'), ('K', 'left')):
        total(ws, b0 + 2, c_, f'=ROUND(SUMIFS(bg_{k},bg_alf,1),2)', MONEY)
    for c_ in 'CDEFLMN':
        total(ws, b0 + 2, c_)
    cf_remind(ws, f'K{b0 + 3}:K{last2}', 'N(K' + str(b0 + 3) + ')>0.005')
    # ---- 收汇记录
    c0 = last2 + 2
    section(ws, c0, '今年的收汇记录（资金台帐的收货款；美元）')
    zr = lambda key: (lambda i, x: f'INDEX({zj(key)},{i})')
    cols3 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '日期', 14, DATE, zr('date_u')), ('C', '单号', 13, None, lambda i, x: f'INDEX({zj("ref")},{i})&""'),
             ('D', '账户', 13, None, lambda i, x: f'INDEX({r.acc("name")},INDEX({zj("acct_i")},{i}))&""'),
             ('E', '客户', 11, None, lambda i, x: f'INDEX({zj("party")},{i})&""'),
             ('F', '到账（原币）', 13, MONEY, lambda i, x: f'INDEX({zj("net")},{i})'), ('G', '手续费', 13, MONEY, lambda i, x: f'N(INDEX({zj("fee")},{i}))'),
             ('H', '冲应收（美元）', 13, MONEY, zr('rusd')),
             ('I', '指定合同（美元）', 14, MONEY, lambda i, x: f'ROUND(INDEX({zj("rspec")},{i})+SUMIFS({fp("usd")},{fp("zrow")},{i}),2)'),
             ('J', '按先后冲（美元）', 12, MONEY, lambda i, x: (f'ROUND(INDEX({zj("rusd")},{i})-INDEX({zj("rspec")},{i})'
                                                             f'-SUMIFS({fp("usd")},{fp("zrow")},{i}),2)')),
             ('K', '出口合同号', 12, None, lambda i, x: f'INDEX({zj("cno")},{i})&""'), ('L', '摘要', 24, None, lambda i, x: f'INDEX({zj("memo")},{i})&""')]
    last3 = listing(ws, c0 + 1, L_FPL, 'dz_zrfc', cols3, 'S', height=36, skip=1)
    total(ws, c0 + 2, 'A')
    total(ws, c0 + 2, 'B', '合计')
    for c_ in 'FGHIJ':
        total(ws, c0 + 2, c_, f'=ROUND(SUM({c_}{c0 + 3}:{c_}{last3}),2)', MONEY)
    # ---- 按合同分配
    d0 = last3 + 2
    section(ws, d0, '今年收汇的按合同分配（一笔收汇分到几张报关单）')
    fr = lambda key: (lambda i, x: f'INDEX({fp(key)},{i})')
    cols4 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '日期', 14, DATE, fr('date_u')), ('C', '单号', 13, None, lambda i, x: f'INDEX({fp("ref")},{i})&""'),
             ('D', '出口合同号', 13, None, lambda i, x: f'INDEX({fp("cno")},{i})&""'), ('E', '分到（美元）', 13, MONEY, fr('usd')),
             ('F', '备注', 13, None, lambda i, x: f'INDEX({fp("note")},{i})&""')]
    last4 = listing(ws, d0 + 1, L_FPL, 'dz_fprfc', cols4, 'T', height=30)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ws.print_title_rows = f'{top}:{top}'
    ROWS['ys'] = dict(top=top, list0=top + 2, b0=b0, c0=c0, d0=d0, last4=last4)
    ws.print_area = f'A1:{last_col}{last4}'


# ===================================================================================== 应收月表
def _st_rec(c):
    ar, recv, left = c('应收（美元）'), c('已收汇'), c('未收汇')
    st = f'IF(N({left})<-0.005,"多收了",IF(N({left})<=0.005,"已收清",IF(N({recv})>0.005,"部分收汇","未收汇")))'
    return f'IF(AND(ABS(N({ar}))<0.005,ABS(N({recv}))<0.005),"",{st})'


def build_ysm(ws, r):
    from stmthy import month_matrix
    items = [('报关单（张）', 'cnt', None), ('应收（美元）', 'sum', 'bg_ar'), ('已收汇', 'sum', 'bg_recv'), ('未收汇', 'sum', 'bg_left'),
             ('最近收汇日', 'max', 'bg_lastr'), ('收汇状态', 'st', _st_rec)]
    ROWS['ysm'] = month_matrix(
        ws, '应收月表（每个客户每个月入账的报关单：应收、已收汇、未收汇；美元；年份、月份在【首页】改）',
        '跟【应付月表】一样横着按月：每一栏是那个月报关入账的货，看到选的月末收了多少汇、还有多少没收。应收＝实际金额减客户扣款；已收汇按【应收账款】的算法'
        '（资金台帐填了出口合同号的、【按合同分配】分了的先算，没指定的按入账先后冲最早没收的）。最近收汇日＝收到这些货的最后一笔。'
        '以前年度＝去年以前入账、还没收清的。D4 选客户（空着＝全部）。',
        '客户（空着＝全部）：', 'yr_c', 'wd_rc', 'wd_rcm', items, 'bg_cus', 'bg_ym', 'bg_al', 'bg_yl')


# ===================================================================================== 报关差异
def build_bgc(ws, r):
    ck = r.ck
    E = lambda key: (lambda i, x: f'INDEX({ck(key)},{i})')
    T = lambda key: (lambda i, x: f'INDEX({ck(key)},{i})&""')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '装柜日期', 11, DATE, E('e_load')),
            ('C', '出口合同号', 10, None, lambda i, x: f'INDEX({ck("cno")},{i})&""'), ('D', '报关单号', 19, None, T('e_dno')),
            ('E', '供应商', 9, None, T('sup')), ('F', '订单号', 22, None, T('ord')), ('G', '货号', 13, None, T('item')),
            ('H', '报关数量', 10, QTY, lambda i, x: f'N(INDEX({ck("qty")},{i}))'), ('I', '实际数量', 10, QTY, E('aqty_u')),
            ('J', '数量差\n（报关－实际）', 11, QTY, lambda i, x: f'N(INDEX({ck("qty")},{i}))-INDEX({ck("aqty_u")},{i})'),
            ('K', '报关单价', 9, '0.00##', lambda i, x: f'N(INDEX({ck("price")},{i}))'),
            ('L', '实际单价', 9, '0.00##', lambda i, x: f'IF(ISNUMBER(INDEX({ck("aprice")},{i})),INDEX({ck("aprice")},{i}),N(INDEX({ck("price")},{i})))'),
            ('M', '报关金额', 12, MONEY, lambda i, x: f'N(INDEX({ck("amt")},{i}))'), ('N', '实际金额', 12, MONEY, E('aamt_u')),
            ('O', '金额差\n（报关－实际）', 12, MONEY, lambda i, x: f'N(INDEX({ck("amt")},{i}))-INDEX({ck("aamt_u")},{i})'),
            ('P', '备注', 30, None, T('note'))]
    last_col = 'P'
    title(ws, '报关差异（报关单上的数量、单价跟实际出货不一样的货；美元）', last_col)
    note(ws, '【出口明细】填了实际数量或实际单价、跟报关不一样的每一行（这一年到选的月末入账的）。应收、收入、采购都按实际算，报关的数留给退税、报关对账用；'
             '报关了但不是我们的货（实际数量 0）也列在这里。', last_col, height=40)
    period_line(ws, 3, last_col)
    last = listing(ws, 5, L_BG, 'dz_cdc', cols, 'R', height=44, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for c_ in 'HIJMNO':
        total(ws, 6, c_, f'=ROUND(SUM({c_}7:{c_}{last}),2)', MONEY if c_ in 'MNO' else QTY)
    for c_ in 'CDEFGKLP':
        total(ws, 6, c_)
    ws.freeze_panes = 'D7'
    ws.auto_filter.ref = f'A5:{last_col}{last}'
    landscape(ws)
    ws.print_title_rows = '5:5'
    print_rows(ws, 'S', 6, 'dz_cdc', last_col, last)
    ROWS['bgc'] = dict(list0=7, last=last)


# ===================================================================================== 运杂费分摊
def build_yzf(ws, r):
    zj, fp = r.zj, r.fp
    ws.sheet_view.showGridLines = False
    last_col = 'M'
    title(ws, '运杂费分摊（海运费、国内运费、订舱费、报关费…怎么算到报关单；年份、月份在【首页】改）', last_col)
    note(ws, '运杂费按归属月份算进利润表。每一笔算到报关单的顺序：① 【按合同分配】填了的（一笔付了几个柜：每个柜分给它的出口合同号）；② 剩下的填了'
             '出口合同号的算那一张（指定合同）；③ 填了柜号的算那个柜的报关单；④ 填了装柜日期的算那天装柜的报关单；⑤ 都没填的（国内运费、订舱费、报关费'
             '这些月结账单）按归属月份入账的报关单分摊。③～⑤ 有几张报关单的按分摊依据（【基础资料】，默认实际货值）分。上面每个月：付的（按付款日期）、'
             '按归属月份的（利润表用这个）、代垫运费收回（冲减）、净运杂费；右边是这个月入账的报关单分到的：直接（①～④）、月结分摊（⑤）、没分出去的（那个月'
             '没有入账的报关单）。下面是今年每一笔和它怎么分。每张报关单分到多少看【报关单利润】的直接运杂费、月结运杂费，或【单张报关单】④。',
         last_col, height=78)
    period_line(ws, 3, last_col, '="年份："&选年&"年（到"&选月&"月）"')
    heads(ws, 5, 'A', ['月份', '付的运杂费\n（按付款月份）', '运杂费\n（按归属月份）', '代垫运费收回', '净运杂费\n（利润表）', '分到这个月入账的\n报关单（直接）',
                       '分到这个月入账的\n报关单（月结分摊）', '没分出去的', '这个月出口\n（美元）'], height=44)
    widths(ws, {'A': 10, 'B': 14, 'C': 14, 'D': 13, 'E': 14, 'F': 15, 'G': 15, 'H': 13, 'I': 14, 'J': 13, 'K': 14, 'L': 14, 'M': 24})
    for m in MONTHS:
        row = 5 + m
        ym = f'(c_y0+{m - 1})'
        plain(ws, row, 'A', f'=选年&"年{m}月"')
        live = f'{ym}<=c_ym'
        plain(ws, row, 'B', f'=IF(NOT({live}),"",ROUND(SUMIFS({zj("v2")},{zj("ctype")},{CT["运杂费"]},{zj("kind")},2,{zj("ym")},{ym}),2))', MONEY)
        plain(ws, row, 'C', f'=IF(NOT({live}),"",ROUND(SUMIFS(yd_m{m},yd_typ,1,yd_frt,1)-SUMIFS(yd_m{m},yd_typ,1,yd_s,{SYS["advrec"]}),2))', MONEY)
        plain(ws, row, 'D', f'=IF(NOT({live}),"",ROUND(-SUMIFS(yd_m{m},yd_typ,1,yd_s,{SYS["advrec"]}),2))', MONEY)
        plain(ws, row, 'E', f'=IF(NOT({live}),"",ROUND(C{row}-D{row},2))', MONEY)
        plain(ws, row, 'F', f'=IF(NOT({live}),"",ROUND(SUMIFS(bg_fa,bg_ym,{ym}),2))', MONEY)
        plain(ws, row, 'G', f'=IF(NOT({live}),"",ROUND(SUMIFS(bg_fm,bg_ym,{ym}),2))', MONEY)
        plain(ws, row, 'H', f'=IF(NOT({live}),"",ROUND(SUMIFS({zj("frt")},{zj("fmode")},5,{zj("fym")},{ym}),2))', MONEY)
        plain(ws, row, 'I', f'=IF(NOT({live}),"",ROUND(SUMIFS(bg_au,bg_ym,{ym}),2))', MONEY)
    total(ws, 18, 'A', '合计')
    for c_ in 'BCDEFGHI':
        total(ws, 18, c_, f'=ROUND(SUM({c_}6:{c_}17),2)', MONEY)
    lined(ws, 'A6:I17', '$A6<>""')
    # ---- 每一笔
    c0 = 20
    section(ws, c0, '今年每一笔运杂费（按归属月份）')
    z = lambda key: (lambda i, x: f'INDEX({zj(key)},{i})')
    modes = '"指定合同","同一柜号","同一天装柜","按月分摊","没分出去"'
    cols = [('A', '序号', 10, INT, lambda i, x: str(x)), ('B', '付款日期', 14, DATE, z('date_u')),
            ('C', '收款方', 14, None, lambda i, x: f'INDEX({zj("party")},{i})&""'), ('D', '收支类别', 13, None, lambda i, x: f'INDEX({zj("cat")},{i})&""'),
            ('E', '金额（人民币）', 14, MONEY, lambda i, x: f'-INDEX({zj("gross")},{i})*INDEX({zj("rate_u")},{i})'),
            ('F', '归属月份', 15, MONTH_CN, lambda i, x: f'DATE(INT(INDEX({zj("aym")},{i})/100),MOD(INDEX({zj("aym")},{i}),100),1)'),
            ('G', '按合同分配了', 15, MONEY, lambda i, x: f'ROUND(INDEX({zj("alloc")},{i})*INDEX({zj("rate_u")},{i}),2)'),
            ('H', '剩下的', 13, MONEY, z('frt')),
            ('I', '剩下的怎么分', 14, None, lambda i, x: f'IF(INDEX({zj("fmode")},{i})=0,"",CHOOSE(INDEX({zj("fmode")},{i}),{modes}))'),
            ('J', '出口合同号', 13, None, lambda i, x: f'INDEX({zj("cno")},{i})&""'),
            ('K', '柜号', 14, None, lambda i, x: f'INDEX({zj("box")},{i})&""'),
            ('L', '装柜日期', 14, DATE, lambda i, x: nz_date(f'INDEX({zj("load_u")},{i})')),
            ('M', '摘要', 24, None, lambda i, x: f'INDEX({zj("memo")},{i})&""')]
    last = listing(ws, c0 + 1, L_FKM, 'dz_zfc', cols, 'O', height=30, skip=1)
    total(ws, c0 + 2, 'A')
    total(ws, c0 + 2, 'B', '合计')
    for c_ in 'EGH':
        total(ws, c0 + 2, c_, f'=ROUND(SUM({c_}{c0 + 3}:{c_}{last}),2)', MONEY)
    cf_remind(ws, f'I{c0 + 3}:I{last}', f'$I{c0 + 3}="没分出去"')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ROWS['yzf'] = dict(m0=6, c0=c0, last=last)
    ws.print_area = f'A1:{last_col}{last}'


# ===================================================================================== 合同清单
def build_htq(ws, r):
    ck = r.ck
    B = lambda key: (lambda i, x: f'INDEX(bg_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '出口合同号', 12, None, B('cno')),
            ('C', '合同签订日期', 12, DATE, lambda i, x: f'INDEX({ck("cdate")},INDEX(bg_p,{i}))'), ('D', '装柜日期', 11, DATE, B('load')),
            ('E', '报关单号', 19, None, B('dno')), ('F', '客户', 12, None, B('cname')), ('G', '报关数量（双）', 12, QTY, B('dq')),
            ('H', '报关金额（美元）', 13, MONEY, B('da')), ('I', '实际金额（美元）', 13, MONEY, B('au')),
            ('J', '内销合同数', 9, INT, lambda i, x: f'INDEX({ck("ngrp")},INDEX(bg_p,{i}))')]
    last_col = 'J'
    title(ws, '合同清单（出口合同、内销合同；做合同用，年份在【首页】改）', last_col)
    note(ws, '上面是这一年到选的月末入账的出口合同（一张报关单一份）：合同号、签订日期（＝装柜日期往前几天，在【出口明细】可以改）；下面是内销合同（一张报关单里'
             '每家供应商一份，发给供应商开发票用）：合同号、签订日期、供应商、数量、金额（含税）。', last_col, height=40)
    period_line(ws, 3, last_col)
    last = listing(ws, 5, L_BG, 'bg_rc', cols, 'L', height=36, skip=1)
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for c_, k in (('G', 'dq'), ('H', 'da'), ('I', 'au')):
        total(ws, 6, c_, f'=ROUND(SUMIFS(bg_{k},bg_yl,1),2)', MONEY if c_ != 'G' else QTY)
    for c_ in 'CDEFJ':
        total(ws, 6, c_)
    n0 = last + 2
    section(ws, n0, '内销合同（供应商合同）')
    N = lambda key: (lambda i, x: f'INDEX(nx_{key},{i})')
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '内销合同号', 12, None, N('sno')), ('C', '签订日期', 12, DATE, N('sdate')),
             ('D', '供应商', 11, None, N('sname')), ('E', '出口合同号', 19, None, N('cno')), ('F', '数量（双）', 12, QTY, N('qty')),
             ('G', '采购金额（含税）', 12, MONEY, N('cost')), ('H', '付款批次', 13, None, N('label')),
             ('I', '入账日期', 13, DATE, N('post'))]
    last2 = listing(ws, n0 + 1, L_NX, 'nx_rc', cols2, 'M', height=30, skip=1)
    total(ws, n0 + 2, 'A')
    total(ws, n0 + 2, 'B', '合计')
    total(ws, n0 + 2, 'F', f'=ROUND(SUMIFS(nx_qty,nx_yl,1),2)', QTY)
    total(ws, n0 + 2, 'G', f'=ROUND(SUMIFS(nx_cost,nx_yl,1),2)', MONEY)
    for c_ in 'CDEHI':
        total(ws, n0 + 2, c_)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['htq'] = dict(list0=7, n0=n0, last2=last2)
    ws.print_area = f'A1:{last_col}{last2}'
