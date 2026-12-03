"""A099 report book, part 2: 平台对账 (每家店的发货、后台、到账、待结算、钱包，和三张清单), 订单跟踪 (没收清、没发货、没对账的订单),
工厂对账 (工厂、供应商的应付；选一家看本月发货的订单)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from rbase99 import *


def table_head(ws, row, cols, height=40):
    for j, (h, w) in enumerate(cols):
        head(ws, row, CL(1 + j), h)
        if w:
            cur = ws.column_dimensions[CL(1 + j)].width or 0
            ws.column_dimensions[CL(1 + j)].width = max(cur, w)
    ws.row_dimensions[row].height = height


def put_row(ws, row, cells, fmts, bold=False):
    for j, f in enumerate(cells):
        c = ws.cell(row, 1 + j, f)
        c.number_format = fmts[j] if j < len(fmts) else GEN
        c.font = F_TOTAL if bold else F_AUTO
        if bold:
            c.fill = FILL_TOTAL
            c.border = BORDER


def list_block(ws, top, counter, n, cols, hc):
    """rows top..top+n-1 list the k-th row (MATCH(k, counter)) of a mirror; cols = [(header, fn(RR) -> formula, fmt, width)];
    the row number goes in the hidden column hc"""
    table_head(ws, top, [(h, w) for h, _, _, w in cols])
    for i in range(n):
        rr = top + 1 + i
        helper(ws, rr, hc, f'=IFERROR(MATCH({i + 1},{counter},0),0)', INT)
        RR = f'${hc}{rr}'
        for j, (_, fn, fmt, _) in enumerate(cols):
            c = ws.cell(rr, 1 + j, f'=IF({RR}=0,"",{fn(RR)})')
            c.number_format = fmt
            c.font = F_AUTO
    ws.column_dimensions[hc].hidden = True
    ws.conditional_formatting.add(f'A{top + 1}:{CL(len(cols))}{top + n}', FormulaRule(formula=[f'${hc}{top + 1}>0'], border=BORDER))
    return top + n + 1


def kdv(k, RR):
    return f'INDEX(kd_{k},{RR})'


# ===================================================================== 平台对账
def sheet_pt(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '平台对账（每家店：发货、后台订单、退款、到账、待结算、钱包）', 'O')
    ws['A2'] = '="看的月份："&选年&"年"&选月&"月（在【首页】换）　　单数、金额都是这个月的；待结算是月初、月末的余额"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'B4'
    n = N_ST
    sd = lambda k, s: f'INDEX(sd_{k},{s})'
    used = lambda s: f'INDEX(sd_used,{s})=1'
    # ① 发货与后台
    section(ws, 3, '① 发货与后台订单（核对发货：开单有没有漏、金额跟后台一样不一样）')
    cols1 = [('店铺', 12), ('本月开单\n单数', 9), ('开单金额', 13), ('本月发货\n单数', 9), ('发货金额\n（收入）', 13), ('后台有效订单\n单数', 10),
             ('后台金额', 13), ('后台有付款、\n开单没有\n（单数）', 13), ('那些订单\n的金额', 12), ('开单对上\n后台\n（单数）', 11),
             ('开单没对上\n后台\n（单数）', 11), ('开单－后台\n差额', 12)]
    table_head(ws, 4, cols1, height=50)
    keys1 = ['n_open', 'a_open', 'n_ship', 'a_ship', 'n_bk', 'a_bk', 'n_bkun', 'a_bkun', 'n_hit', 'n_miss', 'bkd']
    fm1 = [GEN] + [CNT if k.startswith('n_') else MONEYZ for k in keys1]
    put_row(ws, 5, ['合计'] + [f'=SUMPRODUCT(sd_used*sd_{k})' for k in keys1], fm1, bold=True)
    for s in range(1, n + 1):
        rr = 5 + s
        put_row(ws, rr, [f'=IF({used(s)},{sd("name", s)},"")'] + [f'=IF({used(s)},{sd(k, s)},"")' for k in keys1], fm1)
    lined(ws, None, 'A', 6, 5 + n, 'A', 'L')
    ROWS['pt_1'] = 5
    r2 = 7 + n
    section(ws, r2, '② 收款和待结算（月初待结算＋发货收入＋改价－扣收入的退款－平台到账、退款出账（不含不用开单的）－线下定金尾款－平台扣点'
                    '＝月末待结算）')
    cols2 = [('店铺', 12), ('月初待结算\n（负数＝预收）', 13), ('本月发货\n收入', 13), ('本月改价', 11), ('平台退款\n（这个月退的）', 12),
             ('其中扣收入\n（已发货的单）', 12), ('平台到账\n（货款）', 13), ('平台退款\n出账', 11), ('其中不用开单的\n（福袋等，算收入）', 13),
             ('线下定金、\n尾款（开单）', 13), ('平台扣点\n（结算的单）', 12), ('月末待结算', 13), ('到账对不上\n开单的金额', 12), ('现在没收清\n单数', 10),
             ('超过提醒\n天数的', 9)]
    table_head(ws, r2 + 1, cols2, height=44)
    keys2 = ['ar0', 'a_ship', 'adj', 'tk_all', 'tk_rec', 'pin', 'pout', 'fd', 'alloc', 'f', 'ar1', 'pun', 'n_pend', 'n_old']
    fm2 = [GEN] + [CNT if k.startswith('n_') else MONEYZ for k in keys2]
    put_row(ws, r2 + 2, ['合计'] + [f'=SUMPRODUCT(sd_used*sd_{k})' for k in keys2], fm2, bold=True)
    for s in range(1, n + 1):
        rr = r2 + 2 + s
        put_row(ws, rr, [f'=IF({used(s)},{sd("name", s)},"")'] + [f'=IF({used(s)},{sd(k, s)},"")' for k in keys2], fm2)
    lined(ws, None, 'A', r2 + 3, r2 + 2 + n, 'A', 'O')
    ROWS['pt_2'] = r2 + 2
    r3 = r2 + 4 + n
    section(ws, r3, '③ 平台钱包（结算账户＝【基础资料】②填的；余额＝期初＋平台流水；最后一栏是平台流水里最后一笔显示的余额）')
    cols3 = [('店铺', 12), ('结算账户', 12), ('月初余额', 13), ('本月货款到账', 13), ('退款出账', 11), ('提现、充值', 13),
             ('推广、服务费、\n运费险、赔付…', 13), ('保证金', 10), ('没归类的', 10), ('月末余额', 13), ('平台显示的余额\n（月底前最后一笔）', 14),
             ('差额', 11), ('在途（提现了\n银行还没记）', 13)]
    table_head(ws, r3 + 1, cols3, height=44)
    for s in range(1, n + 1):
        rr = r3 + 1 + s
        acc = sd('acc', s)
        cells = [f'=IF(AND({used(s)},{acc}>0),{sd("name", s)},"")', f'=IF(AND({used(s)},{acc}>0),INDEX(ac_name,{acc}),"")']
        cells += [f'=IF(AND({used(s)},{acc}>0),{sd(k, s)},"")' for k in ('wb0', 'pin', 'pout', 'wd', 'fee_ls', 'dep_ls', 'uncl', 'wb1')]
        cells += [f'=IF(AND({used(s)},{acc}>0),{sd("wshow", s)},"")', f'=IF(AND({used(s)},{acc}>0),{sd("wdiff", s)},"")',
                  f'=IF(AND({used(s)},{acc}>0),{sd("transit", s)},"")']
        put_row(ws, rr, cells, [GEN, GEN] + [MONEYZ] * 11)
        cf_bad(ws, f'L{rr}', f'AND(ISNUMBER(L{rr}),ABS(N(L{rr}))>=0.005)')
    lined(ws, None, 'A', r3 + 2, r3 + 1 + n, 'A', 'M')
    ROWS['pt_3'] = r3 + 1
    r4 = r3 + 3 + n
    jump(ws, 3, 'H', '↓ ④ 后台有、开单没有的订单', f"'{ws.title}'!A{r4}")
    jump(ws, 3, 'K', '↓ ⑤ 到账对不上开单', f"'{ws.title}'!A{r4 + N_LIST + 3}")
    section(ws, r4, '④ 本月后台有付款、开单没有的订单（要补开单；或者开单的订单号填错了）')
    ROWS['pt_4'] = r4 + 1
    dd = lambda k, RR: f'INDEX(dd_{k},{RR})'
    nxt = list_block(ws, r4 + 1, 'dd_cl', N_LIST, [
        ('店铺', lambda RR: f'INDEX(st_name,{dd("st", RR)})', GEN, 12), ('订单号', lambda RR: f'MID({dd("ka", RR)},2,40)', GEN, 22),
        ('下单时间', lambda RR: dd('time', RR), DATETIME_M, 16), ('商品', lambda RR: dd('goods', RR), GEN, 30),
        ('订单金额', lambda RR: dd('amt', RR), MONEYZ, 12), ('订单状态', lambda RR: dd('stat', RR), GEN, 10)], 'Z')
    r5 = nxt + 1
    section(ws, r5, '⑤ 本月平台到账、退款出账对不上开单的（订单号在【销售开单】找不到：开账以前的订单、漏开单、订单号填错）')
    ROWS['pt_5'] = r5 + 1
    ls = lambda k, RR: f'INDEX(ls_{k},{RR})'
    nxt = list_block(ws, r5 + 1, 'ls_cl2', N_LIST, [
        ('店铺', lambda RR: f'INDEX(st_name,{ls("st", RR)})', GEN, 12), ('时间', lambda RR: ls('dt', RR), DATETIME_M, 16),
        ('场景', lambda RR: ls('scene', RR), GEN, 18), ('金额', lambda RR: ls('wv', RR), MONEYZ, 12),
        ('订单号', lambda RR: f'MID({ls("ka", RR)},2,40)', GEN, 22)], 'AA')
    r6 = nxt + 1
    section(ws, r6, '⑥ 本月开单金额跟后台不一样的')
    ROWS['pt_6'] = r6 + 1
    jump(ws, 3, 'N', '↓ ⑥ 金额不一样', f"'{ws.title}'!A{r6}")
    nxt = list_block(ws, r6 + 1, 'kd_cd', N_LIST, [
        ('店铺', lambda RR: kdv('store', RR), GEN, 12), ('订单号', lambda RR: kdv('ono', RR), GEN, 22),
        ('客户', lambda RR: kdv('cust', RR), GEN, 12), ('开单日期', lambda RR: kdv('du', RR), DATE, 11),
        ('成交金额', lambda RR: kdv('amt', RR), MONEYZ, 12), ('后台金额', lambda RR: kdv('bk', RR), MONEYZ, 12),
        ('差额', lambda RR: kdv('bkd', RR), MONEYZ, 11)], 'AB')
    note(ws, '说明：①「后台有付款、开单没有」按订单号对（开单的订单号或订单号2）；②平台到账＝平台流水归类「货款到账」，退款出账＝「订单退款」（结算以后'
             '从钱包退的）；订单结算了以后，应收（成交＋改价－平台退款）－已收（平台到账＋定金尾款）的差额算平台扣点；③钱包的差额不是 0：平台流水没贴全、'
             '期初余额没填对、或者平台显示的是别的账户（例如保证金）。商品名有【基础资料】①「不用开单」那几个字的后台订单（直播福袋等）不列进④，'
             '它们的到账不列进⑤、不冲待结算，算利润表的收入。', 'O', row=nxt + 1, height=60)
    page(ws, area=f"'{ws.title}'!$A$1:$O${nxt + 1}", rows='1:2')


# ===================================================================== 订单跟踪
def sheet_gzt(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '订单跟踪（现在的状态：已发货没收清、开了单没发货、没填对账成本）', 'I')
    ws['A2'] = '="截止："&TEXT(报截止日,"yyyy-mm-dd")&"（【基础资料】①截止日期，空着＝今天）；按开单的顺序列，每张最多 ' + str(N_LIST) + ' 行"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'A3'
    r1 = 3
    section(ws, r1, '① 已发货、还没收清的（平台待结算、线下未收）')
    ROWS['gzt_1'] = r1 + 1
    ws.cell(r1, 6, '="共 "&MAX(kd_c_up)&" 单，未收合计 "&TEXT(SUMIFS(kd_due,kd_shp,1,kd_due,">=0.005"),"#,##0.00")').font = F_TOTAL
    nxt = list_block(ws, r1 + 1, 'kd_c_up', N_LIST, [
        ('订单号／单号', lambda RR: kdv('ono', RR), GEN, 22), ('店铺', lambda RR: kdv('store', RR), GEN, 10),
        ('客户', lambda RR: kdv('cust', RR), GEN, 12), ('发货日期', lambda RR: kdv('sd', RR), DATE, 11),
        ('应收（成交＋改价\n－平台退款）', lambda RR: f'{kdv("amt", RR)}+{kdv("adj", RR)}-{kdv("ref", RR)}', MONEYZ, 14),
        ('已收', lambda RR: kdv('rcv', RR), MONEYZ, 12), ('未收', lambda RR: kdv('due', RR), MONEYZ, 12),
        ('已发货天数', lambda RR: kdv('days', RR), CNT, 9), ('状态', lambda RR: kdv('st', RR), GEN, 10)], 'Z')
    r2 = nxt + 1
    jump(ws, 1, 'J', '↓ ② 没发货', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 开了单、还没发货的（撤单的不算）')
    ROWS['gzt_2'] = r2 + 1
    ws.cell(r2, 6, '="共 "&MAX(kd_c_us)&" 单"').font = F_TOTAL
    nxt = list_block(ws, r2 + 1, 'kd_c_us', N_LIST, [
        ('订单号／单号', lambda RR: kdv('ono', RR), GEN, 22), ('店铺', lambda RR: kdv('store', RR), GEN, 10),
        ('客户', lambda RR: kdv('cust', RR), GEN, 12), ('开单日期', lambda RR: kdv('du', RR), DATE, 11),
        ('成交金额', lambda RR: kdv('amt', RR), MONEYZ, 14), ('已收（定金、平台）', lambda RR: kdv('rcv', RR), MONEYZ, 12),
        ('开单几天了', lambda RR: f'报截止日-{kdv("du", RR)}', CNT, 12), ('配置', lambda RR: kdv('goods', RR), GEN, 9)], 'AA')
    r3 = nxt + 1
    jump(ws, 1, 'K', '↓ ③ 没对账', f"'{ws.title}'!A{r3}")
    section(ws, r3, '③ 已发货、还没填对账成本的（等工厂对账单；利润表先用预估成本）')
    ROWS['gzt_3'] = r3 + 1
    ws.cell(r3, 6, '="共 "&MAX(kd_c_ur)&" 单，预估成本合计 "&TEXT(SUMIFS(kd_cu,kd_c_ur,">0",kd_cu_e,1),"#,##0.00")').font = F_TOTAL
    nxt = list_block(ws, r3 + 1, 'kd_c_ur', N_LIST, [
        ('订单号／单号', lambda RR: kdv('ono', RR), GEN, 22), ('店铺', lambda RR: kdv('store', RR), GEN, 10),
        ('客户', lambda RR: kdv('cust', RR), GEN, 12), ('发货日期', lambda RR: kdv('sd', RR), DATE, 11),
        ('发货方', lambda RR: kdv('maker', RR), GEN, 14), ('预估成本', lambda RR: kdv('ecost', RR), MONEYZ, 12),
        ('配置', lambda RR: kdv('goods', RR), GEN, 12)], 'AB')
    page(ws, area=f"'{ws.title}'!$A$1:$I${nxt}", rows='1:2')


# ===================================================================== 工厂对账
def sheet_gc(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '工厂对账（工厂、外购供应商：本月发货的成本、对账、付款、应付）', 'K')
    ws['A2'] = '="看的月份："&选年&"年"&选月&"月（在【首页】换）　发货成本＝发货订单的成本（对账成本优先，没有按预估）"'
    ws['A2'].font = F_PLAIN
    ws.freeze_panes = 'B5'
    section(ws, 3, '① 每家工厂、供应商（有余额或这个月有发生的）')
    cols = [('往来单位', 16), ('类型', 9), ('月初应付\n（负数＝预付）', 13), ('本月发货成本', 13), ('其中预估\n（没对账）', 12),
            ('没对账\n单数', 8), ('本月对账成本\n（对账月份＝本月）', 14), ('本月应付登记', 12), ('本月付款', 12), ('月末应付\n（负数＝预付）', 13),
            ('现在还没对账\n的单数', 11)]
    table_head(ws, 4, cols, height=44)
    keys = ['ap0', 'cost', 'cost_e', 'n_e', 'acost', 'yfm', 'paym', 'ap1', 'n_unrec']
    fm = [GEN, GEN] + [CNT if k.startswith('n_') else MONEYZ for k in keys]
    put_row(ws, 5, ['合计', ''] + [f'=SUM(wl_{k})' for k in keys], fm, bold=True)
    nlist = N_DW + 1
    for i in range(nlist):
        rr = 6 + i
        helper(ws, rr, 'Z', f'=IFERROR(MATCH({i + 1},wl_cu,0),0)', INT)
        RR = f'$Z{rr}'
        cells = [f'=IF({RR}=0,"",INDEX(wl_name,{RR}))',
                 f'=IF({RR}=0,"",IF(INDEX(wl_type,{RR})=0,"",CHOOSE(INDEX(wl_type,{RR}),{",".join(chr(34) + t + chr(34) for t in DW_TYPES)})))']
        cells += [f'=IF({RR}=0,"",INDEX(wl_{k},{RR}))' for k in keys]
        put_row(ws, rr, cells, fm)
    ws.column_dimensions['Z'].hidden = True
    ws.conditional_formatting.add(f'A6:K{5 + nlist}', FormulaRule(formula=['$Z6>0'], border=BORDER))
    r2 = 7 + nlist
    jump(ws, 3, 'F', '↓ ② 选一家看订单', f"'{ws.title}'!A{r2}")
    section(ws, r2, '② 选一家看本月发货的订单（跟工厂的对账单一笔一笔对；对账成本在【销售开单】填）')
    label(ws, f'A{r2 + 1}', '往来单位（空着＝①第一家）：')
    sel(ws, f'B{r2 + 1}')
    ws.merge_cells(f'B{r2 + 1}:C{r2 + 1}')
    nm('报单位清单', f"OFFSET('{ws.title}'!$A$6,0,0,MAX(1,MAX(wl_cu)),1)")      # 下拉只给①列出来的（本地，只给下拉用）
    dvx = DataValidation(type='list', formula1='报单位清单', allow_blank=True)
    dvx.showErrorMessage = False
    ws.add_data_validation(dvx)
    dvx.add(f'B{r2 + 1}')
    pick = f'$B${r2 + 1}'
    helper(ws, r2 + 1, 'Y', f'=IF(TRIM({pick}&"")="",IF(MAX(wl_cu)=0,-1,INDEX(wl_p,MATCH(1,wl_cu,0))),IFERROR(INDEX(wl_p,MATCH(TRIM({pick}&""),wl_name,0)),-1))', INT)
    ws.column_dimensions['Y'].hidden = True
    P = f'$Y${r2 + 1}'
    ws.cell(r2 + 1, 5, f'=IF({P}<0,"没有这个往来单位",INDEX(wl_name,{P}+1)&"：本月发货 "&COUNTIFS(kd_mk_i,{P},kd_sm,月末序,kd_shp,1)&" 单，'
                       f'成本 "&TEXT(SUMIFS(kd_cu,kd_mk_i,{P},kd_sm,月末序,kd_shp,1),"#,##0.00"))').font = F_TOTAL
    top = r2 + 2
    cols2 = [('订单号／单号', 22), ('店铺', 10), ('客户', 12), ('发货日期', 11), ('配置', 30), ('预估成本', 12), ('对账成本', 12),
             ('差异\n（对账－预估）', 12), ('对账月份', 10)]
    table_head(ws, top, cols2, height=36)
    for i in range(N_LIST):
        rr = top + 1 + i
        prev = '0' if i == 0 else f'$X{rr - 1}'
        helper(ws, rr, 'X', (f'=IF(OR({P}<0,{prev}<0),-1,IFERROR(_xlfn.MINIFS(kd_row,kd_mk_i,{P},kd_sm,月末序,kd_shp,1,kd_row,">"&{prev}),0))'
                             if i == 0 else
                             f'=IF({prev}<=0,-1,IFERROR(_xlfn.MINIFS(kd_row,kd_mk_i,{P},kd_sm,月末序,kd_shp,1,kd_row,">"&{prev}),0))'), INT)
        RR = f'$X{rr}'
        cond = f'{RR}>0'
        cells = [f'=IF({cond},{kdv("ono", RR)},"")', f'=IF({cond},{kdv("store", RR)},"")', f'=IF({cond},{kdv("cust", RR)},"")',
                 f'=IF({cond},{kdv("sd", RR)},"")', f'=IF({cond},{kdv("goods", RR)},"")', f'=IF({cond},{kdv("ecost", RR)},"")',
                 f'=IF(AND({cond},INDEX(kd_cu_e,MAX(1,{RR}))=0),{kdv("acost", RR)},"")',
                 f'=IF(AND({cond},INDEX(kd_cu_e,MAX(1,{RR}))=0),{kdv("acost", RR)}-{kdv("ecost", RR)},"")',
                 f'=IF(AND({cond},INDEX(kd_acm,MAX(1,{RR}))>0),EDATE(报开账日,INDEX(kd_acm,MAX(1,{RR}))-1),"")']
        put_row(ws, rr, cells, [GEN, GEN, GEN, DATE, GEN, MONEYZ, MONEYZ, MONEYZ, MON_CN])
    ws.column_dimensions['X'].hidden = True
    ws.conditional_formatting.add(f'A{top + 1}:I{top + N_LIST}', FormulaRule(formula=[f'$X{top + 1}>0'], border=BORDER))
    ROWS['gc_pick'] = r2 + 1
    ROWS['gc_2'] = top
    page(ws, area=f"'{ws.title}'!$A$1:$K${top + N_LIST}", rows='1:2')
