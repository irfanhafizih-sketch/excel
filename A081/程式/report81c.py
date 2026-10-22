"""A081 report book, part 3: 往来对账, 资金报表, 费用分析, 税费试算, 税费汇总, 合同执行, 业务查询, 合作项目, 使用说明."""
from rbase81 import *
from ledger81 import md_sum, WDc, PJD, PJc, N_HZ
from report81b import calc_block

N_PARTY = WL1 - R0 + 1


def rmb_upper(x):
    """人民币大写 of a cell expression (TEXT …"[DBNum2][$-804]0" works in Excel, WPS and LibreOffice)"""
    a = f'ABS(ROUND({x},2))'
    c = f'ROUND({a}*100,0)'
    jiao = f'INT(MOD({c},100)/10)'
    fen = f'MOD({c},10)'
    up = lambda n: f'TEXT({n},"[DBNum2][$-804]0")'
    return (f'IF(ROUND({x},2)=0,"零元整",IF({x}<0,"负","")&IF(INT({a})>0,{up(f"INT({a})")}&"元","")'
            f'&IF(AND({jiao}=0,{fen}=0),"整",IF({jiao}=0,IF(INT({a})>0,"零",""),{up(jiao)}&"角")&IF({fen}=0,"整",{up(fen)}&"分")))')


def lined_when_used(ws, r0, r1, c0, c1):
    """no grid on the empty list rows (the statement prints on one or two pages); a line appears once the row has something"""
    from openpyxl.styles import Border
    from openpyxl.formatting.rule import FormulaRule
    for rr in range(r0, r1 + 1):
        for cc in range(CI(c0), CI(c1) + 1):
            ws.cell(rr, cc).border = Border()
    ws.conditional_formatting.add(f'{c0}{r0}:{c1}{r1}', FormulaRule(formula=[f'${c0}{r0}<>""'], border=BORDER))


# ===================================================================================== 往来对账
def build_dz(ws, r):
    title(ws, '往来对账单（跟一个客户、供应商或承运商对账，可以直接打印）', 'J')
    note(ws, '黄格选往来单位、我方公司（空着＝首页选的公司，首页是合计时＝第一家）、起止日期（空着＝首页那年的 1 月 1 日到首页那个月的月底）。'
             '一、期初余额；二、这段时间的每一车（卖给对方的为正，从对方买的、欠对方的运费为负）；三、收付款；四、费用登记、设备款；期末余额＝对方还欠我们的'
             '（负数＝我们欠对方）。最下面有大写金额和盖章栏。', 'J', height=50)
    for c_, t in (('A', '往来单位'), ('E', '我方公司'), ('G', '起'), ('I', '止')):
        plain(ws, 3, c_, t).font = F_TOTAL
    inp(ws, 3, 'B')
    ws.merge_cells('B3:D3')
    inp(ws, 3, 'F')
    inp(ws, 3, 'H', None, DATE)
    inp(ws, 3, 'J', None, DATE)
    dv_list(ws, f"='{WD}'!${WDc['name']}${D0}:${WDc['name']}${D0 + N_PARTY - 1}", 'B3')
    dv_list(ws, f"='{HOME}'!$X$2:$X${1 + N_CO}", 'F3')
    widths(ws, {'A': 12, 'B': 14, 'C': 12, 'D': 14, 'E': 12, 'F': 12, 'G': 11, 'H': 12, 'I': 14, 'J': 16})
    hidden_names(ws, [
        ('对账单位序', f"=IFERROR(MATCH(B3,'{WD}'!${WDc['name']}${D0}:${WDc['name']}${D0 + N_PARTY - 1},0),0)", INT),
        ('对账公司序', '=IF(F3="",IF(选司序>0,选司序,1),IFERROR(MATCH(F3,' + r.c(JC, COc["name"], CO0, CO0 + N_CO - 1) + ',0),1))', INT),
        ('对账内部', '=IF(对账单位序=0,0,INDEX(wd_pco,对账单位序))', INT),
        ('对账起', '=IF(ISNUMBER(H3),H3,年初日)', DATE), ('对账止', '=IF(ISNUMBER(J3),J3,月末)', DATE),
    ], col_label='Y', col_value='Z')
    ws['A4'] = '=IF(对账单位序=0,"↑ 先选往来单位",B3&"　与　"&INDEX(' + r.c(JC, COc['full'], CO0, CO0 + N_CO - 1) + ',对账公司序)&"（"&CHOOSE(对账公司序,' + \
               ','.join(f'司名{k}' for k in range(1, N_CO + 1)) + ')&"）　对账期间："&TEXT(对账起,"yyyy-mm-dd")&" ～ "&TEXT(对账止,"yyyy-mm-dd"))'
    ws['A4'].font = F_SECTION
    rb, zj, fy, gd, qw = r.rb, r.zj, r.fy, r.gd, r.qw
    P, K, PC = '对账单位序', '对账公司序', '对账内部'

    def bal(d_crit):
        return (f'SUMIFS({qw("ar")},{qw("co_i")},{K},{qw("party_i")},{P})-SUMIFS({qw("ap")},{qw("co_i")},{K},{qw("party_i")},{P})'
                f'+SUMIFS({rb("s_gross")},{rb("co_i")},{K},{rb("cus_i")},{P},{rb("ok")},1,{rb("date")},{d_crit})'
                f'-SUMIFS({rb("b_gross")},{rb("co_i")},{K},{rb("sup_i")},{P},{rb("ok")},1,{rb("date")},{d_crit})'
                f'-SUMIFS({rb("f_gross")},{rb("co_i")},{K},{rb("car_i")},{P},{rb("ok")},1,{rb("date")},{d_crit})'
                f'-IF({PC}>0,SUMIFS({rb("s_gross")},{rb("co_i")},{PC},{rb("to_i")},{K},{rb("ok")},1,{rb("date")},{d_crit}),0)'
                + ''.join(f'-SUMIFS({zj("net")},{zj("co_i")},{K},{zj("party_i")},{P},{zj("type")},"{t}",{zj("ok")},1,{zj("chk")},0,'
                          f'{zj("date")},{d_crit})' for t in ('收款', '付款', '资产购置'))
                + f'-SUMIFS({fy("total")},{fy("co_i")},{K},{fy("party_i")},{P},{fy("ok")},1,{fy("date")},{d_crit})'
                  f'+2*SUMIFS({fy("total")},{fy("co_i")},{K},{fy("party_i")},{P},{fy("ok")},1,{fy("type")},"收入",{fy("date")},{d_crit})'
                  f'-SUMIFS({gd("pay")},{gd("co_i")},{K},{gd("vendor_i")},{P},{gd("ok")},1,{gd("acq")},">="&开账序,{gd("buy")},{d_crit})')
    section(ws, 6, '一、期初余额（起日前一天，对方欠我们为正）')
    total(ws, 6, 'J', f'=IF(对账单位序=0,0,ROUND({bal(chr(34) + "<" + chr(34) + "&对账起")},2))', MONEY)
    # 二、车次
    r2 = 8
    section(ws, r2, '二、这段时间的车次（对方欠我们为正）')
    heads(ws, r2 + 1, 'A', ['日期', '单号', '车号', '煤种', '业务', '数量', '单价', '金额', '磅单号', '合同号'])
    C = Cols(DZ, 'dzr', N_RB, start=30)
    for k in ('act', 'cnt', 'eff', 'qty', 'price', 'kind'):
        C.add(k)
    calc_block(ws, C, N_RB)
    for i in range(1, N_RB + 1):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(RB, RBc[k], er)
        c = lambda k: f'${C[k]}{rr}'
        inr = f'AND(N({e("date")})>=对账起,N({e("date")})<=对账止)'
        own = f'N({e("co_i")})={K}'
        f = {
            'kind': (f'=IF(OR(对账单位序=0,N({e("ok")})=0,NOT({inr})),0,IF(AND({own},N({e("cus_i")})={P}),1,0)+IF(AND({own},N({e("sup_i")})={P}),2,0)'
                     f'+IF(AND({own},N({e("car_i")})={P},N({e("f_gross")})<>0),4,0)+IF(AND({PC}>0,N({e("co_i")})={PC},N({e("to_i")})={K}),8,0))'),
        }
        f['act'] = f'=IF({c("kind")}>0,1,0)'
        f['cnt'] = f'={c("act")}' if i == 1 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        kd = c('kind')
        f['eff'] = (f'=IF({kd}=0,0,IF(MOD({kd},2)=1,N({e("s_gross")}),0)-IF(MOD(INT({kd}/2),2)=1,N({e("b_gross")}),0)'
                    f'-IF(MOD(INT({kd}/4),2)=1,N({e("f_gross")}),0)-IF({kd}>=8,N({e("s_gross")}),0))')
        f['qty'] = (f'=IF({kd}=0,0,IF(OR(MOD({kd},2)=1,{kd}>=8),N({e("sq_u")}),IF(MOD(INT({kd}/2),2)=1,N({e("bq_u")}),N({e("fq_u")}))))')
        f['price'] = (f'=IF({kd}=0,0,IF(OR(MOD({kd},2)=1,{kd}>=8),N({e("sp")}),IF(MOD(INT({kd}/2),2)=1,N({e("bp")}),N({e("fp")}))))')
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    cnt = loc(DZ, C['cnt'], D0, D0 + N_RB - 1)
    calc = lambda k: loc(DZ, C[k], D0, D0 + N_RB - 1)
    n2 = 200
    for i in range(n2):
        rr = r2 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
        ent = lambda k: f'INDEX({r.rb(k)},{m})'
        g = lambda col_, body, fm=None: plain(ws, rr, col_, f'=IF({m}=0,"",{body})', fm)
        g('A', ent('date'), DATE)
        g('B', f'{ent("no")}&""')
        g('C', f'{ent("truck")}&""')
        g('D', f'{ent("coal")}&""')
        g('E', f'IF(INDEX({calc("kind")},{m})>=8,"卖给我们",IF(MOD(INDEX({calc("kind")},{m}),2)=1,{ent("type")}&"（卖给对方）",'
               f'IF(MOD(INT(INDEX({calc("kind")},{m})/2),2)=1,{ent("type")}&"（向对方买）","运费")))')
        g('F', f'INDEX({calc("qty")},{m})', QTY)
        g('G', f'INDEX({calc("price")},{m})', MONEY)
        g('H', f'INDEX({calc("eff")},{m})', MONEY)
        g('I', f'{ent("bd")}&""')
        g('J', f'{ent("ht")}&""')
    t2 = r2 + 2 + n2
    lined_when_used(ws, r2 + 2, t2 - 1, 'A', 'J')
    total(ws, t2, 'A', '车次合计')
    total(ws, t2, 'F', f'=SUM(F{r2 + 2}:F{t2 - 1})', QTY)
    total(ws, t2, 'H', f'=SUM({calc("eff")})', MONEY)
    plain(ws, t2, 'J', f'=IF(MAX({cnt})>{n2},"车次太多，只列了前 {n2} 车（合计是全部的）","")').font = F_WARN
    # 三、收付款
    r3 = t2 + 2
    section(ws, r3, '三、收付款（资金台帐：我们收到的为负，我们付给对方的为正）')
    heads(ws, r3 + 1, 'A', ['日期', '账户', '类别', '摘要', '', '收入', '支出', '影响', '凭证／附件', ''])
    Z = Cols(DZ, 'dzz', ZJ1 - R0 + 1, start=40)
    for k in ('act', 'cnt', 'eff'):
        Z.add(k)
    calc_block(ws, Z, ZJ1 - R0 + 1)
    for i in range(1, ZJ1 - R0 + 2):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(ZJ, ZJc[k], er)
        c = lambda k: f'${Z[k]}{rr}'
        f = {'act': (f'=IF(AND(对账单位序>0,N({e("ok")})=1,N({e("chk")})=0,N({e("co_i")})={K},N({e("party_i")})={P},'
                     f'OR({e("type")}="收款",{e("type")}="付款",{e("type")}="资产购置"),N({e("date")})>=对账起,N({e("date")})<=对账止),1,0)')}
        f['cnt'] = f'={c("act")}' if i == 1 else f'=${Z["cnt"]}{rr - 1}+{c("act")}'
        f['eff'] = f'=IF({c("act")}=0,0,-N({e("net")}))'
        for k, v in f.items():
            helper(ws, rr, Z[k], v)
    zcnt = loc(DZ, Z['cnt'], D0, D0 + ZJ1 - R0)
    n3 = 60
    for i in range(n3):
        rr = r3 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{zcnt},0),0)'
        ent = lambda k: f'INDEX({r.zj(k)},{m})'
        g = lambda col_, body, fm=None: plain(ws, rr, col_, f'=IF({m}=0,"",{body})', fm)
        g('A', ent('date'), DATE)
        g('B', f'{ent("acct")}&""')
        g('C', f'{ent("cat")}&""')
        g('D', f'{ent("memo")}&""')
        g('F', f'IF(N({ent("inc")})=0,"",{ent("inc")})', MONEY)
        g('G', f'IF(N({ent("out")})=0,"",{ent("out")})', MONEY)
        g('H', f'-N({ent("net")})', MONEY)
        g('I', f'{ent("att")}&""')
    t3 = r3 + 2 + n3
    lined_when_used(ws, r3 + 2, t3 - 1, 'A', 'J')
    total(ws, t3, 'A', '收付款合计')
    total(ws, t3, 'H', f"=SUM({loc(DZ, Z['eff'], D0, D0 + ZJ1 - R0)})", MONEY)
    # 四、费用登记、设备款
    r4 = t3 + 2
    section(ws, r4, '四、费用登记（欠对方的为负、对方欠我们的为正）、买设备欠的款')
    heads(ws, r4 + 1, 'A', ['日期', '类别', '摘要', '', '', '', '', '影响', '', ''])
    Fq = Cols(DZ, 'dzf', FY1 - R0 + 1, start=45)
    for k in ('act', 'cnt', 'eff'):
        Fq.add(k)
    calc_block(ws, Fq, FY1 - R0 + 1)
    for i in range(1, FY1 - R0 + 2):
        rr, er = D0 + i - 1, R0 + i - 1
        e = lambda k: r.cell(FY, FYc[k], er)
        c = lambda k: f'${Fq[k]}{rr}'
        f = {'act': (f'=IF(AND(对账单位序>0,N({e("ok")})=1,N({e("co_i")})={K},N({e("party_i")})={P},N({e("date")})>=对账起,'
                     f'N({e("date")})<=对账止),1,0)')}
        f['cnt'] = f'={c("act")}' if i == 1 else f'=${Fq["cnt"]}{rr - 1}+{c("act")}'
        f['eff'] = f'=IF({c("act")}=0,0,IF({e("type")}="收入",1,-1)*N({e("total")}))'
        for k, v in f.items():
            helper(ws, rr, Fq[k], v)
    fcnt = loc(DZ, Fq['cnt'], D0, D0 + FY1 - R0)
    n4 = 30
    for i in range(n4):
        rr = r4 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{fcnt},0),0)'
        ent = lambda k: f'INDEX({r.fy(k)},{m})'
        g = lambda col_, body, fm=None: plain(ws, rr, col_, f'=IF({m}=0,"",{body})', fm)
        g('A', ent('date'), DATE)
        g('B', f'{ent("cat")}&""')
        g('C', f'{ent("memo")}&""')
        g('H', f'INDEX({loc(DZ, Fq["eff"], D0, D0 + FY1 - R0)},{m})', MONEY)
    t4 = r4 + 2 + n4
    lined_when_used(ws, r4 + 2, t4 - 1, 'A', 'J')
    plain(ws, t4, 'A', '买设备欠的款（固定资产表供应商＝这个单位，开账以后买的）')
    plain(ws, t4, 'H', f'=IF(对账单位序=0,0,-SUMIFS({gd("pay")},{gd("co_i")},{K},{gd("vendor_i")},{P},{gd("ok")},1,{gd("acq")},">="&开账序,'
                       f'{gd("buy")},">="&对账起,{gd("buy")},"<="&对账止))', MONEY)
    total(ws, t4 + 1, 'A', '费用、设备款合计')
    total(ws, t4 + 1, 'H', f"=SUM({loc(DZ, Fq['eff'], D0, D0 + FY1 - R0)})+H{t4}", MONEY)
    rE = t4 + 3
    total(ws, rE, 'A', '期末余额（对方欠我们为正，负数＝我们欠对方）')
    total(ws, rE, 'J', f'=J6+H{t2}+H{t3}+H{t4 + 1}', MONEY)
    plain(ws, rE + 1, 'A', '核对：按止日直接算的余额')
    plain(ws, rE + 1, 'J', f'=IF(对账单位序=0,0,ROUND({bal(chr(34) + "<=" + chr(34) + "&对账止")},2))', MONEY)
    plain(ws, rE + 2, 'A', '差额（应为 0）')
    plain(ws, rE + 2, 'J', f'=ROUND(J{rE}-J{rE + 1},2)', MONEY)
    cf_bad(ws, f'J{rE + 2}', f'ABS(J{rE + 2})>0.005')
    plain(ws, rE + 3, 'A', f'="期末余额大写：人民币"&{rmb_upper(f"J{rE}")}').font = F_TOTAL
    ws.merge_cells(f'A{rE + 3}:J{rE + 3}')
    plain(ws, rE + 4, 'A', '=IF(J' + str(rE) + '>=0,"以上余额为贵方尚欠我方款项，请核对后盖章确认。","以上余额为我方尚欠贵方款项，请核对后盖章确认。")')
    ws.merge_cells(f'A{rE + 4}:J{rE + 4}')
    plain(ws, rE + 6, 'A', '我方（盖章）：').font = F_TOTAL
    plain(ws, rE + 6, 'F', '对方（盖章）：').font = F_TOTAL
    plain(ws, rE + 7, 'A', '经办人：　　　　日期：')
    plain(ws, rE + 7, 'F', '经办人：　　　　日期：')
    ROWS['dz'] = dict(open=6, trips=t2, cash=t3, other=t4 + 1, end=rE, check=rE + 2)
    ws.print_area = f'A1:J{rE + 7}'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# ===================================================================================== 资金报表
def build_zjb(ws, r):
    title(ws, '资金报表（每个账户：月初、本月收支、互转、月底；本月收支按类别）', 'L')
    note(ws, '首页选的公司（合计＝所有公司）和月份。收入、支出不含自己账户之间的互转，互转单独两栏；月底余额＝月初＋收入－支出＋转入－转出，'
             '跟资金台帐最后一行的余额一样。下面是本月按收支类别的汇总（钱花到哪去了）。', 'L', height=44)
    ws['A3'] = '=集团名称&"　"&月份名&"　"&IF(选司序=0,"所有公司",选司)'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['账户', '公司', '类型', '月初余额', '本月收入', '本月支出', '互转转入', '互转转出', '月底余额', '本年收入', '本年支出', '说明'],
          height=32)
    widths(ws, {'A': 18, 'B': 12, 'C': 8, 'D': 14, 'E': 14, 'F': 14, 'G': 13, 'H': 13, 'I': 14, 'J': 14, 'K': 14, 'L': 30})
    zj = r.zj
    n_acc = ACC1 - ACC0 + 1
    C = Cols(ZJB, 'zja', n_acc, start=30)
    for k in ('a', 'name', 'co', 'type', 'open', 'm0', 'inc', 'out', 'tin', 'tout', 'end', 'inc_y', 'out_y', 'act', 'cnt'):
        C.add(k)
    calc_block(ws, C, n_acc)
    for i in range(n_acc):
        rr, er = D0 + i, ACC0 + i
        c = lambda k: f'${C[k]}{rr}'
        a = c('a')
        e = lambda k: r.cell(JC, ACCc[k], er)
        flow = lambda col_, key, crit: f'SUMIFS({zj(col_)},{zj(key)},{a},{zj("ym")},{crit})'
        tr = lambda col_, key, crit: f'SUMIFS({zj(col_)},{zj(key)},{a},{zj("type")},"内部转账",{zj("ym")},{crit})'
        f = {'a': i + 1, 'name': f'={e("name")}&""', 'co': f'={e("co_u")}&""', 'type': f'={e("type")}&""', 'open': f'=N({e("open")})'}
        nx = lambda col_, crit: f'({flow(col_, "acct_i", crit)}-{tr(col_, "acct_i", crit)})'
        f['m0'] = (f'={c("open")}+{flow("net", "acct_i", "c_ltm")}+{tr("out", "peer_i", "c_ltm")}-{tr("inc", "peer_i", "c_ltm")}')
        f['inc'] = '=' + nx('inc', '本月')
        f['out'] = '=' + nx('out', '本月')
        f['tin'] = f'={tr("inc", "acct_i", "本月")}+{tr("out", "peer_i", "本月")}'
        f['tout'] = f'={tr("out", "acct_i", "本月")}+{tr("inc", "peer_i", "本月")}'
        f['end'] = f'={c("m0")}+{c("inc")}-{c("out")}+{c("tin")}-{c("tout")}'
        yr = '">="&年初月'
        f['inc_y'] = (f'=SUMIFS({zj("inc")},{zj("acct_i")},{a},{zj("ym")},{yr},{zj("ym")},c_le)'
                      f'-SUMIFS({zj("inc")},{zj("acct_i")},{a},{zj("type")},"内部转账",{zj("ym")},{yr},{zj("ym")},c_le)')
        f['out_y'] = (f'=SUMIFS({zj("out")},{zj("acct_i")},{a},{zj("ym")},{yr},{zj("ym")},c_le)'
                      f'-SUMIFS({zj("out")},{zj("acct_i")},{a},{zj("type")},"内部转账",{zj("ym")},{yr},{zj("ym")},c_le)')
        f['act'] = f'=IF(AND({c("name")}<>"",OR(选司序=0,{c("co")}=选司)),1,0)'
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    cnt = loc(ZJB, C['cnt'], D0, D0 + n_acc - 1)
    n_show = n_acc
    vis = [('A', 'name'), ('B', 'co'), ('C', 'type'), ('D', 'm0'), ('E', 'inc'), ('F', 'out'), ('G', 'tin'), ('H', 'tout'), ('I', 'end'),
           ('J', 'inc_y'), ('K', 'out_y')]
    for i in range(n_show):
        rr = D0 + i
        m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
        for c_, k in vis:
            plain(ws, rr, c_, f'=IF({m}=0,"",INDEX({loc(ZJB, C[k], D0, D0 + n_acc - 1)},{m}))', None if k in ('name', 'co', 'type') else MONEY)
    tr_ = D0 + n_show
    total(ws, tr_, 'A', '合计')
    for c_ in 'DEFGHIJK':
        total(ws, tr_, c_, f'=SUM({c_}{D0}:{c_}{tr_ - 1})', MONEY)
    ROWS['zjb_total'] = tr_
    # 本月按类别
    r2 = tr_ + 2
    ROWS['zjb_cat'] = r2 + 2
    section(ws, r2, '本月收支按类别')
    heads(ws, r2 + 1, 'A', ['收支类别', '类型', '', '本月收入', '本月支出', '本年收入', '本年支出'])
    n_cat = LB1 - R0 + 1
    K = Cols(ZJB, 'zjc', n_cat, start=50)
    for k in ('ci', 'name', 'type', 'inc', 'out', 'inc_y', 'out_y', 'act', 'cnt'):
        K.add(k)
    calc_block(ws, K, n_cat)
    for i in range(n_cat):
        rr, er = D0 + i, R0 + i
        c = lambda k: f'${K[k]}{rr}'
        e = lambda k: r.cell(LB, LBc[k], er)
        sm = lambda col_, crit2: (f'SUMIFS({zj(col_)},{zj("cat_i")},{c("ci")},{zj("co_i")},司条件,{zj("ok")},1,{crit2})')
        f = {'ci': i + 1, 'name': f'={e("name")}&""', 'type': f'={e("typ_u")}&""',
             'inc': '=' + sm('inc', f'{zj("ym")},本月'), 'out': '=' + sm('out', f'{zj("ym")},本月'),
             'inc_y': '=' + sm('inc', f'{zj("ym")},">="&年初月,{zj("ym")},c_le'), 'out_y': '=' + sm('out', f'{zj("ym")},">="&年初月,{zj("ym")},c_le')}
        f['act'] = f'=IF(AND({c("name")}<>"",OR({c("inc")}<>0,{c("out")}<>0,{c("inc_y")}<>0,{c("out_y")}<>0)),1,0)'
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${K["cnt"]}{rr - 1}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, K[k], v)
    kcnt = loc(ZJB, K['cnt'], D0, D0 + n_cat - 1)
    for i in range(n_cat):
        rr = r2 + 2 + i
        m = f'IFERROR(MATCH({i + 1},{kcnt},0),0)'
        for c_, k in (('A', 'name'), ('B', 'type'), ('D', 'inc'), ('E', 'out'), ('F', 'inc_y'), ('G', 'out_y')):
            plain(ws, rr, c_, f'=IF({m}=0,"",INDEX({loc(ZJB, K[k], D0, D0 + n_cat - 1)},{m}))', None if k in ('name', 'type') else MONEY)
    plain(ws, r2 + 2 + n_cat, 'A', '（待查：类别没选或不对的钱不在这里，看首页「要处理的问题」）').font = F_HELPER


# ===================================================================================== 费用分析
def build_fyf(ws, r):
    title(ws, '费用分析（首页选的公司、年份，每个类别每个月）', 'Q')
    note(ws, '资金台帐、费用登记里类型是费用、进货费用、加工费用的类别，加上工资（按岗位）和设备折旧；进货费用、加工费用会分摊进煤的成本，'
             '其他的进利润表的期间费用。看哪一类花得多、哪个月花得多。', 'Q', height=36)
    ws['A3'] = '=集团名称&"　"&选年&"年　"&IF(选司序=0,"所有公司",选司)'
    ws['A3'].font = F_SECTION
    head(ws, 5, 'A', '类别')
    head(ws, 5, 'B', '类型')
    head(ws, 5, 'C', '利润表归属')
    for m in range(1, 13):
        head(ws, 5, CL(3 + m), f'{m}月')
    head(ws, 5, 'P', '全年（到选的月）')
    head(ws, 5, 'Q', '本月')
    widths(ws, dict({'A': 18, 'B': 9, 'C': 12, 'P': 14, 'Q': 13}, **{CL(3 + m): 11 for m in range(1, 13)}))
    ws.freeze_panes = 'D6'
    zj, fy = r.zj, r.fy
    n_cat = LB1 - R0 + 1
    C = Cols(FYF, 'fyr', n_cat + 6, start=30)
    for k in ('ci', 'name', 'type', 'grp', 'month', 'year', 'act', 'cnt', 'rank'):
        C.add(k)
    calc_block(ws, C, n_cat + 6)
    mcols = []
    for m in range(1, 13):
        mcols.append(C.add(f'm{m}'))
        head(ws, 5, mcols[-1], f'm{m}', helper=True)
        ws.column_dimensions[mcols[-1]].hidden = True
    gz, gd = r.gz, r.gd
    for i in range(n_cat + 6):
        rr = D0 + i
        c = lambda k: f'${C[k]}{rr}'
        if i < n_cat:
            er = R0 + i
            e = lambda k: r.cell(LB, LBc[k], er)
            f = {'ci': i + 1, 'name': f'={e("name")}&""', 'type': f'={e("typ_u")}&""', 'grp': f'={e("grp_u")}&""'}
            amt = lambda ym: (f'(-SUMIFS({zj("net")},{zj("cat_i")},{c("ci")},{zj("co_i")},司条件,{zj("ok")},1,{zj("chk")},0,{zj("ym")},{ym})'
                              f'+SUMIFS({fy("amt")},{fy("cat_i")},{c("ci")},{fy("co_i")},司条件,{fy("ok")},1,{fy("ym")},{ym}))')
            okt = f'OR({c("type")}="费用",{c("type")}="进货费用",{c("type")}="加工费用")'
        else:
            post = ['加工', '管理', '销售'][(i - n_cat) % 3]
            if i - n_cat < 3:
                f = {'ci': 0, 'name': f'工资（{post}）', 'type': '工资', 'grp': {'加工': '加工费用', '管理': '管理费用', '销售': '销售费用'}[post]}
                amt = lambda ym, post=post: (f'(SUMIFS({gz("gross")},{gz("co_i")},司条件,{gz("ym_u")},{ym},{gz("ok")},1,{gz("post")},"{post}")'
                                             f'+SUMIFS({gz("co_si")},{gz("co_i")},司条件,{gz("ym_u")},{ym},{gz("ok")},1,{gz("post")},"{post}"))')
            else:
                key = {'加工': 'pj_dep', '管理': 'dep_admin', '销售': 'dep_sell'}[post]
                f = {'ci': 0, 'name': f'设备折旧（{post}）', 'type': '折旧', 'grp': {'加工': '加工费用', '管理': '管理费用', '销售': '销售费用'}[post]}
                amt = lambda ym, key=key: md_sum(key, 'sel', ym, ym)
            okt = 'TRUE'
        for m in range(1, 13):
            ym = f'(选年*100+{m})'
            f[f'm{m}'] = f'=IF(AND({okt},{m}<=选月),{amt(ym)},0)'
        f['year'] = '=' + '+'.join(c(f'm{m}') for m in range(1, 13))
        f['month'] = f'=CHOOSE(选月,{",".join(c(f"m{m}") for m in range(1, 13))})'
        f['act'] = f'=IF(AND({c("name")}<>"",{okt},OR({",".join(c(f"m{m}") + "<>0" for m in range(1, 13))})),1,0)'
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        f['rank'] = f'=IF({c("month")}>0.005,{c("month")}+{i + 1}*1E-9,0)'
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    for k in ('name', 'month', 'year', 'rank'):
        C.nm(k)
    cnt = loc(FYF, C['cnt'], D0, D0 + n_cat + 5)
    n_show = 60
    for i in range(n_show):
        rr = D0 + i
        m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
        cl = lambda k: loc(FYF, C[k], D0, D0 + n_cat + 5)
        plain(ws, rr, 'A', f'=IF({m}=0,"",INDEX({cl("name")},{m}))')
        plain(ws, rr, 'B', f'=IF({m}=0,"",INDEX({cl("type")},{m}))')
        plain(ws, rr, 'C', f'=IF({m}=0,"",INDEX({cl("grp")},{m}))')
        for mm in range(1, 13):
            plain(ws, rr, CL(3 + mm), f'=IF(OR({m}=0,{mm}>选月),"",INDEX({cl(f"m{mm}")},{m}))', MONEY)
        plain(ws, rr, 'P', f'=IF({m}=0,"",INDEX({cl("year")},{m}))', MONEY)
        plain(ws, rr, 'Q', f'=IF({m}=0,"",INDEX({cl("month")},{m}))', MONEY)
    tr = D0 + n_show
    total(ws, tr, 'A', '合计')
    for c_ in [CL(3 + mm) for mm in range(1, 13)] + ['P', 'Q']:
        total(ws, tr, c_, f'=SUM({c_}{D0}:{c_}{tr - 1})', MONEY)
    ROWS['fyf_total'] = tr


# ===================================================================================== 税费试算、税费汇总
SF_LINES = [
    ('一、增值税（申报口径：按发票）', None, 'h'),
    ('　　销项税额（销项发票，开票月份）', 'vat_out_inv', ''),
    ('　　销项税额（按车次：设置成没开票也算时用这一行）', 'vat_out_trip', ''),
    ('　　本月用的销项税额', 'vat_out', 'b'),
    ('　　进项税额（进项发票，抵扣月份）', 'vat_in', ''),
    ('　　上期留抵', 'cr_prev', ''),
    ('　　本月应交增值税', 'vat_pay', 'b'),
    ('　　期末留抵（进项多的，下个月接着抵）', 'cr_end', ''),
    ('二、附加税（跟着增值税）', None, 'h'),
    ('　　城市维护建设税', 'city', ''),
    ('　　教育费附加', 'edu', ''),
    ('　　地方教育附加', 'edu2', ''),
    ('三、印花税（买卖合同）', None, 'h'),
    ('　　采购金额（不含税）', 'sb_buy', ''),
    ('　　销售金额（不含税）', 'sb_sale', ''),
    ('　　印花税', 'stamp', 'b'),
    ('四、企业所得税（按季度预缴）', None, 'h'),
    ('　　本年累计利润总额（内账）', 'ytd_pbt', ''),
    ('　　是否按小微企业（1＝是）', 'micro', 'i'),
    ('　　本年累计应纳所得税', 'ytd_tax', ''),
    ('　　本季应预缴（季末月才有）', 'cit_q', 'b'),
    ('五、代扣个人所得税（工资）', 'iit', 'b'),
]


def _tax_val(key, k, lo, hi):
    if key in ('cr_prev',):
        return f'IF(选司序=0,SUMIFS(md_cr_prev,md_ym,{lo}),SUMIFS(md_cr_prev,md_k,选司序,md_ym,{lo}))'
    if key in ('cr_end', 'ytd_pbt', 'micro', 'ytd_tax'):
        return f'IF(选司序=0,SUMIFS(md_{key},md_ym,{hi}),SUMIFS(md_{key},md_k,选司序,md_ym,{hi}))'
    return md_sum(key, k, lo, hi)


def build_sf(ws, r):
    title(ws, '税费试算（首页选的公司、月份）', 'E')
    note(ws, '增值税按发票算（销项发票按开票月份、进项发票按抵扣月份；基础资料设成「没开票的销售也算销项」就按车次算）；附加税＝应交增值税×城建税率、'
             '教育费附加 3%、地方教育附加 2%（六税两费减半的公司打五折）；印花税＝（采购金额×核定比例＋销售金额×核定比例）×万分之三；'
             '企业所得税按本年累计利润算，年应纳税所得额不超过 300 万、人数、资产都符合的按小微企业实际税负 5%，季末月算本季应预缴（减掉前面季度已经预缴的）；'
             '个税＝工资表本月代扣的。这是试算，申报以税务系统为准。', 'E', height=64)
    ws['A3'] = '=集团名称&"　"&月份名&"　"&IF(选司序=0,"所有公司（合计）",选司)'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目', '本月', '本年累计', '说明', ''])
    widths(ws, {'A': 46, 'B': 15, 'C': 15, 'D': 50})
    rows = {}
    for i, (label, key, kind) in enumerate(SF_LINES):
        rr = 6 + i
        rows[label] = rr
        fn = total if kind in ('b', 'h') else plain
        fn(ws, rr, 'A', label)
        if key:
            fm = INT if kind == 'i' else MONEY
            v = _tax_val(key, 'sel', '本月', '本月')
            fn(ws, rr, 'B', f'=IF(选司序=0,"",{v})' if key == 'micro' else '=' + v, fm)
            if key not in ('cr_prev', 'cr_end', 'ytd_pbt', 'micro', 'ytd_tax'):
                fn(ws, rr, 'C', '=' + _tax_val(key, 'sel', '年初月', '本月'), fm)
    rr = 6 + len(SF_LINES)
    total(ws, rr, 'A', '本月应交合计（增值税＋附加＋印花＋所得税＋个税）')
    pay = '+'.join(f'B{rows[x]}' for x in ('　　本月应交增值税', '　　城市维护建设税', '　　教育费附加', '　　地方教育附加', '　　印花税',
                                          '　　本季应预缴（季末月才有）', '五、代扣个人所得税（工资）'))
    total(ws, rr, 'B', f'={pay}', MONEY)
    total(ws, rr, 'C', '=' + '+'.join(f'C{rows[x]}' for x in ('　　本月应交增值税', '　　城市维护建设税', '　　教育费附加', '　　地方教育附加', '　　印花税',
                                                           '　　本季应预缴（季末月才有）', '五、代扣个人所得税（工资）')), MONEY)
    rows['due'] = rr
    rr += 2
    section(ws, rr, '本月已交（资金台帐「税费」类别，按税种）')
    from ledger81 import TAXES
    for i, tx in enumerate(TAXES):
        plain(ws, rr + 1 + i, 'A', f'　　{tx}')
        plain(ws, rr + 1 + i, 'B', '=' + md_sum(f'paid_{i}', 'sel', '本月', '本月'), MONEY)
        plain(ws, rr + 1 + i, 'C', '=' + md_sum(f'paid_{i}', 'sel', '年初月', '本月'), MONEY)
    rows['paid'] = (rr + 1, rr + len(TAXES))
    rr += len(TAXES) + 2
    section(ws, rr, '账面（按车次）和申报（按发票）的增值税对比')
    lines = [('　　车次的销项税额（发货就算）', f'SUMIFS({r.rb("s_tax")},{r.rb("co_i")},司条件,{r.rb("ok")},1,{r.rb("ym")},本月)'),
             ('　　销项发票的税额', md_sum('vat_out_inv', 'sel', '本月', '本月')),
             ('　　车次的进项税额（煤款、运费）', f'SUMIFS({r.rb("b_tax")},{r.rb("co_i")},司条件,{r.rb("ok")},1,{r.rb("ym")},本月)'
                                         f'+SUMIFS({r.rb("f_vat")},{r.rb("co_i")},司条件,{r.rb("ok")},1,{r.rb("ym")},本月)'
                                         f'+SUMIFS({r.rb("s_tax")},{r.rb("to_i")},司条件,{r.rb("ok")},1,{r.rb("ym")},本月)'),
             ('　　进项发票的税额（本月抵扣）', md_sum('vat_in', 'sel', '本月', '本月'))]
    for i, (label, f_) in enumerate(lines):
        plain(ws, rr + 1 + i, 'A', label)
        plain(ws, rr + 1 + i, 'B', '=' + f_, MONEY)
    plain(ws, rr + 1, 'D', '车次比发票多＝发了货还没开票（销售汇总看哪个客户）').font = F_HELPER
    plain(ws, rr + 3, 'D', '车次比发票多＝进了煤还没收到票（采购汇总、运费汇总看是谁）').font = F_HELPER
    ROWS['sf'] = rows
    for label, txt in (('　　本月应交增值税', '销项－进项－上期留抵，负数为 0（留到下个月）'),
                       ('　　城市维护建设税', '城建税率在基础资料公司表（市区 7%、县城 5%、其他 1%）'),
                       ('　　印花税', '核定比例、税率在基础资料；六税两费减半的打五折'),
                       ('　　是否按小微企业（1＝是）', '本年累计利润不超过 300 万，公司表的从业人数、资产总额也符合（空着＝符合）'),
                       ('　　本季应预缴（季末月才有）', '3、6、9、12 月算：本年累计应纳－前面季度已经预缴的')):
        plain(ws, rows[label], 'D', txt).font = F_HELPER


SFH_LINES = [('销项税额', 'vat_out'), ('进项税额', 'vat_in'), ('应交增值税', 'vat_pay'), ('期末留抵', 'cr_end'), ('城市维护建设税', 'city'),
             ('教育费附加', 'edu'), ('地方教育附加', 'edu2'), ('印花税', 'stamp'), ('企业所得税（季度预缴）', 'cit_q'), ('代扣个人所得税', 'iit')]


def build_sfh(ws, r):
    title(ws, '税费汇总（首页选的公司、年份，每个月一栏，报税前核对）', 'O')
    note(ws, '每个月要交的税：增值税、附加税、印花税、企业所得税（季末月）、代扣个税，跟资金台帐实际交的比；差额＝还没交的（或多交的）。'
             '每个月怎么算的看【税费试算】（首页换月份）。', 'O', height=36)
    ws['A3'] = '=集团名称&"　"&选年&"年　"&IF(选司序=0,"所有公司（合计）",选司)'
    ws['A3'].font = F_SECTION
    head(ws, 5, 'A', '项目')
    for m in range(1, 13):
        head(ws, 5, CL(1 + m), f'{m}月')
    head(ws, 5, 'N', '全年（到选的月）')
    widths(ws, dict({'A': 26, 'N': 14}, **{CL(1 + m): 11 for m in range(1, 13)}))
    ws.freeze_panes = 'B6'
    rows = {}
    for i, (label, key) in enumerate(SFH_LINES):
        rr = 6 + i
        rows[label] = rr
        plain(ws, rr, 'A', label)
        for m in range(1, 13):
            ym = f'(选年*100+{m})'
            v = _tax_val(key, 'sel', ym, ym)
            plain(ws, rr, CL(1 + m), f'=IF({m}>选月,"",{v})', MONEY)
        if key != 'cr_end':
            plain(ws, rr, 'N', f'=SUM(B{rr}:M{rr})', MONEY)
    rr = 6 + len(SFH_LINES)
    due = ['应交增值税', '城市维护建设税', '教育费附加', '地方教育附加', '印花税', '企业所得税（季度预缴）', '代扣个人所得税']
    total(ws, rr, 'A', '应交合计')
    for m in range(1, 14):
        c_ = CL(1 + m)
        total(ws, rr, c_, '=' + '+'.join(f'N({c_}{rows[x]})' for x in due), MONEY)
    from ledger81 import TAXES
    total(ws, rr + 1, 'A', '已交合计（资金台帐「税费」）')
    for m in range(1, 13):
        ym = f'(选年*100+{m})'
        total(ws, rr + 1, CL(1 + m), f'=IF({m}>选月,"",' + '+'.join(md_sum(f'paid_{i}', 'sel', ym, ym) for i in range(len(TAXES))) + ')', MONEY)
    total(ws, rr + 1, 'N', f'=SUM(B{rr + 1}:M{rr + 1})', MONEY)
    total(ws, rr + 2, 'A', '差额（应交－已交）')
    for m in range(1, 14):
        c_ = CL(1 + m)
        total(ws, rr + 2, c_, f'=N({c_}{rr})-N({c_}{rr + 1})', MONEY)
    ROWS['sfh'] = dict(rows, due=rr, paid=rr + 1, diff=rr + 2)


# ===================================================================================== 合同执行
def build_htz(ws, r):
    title(ws, '合同执行（每份合同执行了多少、开了多少票、收付了多少）', 'R')
    note(ws, '日报明细的「合同号」填了这份合同的，算执行：采购合同按采购价税合计，销售合同按销售价税合计，运输合同按运费价税合计；发票的合同号算已开票；'
             '资金台帐的关联单号填合同号的算收付款。到了结束日期还没执行完、或执行超过合同数量的有提示。', 'R', height=44)
    heads(ws, 5, 'A', ['合同编号', '公司', '类型', '对方单位', '煤种', '签订日期', '结束日期', '合同数量', '合同金额', '已执行车数', '已执行数量',
                       '已执行金额', '执行率', '剩余数量', '已开票', '已收付款', '状态', '附件'], height=32)
    widths(ws, {'A': 14, 'B': 10, 'C': 7, 'D': 24, 'E': 13, 'F': 11, 'G': 11, 'H': 11, 'I': 13, 'J': 9, 'K': 11, 'L': 13, 'M': 8, 'N': 11,
                'O': 13, 'P': 13, 'Q': 16, 'R': 10})
    ws.freeze_panes = 'B6'
    rb = r.rb
    n = HT1 - R0 + 1
    C = Cols(HTZ, 'htk', n, start=30)
    for k in ('act', 'cnt', 'trips', 'qty', 'amt', 'inv', 'paid'):
        C.add(k)
    calc_block(ws, C, n)
    for i in range(n):
        rr, er = D0 + i, R0 + i
        e = lambda k: r.cell(HT, HTc[k], er)
        c = lambda k: f'${C[k]}{rr}'
        no, kind = f'{e("no")}&""', e('kind')
        g = lambda body: f'=IF({c("act")}=0,0,{body})'
        f = {'act': f'=IF(N({e("ok")})=1,1,0)'}
        f['cnt'] = f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}'
        f['trips'] = g(f'COUNTIFS({rb("ht")},{no},{rb("ok")},1)')
        pick = lambda b, s, t: f'IF({kind}="采购",{b},IF({kind}="销售",{s},IF({kind}="运输",{t},0)))'
        sm = lambda col_: f'SUMIFS({rb(col_)},{rb("ht")},{no},{rb("ok")},1)'
        f['qty'] = g(pick(sm('bq_u'), sm('sq_u'), sm('fq_u')))
        f['amt'] = g(pick(sm('b_gross'), sm('s_gross'), sm('f_gross')))
        f['inv'] = g(f'SUMIFS({r.jx("total")},{r.jx("ht")},{no},{r.jx("ok")},1)+SUMIFS({r.xx("total")},{r.xx("ht")},{no},{r.xx("ok")},1)')
        f['paid'] = g(f'ABS(SUMIFS({r.zj("net")},{r.zj("ref")},{no},{r.zj("ok")},1))')
        for k, v in f.items():
            helper(ws, rr, C[k], v)
    cnt = loc(HTZ, C['cnt'], D0, D0 + n - 1)
    cl = lambda k: loc(HTZ, C[k], D0, D0 + n - 1)
    n_show = 200
    for i in range(n_show):
        rr = D0 + i
        m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
        ent = lambda k: f'INDEX({r.ht(k)},{m})'
        g = lambda col_, body, fm=None: plain(ws, rr, col_, f'=IF({m}=0,"",{body})', fm)
        g('A', f'{ent("no")}&""')
        g('B', f'{ent("co_u")}&""')
        g('C', f'{ent("kind")}&""')
        g('D', f'{ent("party")}&""')
        g('E', f'{ent("coal")}&""')
        g('F', f'IF(ISNUMBER({ent("sign")}),{ent("sign")},"")', DATE)
        g('G', f'IF(ISNUMBER({ent("end")}),{ent("end")},"")', DATE)
        g('H', f'N({ent("qty")})', QTY)
        g('I', ent('amt_u'), MONEY)
        g('J', f'INDEX({cl("trips")},{m})', INT)
        g('K', f'INDEX({cl("qty")},{m})', QTY)
        g('L', f'INDEX({cl("amt")},{m})', MONEY)
        g('M', f'IF(N(H{rr})>0,K{rr}/H{rr},IF(N(I{rr})>0,L{rr}/I{rr},""))', PCT)
        g('N', f'IF(N(H{rr})>0,H{rr}-K{rr},"")', QTY)
        g('O', f'INDEX({cl("inv")},{m})', MONEY)
        g('P', f'INDEX({cl("paid")},{m})', MONEY)
        g('Q', f'IF(AND(N(H{rr})>0,K{rr}>H{rr}*1.0001),"超过合同数量",IF(AND(ISNUMBER(G{rr}),G{rr}<月末,N(N{rr})>0.0005),"到期还没执行完",""))')
        g('R', f'IF({ent("att")}="","",HYPERLINK({ent("att")}&"","打开"))')
    cf_bad(ws, f'Q{D0}:Q{D0 + n_show - 1}', f'Q{D0}="超过合同数量"')
    cf_remind(ws, f'Q{D0}:Q{D0 + n_show - 1}', f'Q{D0}="到期还没执行完"')


# ===================================================================================== 业务查询
def build_cxq(ws, r):
    title(ws, '业务查询（输入单号、合同号、磅单号、车号或发票号，一次查到相关的车次、合同、发票、收付款）', 'N')
    note(ws, '在黄格输入要查的号码（跟录入时一模一样），下面列出：日报明细里单号／合同号／磅单号／车号是它的车次；合同号是它的合同（或查到的车次用的合同）；'
             '发票号码、合同号或关联单号是它的发票；资金台帐、费用登记的关联单号是它的；加工单号是它的。附件位置填了的，点「打开」看扫描件。', 'N', height=50)
    plain(ws, 3, 'A', '要查的号码').font = F_TOTAL
    inp(ws, 3, 'B')
    ws.merge_cells('B3:D3')
    widths(ws, {'A': 12, 'B': 14, 'C': 8, 'D': 10, 'E': 14, 'F': 20, 'G': 20, 'H': 10, 'I': 12, 'J': 12, 'K': 12, 'L': 12, 'M': 12, 'N': 8})
    hidden_names(ws, [('查号', '=TRIM(B3&"")', None)], col_label='Y', col_value='Z')
    plain(ws, 4, 'A', '=IF(查号="","↑ 输入号码","")').font = F_WARN
    secs = []

    def section_list(row0, label, src_name, src_r1, cond_fn, cols, n_show, prefix, start):
        C = Cols(CXQ, prefix, src_r1 - R0 + 1, start=start)
        for k in ('act', 'cnt'):
            C.add(k)
        calc_block(ws, C, src_r1 - R0 + 1)
        for i in range(src_r1 - R0 + 1):
            rr, er = D0 + i, R0 + i
            c = lambda k: f'${C[k]}{rr}'
            helper(ws, rr, C['act'], f'=IF(查号="",0,IF({cond_fn(er)},1,0))')
            helper(ws, rr, C['cnt'], f'={c("act")}' if i == 0 else f'=${C["cnt"]}{rr - 1}+{c("act")}')
        cnt = loc(CXQ, C['cnt'], D0, src_r1 - R0 + D0)
        ROWS.setdefault('cxq', {})[prefix] = row0 + 2
        section(ws, row0, f'=" {label}（"&MAX({cnt})&" 条）"')
        heads(ws, row0 + 1, 'A', [h for h, _, _ in cols])
        for i in range(n_show):
            rr = row0 + 2 + i
            m = f'IFERROR(MATCH({i + 1},{cnt},0),0)'
            for j, (h, body, fm) in enumerate(cols):
                plain(ws, rr, CL(1 + j), f'=IF({m}=0,"",{body(m)})', fm)
        return row0 + 2 + n_show + 1

    rbx = lambda k, er: f'({r.cell(RB, RBc[k], er)}&"")'
    rr = 6
    rr = section_list(rr, '① 车次（日报明细）', RB, RB1,
                      lambda er: f'OR({rbx("no", er)}=查号,{rbx("ht", er)}=查号,{rbx("bd", er)}=查号,{rbx("truck", er)}=查号)',
                      [('日期', lambda m: f'INDEX({r.rb("date")},{m})', DATE), ('单号', lambda m: f'INDEX({r.rb("no")},{m})&""', None),
                       ('业务', lambda m: f'INDEX({r.rb("type")},{m})&""', None), ('公司', lambda m: f'INDEX({r.rb("co_u")},{m})&""', None),
                       ('煤种', lambda m: f'INDEX({r.rb("coal")},{m})&""', None), ('供应商', lambda m: f'INDEX({r.rb("sup")},{m})&""', None),
                       ('客户', lambda m: f'INDEX({r.rb("cus")},{m})&""', None), ('车号', lambda m: f'INDEX({r.rb("truck")},{m})&""', None),
                       ('合同号', lambda m: f'INDEX({r.rb("ht")},{m})&""', None), ('磅单号', lambda m: f'INDEX({r.rb("bd")},{m})&""', None),
                       ('采购额', lambda m: f'INDEX({r.rb("b_gross")},{m})', MONEY), ('销售额', lambda m: f'INDEX({r.rb("s_gross")},{m})', MONEY),
                       ('毛利', lambda m: f'INDEX(cc_gp_v,{m})', MONEY),
                       ('附件', lambda m: f'IF(INDEX({r.rb("att")},{m})&""="","",HYPERLINK(INDEX({r.rb("att")},{m})&"","打开"))', None)],
                      40, 'cxa', 40)
    first_ht = f'IFERROR(INDEX({r.rb("ht")},MATCH(1,{loc(CXQ, "AN", D0, D0 + RB1 - R0)},0))&"","")'
    nm('查号合同', f"'{CXQ}'!$Z$3")
    helper(ws, 3, 'Y', '查号合同')
    helper(ws, 3, 'Z', f'={first_ht}')
    htx = lambda k, er: f'({r.cell(HT, HTc[k], er)}&"")'
    rr = section_list(rr, '② 合同', HT, HT1, lambda er: f'OR({htx("no", er)}=查号,AND(查号合同<>"",{htx("no", er)}=查号合同))',
                      [('合同编号', lambda m: f'INDEX({r.ht("no")},{m})&""', None), ('公司', lambda m: f'INDEX({r.ht("co_u")},{m})&""', None),
                       ('类型', lambda m: f'INDEX({r.ht("kind")},{m})&""', None), ('对方', lambda m: f'INDEX({r.ht("party")},{m})&""', None),
                       ('煤种', lambda m: f'INDEX({r.ht("coal")},{m})&""', None), ('数量', lambda m: f'INDEX({r.ht("qty")},{m})', QTY),
                       ('金额', lambda m: f'INDEX({r.ht("amt_u")},{m})', MONEY), ('结束日期', lambda m: f'INDEX({r.ht("end")},{m})', DATE),
                       ('质量要求', lambda m: f'INDEX({r.ht("quality")},{m})&""', None),
                       ('附件', lambda m: f'IF(INDEX({r.ht("att")},{m})&""="","",HYPERLINK(INDEX({r.ht("att")},{m})&"","打开"))', None)],
                      5, 'cxb', 44)
    for kind, sheet, rf, pre, st in (('进项', JX, r.jx, 'cxc', 48), ('销项', XX, r.xx, 'cxd', 52)):
        fpx = lambda k, er, sheet=sheet: f'({r.cell(sheet, FPc[k], er)}&"")'
        rr = section_list(rr, f'③ {kind}发票', sheet, FP1,
                          lambda er, fpx=fpx: f'OR({fpx("no", er)}=查号,{fpx("ht", er)}=查号,{fpx("ref", er)}=查号,AND(查号合同<>"",{fpx("ht", er)}=查号合同))',
                          [('发票号码', lambda m, rf=rf: f'INDEX({rf("no")},{m})&""', None),
                           ('开票日期', lambda m, rf=rf: f'INDEX({rf("date_u")},{m})', DATE),
                           ('对方', lambda m, rf=rf: f'INDEX({rf("party")},{m})&""', None), ('公司', lambda m, rf=rf: f'INDEX({rf("co")},{m})&""', None),
                           ('货物', lambda m, rf=rf: f'INDEX({rf("goods")},{m})&""', None), ('数量', lambda m, rf=rf: f'INDEX({rf("qty")},{m})', QTY),
                           ('金额', lambda m, rf=rf: f'INDEX({rf("amt")},{m})', MONEY), ('税额', lambda m, rf=rf: f'INDEX({rf("tax")},{m})', MONEY),
                           ('价税合计', lambda m, rf=rf: f'INDEX({rf("total")},{m})', MONEY),
                           ('附件', lambda m, rf=rf: f'IF(INDEX({rf("att")},{m})&""="","",HYPERLINK(INDEX({rf("att")},{m})&"","打开"))', None)],
                          10, pre, st)
    zjx = lambda k, er: f'({r.cell(ZJ, ZJc[k], er)}&"")'
    rr = section_list(rr, '④ 收付款（资金台帐）', ZJ, ZJ1, lambda er: f'OR({zjx("ref", er)}=查号,AND(查号合同<>"",{zjx("ref", er)}=查号合同))',
                      [('日期', lambda m: f'INDEX({r.zj("date")},{m})', DATE), ('账户', lambda m: f'INDEX({r.zj("acct")},{m})&""', None),
                       ('类别', lambda m: f'INDEX({r.zj("cat")},{m})&""', None), ('单位', lambda m: f'INDEX({r.zj("party")},{m})&""', None),
                       ('摘要', lambda m: f'INDEX({r.zj("memo")},{m})&""', None), ('收入', lambda m: f'INDEX({r.zj("inc")},{m})', MONEY),
                       ('支出', lambda m: f'INDEX({r.zj("out")},{m})', MONEY),
                       ('凭证', lambda m: f'IF(INDEX({r.zj("att")},{m})&""="","",HYPERLINK(INDEX({r.zj("att")},{m})&"","打开"))', None)],
                      15, 'cxe', 56)
    jgx = lambda k, er: f'({r.cell(JG, JGc[k], er)}&"")'
    rr = section_list(rr, '⑤ 加工单', JG, JG1, lambda er: f'{jgx("no", er)}=查号',
                      [('日期', lambda m: f'INDEX({r.jg("date")},{m})', DATE), ('公司', lambda m: f'INDEX({r.jg("co_u")},{m})&""', None),
                       ('类型', lambda m: f'INDEX({r.jg("kind")},{m})&""', None), ('产出', lambda m: f'INDEX({r.jg("o1")},{m})&""', None),
                       ('吨数', lambda m: f'INDEX({r.jg("q1")},{m})', QTY), ('投料吨数', lambda m: f'INDEX({r.jg("in_q")},{m})', QTY)],
                      5, 'cxf', 60)
    fyx = lambda k, er: f'({r.cell(FY, FYc[k], er)}&"")'
    section_list(rr, '⑥ 费用登记', FY, FY1, lambda er: f'OR({fyx("ref", er)}=查号,AND(查号合同<>"",{fyx("ref", er)}=查号合同))',
                 [('日期', lambda m: f'INDEX({r.fy("date")},{m})', DATE), ('公司', lambda m: f'INDEX({r.fy("co_u")},{m})&""', None),
                  ('类别', lambda m: f'INDEX({r.fy("cat")},{m})&""', None), ('单位', lambda m: f'INDEX({r.fy("party")},{m})&""', None),
                  ('摘要', lambda m: f'INDEX({r.fy("memo")},{m})&""', None), ('金额', lambda m: f'INDEX({r.fy("amt")},{m})', MONEY)],
                 10, 'cxg', 64)


# ===================================================================================== 合作项目
def build_hzb(ws, r):
    title(ws, '合作项目（公司和合作人一起出钱的业务：各段的成本利润、合作人应分多少）', 'P')
    note(ws, '每个合作项目：打了这个项目标记的车次（日报明细的合作项目）、加工单、费用。母公司段＝核算公司自己的车次毛利（买进卖出，卖给子公司也算）减项目费用；'
             '全链条＝所有公司打了标记的车次毛利（母公司卖给子公司赚的＋子公司加工后卖给终端客户赚的，内部买卖自动抵掉）减项目费用。'
             '合作人应分＝项目利润×分利比例（记在核算公司利润表的「合作分成」）；欠合作人＝他投的钱＋应分的利润－已经退给他的。', 'P', height=64)
    ws['A3'] = '=集团名称&"　"&选年&"年1月～"&选月&"月"'
    ws['A3'].font = F_SECTION
    heads(ws, 5, 'A', ['项目', '合作人', '核算公司', '核算范围', '分利比例', '本年采购吨数', '本年销售吨数', '本年车次毛利', '本年项目费用', '本年项目利润',
                       '本年合作人应分', '累计项目利润', '累计合作人应分', '合作人投入（累计）', '已退回／已分（累计）', '欠合作人（月底）'], height=40)
    widths(ws, dict({'A': 18, 'B': 20, 'C': 10, 'D': 9, 'E': 8}, **{CL(i): 13 for i in range(6, 17)}))
    ws.freeze_panes = 'B6'
    zj, rb = r.zj, r.rb
    for p in range(1, N_HZ + 1):
        rr, er = D0 + p - 1, R0 + p - 1
        e = lambda k: r.cell(HZ, HZc[k], er)
        act = f'N({e("ok")})=1'
        g = lambda col_, body, fm=None: plain(ws, rr, col_, f'=IF({act},{body},"")', fm)
        yr = f'pj_ym,">="&年初月,pj_ym,c_le'
        g('A', f'{e("name")}&""')
        g('B', f'{e("partner")}&""')
        g('C', f'{e("co_u")}&""')
        g('D', f'IF({e("scope")}="全链条","全链条","母公司段")')
        g('E', f'N({e("share")})', PCT)
        g('F', f'SUMIFS({rb("bq_u")},{rb("proj_i")},{p},{rb("ok")},1,{rb("ym")},">="&年初月,{rb("ym")},c_le)', QTY)
        g('G', f'SUMIFS({rb("sq_u")},{rb("proj_i")},{p},{rb("ok")},1,{rb("ym")},">="&年初月,{rb("ym")},c_le,{rb("to_i")},0)', QTY)
        g('H', f'IF({e("scope")}="全链条",SUMIFS(pj_gp_all,pj_p,{p},{yr}),SUMIFS(pj_gp_own,pj_p,{p},{yr}))', MONEY)
        g('I', f'IF({e("scope")}="全链条",SUMIFS(pj_exp_all,pj_p,{p},{yr}),SUMIFS(pj_exp_own,pj_p,{p},{yr}))', MONEY)
        g('J', f'SUMIFS(pj_profit,pj_p,{p},{yr})', MONEY)
        g('K', f'SUMIFS(pj_share,pj_p,{p},{yr})', MONEY)
        g('L', f'SUMIFS(pj_profit,pj_p,{p},pj_ym,c_le)', MONEY)
        g('M', f'SUMIFS(pj_share,pj_p,{p},pj_ym,c_le)', MONEY)
        g('N', f'SUMIFS({zj("net")},{zj("proj_i")},{p},{zj("type")},"合作人投入",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le)', MONEY)
        g('O', f'-SUMIFS({zj("net")},{zj("proj_i")},{p},{zj("type")},"合作人退回",{zj("ok")},1,{zj("chk")},0,{zj("ym")},c_le)', MONEY)
        g('P', f'N(N{rr})+N(M{rr})-N(O{rr})', MONEY)
    tr = D0 + N_HZ
    total(ws, tr, 'A', '合计')
    for c_ in 'FGHIJKLMNOP':
        total(ws, tr, c_, f'=SUM({c_}{D0}:{c_}{tr - 1})', QTY if c_ in 'FG' else MONEY)
    ROWS['hz_total'] = tr
    rr = tr + 2
    section(ws, rr, '母公司、子公司、合作人的业务怎么记（建议）')
    texts = [
        '① 合作人出的钱：资金台帐记「合作人投入」（往来单位＝合作人，合作项目＝项目名），退本金或分利润记「合作人退回」。这笔钱是欠合作人的（其他应付款），不是公司的收入。',
        '② 母公司买煤：日报明细照常记（采购或直发），合作项目栏填项目名；卖给子公司就是客户选子公司（内部公司），子公司的入库和应付自动记，不用再录一次。',
        '③ 子公司加工：加工单记投料和产出（合作项目栏填项目名），加工费用按月分摊进加工后的煤；子公司卖给终端客户，日报明细公司选子公司，合作项目栏也填项目名。',
        '④ 利润：母公司段＝母公司这些车次的毛利；全链条＝母公司卖给子公司赚的＋子公司卖给终端客户赚的（中间内部的买卖互相抵掉）；再减掉打了项目标记的费用。',
        '⑤ 合作人应分＝项目利润×分利比例，按月记在核算公司的利润表「合作分成」，资产负债表的其他应付款里就是欠合作人的钱；实际付给他时记「合作人退回」冲掉。',
        '⑥ 分利方式（按出资比例、固定比例、按吨固定金额）、亏了要不要一起承担、多久结一次，请按跟合作人的约定填在合作项目表的约定说明里，比例不同的分成不同的项目。',
    ]
    for i, t in enumerate(texts):
        c_ = ws.cell(rr + 1 + i, 1, t)
        c_.font = F_NOTE
        c_.alignment = A_WRAP
        ws.merge_cells(f'A{rr + 1 + i}:P{rr + 1 + i}')
        ws.row_dimensions[rr + 1 + i].height = 30


def build_sm(ws, r):
    from guide81 import GUIDE
    title(ws, '使用说明', 'B')
    widths(ws, {'A': 4, 'B': 140})
    rr = 3
    for kind, text in GUIDE:
        if kind == 'h':
            section(ws, rr, text, 'A')
        else:
            c_ = ws.cell(rr, 2, text)
            c_.font = F_PLAIN
            c_.alignment = A_WRAP
            ws.row_dimensions[rr].height = max(18, 16 * (1 + len(text) // 70))
        rr += 1
