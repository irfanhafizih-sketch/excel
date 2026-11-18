"""泓溢鞋业 report book: the supplier side and the lists — 应付汇总, 供应商明细, 应付跟踪, 发票跟踪, 付款计划, 供应商对账单, 代垫运费汇总,
工资汇总, 费用付款明细 — and 对账底稿 (the selections of the list sheets, a flag or a sort key per entry-book row for every list)."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from rbasehy import *
from calchy import esc, batch_code
import ledgerhy as L
import ledgerhy2 as L2
from reporthy import landscape, lined, nz_date, period_line, listing, print_rows

MONTHS = list(range(1, 13))
NMAX = max(N_ZJ, N_CK, N_KK, N_FJ, N_DD, N_FP)

DZD_KEYS = ['i', 'zr', 'zrc', 'zf', 'zfc', 'zk', 'ds', 'dsc', 'dr', 'drc', 'cd', 'cdc', 'gdl', 'gdlc', 'kd', 'kdc', 'kg', 'kgc', 'fy',
            'fyc', 'ddz', 'ddzc', 'ddg', 'ddgc', 'fpr', 'fprc', 'fkl', 'gmz', 'gmc', 'gmk', 'gmf', 'gms',
            # 付货款 not tied to a 付款批次 (the pool of 批次底稿) and 收货款 not tied to a declaration (先收先抵): running totals by date
            'pv', 'pp', 'pk', 'pd', 'pcu', 'ru', 'rp', 'rk', 'rd', 'rcu',
            # 应收账款 lists of the customer picked on it
            'zrf', 'zrfc', 'fprf', 'fprfc']
DZDc = cols_of([(k, k) for k in DZD_KEYS])


def _sel(r):
    """the selections of the list sheets (named cells on 对账底稿, rows 2.. in BA:BB)"""
    gt = lambda sh, ref: f"'{sh}'!${ref[0]}${ref[1:]}"
    bcell = gt(GDZ, 'D3')
    items = [
        # 单张报关单: B3 出口合同号 (空＝选的月末以前最后入账的一张)
        ('sel_k', (f"=IF(TRIM({gt(DZB, 'B3')}&\"\")=\"\",IFERROR(MATCH(_xlfn.MAXIFS(bg_sk,bg_ok,1,bg_post,\"<=\"&月末日),bg_sk,0),0),"
                   f"IFERROR(MATCH({esc(gt(DZB, 'B3'))},bg_cno,0),0))"), INT),
        ('sel_d', '=IF(sel_k=0,0,INDEX(bg_p,sel_k))', INT),
        ('sel_dw', '=IF(sel_k=0,0,INDEX(bg_dw,sel_k))', '0.00'),
        ('sel_box', '=IF(sel_k=0,0,INDEX(bg_boxid,sel_k))', INT),
        ('sel_load', '=IF(sel_k=0,0,INDEX(bg_load,sel_k))', DATE),
        ('sel_ym', '=IF(sel_k=0,0,INDEX(bg_ym,sel_k))', INT),
        # 供应商明细: B3 供应商 (空＝应付汇总第一个), D3、F3 起止日期
        ('gm_s', (f"=IF(TRIM({gt(GYM, 'B3')}&\"\")=\"\",IFERROR(INDEX(wd_i,MATCH(1,wd_rs,0)),0),"
                  f"IFERROR(MATCH({esc(gt(GYM, 'B3'))},wd_name,0),0))"), INT),
        ('gm_d0', f"=IF(ISNUMBER({gt(GYM, 'D3')}),INT({gt(GYM, 'D3')}),期初日)", DATE),
        ('gm_d1', f"=IF(ISNUMBER({gt(GYM, 'F3')}),INT({gt(GYM, 'F3')}),月末日)", DATE),
        # 供应商对账单: B3 供应商, D3 付款批次 (空＝看起止日期；起止也空＝选的月份的下半月), F3、H3 起止日期
        ('gd_s', (f"=IF(TRIM({gt(GDZ, 'B3')}&\"\")=\"\",IFERROR(INDEX(wd_i,MATCH(1,wd_rs,0)),0),"
                  f"IFERROR(MATCH({esc(gt(GDZ, 'B3'))},wd_name,0),0))"), INT),
        ('gd_bt', f'={batch_code(bcell)}', INT),
        ('gd_b', (f"=IF(gd_bt>0,gd_bt,IF(AND(NOT(ISNUMBER({gt(GDZ, 'F3')})),NOT(ISNUMBER({gt(GDZ, 'H3')}))),"
                  f"选年*1000+选月*10+2,0))"), INT),
        ('gd_d0', f"=IF(gd_b>0,{batch_from('gd_b')},IF(ISNUMBER({gt(GDZ, 'F3')}),INT({gt(GDZ, 'F3')}),期初日))", DATE),
        ('gd_d1', f"=IF(gd_b>0,{batch_to('gd_b')},IF(ISNUMBER({gt(GDZ, 'H3')}),INT({gt(GDZ, 'H3')}),月末日))", DATE),
        # 应付跟踪 D4, 应付月表 D4 (供应商), 应收账款 D4, 应收月表 D4 (客户): 空＝all, −1＝not in 往来单位
        ('yg_s', pick(gt(YFG, 'D4')), INT),
        ('yy_s', pick(gt(YYM, 'D4')), INT),
        ('ys_c', pick(gt(YS, 'D4')), INT),
        ('yr_c', pick(gt(YSM, 'D4')), INT),
    ]
    return items


def pick(cell):
    return f'=IF(TRIM({cell}&"")="",0,IFERROR(MATCH({esc(cell)},wd_name,0),-1))'


def build_dzd(ws, r):
    C = DZDc
    ws['A1'] = '对账底稿（隐藏）：各个清单表的选择和每一行的标记、排序键'
    assert len(DZD_KEYS) < CI('BA'), len(DZD_KEYS)
    hidden_names(ws, _sel(r), 'BA', 'BB', row0=2)
    for k in DZD_KEYS:
        head(ws, 7, C[k], k, helper=True)
    zj, ck, kk, fj, dd, fp = r.zj, r.ck, r.kk, r.fj, r.dd, r.fp
    yr = lambda d: f'AND({d}>=年初日,{d}<=月末日)'
    for i in range(1, NMAX + 1):
        row = D0 + i - 1
        c = lambda k: f'{C[k]}{row}'
        run = lambda k: f'=IF({c(k)}=0,0,SUM(${C[k]}${D0}:{C[k]}{row}))'
        f = {'i': i}
        if i <= N_ZJ:
            z = lambda k: f'INDEX({zj(k)},{i})'
            f.update({
                'zr': f'=IF(AND({z("kind")}=2,{z("ctype")}={CT["收货款"]},{yr(z("date_u"))}),1,0)',
                'zrc': run('zr'),
                'zf': f'=IF(AND({z("kind")}=2,{z("ctype")}={CT["运杂费"]},{z("fym")}>=c_y0,{z("fym")}<=c_ym),1,0)',
                'zfc': run('zf'),
                # 费用付款明细: this month's payments other than 付货款 and 内部转账, sorted by 收支类别 then date
                'zk': (f'=IF(AND({z("ok")}=1,{z("net")}<0,{z("ym")}=c_ym,{z("kind")}<>1,{z("ctype")}<>{CT["付货款"]}),'
                       f'({z("cat_i")}+1)*100000000+({z("date_u")}-40000)*10000+{i},"")'),
                'ds': (f'=IF(OR(sel_d=0,{z("kind")}<>2,{z("ctype")}<>{CT["运杂费"]}),0,ROUND(SUMIFS({fp("cny")},{fp("zrow")},{i},{fp("did")},sel_d)'
                       f'+IF(AND({z("fmode")}=1,{z("did")}=sel_d),{z("frt")},0)+IF(AND({z("fmode")}=2,{z("boxid")}=sel_box,sel_box>0),'
                       f'sel_dw*{z("frate")},0)+IF(AND({z("fmode")}=3,{z("load_u")}=sel_load),sel_dw*{z("frate")},0)'
                       f'+IF(AND({z("fmode")}=4,{z("fym")}=sel_ym),sel_dw*{z("frate")},0),2))'),
                'dsc': f'=IF({c("ds")}=0,0,COUNTIF(${C["ds"]}${D0}:{C["ds"]}{row},"<>0"))',
                'dr': (f'=IF(OR(sel_d=0,{z("rusd")}=0),0,ROUND(IF({z("did")}=sel_d,{z("rspec")},0)+SUMIFS({fp("usd")},{fp("zrow")},{i},'
                       f'{fp("did")},sel_d),2))'),
                'drc': f'=IF({c("dr")}=0,0,COUNTIF(${C["dr"]}${D0}:{C["dr"]}{row},"<>0"))',
                'gmz': (f'=IF(AND({z("pay")}<>0,{z("party_i")}=gm_s,{z("date_u")}>=gm_d0,{z("date_u")}<=gm_d1),'
                        f'({z("date_u")}-40000)*100000+20000+{i},"")'),
                'pv': f'=IF(AND({z("kind")}=2,{z("ctype")}={CT["付货款"]},{z("bkey")}=0,{z("party_i")}>0),{z("pay")},0)',
                'pp': f'=IF({c("pv")}=0,0,{z("party_i")})',
                'pk': f'=IF({c("pp")}=0,0,{z("date_u")}*100000+{i})',
                'pd': f'=IF({c("pv")}>0,{z("date_u")},0)',
                # pool reached after this payment = 没指定批次的付款 + 抵货款 without a batch + 手工凭证 (应付账款) to this day − 期初应付
                'pcu': (f'=IF({c("pp")}=0,0,ROUND(SUMIFS(${C["pv"]}${D0}:${C["pv"]}${D0 + N_ZJ - 1},${C["pp"]}${D0}:${C["pp"]}${D0 + N_ZJ - 1},'
                        f'{c("pp")},${C["pk"]}${D0}:${C["pk"]}${D0 + N_ZJ - 1},"<="&{c("pk")})'
                        f'+SUMIFS({kk("v3")},{kk("sup_i")},{c("pp")},{kk("mode_i")},1,{kk("bkey")},0,{kk("ok")},1,{kk("date_u")},"<="&{z("date_u")})'
                        f'+SUMIFS({r.sg("v")},{r.sg("s1")},{SYS["ap"]},{r.sg("aux")},{c("pp")},{r.sg("ok")},1,{r.sg("date_u")},"<="&{z("date_u")})'
                        f'-INDEX(wd_oap,{c("pp")}),2))'),
                'ru': (f'=IF(AND({z("kind")}=2,{z("ctype")}={CT["收货款"]},{z("party_i")}>0),ROUND({z("rusd")}-{z("rspec")}'
                       f'-SUMIFS({fp("usd")},{fp("zrow")},{i}),2),0)'),
                'rp': f'=IF({c("ru")}=0,0,{z("party_i")})',
                'rk': f'=IF({c("rp")}=0,0,{z("date_u")}*100000+{i})',
                'rd': f'=IF({c("ru")}>0,{z("date_u")},0)',
                # 先收先抵 pool reached after this receipt = receipts not tied to a declaration + 客户扣款 without one − 期初应收
                'rcu': (f'=IF({c("rp")}=0,0,ROUND(SUMIFS(${C["ru"]}${D0}:${C["ru"]}${D0 + N_ZJ - 1},${C["rp"]}${D0}:${C["rp"]}${D0 + N_ZJ - 1},'
                        f'{c("rp")},${C["rk"]}${D0}:${C["rk"]}${D0 + N_ZJ - 1},"<="&{c("rk")})'
                        f'+SUMIFS({kk("cusd_u")},{kk("cus_i")},{c("rp")},{kk("did")},0,{kk("ok")},1,{kk("date_u")},"<="&{z("date_u")})'
                        f'-INDEX(wd_oar,{c("rp")}),2))'),
                'zrf': f'=IF(AND({c("zr")}=1,OR(ys_c=0,ys_c={z("party_i")})),1,0)',
                'zrfc': run('zrf'),
            })
        if i <= N_CK:
            k_ = lambda k: f'INDEX({ck(k)},{i})'
            f.update({
                'cd': f'=IF(AND({k_("diff")}=1,{k_("pst")}=1,{yr(k_("post_u"))}),1,0)',
                'cdc': run('cd'),
                'gdl': (f'=IF(AND({k_("pst")}=1,{k_("sup_i")}=gd_s,gd_s>0),IF(gd_b>0,IF({k_("bcode")}=gd_b,1,0),'
                        f'IF(AND({k_("post_u")}>=gd_d0,{k_("post_u")}<=gd_d1),1,0)),0)'),
                'gdlc': run('gdl'),
                'gmc': (f'=IF(AND({k_("pst")}=1,{k_("sup_i")}=gm_s,gm_s>0,{k_("post_u")}>=gm_d0,{k_("post_u")}<=gm_d1),'
                        f'({k_("post_u")}-40000)*100000+{i},"")'),
                # 付款计划: the goods lines of the batches due by 付款日 (sorted by supplier, batch, row)
                'fkl': f'=IF({k_("bkey")}=0,"",IF(COUNTIF(pc_k2,{k_("bkey")})>0,{k_("bkey")}*10000+{i},""))',
            })
        if i <= N_KK:
            q = lambda k: f'INDEX({kk(k)},{i})'
            f.update({
                'kd': f'=IF(AND({q("ok")}=1,{q("did")}=sel_d,sel_d>0),1,0)',
                'kdc': run('kd'),
                'kg': (f'=IF(AND({q("ok")}=1,{q("sup_i")}=gd_s,gd_s>0,{q("scny_u")}<>0),IF(gd_b>0,IF(OR({q("bkey")}=gd_s*10000000+gd_b,'
                       f'AND({q("bkey")}=0,{q("date_u")}>=gd_d0,{q("date_u")}<=gd_d1)),1,0),IF(AND({q("date_u")}>=gd_d0,{q("date_u")}<=gd_d1),1,0)),0)'),
                'kgc': run('kg'),
                'gmk': (f'=IF(AND({q("ok")}=1,{q("mode_i")}=1,{q("sup_i")}=gm_s,gm_s>0,{q("scny_u")}<>0,{q("date_u")}>=gm_d0,{q("date_u")}<=gm_d1),'
                        f'({q("date_u")}-40000)*100000+30000+{i},"")'),
            })
        if i <= N_FJ:
            j_ = lambda k: f'INDEX({fj(k)},{i})'
            dj = j_('date_e')
            f.update({
                'gmf': (f'=IF(AND({j_("ok")}=1,{j_("sup_i")}=gm_s,gm_s>0,{dj}>=gm_d0,{dj}<=gm_d1),({dj}-40000)*100000+40000+{i},"")'),
                'fy': f'=IF(AND({j_("ok")}=1,OR({j_("date_u")}=0,{yr(j_("date_u"))})),1,0)',
                'fyc': run('fy'),
            })
        if i <= N_DD:
            d_ = lambda k: f'INDEX({dd(k)},{i})'
            share3 = (f'IF({d_("date_u")}=sel_load,{d_("rate")}*SUMIFS({ck("bamt_u")},{ck("did")},sel_d,{ck("sup_i")},{d_("sup_i")},'
                      f'{ck("pst")},1),0)')
            f.update({
                'ddz': (f'=IF(OR(sel_d=0,{d_("ok")}=0),0,ROUND(IF({d_("mode")}=3,{share3},IF({d_("did")}=sel_d,IF({d_("mode")}>0,'
                        f'{d_("amt_u")},0),0)),2))'),
                'ddzc': f'=IF({c("ddz")}=0,0,COUNTIF(${C["ddz"]}${D0}:{C["ddz"]}{row},"<>0"))',
                'ddg': (f'=IF(AND({d_("ok")}=1,{d_("sup_i")}=gd_s,gd_s>0,{d_("date_u")}>=gd_d0,{d_("date_u")}<=gd_d1),1,0)'),
                'ddgc': run('ddg'),
            })
        if i <= N_FP:
            p_ = lambda k: f'INDEX({fp(k)},{i})'
            f.update({
                'fpr': f'=IF(AND({p_("ok")}=1,{p_("usd")}<>0,{yr(p_("date_u"))}),1,0)',
                'fprc': run('fpr'),
                'fprf': f'=IF(AND({c("fpr")}=1,OR(ys_c=0,ys_c={p_("cus")})),1,0)',
                'fprfc': run('fprf'),
            })
        if i <= N_SG:
            g_ = lambda k: f'INDEX({r.sg(k)},{i})'
            f['gms'] = (f'=IF(AND({g_("ok")}=1,{g_("s1")}={SYS["ap"]},{g_("aux")}=gm_s,gm_s>0,{g_("v")}<>0,{g_("date_u")}>=gm_d0,'
                        f'{g_("date_u")}<=gm_d1),({g_("date_u")}-40000)*100000+50000+{i},"")')
        fm = {k: '0' for k in ('zk', 'gmz', 'gmc', 'gmk', 'gmf', 'fkl', 'gms', 'pk', 'rk')}
        fm.update({k: MONEY for k in ('ds', 'dr', 'ddz', 'pv', 'pcu', 'ru', 'rcu')})
        fm.update({'pd': DATE, 'rd': DATE})
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in DZD_KEYS:
        nm(f'dz_{k}', loc(DZD, C[k], D0, D0 + NMAX - 1))
    nm('dz_gmkeys', f"'{DZD}'!${C['gmz']}${D0}:${C['gms']}${D0 + NMAX - 1}")
    ws.freeze_panes = 'B8'


# ===================================================================================== 应付汇总
def build_yfh(ws, r):
    W = lambda key: (lambda i, x: f'INDEX(wd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 12, None, W('name')),
            ('C', '年初结欠', 13, MONEY, W('y0')), ('D', '本年货款', 14, MONEY, W('buy')), ('E', '扣款退货折扣\n（抵货款）', 12, MONEY, W('sded')),
            ('F', '本年付款', 14, MONEY, W('pay')), ('G', '其他\n（手工凭证）', 10, MONEY, W('oth')), ('H', '结欠\n（月末，负数＝预付）', 14, MONEY, W('be')),
            ('I', '已开票\n（累计）', 14, MONEY, W('itot1')), ('J', '未开票\n（累计）', 14, MONEY, W('noinv')),
            ('K', '已付没收票', 12, MONEY, W('pni')), ('L', '最近付款日', 11, DATE, lambda i, x: nz_date(f'INDEX(wd_lastp,{i})'))]
    last_col = 'N'
    title(ws, '应付账款汇总表（按供应商，人民币；年份、月份在【首页】改）', last_col)
    note(ws, '跟原来的「应付账款汇总表」一样：每家供应商一行，年初结欠＋本年货款－扣款退货折扣（处理方式＝抵货款的）－本年付款＝结欠（到选的月末）。'
             '本年货款＝【出口明细】这家的采购金额（按入账日期）；已开票、未开票是累计到月末的（未开票＝期初未开票＋货款－抵货款的扣款－已收的发票）；已付没收票＝付的钱比收到的发票多'
             '（付款前要先收到发票）。下面两块是每个月的货款、付款。每一批货的付款、发票看【应付跟踪】，一家的明细看【供应商明细】。', last_col, height=52)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）"')
    top = 5
    last = listing(ws, top, L_SUP, 'wd_rs', cols, 'P', height=44, skip=1)
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '合计')
    for c_, k in (('C', 'y0'), ('D', 'buy'), ('E', 'sded'), ('F', 'pay'), ('G', 'oth'), ('H', 'be'), ('I', 'itot1'), ('J', 'noinv'),
                  ('K', 'pni')):
        total(ws, top + 1, c_, f'=ROUND(SUMIFS(wd_{k},wd_ls,1),2)', MONEY)
    total(ws, top + 1, 'L')
    cf_remind(ws, f'K{top + 2}:K{last}', f'N(K{top + 2})>0.005')
    # ---- 每月货款、付款
    blocks = [('b', '每个月的货款（按入账日期）'), ('p', '每个月的付款')]
    starts = {}
    row = last + 2
    for key, lab in blocks:
        section(ws, row, f'="{lab}："&选年&"年"')
        heads(ws, row + 1, 'A', ['序号', '供应商'] + [f'{m}月' for m in MONTHS] + [''], height=24)
        starts[key] = row + 2
        for x in range(1, L_SUP + 1):
            rr = row + 1 + x
            i = f'$P{last - L_SUP + x}'
            plain(ws, rr, 'A', f'=IF({i}=0,"",{x})', INT).border = Border()
            plain(ws, rr, 'B', f'=IF({i}=0,"",INDEX(wd_name,{i}))').border = Border()
            for m in MONTHS:
                plain(ws, rr, CL(2 + m), f'=IF(OR({i}=0,{m}>选月),"",INDEX(wd_{key}{m},{i}))', MONEY).border = Border()
        lined(ws, f'A{row + 2}:N{row + 1 + L_SUP}', f'$A{row + 2}<>""')
        tr_ = row + 2 + L_SUP
        total(ws, tr_, 'B', '合计')
        for m in MONTHS:
            total(ws, tr_, CL(2 + m), f'=IF({m}>选月,"",ROUND(SUMIFS(wd_{key}{m},wd_ls,1),2))', MONEY)
        row = tr_ + 2
    for m in MONTHS:
        ws.column_dimensions[CL(2 + m)].width = max(ws.column_dimensions[CL(2 + m)].width or 0, 12)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['yfh'] = dict(top=top, list0=top + 2, last=last, b=starts['b'], p=starts['p'])
    ws.print_area = f'A1:{last_col}{row}'


# ===================================================================================== 应付月表、应收月表
def month_matrix(ws, title_text, note_text, pick_label, sel, pick_flag, list_flag, items, by, ym, old, key):
    """one block of rows per supplier (customer), one row per item, the months of 选年 across (like 利润表):
    D 以前年度 (older ones still open), E..P 1～12 月 (the month of the goods), Q 本年合计; a 合计 block on top.
    items = (label, kind, x): kind 'sum' / 'cnt' / 'max' (x = the 底稿 column name), 'st' (x = fn(cell of label) -> status formula)"""
    ws.sheet_view.showGridLines = False
    last_col = 'Q'
    title(ws, title_text, last_col)
    note(ws, note_text, last_col, height=78)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）；每一栏是那个月的货，付款、开票、收汇都算到选的月末"')
    pick_row(ws, pick_label, sel, L_SUP, flag=pick_flag)
    heads(ws, 5, 'A', ['序号', '名称', '项目', '以前年度\n（还没清的）'] + [f'{m}月' for m in MONTHS] + ['本年合计'], height=36)
    widths(ws, {'A': 5, 'B': 14, 'C': 13, 'D': 13, 'Q': 14})
    for m in MONTHS:
        ws.column_dimensions[CL(4 + m)].width = 12
    ws.freeze_panes = 'D6'
    NI = len(items)
    t0 = 6
    b0 = t0 + NI
    b1 = b0 + L_SUP * NI - 1
    cols = ['D'] + [CL(4 + m) for m in MONTHS] + ['Q']
    fmt = {'sum': MONEY, 'cnt': INT, 'max': DATE, 'st': None}
    yrm = lambda m: f'选年*100+{m}'

    def cell_fn(kind, x, col_, i, rowmap, row):
        if kind == 'st':
            return x(lambda lab: f'{col_}{rowmap[lab]}')
        if col_ == 'Q':
            if kind == 'max':
                return f'IF(MAX(E{row}:P{row})=0,"",MAX(E{row}:P{row}))'
            return f'ROUND(SUM(E{row}:P{row}),2)' if kind == 'sum' else f'SUM(E{row}:P{row})'
        if col_ == 'D':
            crit = f'{by},{i},{ym},"<"&({yrm(1)}),{old},1'
        else:
            crit = f'{by},{i},{ym},{yrm(cols.index(col_))},{key},1'
        if kind == 'sum':
            return f'ROUND(SUMIFS({x},{crit}),2)'
        if kind == 'cnt':
            return f'COUNTIFS({crit})'
        return f'IF(_xlfn.MAXIFS({x},{crit})=0,"",_xlfn.MAXIFS({x},{crit}))'

    # ---- 合计 (the blocks below, by the item label in C)
    rowmap = {lab: t0 + n for n, (lab, _k, _x) in enumerate(items)}
    for n, (lab, kind, x) in enumerate(items):
        row = t0 + n
        total(ws, row, 'A')
        total(ws, row, 'B', '="合计（"&IF(' + sel + '=0,"全部",IF(' + sel + '<0,"没有这个名字",INDEX(wd_name,' + sel + ')))&"）"' if n == 0 else None)
        total(ws, row, 'C', lab)
        for col_ in cols:
            if kind == 'st':
                f = x(lambda l_: f'{col_}{rowmap[l_]}')
            elif kind == 'max':
                f = f'IF(_xlfn.MAXIFS({col_}${b0}:{col_}${b1},$C${b0}:$C${b1},"{lab}")=0,"",_xlfn.MAXIFS({col_}${b0}:{col_}${b1},$C${b0}:$C${b1},"{lab}"))'
            else:
                f = f'ROUND(SUMIF($C${b0}:$C${b1},"{lab}",{col_}${b0}:{col_}${b1}),2)'
            if col_ not in ('D', 'Q') and kind != 'st':
                f = f'IF({cols.index(col_)}>选月,"",{f})'
            total(ws, row, col_, f'={f}', fmt[kind])
    # ---- one block per supplier (customer)
    for xs in range(1, L_SUP + 1):
        first = b0 + (xs - 1) * NI
        rowmap = {lab: first + n for n, (lab, _k, _x) in enumerate(items)}
        for n, (lab, kind, x) in enumerate(items):
            row = first + n
            helper(ws, row, 'S', f'=IFERROR(MATCH({xs},{list_flag},0),0)' if n == 0 else f'=$S${first}', INT)
            i = f'$S{row}'
            plain(ws, row, 'A', f'=IF({i}=0,"",{xs})' if n == 0 else None, INT).border = Border()
            c_ = plain(ws, row, 'B', f'=IF({i}=0,"",INDEX(wd_name,{i}))' if n == 0 else None)
            c_.border = Border()
            c_.font = F_TOTAL
            plain(ws, row, 'C', f'=IF({i}=0,"","{lab}")').border = Border()
            for col_ in cols:
                body = cell_fn(kind, x, col_, i, rowmap, row)
                if col_ not in ('D', 'Q') and kind != 'st':
                    body = f'IF({cols.index(col_)}>选月,"",{body})'
                plain(ws, row, col_, f'=IF({i}=0,"",{body})', fmt[kind]).border = Border()
    ws.column_dimensions['S'].hidden = True
    lined(ws, f'A{b0}:Q{b1}', f'$S{b0}>0')
    landscape(ws)
    ws.print_title_rows = '5:5'
    helper(ws, 2, 'T', f'={b0 - 1}+{NI}*MAX(1,MAX({list_flag}))', INT)
    ws.column_dimensions['T'].hidden = True
    t = ws.title
    PRINT[t] = f"'{t}'!$A$1:INDEX('{t}'!$Q$1:$Q${b1},'{t}'!$T$2)"
    return dict(t0=t0, b0=b0, b1=b1, ni=NI, items=[lab for lab, _k, _x in items])


def _none(c):
    ap, paid, inv = (c(x) for x in ('应付货款', '已付', '已开票'))
    return f'AND(ABS(N({ap}))<0.005,ABS(N({paid}))<0.005,ABS(N({inv}))<0.005)'


def _st_pay(c):
    paid, left = c('已付'), c('尚欠')
    return (f'IF({_none(c)},"",IF(N({left})<-0.005,"多付",IF(N({left})<=0.005,"已付清",IF(N({paid})>0.005,"部分付",'
            f'"未付"))))')


def _st_inv(c):
    inv, owe = c('已开票'), c('未开票')
    return (f'IF({_none(c)},"",IF(N({owe})<-0.005,"多开票",IF(N({owe})<=0.005,"已开票",IF(N({inv})>0.005,"部分开票",'
            f'"未开票"))))')


def build_yym(ws, r):
    items = [('应付货款', 'sum', 'pc_ap1'), ('已付', 'sum', 'pc_paid1'), ('尚欠', 'sum', 'pc_left1'), ('已开票', 'sum', 'pc_inv1'),
             ('未开票', 'sum', 'pc_owe1'), ('已付没收票', 'sum', 'pc_pni1'), ('最近付款日', 'max', 'pc_lastp'), ('付款状态', 'st', _st_pay),
             ('开票状态', 'st', _st_inv)]
    ROWS['yym'] = month_matrix(
        ws, '应付月表（每家供应商每个月的货：应付、已付、尚欠、开票；年份、月份在【首页】改）',
        '跟利润表一样横着按月：每一栏是那个月装柜（入账）的货（两批：1～15 日、16 日～月底），看这些货到选的月末付了多少、还欠多少、收了多少发票。'
        '例如 3 月的货 5 月才付清：3 月那一栏的已付就是 5 月付的钱，付款状态「已付清」（只付了一部分＝「部分付」），开票状态「已开票」（还没收发票＝「未开票」）。'
        '应付货款＝那些批次的采购金额减抵货款的扣款；已付、已开票按付款批次算（填了批次的算那一批，没填的按到期先后冲，跟【应付跟踪】一样）。'
        '已付没收票＝每一批付的比收到的发票多的部分；最近付款日＝付到这些货的最后一笔。以前年度＝去年以前的货还没付清、没收齐票的。'
        'D4 选供应商（空着＝全部）。',
        '供应商（空着＝全部）：', 'yy_s', 'wd_rs', 'wd_rsm', items, 'pc_sup', 'pc_bym', 'pc_l1', 'pc_l1')


# ===================================================================================== 供应商明细
def build_gym(ws, r):
    ck, zj, kk, fj = r.ck, r.zj, r.kk, r.fj
    ws.sheet_view.showGridLines = False
    hd = ['装柜日期', '报关单号', '出口合同\n签订日期', '出口合同\n协议号', '供应商\n签订日期', '供应商\n合同号', '供应商订单号', '货号', '产品名称', '规格型号',
          '数量（双）', '单价\n（含税）', '货款', '还款', '扣款\n（抵货款、调整）', '欠款', '已开票金额', '未开票金额', '备注']
    last_col = CL(len(hd))
    title(ws, '="供应商明细（应付账款明细）："&IF(gm_s=0,"（B3 选供应商）",INDEX(wd_name,gm_s))', last_col)
    note(ws, 'B3 选供应商（空着＝应付汇总的第一家），D3、F3 起止日期（空＝今年 1 月 1 日到首页选的月末）。跟原来的「应付账款明细表」一样：每一行货（按入账日期）、'
             '每一笔付款、扣款、收到的发票按日期排，欠款、未开票逐行算。没写收票日期的发票排在它那一批的最后一天。', last_col, height=40)
    for col_, lab in (('A', '供应商'), ('C', '起始日期'), ('E', '截止日期')):
        plain(ws, 3, col_, lab).font = F_TOTAL
    inp(ws, 3, 'B', None)
    inp(ws, 3, 'D', None, DATE)
    inp(ws, 3, 'F', None, DATE)
    widths(ws, {'A': 12, 'B': 22, 'C': 12, 'D': 10, 'E': 12, 'F': 11, 'G': 22, 'H': 13, 'I': 10, 'J': 9, 'K': 10, 'L': 9, 'M': 14, 'N': 14,
                'O': 13, 'P': 15, 'Q': 14, 'R': 15, 'S': 24})
    heads(ws, 5, 'A', hd, height=44)
    plain(ws, 4, 'A', '="期间："&TEXT(gm_d0,"yyyy年m月d日")&" 至 "&TEXT(gm_d1,"yyyy年m月d日")').font = F_SECTION
    ws.merge_cells('A4:H4')
    s = 'gm_s'
    # 上期结欠 and 未开票 at the start of the period
    open_ap = (f'IF({s}=0,0,ROUND(INDEX(wd_oap,{s})+SUMIFS({ck("bamt_u")},{ck("sup_i")},{s},{ck("pst")},1,{ck("post_u")},"<"&gm_d0)'
               f'-SUMIFS({kk("v3")},{kk("sup_i")},{s},{kk("mode_i")},1,{kk("ok")},1,{kk("date_u")},"<"&gm_d0)'
               f'-SUMIFS({zj("pay")},{zj("party_i")},{s},{zj("date_u")},"<"&gm_d0)'
               f'+SUMIFS({r.sg("v")},{r.sg("s1")},{SYS["ap"]},{r.sg("aux")},{s},{r.sg("ok")},1,{r.sg("date_u")},"<"&gm_d0)*-1,2))')
    open_ni = (f'IF({s}=0,0,ROUND(INDEX(wd_oni,{s})+SUMIFS({ck("bamt_u")},{ck("sup_i")},{s},{ck("pst")},1,{ck("post_u")},"<"&gm_d0)'
               f'-SUMIFS({kk("v3")},{kk("sup_i")},{s},{kk("mode_i")},1,{kk("ok")},1,{kk("date_u")},"<"&gm_d0)'
               f'-SUMIFS({r.sg("v")},{r.sg("s1")},{SYS["ap"]},{r.sg("aux")},{s},{r.sg("ok")},1,{r.sg("date_u")},"<"&gm_d0)'
               f'-SUMIFS({fj("amt_u")},{fj("sup_i")},{s},{fj("ok")},1,{fj("date_e")},"<"&gm_d0),2))')
    plain(ws, 6, 'B', '上期结欠')
    plain(ws, 6, 'P', f'={open_ap}', MONEY)
    plain(ws, 6, 'R', f'={open_ni}', MONEY)
    top = 7
    last = top + L_GYM - 1
    hk = ['key', 'src', 'i']
    HC_ = {k: CL(CI('U') + n) for n, k in enumerate(hk)}
    for x in range(1, L_GYM + 1):
        row = top + x - 1
        h = lambda k: f'${HC_[k]}{row}'
        helper(ws, row, HC_['key'], f'=IFERROR(SMALL(dz_gmkeys,{x}),"")', '0')
        helper(ws, row, HC_['src'], f'=IF({h("key")}="",0,INT(MOD({h("key")},100000)/10000))', INT)
        helper(ws, row, HC_['i'], f'=IF({h("key")}="",0,MOD({h("key")},10000))', INT)
        src_, i = h('src'), h('i')
        e = lambda k: f'INDEX({ck(k)},{i})'
        z = lambda k: f'INDEX({zj(k)},{i})'
        q = lambda k: f'INDEX({kk(k)},{i})'
        j_ = lambda k: f'INDEX({fj(k)},{i})'
        g_ = lambda k: f'INDEX({r.sg(k)},{i})'
        isck = f'{src_}=0'
        date = f'IF({h("key")}="","",INT({h("key")}/100000)+40000)'
        did = f'MAX(1,{e("did")})'
        cells = {
            'A': (f'={date}', DATE),
            'B': (f'=IF({h("key")}="","",IF({isck},{e("e_dno")}&"",IF({src_}=2,"付款 "&INDEX({r.acc("name")},MAX(1,{z("acct_i")}))&" "&{z("batch")},'
                  f'IF({src_}=3,{q("type")}&"",IF({src_}=5,"手工凭证 "&{g_("vno")},IF({j_("date_u")}=0,"发票（没写收票日期）","收到发票"))))))', None),
            'C': (f'=IF(OR({h("key")}="",NOT({isck})),"",INDEX({ck("cdate")},{did}))', DATE),
            'D': (f'=IF({h("key")}="","",IF({isck},INDEX({ck("cno")},{did})&"",IF({src_}=3,{q("cno")}&"","")))', None),
            'E': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("sdate_u")})', DATE),
            'F': (f'=IF({h("key")}="","",IF({isck},{e("sno")}&"",IF({src_}=4,{j_("sno")}&"","")))', None),
            'G': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("ord")}&"")', None),
            'H': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("item")}&"")', None),
            'I': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("prod")}&"")', None),
            'J': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("spec")}&"")', None),
            'K': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("iqty_u")})', QTY),
            'L': (f'=IF(OR({h("key")}="",NOT({isck})),"",N({e("bprice")}))', '0.00##'),
            'M': (f'=IF(OR({h("key")}="",NOT({isck})),"",{e("bamt_u")})', MONEY),
            'N': (f'=IF(OR({h("key")}="",{src_}<>2),"",{z("pay")})', MONEY),
            'O': (f'=IF({h("key")}="","",IF({src_}=3,{q("v3")},IF({src_}=5,{g_("v")},"")))', MONEY),
            'P': (f'=IF({h("key")}="","",ROUND(P{row - 1}+N(M{row})-N(N{row})-N(O{row}),2))', MONEY),
            'Q': (f'=IF(OR({h("key")}="",{src_}<>4),"",{j_("amt_u")})', MONEY),
            'R': (f'=IF({h("key")}="","",ROUND(R{row - 1}+N(M{row})-N(O{row})-N(Q{row}),2))', MONEY),
            'S': (f'=IF({h("key")}="","",IF({isck},{e("note")}&"",IF({src_}=2,{z("memo")}&"",IF({src_}=3,{q("note")}&"",'
                  f'IF({src_}=5,{g_("memo")}&"",{j_("ino")}&" "&{j_("note")})))))', None),
        }
        for col_, (fx_, fm_) in cells.items():
            plain(ws, row, col_, fx_, fm_).border = Border()
    for k in hk:
        ws.column_dimensions[HC_[k]].hidden = True
    lined(ws, f'A{top}:S{last}', f'$A{top}<>""')
    tr_ = 4
    total(ws, tr_, 'L', '本期合计')
    for c_ in 'MNOQ':
        total(ws, tr_, c_, f'=ROUND(SUM({c_}{top}:{c_}{last}),2)', MONEY)
    total(ws, tr_, 'P', f'=ROUND(P6+M4-N4-O4,2)', MONEY)
    total(ws, tr_, 'R', f'=ROUND(R6+M4-O4-Q4,2)', MONEY)
    warn(ws, 3, 'H', f'=IF(COUNT(dz_gmkeys)>{L_GYM},"超过 {L_GYM} 行，只列了前 {L_GYM} 行（把日期范围缩小）","")')
    _sup_dropdown(ws, 'B3')
    ws.freeze_panes = 'C7'
    ws.auto_filter.ref = f'A5:S{last}'
    landscape(ws)
    ROWS['gym'] = dict(top=top, last=last)
    helper(ws, 2, 'T', f'={top - 1}+MAX(1,MIN({L_GYM},COUNT(dz_gmkeys)))', INT)
    ws.column_dimensions['T'].hidden = True
    PRINT[GYM] = f"'{GYM}'!$A$1:INDEX('{GYM}'!$S$1:$S${last},'{GYM}'!$T$2)"


def _sup_dropdown(ws, cell):
    """dropdown of the suppliers listed on 应付汇总 (a local list)"""
    col_ = 'AA'
    helper(ws, 1, col_, '=MAX(wd_rs)', INT)
    for x in range(1, L_SUP + 1):
        helper(ws, 1 + x, col_, f'=IFERROR(INDEX(wd_name,MATCH({x},wd_rs,0))&"","")', None)
    ws.column_dimensions[col_].hidden = True
    name = f'L_供应商_{ws.title}'
    nm(name, f"OFFSET('{ws.title}'!${col_}$2,0,0,MAX(1,'{ws.title}'!${col_}$1),1)")
    dvv = DataValidation(type='list', formula1=name, allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add(cell)


def pick_row(ws, label, sel, n, flag='wd_rs', col_='AA'):
    """row 4: label in A:C, the pick in D4 (merged D4:F4) with a dropdown of the names listed on 应付汇总 (wd_rs) or 应收账款 (wd_rc);
    a warning in G4 when the name is not in 往来单位"""
    ws.merge_cells('A4:C4')
    c = plain(ws, 4, 'A', label)
    c.font = F_TOTAL
    c.alignment = Alignment(horizontal='right', vertical='center')
    c.border = Border()
    inp(ws, 4, 'D', None)
    ws.merge_cells('D4:F4')
    warn(ws, 4, 'G', f'=IF({sel}<0,"✘ 往来单位里没有这个名字（空着＝全部）","")')
    helper(ws, 1, col_, f'=MAX({flag})', INT)
    for x in range(1, n + 1):
        helper(ws, 1 + x, col_, f'=IFERROR(INDEX(wd_name,MATCH({x},{flag},0))&"","")', None)
    ws.column_dimensions[col_].hidden = True
    name = f'L_选_{ws.title}'
    nm(name, f"OFFSET('{ws.title}'!${col_}$2,0,0,MAX(1,'{ws.title}'!${col_}$1),1)")
    dvv = DataValidation(type='list', formula1=name, allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add('D4')


# ===================================================================================== 应付跟踪
def build_yfg(ws, r):
    P = lambda key: (lambda i, x: f'INDEX(pc_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 11, None, P('sname')), ('C', '付款批次', 10, None, P('label')),
            ('D', '装柜起', 11, DATE, P('from')), ('E', '装柜止', 11, DATE, P('to')), ('F', '到期日', 11, DATE, P('due')),
            ('G', '数量（双）', 10, QTY, P('qty')), ('H', '应付货款', 14, MONEY, P('ap1')), ('I', '已收票', 14, MONEY, P('inv1')),
            ('J', '已付', 14, MONEY, P('paid1')), ('K', '未付', 14, MONEY, P('left1')), ('L', '欠票', 13, MONEY, P('owe1')),
            ('M', '状态', 8, None, P('st')), ('N', '逾期天数', 8, INT, lambda i, x: f'IF(INDEX(pc_od,{i})=0,"",INDEX(pc_od,{i}))'),
            ('O', '开票状态', 8, None, P('ist')),
            ('P', '可付\n（未付，最多到已收票）', 13, MONEY, lambda i, x: f'ROUND(MAX(0,MIN(INDEX(pc_left1,{i}),INDEX(pc_inv1,{i})-INDEX(pc_paid1,{i}))),2)'),
            ('Q', '最近付款日', 11, DATE, lambda i, x: nz_date(f'INDEX(pc_lastp,{i})'))]
    last_col = 'Q'
    title(ws, '应付跟踪（按供应商 × 付款批次：应付、已付、未付、发票；年份、月份在【首页】改）', last_col)
    note(ws, '每家供应商每半个月的货一批：1～15 日装柜＝「上」，次月月底付；16 日～月底装柜＝「下」，次次月 15 日付（付款前要先收到发票）。应付＝那一批入账的采购'
             '减抵货款的扣款；已付＝资金台帐付货款填了这一批的，加上没填批次的按到期先后冲的；发票同样（发票登记填了批次或内销合同号的算那一批，没填的按先后冲）。'
             '都算到选的月末。状态：已付清、多付、逾期（到期日过了还没付清）、待付（到期日在月末以后 15 天以内）、未到期。列出今年的批次和以前还没付清、没收齐票的。'
             'D4 选供应商（空着＝全部供应商）：下面只列这家的批次，合计也只算这家。最近付款日＝付到这一批的最后一笔（没填批次的按到期先后冲到这一批的那一笔）。',
         last_col, height=78)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")&"（"&期间&"）"')
    pick_row(ws, '供应商（空着＝全部）：', 'yg_s', L_SUP)
    top = 5
    last = listing(ws, top, L_PC, 'pc_r1f', cols, 'R', height=44, skip=1)
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '="合计（"&IF(yg_s=0,"全部供应商",IF(yg_s<0,"没有这家",INDEX(wd_name,yg_s)))&"）"')
    for c_, k in (('H', 'ap1'), ('I', 'inv1'), ('J', 'paid1'), ('K', 'left1'), ('L', 'owe1')):
        total(ws, top + 1, c_, f'=ROUND(SUMIFS(pc_{k},pc_l1f,1),2)', MONEY)
    total(ws, top + 1, 'G', '=SUMIFS(pc_qty,pc_l1f,1)', QTY)
    total(ws, top + 1, 'P', f'=ROUND(SUM(P{top + 2}:P{last}),2)', MONEY)
    total(ws, top + 1, 'Q', f'=IF(MAX(Q{top + 2}:Q{last})=0,"",MAX(Q{top + 2}:Q{last}))', DATE)
    for c_ in 'CDEFMNO':
        total(ws, top + 1, c_)
    cf_bad(ws, f'M{top + 2}:N{last}', f'$M{top + 2}="逾期"')
    cf_remind(ws, f'M{top + 2}:M{last}', f'$M{top + 2}="待付"')
    cf_remind(ws, f'O{top + 2}:O{last}', f'AND($O{top + 2}<>"",$O{top + 2}<>"已收齐")')
    ws.freeze_panes = 'D7'
    landscape(ws)
    ws.print_title_rows = f'{top}:{top}'
    print_rows(ws, 'S', top + 1, 'pc_r1f', last_col, last)
    ROWS['yfg'] = dict(top=top, list0=top + 2, last=last)


# ===================================================================================== 发票跟踪
def build_fpg(ws, r):
    fj = r.fj
    W = lambda key: (lambda i, x: f'INDEX(wd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 12, None, W('name')),
            ('C', '应开票（累计：期初未开票\n＋货款－抵货款的扣款）', 18, MONEY, lambda i, x: f'INDEX(wd_noinv,{i})+INDEX(wd_itot1,{i})'),
            ('D', '已收票（累计）', 15, MONEY, W('itot1')), ('E', '欠票', 15, MONEY, W('noinv')), ('F', '已付货款（累计）', 15, MONEY, W('ptot1')),
            ('G', '已付没收票', 13, MONEY, W('pni')),
            ('H', '欠票的批次', 10, INT, lambda i, x: f'COUNTIFS(pc_sup,INDEX(wd_i,{i}),pc_owe1,">0.005",pc_l1,1)')]
    last_col = 'I'
    title(ws, '发票跟踪（供应商的发票：应开、已收、欠票；年份、月份在【首页】改）', last_col)
    note(ws, '内销合同发给供应商开发票，付款前要先收到发票。上面每家供应商：应开票＝期初未开票＋入账的货款（含税）－抵货款的扣款，已收票＝【发票登记】（没写收票日期的也算收到），'
             '欠票＝应开－已收；已付没收票＝付的货款比收到的发票多。每一批欠多少票看【应付跟踪】。下面是今年登记的每一张发票和它算到哪一批。', last_col, height=48)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")')
    top = 5
    last = listing(ws, top, L_SUP, 'wd_rf', cols, 'K', height=44, skip=1)
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '合计')
    for c_ in 'CDEFG':
        total(ws, top + 1, c_, f'=ROUND(SUM({c_}{top + 2}:{c_}{last}),2)', MONEY)
    total(ws, top + 1, 'H', f'=SUM(H{top + 2}:H{last})', INT)
    cf_remind(ws, f'G{top + 2}:G{last}', f'N(G{top + 2})>0.005')
    c0 = last + 2
    section(ws, c0, '今年登记的发票')
    J = lambda key: (lambda i, x: f'INDEX({fj(key)},{i})&""')
    cols2 = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '收票日期', 12, DATE, lambda i, x: nz_date(f'INDEX({fj("date_u")},{i})')),
             ('C', '供应商', 16, None, J('sup')), ('D', '付款批次（填的）', 15, None, J('batch')), ('E', '内销合同号', 15, None, J('sno')),
             ('F', '发票号', 15, None, J('ino')), ('G', '金额（价税合计）', 13, MONEY, lambda i, x: f'INDEX({fj("amt_u")},{i})'),
             ('H', '归到批次', 10, None, J('to')), ('I', '备注', 24, None, J('note'))]
    last2 = listing(ws, c0 + 1, L_FPL, 'dz_fyc', cols2, 'L', height=30, skip=1)
    total(ws, c0 + 2, 'A')
    total(ws, c0 + 2, 'B', '合计')
    total(ws, c0 + 2, 'G', f'=ROUND(SUM(G{c0 + 3}:G{last2}),2)', MONEY)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['fpg'] = dict(top=top, list0=top + 2, last=last, c0=c0, last2=last2)
    ws.print_area = f'A1:{last_col}{last2}'


# ===================================================================================== 付款计划
def build_fkj(ws, r):
    ck = r.ck
    ws.sheet_view.showGridLines = False
    last_col = 'M'
    title(ws, '="付款计划（给老板的付款明细）：付款日 "&TEXT(付款日,"yyyy年m月d日")', last_col)
    note(ws, 'B3 填付款日（每月 15 日或月底；空着＝首页选的月份的月底）。列出到期日在付款日以前、付款日前一天还没付清的批次（1～15 日装柜的次月月底到期，'
             '16 日～月底装柜的次次月 15 日到期）：应付、已收票、已付（付款日以前）、本次应付、本次可付（最多到收到的发票）、欠票；付款日当天付了的写在「当天付的」。'
             '下面按供应商列每一批的货（跟原来的付款明细一样），每家的对账单在【供应商对账单】。', last_col, height=52)
    plain(ws, 3, 'A', '付款日').font = F_TOTAL
    inp(ws, 3, 'B', None, DATE_CN)
    widths(ws, {'A': 11, 'B': 15, 'C': 11, 'D': 22, 'E': 13, 'F': 15, 'G': 15, 'H': 15, 'I': 15, 'J': 15, 'K': 15, 'L': 14, 'M': 12})
    heads(ws, 5, 'A', ['序号', '供应商', '付款批次', '装柜', '到期日', '应付货款', '已收票', '已付\n（付款日以前）', '本次应付\n（未付）',
                       '本次可付\n（最多到已收票）', '欠票', '当天付的', '状态'], height=44)
    top = 7
    n = L_FKJ
    hk = 'O'
    for x in range(1, n + 1):
        row = top + x - 1
        helper(ws, row, hk, f'=IFERROR(MATCH(SMALL(pc_k2,{x}),pc_k2,0),0)', INT)
        i = f'${hk}{row}'
        g = lambda key: f'INDEX(pc_{key},{i})'
        vals = [(str(x), INT), (g('sname'), None), (g('label'), None), (f'TEXT({g("from")},"m月d日")&"～"&TEXT({g("to")},"m月d日")', None),
                (g('due'), DATE), (g('ap2'), MONEY), (g('inv2'), MONEY), (g('paid2'), MONEY), (g('left2'), MONEY), (g('can'), MONEY),
                (g('owe2'), MONEY), (f'IF({g("payd")}=0,"",{g("payd")})', MONEY),
                (f'IF({g("left2")}<=0.005,"已付清",IF({g("owe2")}>0.005,IF({g("can")}>0.005,"欠部分票","欠票不能付"),"可以付"))', None)]
        for k, (v, fm) in enumerate(vals):
            plain(ws, row, CL(1 + k), f'=IF({i}=0,"",{v})', fm).border = Border()
    last = top + n - 1
    ws.column_dimensions[hk].hidden = True
    lined(ws, f'A{top}:M{last}', f'${hk}{top}>0')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    for c_ in 'FGHIJKL':
        total(ws, 6, c_, f'=ROUND(SUM({c_}{top}:{c_}{last}),2)', MONEY)
    for c_ in 'CDEM':
        total(ws, 6, c_)
    cf_bad(ws, f'M{top}:M{last}', f'$M{top}="欠票不能付"')
    cf_remind(ws, f'M{top}:M{last}', f'$M{top}="欠部分票"')
    # ---- the goods lines of those batches
    l0 = last + 2
    section(ws, l0, '这些批次的货（按供应商、批次）')
    heads(ws, l0 + 1, 'A', ['供应商', '装柜日期', '到期时间', '供应商订单号', '货号', '产品名称', '规格型号', '数量（双）', '单价（含税）', '金额',
                            '出口合同号', '付款批次', '备注'], height=30)
    for x in range(1, L_FKL + 1):
        row = l0 + 1 + x
        helper(ws, row, hk, f'=IFERROR(MOD(SMALL(dz_fkl,{x}),10000),0)', INT)
        i = f'${hk}{row}'
        e = lambda key: f'INDEX({ck(key)},{i})'
        vals = [(f'{e("sup")}&""', None), (e('e_load'), DATE), (e('due_u'), DATE), (f'{e("ord")}&""', None), (f'{e("item")}&""', None),
                (f'{e("prod")}&""', None), (f'{e("spec")}&""', None), (e('iqty_u'), QTY), (f'N({e("bprice")})', '0.00##'), (e('bamt_u'), MONEY),
                (f'INDEX({ck("cno")},MAX(1,{e("did")}))&""', None), (f'{e("batch")}&""', None), (f'{e("note")}&""', None)]
        for k, (v, fm) in enumerate(vals):
            plain(ws, row, CL(1 + k), f'=IF({i}=0,"",{v})', fm).border = Border()
    last2 = l0 + 1 + L_FKL
    lined(ws, f'A{l0 + 2}:M{last2}', f'${hk}{l0 + 2}>0')
    warn(ws, 4, 'D', f'=IF(COUNT(pc_k2)>{n},"超过 {n} 批，只列了前 {n} 批","")')
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['fkj'] = dict(top=top, last=last, l0=l0, last2=last2)
    ws.print_area = f'A1:M{last2}'


# ===================================================================================== 供应商对账单
GDZ_KIND = {'line': 1, 'tot': 2, 'blank': 3, 'title': 4, 'head': 5, 'ded': 6, 'dtot': 7, 'net': 8, 'sign': 9}


def build_gdz(ws, r):
    ck, dd, kk = r.ck, r.dd, r.kk
    ws.sheet_view.showGridLines = False
    title(ws, '供应商对账单（B3 选供应商，D3 付款批次或 F3、H3 起止日期）', 'J')
    note(ws, 'B3 选供应商（空着＝应付汇总的第一家），D3 填付款批次（例如 2026-05上＝5 月 1～15 日装柜的货；空着看 F3、H3 的起止日期；都空着＝首页选的月份的下半月）。'
             '跟原来发给供应商的对账单一样：每一行货（出货日期、客户订单号、客户款号、产品、规格、数量、含税单价、金额），合计；下面是应扣款项（代垫的柜运费、扣款）。',
         'J', height=48)
    for col_, lab in (('A', '供应商'), ('C', '付款批次'), ('E', '起始日期'), ('G', '截止日期')):
        plain(ws, 3, col_, lab).font = F_TOTAL
    inp(ws, 3, 'B', None)
    inp(ws, 3, 'D', None, '@')
    inp(ws, 3, 'F', None, DATE)
    inp(ws, 3, 'H', None, DATE)
    widths(ws, {'A': 7, 'B': 12, 'C': 28, 'D': 14, 'E': 11, 'F': 10, 'G': 10, 'H': 12, 'I': 15, 'J': 26})
    head_t = (f'=IF(gd_s=0,"（选供应商）",INDEX(wd_name,gd_s)&IF(gd_b>0,TEXT(gd_d0,"yyyy年m月d")&"-"&DAY(gd_d1)&"日对账单",'
              f'TEXT(gd_d0,"yyyy年m月d日")&"至"&TEXT(gd_d1,"yyyy年m月d日")&"对账单"))')
    c_ = ws.cell(5, 1, head_t)
    c_.font = Font(name=FONT, size=14, bold=True)
    c_.alignment = Alignment(horizontal='center')
    ws.merge_cells('A5:J5')
    full = f'IF(gd_s=0,"",IF(TRIM(INDEX({r.wl("full")},gd_s)&"")="",INDEX(wd_name,gd_s),INDEX({r.wl("full")},gd_s)&""))'
    ws.cell(6, 1, f'="供应商："&{full}').font = F_TOTAL
    ws.merge_cells('A6:E6')
    heads(ws, 7, 'A', ['序号', '出货日期', '客户订单号', '客户款号', '产品名称', '规格型号', '数量', '含税单价', '金额', '备注'], height=24)
    # K3 = goods lines shown, K4 = deduction lines shown (代垫运费 first, then 扣款)
    helper(ws, 3, 'K', f'=MIN({L_GDZ},MAX(dz_gdlc))', INT)
    helper(ws, 4, 'K', f'=MIN({L_GDA},MAX(dz_ddgc)+MAX(dz_kgc))', INT)
    G, A = '$K$3', '$K$4'
    top = 7
    N = L_GDZ + L_GDA + 8
    K = GDZ_KIND
    for n in range(1, N + 1):
        row = top + n
        kind = (f'=IF({n}<={G},1,IF({n}={G}+1,2,IF({A}>0,IF({n}={G}+2,3,IF({n}={G}+3,4,IF({n}={G}+4,5,IF({n}<={G}+4+{A},6,'
                f'IF({n}={G}+5+{A},7,IF({n}={G}+6+{A},8,IF({n}={G}+8+{A},9,0))))))),IF({n}={G}+3,9,0))))')
        helper(ws, row, 'L', kind, INT)
        k_ = f'$L{row}'
        helper(ws, row, 'M', f'=IF({k_}=1,IFERROR(MATCH({n},dz_gdlc,0),0),0)', INT)
        a = f'({n}-{G}-4)'
        helper(ws, row, 'N', f'=IF({k_}=6,IF({a}<=MAX(dz_ddgc),IFERROR(MATCH({a},dz_ddgc,0),0),0),0)', INT)
        helper(ws, row, 'O', f'=IF(AND({k_}=6,$N{row}=0),IFERROR(MATCH({a}-MAX(dz_ddgc),dz_kgc,0),0),0)', INT)
        i, d_, q_ = f'$M{row}', f'$N{row}', f'$O{row}'
        e = lambda key: f'INDEX({ck(key)},{i})'
        dv_ = lambda key: f'INDEX({dd(key)},{d_})'
        kv = lambda key: f'INDEX({kk(key)},{q_})'
        # hidden numbers: P quantity, Q amount, R 抵货款 deduction (the totals add these, not the shown cells)
        helper(ws, row, 'P', f'=IF({k_}=1,N({e("iqty_u")}),0)', QTY)
        helper(ws, row, 'Q', f'=IF({k_}=1,N({e("bamt_u")}),IF({k_}=6,IF({d_}>0,N({dv_("amt_u")}),IF({q_}>0,N({kv("scny_u")}),0)),0))', MONEY)
        helper(ws, row, 'R', f'=IF(AND({k_}=6,{q_}>0),IF({kv("mode_i")}=1,N({kv("scny_u")}),0),0)', MONEY)
        prev_did = f'INDEX({ck("did")},MAX(1,$M{row - 1}))' if n > 1 else '0'
        first = f'OR($L{row - 1}<>1,{prev_did}<>{e("did")})' if n > 1 else 'TRUE'
        ded_name = (f'IF({d_}>0,TEXT({dv_("date_u")},"yyyy/m/d")&"柜运费",IF({q_}>0,TEXT({kv("date_u")},"yyyy/m/d")&{kv("type")}'
                    f'&IF({kv("cno")}&""="",""," "&{kv("cno")}),""))')
        ded_note = (f'IF({d_}>0,"退私账"&IF({dv_("note")}&""="",""," "&{dv_("note")}),IF({q_}>0,CHOOSE({kv("mode_i")},"抵货款","退私账",'
                    f'"现金退回")&IF({kv("note")}&""="",""," "&{kv("note")}),""))')
        net_lab = '"应付货款（扣抵货款后）"'
        cells = {
            #     line                         tot      title                 head      ded                          dtot     net       sign
            'A': (f'{n}', '"合计"', '""', '"序号"', f'{a}', '"合计"', '""', '""', INT),
            'B': (f'IF({first},{e("e_load")},"")', '""', '""', '""', '""', '""', '""', '""', DATE),
            'C': (f'{e("ord")}&""', '""', '"应扣材料款项明细"', '"材料名称"', ded_name, '""', net_lab, '"供应商确认（签章）："', None),
            'D': (f'{e("item")}&""', '""', '""', '""', '""', '""', '""', '""', None),
            'E': (f'{e("prod")}&""', '""', '""', '"数量"', f'IF({d_}>0,N({dv_("cbm")}),"")', '""', '""', '""', '0.00##'),
            'F': (f'{e("spec")}&""', '""', '""', '""', '""', '""', '""', '""', None),
            'G': (f'N({e("iqty_u")})', f'SUMIFS($P${top + 1}:$P${top + N},$L${top + 1}:$L${top + N},1)', '""', '"单位"',
                  f'IF({d_}>0,"方","")', '""', '""', '""', QTY),
            'H': (f'N({e("bprice")})', '""', '""', '"单价"', f'IF({d_}>0,N({dv_("price")}),"")', '""', '""', '""', '0.00##'),
            'I': (f'N({e("bamt_u")})', f'ROUND(SUMIFS($Q${top + 1}:$Q${top + N},$L${top + 1}:$L${top + N},1),2)', '""', '"金额"',
                  f'$Q{row}', f'ROUND(SUMIFS($Q${top + 1}:$Q${top + N},$L${top + 1}:$L${top + N},6),2)',
                  f'ROUND(SUMIFS($Q${top + 1}:$Q${top + N},$L${top + 1}:$L${top + N},1)-SUM($R${top + 1}:$R${top + N}),2)', '""', MONEY),
            'J': (f'{e("note")}&""', '""', '""', '"备注"', ded_note, '""', '""', '公司名', None),
        }
        for col_, (ln, tot, ttl, hd, ded, dtot, net, sign, fm) in cells.items():
            # CHOOSE by kind: 1 line, 2 tot, 3 blank, 4 title, 5 head, 6 ded, 7 dtot, 8 net, 9 sign
            f = f'=IF({k_}=0,"",CHOOSE({k_},{ln},{tot},"",{ttl},{hd},{ded},{dtot},{net},{sign}))'
            plain(ws, row, col_, f, fm).border = Border()
    for c_ in 'KLMNOPQR':
        ws.column_dimensions[c_].hidden = True
    rng_ = f'A{top + 1}:J{top + N}'
    L1 = f'$L{top + 1}'
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({L1}=1,{L1}=2,{L1}=5,{L1}=6,{L1}=7)'], border=BORDER))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({L1}=2,{L1}=7,{L1}=8)'], font=Font(bold=True), fill=FILL_TOTAL))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'{L1}=5'], font=Font(bold=True), fill=fill('FFDDEBF7')))
    ws.conditional_formatting.add(rng_, FormulaRule(formula=[f'OR({L1}=4,{L1}=9)'], font=Font(bold=True)))
    warn(ws, 4, 'A', (f'=IF(MAX(dz_gdlc)>{L_GDZ},"货超过 {L_GDZ} 行，只列了前 {L_GDZ} 行","")&IF(MAX(dz_ddgc)+MAX(dz_kgc)>{L_GDA},'
                      f'"  应扣款项超过 {L_GDA} 行，只列了前 {L_GDA} 行","")'))
    _sup_dropdown(ws, 'B3')
    ws.freeze_panes = 'A8'
    landscape(ws, portrait=True)
    helper(ws, 2, 'K', f'={top}+IFERROR(MATCH(9,$L${top + 1}:$L${top + N},0),{N})', INT)
    PRINT[GDZ] = f"'{GDZ}'!$A$1:INDEX('{GDZ}'!$J$1:$J${top + N},'{GDZ}'!$K$2)"
    ROWS['gdz'] = dict(top=top, N=N)


# ===================================================================================== 代垫运费汇总
def build_ddh(ws, r):
    W = lambda key: (lambda i, x: f'INDEX(wd_{key},{i})')
    cols = [('A', '序号', 5, INT, lambda i, x: str(x)), ('B', '供应商', 12, None, W('name')),
            ('C', '运费方式', 22, None, lambda i, x: f'INDEX({r.wl("frt")},INDEX(wd_i,{i}))&""'),
            ('D', '年初结欠', 13, MONEY, W('av0')), ('E', '本年代垫', 13, MONEY, W('avy')), ('F', '本年收回', 13, MONEY, W('rvy')),
            ('G', '结欠\n（月末，他还欠我们的）', 14, MONEY, W('avb'))]
    last_col = 'N'
    title(ws, '代垫运费汇总（替供应商垫的柜运费、收回；年份、月份在【首页】改）', last_col)
    note(ws, '每家供应商：年初结欠＋本年代垫（【代垫运费】，按出货日期）－本年收回（资金台帐「收回代垫运费」，一般私账收）＝结欠。下面是每个月的代垫和收回。'
             '代垫运费记其他应收款—代垫运费，冲减出口运杂费（算进报关单利润）。', last_col, height=40)
    period_line(ws, 3, last_col, '="截止："&TEXT(月末日,"yyyy年m月d日")')
    top = 5
    last = listing(ws, top, L_SUP, 'wd_ra', cols, 'P', height=44, skip=1)
    total(ws, top + 1, 'A')
    total(ws, top + 1, 'B', '合计')
    total(ws, top + 1, 'C')
    for c_, k in (('D', 'av0'), ('E', 'avy'), ('F', 'rvy'), ('G', 'avb')):
        total(ws, top + 1, c_, f'=ROUND(SUMIFS(wd_{k},wd_la,1),2)', MONEY)
    row = last + 2
    starts = {}
    for key, lab in (('av', '每个月代垫'), ('rv', '每个月收回')):
        section(ws, row, f'="{lab}："&选年&"年"')
        heads(ws, row + 1, 'A', ['序号', '供应商'] + [f'{m}月' for m in MONTHS], height=24)
        starts[key] = row + 2
        for x in range(1, L_SUP + 1):
            rr = row + 1 + x
            i = f'$P{last - L_SUP + x}'
            plain(ws, rr, 'A', f'=IF({i}=0,"",{x})', INT).border = Border()
            plain(ws, rr, 'B', f'=IF({i}=0,"",INDEX(wd_name,{i}))').border = Border()
            for m in MONTHS:
                plain(ws, rr, CL(2 + m), f'=IF(OR({i}=0,{m}>选月),"",INDEX(wd_{key}{m},{i}))', MONEY).border = Border()
        lined(ws, f'A{row + 2}:N{row + 1 + L_SUP}', f'$A{row + 2}<>""')
        tr_ = row + 2 + L_SUP
        total(ws, tr_, 'B', '合计')
        for m in MONTHS:
            total(ws, tr_, CL(2 + m), f'=IF({m}>选月,"",ROUND(SUMIFS(wd_{key}{m},wd_la,1),2))', MONEY)
        row = tr_ + 2
    for m in MONTHS:
        ws.column_dimensions[CL(2 + m)].width = max(ws.column_dimensions[CL(2 + m)].width or 0, 11)
    ws.freeze_panes = 'C7'
    landscape(ws)
    ROWS['ddh'] = dict(top=top, list0=top + 2, av=starts['av'], rv=starts['rv'])
    ws.print_area = f'A1:{last_col}{row}'


# ===================================================================================== 工资汇总
def build_gzh(ws, r):
    gz, zj, yg = r.gz, r.zj, r.yg
    from ledgerhy import yd_row
    ws.sheet_view.showGridLines = False
    last_col = 'R'
    title(ws, '工资汇总（每个员工每个月的实发工资；年份在【首页】改）', last_col)
    note(ws, '【工资表】每个员工每个月的实发工资（1～12 月）和本年应发、实发。下面是每个月的合计（应发、社保、个税、其他扣款、实发，跟计提凭证一样）、'
             '资金台帐「发工资」付出去的（按付款月份）和月底还没发的工资（应付职工薪酬）。', last_col, height=40)
    period_line(ws, 3, last_col, '="年份："&选年&"年（到"&选月&"月）"')
    heads(ws, 5, 'A', ['序号', '姓名', '职位'] + [f'{m}月' for m in MONTHS] + ['本年应发', '本年实发', '备注'], height=30)
    widths(ws, {'A': 5, 'B': 10, 'C': 8, 'P': 13, 'Q': 13, 'R': 12})
    for m in MONTHS:
        ws.column_dimensions[CL(3 + m)].width = 10
    # employees with a row in the year (helpers in T:U)
    for e in range(1, N_YG + 1):
        rr = 5 + e
        helper(ws, rr, 'T', f'=IF(COUNTIFS({gz("emp_i")},{e},{gz("ok")},1,{gz("ym")},">="&c_y0,{gz("ym")},"<="&c_ym)>0,1,0)', INT)
        helper(ws, rr, 'U', f'=IF(T{rr}=0,0,SUM($T$6:T{rr}))', INT)
    top = 7
    yy = f'{gz("ym")},">="&c_y0,{gz("ym")},"<="&c_ym'
    for x in range(1, L_GZ + 1):
        row = top + x - 1
        helper(ws, row, 'V', f'=IFERROR(MATCH({x},$U$6:$U${5 + N_YG},0),0)', INT)
        e = f'$V{row}'
        plain(ws, row, 'A', f'=IF({e}=0,"",{x})', INT).border = Border()
        plain(ws, row, 'B', f'=IF({e}=0,"",INDEX({yg("name")},{e})&"")').border = Border()
        plain(ws, row, 'C', f'=IF({e}=0,"",INDEX({yg("pos")},{e})&"")').border = Border()
        for m in MONTHS:
            plain(ws, row, CL(3 + m), f'=IF(OR({e}=0,{m}>选月),"",SUMIFS({gz("n_u")},{gz("emp_i")},{e},{gz("ok")},1,{gz("ym")},c_y0+{m - 1}))',
                  MONEY).border = Border()
        plain(ws, row, 'P', f'=IF({e}=0,"",SUMIFS({gz("g_u")},{gz("emp_i")},{e},{gz("ok")},1,{yy}))', MONEY).border = Border()
        plain(ws, row, 'Q', f'=IF({e}=0,"",SUMIFS({gz("n_u")},{gz("emp_i")},{e},{gz("ok")},1,{yy}))', MONEY).border = Border()
        plain(ws, row, 'R', (f'=IF({e}=0,"",IF(AND(N(INDEX({yg("leave")},{e}))>0,N(INDEX({yg("leave")},{e}))<=月末日),'
                             f'"离职 "&TEXT(INDEX({yg("leave")},{e}),"yyyy-mm-dd"),""))')).border = Border()
    last = top + L_GZ - 1
    lined(ws, f'A{top}:R{last}', f'$V{top}>0')
    total(ws, 6, 'A')
    total(ws, 6, 'B', '合计')
    total(ws, 6, 'C')
    total(ws, 6, 'R')
    for c_ in [CL(3 + m) for m in MONTHS] + ['P', 'Q']:
        total(ws, 6, c_, f'=ROUND(SUM({c_}{top}:{c_}{last}),2)', MONEY)
    m0 = last + 2
    section(ws, m0, '每个月的合计')
    heads(ws, m0 + 1, 'A', ['', '项目', ''] + [f'{m}月' for m in MONTHS] + ['本年'], height=24)
    wrow = yd_row('wage')
    from ledgerhy import YDc
    lines = [('应发工资', 'g_u'), ('社保', 'social'), ('个税', 'iit'), ('其他扣款', 'oded'), ('实发工资（计提）', 'n_u'),
             ('发工资（资金台帐）', None), ('月底还没发的', 'bal')]
    for k, (lab, col_) in enumerate(lines):
        row = m0 + 2 + k
        plain(ws, row, 'B', lab).border = Border()
        ws.merge_cells(f'B{row}:C{row}')
        for m in MONTHS:
            if col_ is None:
                v = (f'SUMIFS({zj("v2")},{zj("ctype")},{CT["发工资"]},{zj("kind")},2,{zj("ok")},1,{zj("ym")},c_y0+{m - 1})')
            elif col_ == 'bal':
                v = f"-'{YD}'!{YDc[f'e{m}']}{wrow}"
            else:
                v = f'SUMIFS({gz(col_)},{gz("ok")},1,{gz("ym")},c_y0+{m - 1})'
            plain(ws, row, CL(3 + m), f'=IF({m}>选月,"",ROUND({v},2))', MONEY).border = Border()
        if col_ is None:
            yv = f'SUMIFS({zj("v2")},{zj("ctype")},{CT["发工资"]},{zj("kind")},2,{zj("ok")},1,{zj("ym")},">="&c_y0,{zj("ym")},"<="&c_ym)'
        elif col_ == 'bal':
            yv = f"-'{YD}'!{YDc['be']}{wrow}"
        else:
            yv = f'SUMIFS({gz(col_)},{gz("ok")},1,{yy})'
        plain(ws, row, 'P', f'=ROUND({yv},2)', MONEY).border = Border()
    lined(ws, f'A{m0 + 2}:P{m0 + 1 + len(lines)}', 'TRUE')
    for c_ in 'TUV':
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'D7'
    landscape(ws)
    ROWS['gzh'] = dict(top=top, last=last, m0=m0)
    ws.print_area = f'A1:{last_col}{m0 + 1 + len(lines)}'


# ===================================================================================== 费用付款明细
def build_fkm(ws, r):
    zj = r.zj
    ws.sheet_view.showGridLines = False
    last_col = 'I'
    title(ws, '="费用付款明细："&选年&"年"&选月&"月（除了付供应商货款、内部转账，这个月付出去的每一笔）"', last_col)
    note(ws, '给老板看的每个月各项费用付款：资金台帐这个月记在支出栏的（付供应商货款、账户之间转账除外），上面按收支类别加总，下面按类别、日期列每一笔'
             '（运费、报关费、房租、水电、工资、税费、还借款…）。月份在【首页】改。', last_col, height=40)
    heads(ws, 4, 'A', ['序号', '收支类别', '笔数', '金额（人民币）'], height=24)
    widths(ws, {'A': 6, 'B': 16, 'C': 12, 'D': 15, 'E': 12, 'F': 30, 'G': 15, 'H': 13, 'I': 11})
    # 1) by category (helpers in K:L over the 收支类别 rows + one for 没选类别)
    ncat = N_CAT_R + 1
    for k in range(1, ncat + 1):
        rr = 4 + k
        cat = k - 1                              # 0 = 没选类别
        amt = (f'-SUMIFS({zj("v1")},{zj("cat_i")},{cat},{zj("ok")},1,{zj("ym")},c_ym,{zj("net")},"<0",{zj("kind")},"<>1",'
               f'{zj("ctype")},"<>{CT["付货款"]}")')
        helper(ws, rr, 'K', f'=ROUND({amt},2)', MONEY)
        helper(ws, rr, 'L', f'=IF(ABS(K{rr})<0.005,0,COUNTIF($K$5:K{rr},"<>0"))', INT)
    top = 5
    ncl = 30 if SMALL else 60
    for x in range(1, ncl + 1):
        row = top + x - 1
        helper(ws, row, 'M', f'=IFERROR(MATCH({x},$L$5:$L${4 + ncat},0),0)', INT)
        k = f'$M{row}'
        plain(ws, row, 'A', f'=IF({k}=0,"",{x})', INT).border = Border()
        plain(ws, row, 'B', f'=IF({k}=0,"",IF({k}=1,"（没选类别）",INDEX({r.cat("name")},{k}-1)&""))').border = Border()
        plain(ws, row, 'C', (f'=IF({k}=0,"",COUNTIFS({zj("cat_i")},{k}-1,{zj("ok")},1,{zj("ym")},c_ym,{zj("net")},"<0",{zj("kind")},"<>1",'
                             f'{zj("ctype")},"<>{CT["付货款"]}"))'), INT).border = Border()
        plain(ws, row, 'D', f'=IF({k}=0,"",INDEX($K$5:$K${4 + ncat},{k}))', MONEY).border = Border()
    last = top + ncl - 1
    lined(ws, f'A{top}:D{last}', f'$M{top}>0')
    total(ws, 3, 'C', '合计')
    total(ws, 3, 'D', f'=ROUND(SUM(D{top}:D{last}),2)', MONEY)
    # 2) every payment, by category then date
    l0 = last + 2
    section(ws, l0, '每一笔（按收支类别、日期）')
    heads(ws, l0 + 1, 'A', ['序号', '收支类别', '日期', '账户', '往来单位', '摘要', '金额（人民币）', '出口合同号', '凭证号'], height=24)
    for x in range(1, L_FKM + 1):
        row = l0 + 1 + x
        helper(ws, row, 'N', f'=IFERROR(MOD(SMALL(dz_zk,{x}),10000),0)', INT)
        i = f'$N{row}'
        z = lambda key: f'INDEX({zj(key)},{i})'
        vals = [(str(x), INT), (f'IF({z("cat_i")}=0,"（没选类别）",{z("cat")}&"")', None), (z('date_u'), DATE),
                (f'INDEX({r.acc("name")},{z("acct_i")})&""', None), (f'{z("party")}&""', None), (f'{z("memo")}&""', None), (f'-{z("v1")}', MONEY),
                (f'IF({z("cno")}&""<>"",{z("cno")}&"",IF({z("bm")}&""<>"",TEXT({z("bm")},"yyyy年m月")&"账单",""))', None), (f'{z("vno")}&""', None)]
        for k, (v, fm) in enumerate(vals):
            plain(ws, row, CL(1 + k), f'=IF({i}=0,"",{v})', fm).border = Border()
    last2 = l0 + 1 + L_FKM
    lined(ws, f'A{l0 + 2}:I{last2}', f'$N{l0 + 2}>0')
    for c_ in 'KLMN':
        ws.column_dimensions[c_].hidden = True
    warn(ws, 3, 'F', f'=IF(COUNT(dz_zk)>{L_FKM},"超过 {L_FKM} 笔，只列了前 {L_FKM} 笔","")')
    ws.freeze_panes = 'A5'
    landscape(ws)
    ROWS['fkm'] = dict(top=top, last=last, l0=l0, last2=last2)
    ws.print_area = f'A1:I{last2}'
