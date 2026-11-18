"""泓溢鞋业 report book: 记账凭证 (every voucher line of the month picked on the 首页, in voucher order, with an autofilter — no
print page) and 明细账 (one 科目, optionally one 往来单位／账户 and one 出口合同号, over a period of the year: opening balance, the lines
in date order, running balance).
凭证底稿: the month's vouchers in order — 转 first (出口入账、扣款、代垫运费、工资计提、预提预付、手工凭证、月末调汇), then 记 (资金台帐) —
each with its source row and number of lines; 记账凭证 expands them line by line from the voucher columns of the entry book.
明细底稿: one key per voucher line slot of every source row (date × 1E7 + slot id) when the line matches the 明细账 selection."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font
from openpyxl.worksheet.datavalidation import DataValidation
from rbasehy import *
from ledgerhy import HXc, HX_A0, HX_LAST, YD_B0, YD_C0
from calchy import esc, key_of

N_DIR = 60 if SMALL else 600            # vouchers of one month
N_JL = 300 if SMALL else 2500           # voucher lines of one month
N_MX = 200 if SMALL else 1500           # 明细账 lines
S_ = SYS

SRC_NAMES = ['出口明细', '扣款登记', '代垫运费', '工资表', '资金台帐（预提预付）', '手工凭证', '月末调汇', '资金台帐']


def build_pzd(ws, r):
    """凭证底稿: the month's voucher directory"""
    ck, kk, dd, gz, zj, sg = r.ck, r.kk, r.dd, r.gz, r.zj, r.sg
    ws['A1'] = '凭证底稿（隐藏）：这个月的凭证目录（转字在前：出口入账、扣款、代垫运费、工资计提、预提预付、手工凭证、月末调汇；再记字＝资金台帐）'
    hs = [('n_ck', f'=COUNTIFS({ck("ym")},c_ym,{ck("dp")},1,{ck("nl")},">0")'), ('n_kk', f'=COUNTIFS({kk("ym")},c_ym,{kk("ok")},1)'),
          ('n_dd', f'=COUNTIFS({dd("ym")},c_ym,{dd("ok")},1)'), ('n_gz', f'=COUNTIFS({gz("ym")},c_ym,{gz("mfirst")},1)'),
          ('n_ac', f'=COUNTIFS({zj("aym")},c_ym,{zj("acr")},">0")'), ('n_sg', f'=COUNTIFS({sg("ym")},c_ym,{sg("first")},1)'),
          ('n_fx', '=IF(hx_nfx>0,1,0)'), ('n_j', f'=COUNTIFS({zj("ym")},c_ym,{zj("ok")},1)')]
    for i, (k, f) in enumerate(hs):              # in N:O (rows 2..9; the list starts at row 8 in A:L)
        helper(ws, 2 + i, 'N', k)
        helper(ws, 2 + i, 'O', f, INT)
        nm(f'pz_{k}', f"'{PZD}'!$O${2 + i}")
    cum = []
    acc = '0'
    for k in ('n_ck', 'n_kk', 'n_dd', 'n_gz', 'n_ac', 'n_sg', 'n_fx'):
        acc = f'{acc}+pz_{k}'
        cum.append(acc)
    helper(ws, 2, 'D', 'n_z')
    helper(ws, 2, 'E', f'={cum[-1]}', INT)
    nm('pz_nz', f"'{PZD}'!$E$2")
    helper(ws, 3, 'D', 'n_all')
    helper(ws, 3, 'E', '=pz_nz+pz_n_j', INT)
    nm('pz_nall', f"'{PZD}'!$E$3")
    keys = ['d', 't', 'n', 'key', 'p', 'nl', 'cumb', 'date', 'vno', 'memo', 'src', 'tot']
    C = cols_of([(k, k) for k in keys])
    for k in keys:
        head(ws, 7, C[k], k, helper=True)
    last = D0 + N_DIR - 1
    for row in range(D0, last + 1):
        d = row - D0 + 1
        c = lambda k: f'{C[k]}{row}'
        t = c('t')
        p = c('p')
        tz = (f'IF({d}<={cum[0]},1,IF({d}<={cum[1]},2,IF({d}<={cum[2]},3,IF({d}<={cum[3]},4,IF({d}<={cum[4]},5,'
              f'IF({d}<={cum[5]},6,7))))))')
        ix = lambda name: f'INDEX({name},{p})'
        f = {
            'd': d,
            't': f'=IF({d}<=pz_nz,{tz},IF({d}<=pz_nall,8,0))',
            'n': f'=IF({t}=0,0,IF({t}=8,{d}-pz_nz,{d}))',
            'key': f'=IF({t}=0,0,c_ym*100000+IF({t}=8,20000,10000)+{c("n")})',
            'p': (f'=IF({t}=0,0,IF({t}=7,-1,IFERROR(MATCH({c("key")},CHOOSE({t},{ck("vkey")},{kk("vkey")},{dd("vkey")},{gz("vkey")},'
                  f'{zj("avkey")},{sg("vkey")},{ck("vkey")},{zj("vkey")}),0),0)))'),
            'nl': (f'=IF(OR({t}=0,{p}=0),0,CHOOSE({t},{ix(ck("nl"))},{ix(kk("nl"))},2,'
                   f'IF(ABS({ix(gz("v1"))})>=0.005,1,0)+IF(ABS({ix(gz("v2"))})>=0.005,1,0)+IF(ABS({ix(gz("v3"))})>=0.005,1,0),2,'
                   f'{ix(sg("nl"))},hx_nfx+1,{ix(zj("nl"))}))'),
            'date': (f'=IF(OR({t}=0,{p}=0),0,CHOOSE({t},{ix(ck("post_u"))},{ix(kk("date_u"))},{ix(dd("date_u"))},月末日,月末日,'
                     f'{ix(sg("date_u"))},月末日,{ix(zj("date_u"))}))'),
            'vno': f'=IF({t}=0,"",IF({t}=8,"记-","转-")&TEXT({c("n")},"000"))',
            'memo': (f'=IF(OR({t}=0,{p}=0),"",CHOOSE({t},"出口入账："&{ix(ck("cno"))}&" 报关单"&{ix(ck("e_dno"))},'
                     f'{ix(kk("type"))}&"："&{ix(kk("cno"))}&" "&{ix(kk("cus"))}&" "&{ix(kk("sup"))},'
                     f'"代垫运费："&{ix(dd("sup"))}&" "&{ix(dd("cno"))},"计提"&选月&"月工资",'
                     f'IF({ix(zj("acr"))}=1,"预提：","预付转费用：")&{ix(zj("memo"))},{ix(sg("memo"))}&"",'
                     f'"月末调汇（月末汇率 "&TEXT(INDEX(hx_rate_m,1,选月+1),"0.0000")&"）",{ix(zj("memo"))}&""))'),
            'src': f'=IF({t}=0,"",CHOOSE({t},"' + '","'.join(SRC_NAMES) + '"))',
        }
        # cumb: running count of the lines before this voucher (the rows after the last voucher get a big number)
        f['cumb'] = f'=IF({t}=0,1000000000,0)' if d == 1 else f'=IF({t}=0,1000000000,{C["cumb"]}{row - 1}+{C["nl"]}{row - 1})'
        fm = {'date': DATE, 'vno': None, 'memo': None, 'src': None, 'key': '0', 'tot': MONEY, 'cumb': '0'}
        for k, v in f.items():
            helper(ws, row, C[k], v, fm.get(k, INT))
    for k in keys:
        nm(f'pd_{k}', loc(PZD, C[k], D0, last))
    helper(ws, 4, 'D', 'n_lines')
    helper(ws, 4, 'E', f'=SUMIFS({loc(PZD, C["nl"], D0, last)},{loc(PZD, C["t"], D0, last)},">0")', INT)
    nm('pz_nlines', f"'{PZD}'!$E$4")
    ROWS['pzd'] = dict(C=C, last=last)


def build_pz(ws, r):
    """记账凭证: every line of every voucher of the month"""
    ck, kk, dd, gz, zj, sg = r.ck, r.kk, r.dd, r.gz, r.zj, r.sg
    ws.sheet_view.showGridLines = False
    vis = ['凭证号', '日期', '摘要', '科目代码', '科目名称', '往来单位／账户', '出口合同号', '借方金额', '贷方金额', '来源']
    title(ws, '记账凭证（这个月的每一张凭证、每一行分录；月份在【首页】改，可以用筛选查）', 'J')
    note(ws, '每一笔业务自动生成记账凭证：资金台帐一行＝一张记字凭证（记-001 起按月编）；转字凭证（转-001 起）每月按顺序：出口明细每张报关单入账（应收／收入、'
             '成本／应付、退税）、扣款登记、代垫运费、工资计提、资金台帐的预提预付（费用的归属月份跟付款月份不一样的）、手工凭证、最后一张月末调汇。'
             '第 4 行有筛选，可以按凭证号、科目、往来单位筛。借贷合计在第 3 行。', 'J', height=48)
    widths(ws, {'A': 9, 'B': 11, 'C': 34, 'D': 9, 'E': 24, 'F': 14, 'G': 10, 'H': 14, 'I': 14, 'J': 16})
    ws.freeze_panes = 'A5'
    plain(ws, 3, 'A', '="期间："&期间&"　凭证 "&pz_nall&" 张，分录 "&pz_nlines&" 行"').font = F_SECTION
    ws.merge_cells('A3:F3')
    heads(ws, 4, 'A', vis, height=30)
    top = 5
    last = top + N_JL - 1
    total(ws, 3, 'G', '合计')
    total(ws, 3, 'H', f'=ROUND(SUM(H{top}:H{last}),2)', MONEY)
    total(ws, 3, 'I', f'=ROUND(SUM(I{top}:I{last}),2)', MONEY)
    warn(ws, 3, 'J', '=IF(ROUND(H3-I3,2)<>0,"借贷不平",IF(pz_nlines>' + str(N_JL) + ',"超过' + str(N_JL) + '行，只列了前面的",""))')
    hk = ['q', 'jj', 't', 'p', 'slot', 'row', 'v', 's', 'n5', 'it']
    HC_ = {k: CL(CI('L') + i) for i, k in enumerate(hk)}
    for k in hk:
        head(ws, 4, HC_[k], k, helper=True)
    pd = lambda k, q: f'INDEX(pd_{k},{q})'
    for x in range(1, N_JL + 1):
        row = top + x - 1
        h = lambda k: f'${HC_[k]}{row}'
        q, jj, t, p, slot, rw = h('q'), h('jj'), h('t'), h('p'), h('slot'), h('row')
        ix = lambda name, rr=None: f'INDEX({name},{rr or p})'
        rank = lambda src_, ks: '+'.join(f'IF({ix(src_(k_))}<{jj},1,0)' for k_ in ks)
        g = {
            'q': f'=IF({x}>pz_nlines,0,IFERROR(MATCH({x - 1},pd_cumb,1),0))',
            'jj': f'=IF({q}=0,0,{x}-{pd("cumb", q)})',
            't': f'=IF({q}=0,0,{pd("t", q)})',
            'p': f'=IF({q}=0,0,{pd("p", q)})',
            'n5': f'=IF({t}<>1,0,{ix(ck("nl"))}-{ix(ck("ngrp"))})',
            # which voucher column of the source row holds this line
            'slot': (f'=IF(OR({t}=0,{p}=0),0,CHOOSE({t},IF({jj}<={h("n5")},1+{rank(ck, ["r1", "r2", "r3", "r4"])},6),'
                     f'1+{rank(kk, ["r1", "r2", "r3", "r4", "r5"])},{jj},'
                     f'IF({jj}<=IF(ABS({ix(gz("v1"))})>=0.005,1,0),1,IF({jj}<=IF(ABS({ix(gz("v1"))})>=0.005,1,0)+IF(ABS({ix(gz("v2"))})>=0.005,1,0),2,3)),'
                     f'{jj},1,IF({jj}<=hx_nfx,1,2),1+{rank(zj, ["r1", "r2", "r3"])}))'),
            'row': (f'=IF(OR({t}=0,{p}=0),0,IF(AND({t}=1,{slot}=6),IFERROR(MATCH({p}*100+{jj}-{h("n5")},{ck("gkey")},0),0),'
                    f'IF({t}=6,IFERROR(MATCH({pd("key", q)}*100+{jj},{sg("lk")},0),0),IF({t}=7,IF({slot}=1,IFERROR(MATCH({jj},hx_rc,0),0),0),{p}))))'),
        }
        v_ck = ','.join(ix(ck(f'v{k}'), rw) for k in range(1, 7))
        v_kk = ','.join(ix(kk(f'v{k}'), rw) for k in range(1, 7))
        v_gz = ','.join(ix(gz(f'v{k}'), rw) for k in range(1, 4))
        v_zj = ','.join(ix(zj(f'v{k}'), rw) for k in range(1, 5))
        g['v'] = (f'=IF(OR({t}=0,{rw}=0,AND({t}=7,{slot}=1,{rw}=0)),IF(AND({t}=7,{slot}=2),hxf_adjM,0),'
                  f'CHOOSE({t},CHOOSE({slot},{v_ck}),CHOOSE({slot},{v_kk}),CHOOSE({slot},{ix(dd("v1"), rw)},{ix(dd("v2"), rw)}),'
                  f'CHOOSE({slot},{v_gz}),CHOOSE({slot},{ix(zj("a1v"), rw)},{ix(zj("a2v"), rw)}),{ix(sg("v"), rw)},'
                  f'IF({slot}=1,INDEX(hx_adjM,{rw}),hxf_adjM),CHOOSE({slot},{v_zj})))')
        g['s'] = (f'=IF({t}=0,0,IF(AND({t}=7,{slot}=2),{S_["fx"]},IF({rw}=0,0,'
                  f'CHOOSE({t},CHOOSE({slot},{S_["ar"]},{S_["rev"]},{S_["cogs"]},{S_["refund"]},退税科目,{S_["ap"]}),'
                  f'CHOOSE({slot},{ix(kk("s1"), rw)},{S_["ar"]},{ix(kk("s3"), rw)},{S_["cogs"]},退税科目,{S_["refund"]}),'
                  f'CHOOSE({slot},{S_["adv"]},{S_["advrec"]}),CHOOSE({slot},{S_["salary"]},{S_["wage"]},{S_["wh"]}),'
                  f'CHOOSE({slot},{ix(zj("as1"), rw)},{ix(zj("as2"), rw)}),{ix(sg("s1"), rw)},INDEX(hx_s,{rw}),'
                  f'CHOOSE({slot},{ix(zj("s1"), rw)},{ix(zj("s2"), rw)},{S_["fee"]},{S_["fx"]})))))')
        pname = lambda idx_: f'IF({idx_}>0,INDEX({r.wl("name")},{idx_})&"","")'
        aname = lambda idx_: f'IF({idx_}>0,INDEX({r.acc("name")},{idx_})&"","")'
        g['it'] = (f'=IF(OR({t}=0,{rw}=0),"",CHOOSE({t},IF({slot}=1,{pname(ix(ck("cus_i"), rw))},IF({slot}=6,{pname(ix(ck("sup_i"), rw))},"")),'
                   f'IF({slot}=2,{pname(ix(kk("cus_i"), rw))},IF({slot}=3,{pname(ix(kk("sup_i"), rw))},"")),'
                   f'IF({slot}=1,{pname(ix(dd("sup_i"), rw))},""),"",{pname(ix(zj("party_i"), rw))},{pname(ix(sg("aux"), rw))},'
                   f'IF({slot}=1,INDEX(hx_name,{rw})&"",""),'
                   f'IF({slot}=1,{aname(ix(zj("acct_i"), rw))},IF({slot}=2,IF({ix(zj("kind"), rw)}=1,{aname(ix(zj("peer_i"), rw))},'
                   f'{pname(ix(zj("party_i"), rw))}),""))))')
        for k, v in g.items():
            helper(ws, row, HC_[k], v, MONEY if k == 'v' else (None if k == 'it' else INT))
        v_, s_ = h('v'), h('s')
        cno = (f'CHOOSE({t},INDEX({ck("cno")},MAX(1,{ix(ck("did"), rw)}))&"",{ix(kk("cno"), rw)}&"",{ix(dd("cno"), rw)}&"","",'
               f'{ix(zj("cno"), rw)}&"",{ix(sg("cno"), rw)}&"","",{ix(zj("cno"), rw)}&"")')
        line = f'AND({q}>0,ABS({v_})>=0.005)'
        cells = {
            'A': (f'=IF({q}=0,"",{pd("vno", q)})', None), 'B': (f'=IF({q}=0,"",{pd("date", q)})', DATE),
            'C': (f'=IF({q}=0,"",{pd("memo", q)})', None),
            'D': (f'=IF(OR({q}=0,{s_}=0),"",INDEX({r.km("code")},{s_})&"")', None),
            'E': (f'=IF(OR({q}=0,{s_}=0),"",INDEX({r.km("full")},{s_})&"")', None),
            'F': (f'=IF({q}=0,"",{h("it")})', None),
            'G': (f'=IF(OR({q}=0,{rw}=0),"",{cno})', None),
            'H': (f'=IF({line},IF({v_}>0,{v_},""),"")', MONEY), 'I': (f'=IF({line},IF({v_}<0,-{v_},""),"")', MONEY),
            'J': (f'=IF({q}=0,"",{pd("src", q)})', None),
        }
        for col_, (fx_, fm_) in cells.items():
            plain(ws, row, col_, fx_, fm_).border = Border()
    ws.conditional_formatting.add(f'A{top}:J{last}', FormulaRule(formula=[f'$A{top}<>""'], border=BORDER))
    ws.conditional_formatting.add(f'A{top}:J{last}', FormulaRule(formula=[f'AND($A{top}<>"",$A{top}<>$A{top - 1})'],
                                                                fill=fill('FFEAF1FB')))
    for k in hk:
        ws.column_dimensions[HC_[k]].hidden = True
    ws.auto_filter.ref = f'A4:J{last}'
    ROWS['pz'] = dict(top=top, last=last, HC=HC_)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ===================================================================================== 明细账
# slot id = source offset + row × 10 + slot (the key = (date − 40000) × 1E7 + slot id)
OFF = {'zj': 1000000, 'ck': 2000000, 'kk': 3000000, 'dd': 4000000, 'gz': 5000000, 'sg': 6000000, 'hx': 7000000}
NROWS = {'zj': N_ZJ, 'ck': N_CK, 'kk': N_KK, 'dd': N_DD, 'gz': N_GZ, 'sg': N_SG}
# (source, slot, value column, subject (column name or system key), aux kind (1 party col, 2 account col, None), aux column, date)
MX_SLOTS = [
    ('zj', 1, 'v1', 's1', 2, 'acct_i', 'd'), ('zj', 2, 'v2', 's2', 9, 'a2', 'd'), ('zj', 3, 'v3', '#fee', None, None, 'd'),
    ('zj', 4, 'v4', '#fx', None, None, 'd'), ('zj', 5, 'a1v', 'as1', 1, 'party_i', 'am'), ('zj', 6, 'a2v', 'as2', 1, 'party_i', 'am'),
    ('ck', 1, 'v1', '#ar', 1, 'cus_i', 'post'), ('ck', 2, 'v2', '#rev', None, None, 'post'), ('ck', 3, 'v3', '#cogs', None, None, 'post'),
    ('ck', 4, 'v4', '#refund', None, None, 'post'), ('ck', 5, 'v5', '@reb', None, None, 'post'), ('ck', 6, 'v6', '#ap', 1, 'sup_i', 'post'),
    ('kk', 1, 'v1', 's1', None, None, 'd'), ('kk', 2, 'v2', '#ar', 1, 'cus_i', 'd'), ('kk', 3, 'v3', 's3', 1, 'sup_i', 'd'),
    ('kk', 4, 'v4', '#cogs', None, None, 'd'), ('kk', 5, 'v5', '@reb', None, None, 'd'), ('kk', 6, 'v6', '#refund', None, None, 'd'),
    ('dd', 1, 'v1', '#adv', 1, 'sup_i', 'd'), ('dd', 2, 'v2', '#advrec', None, None, 'd'),
    ('gz', 1, 'v1', '#salary', None, None, 'me'), ('gz', 2, 'v2', '#wage', None, None, 'me'), ('gz', 3, 'v3', '#wh', None, None, 'me'),
    ('sg', 1, 'v', 's1', 1, 'aux', 'd'),
]


def mx_cols():
    out = {}
    c0 = CI('B')
    for i, sl in enumerate(MX_SLOTS):
        out[(sl[0], sl[1])] = CL(c0 + i)
    hx0 = c0 + len(MX_SLOTS) + 1
    for m in range(1, 13):
        out[('hx', m)] = CL(hx0 + m - 1)
    return out


MXC = mx_cols()


def _sel_names(ws, r):
    """the 明细账 selection: 科目 (B3), 往来单位／账户 (D3), 出口合同号 (F3), 起止日期 (H3, J3)"""
    t = MXZ
    yd_n = f"'{YD}'!$C${D0}:$C${D0 + N_KMR - 1}"
    b3, d3, f3 = f"'{t}'!$B$3", f"'{t}'!$D$3", f"'{t}'!$F$3"
    items = [
        ('mx_s', f"=IF(TRIM('{t}'!$B$3&\"\")=\"\",0,IFERROR(MATCH({esc(b3)},{yd_n},0),0))", INT),
        ('mx_at', f'=IF(mx_s=0,0,N(INDEX({r.km("aux")},mx_s)))', INT),
        ('mx_acc', f"=IF(OR(mx_at<>1,TRIM('{t}'!$D$3&\"\")=\"\"),0,IFERROR(MATCH({esc(d3)},hx_name,0),0))", INT),
        ('mx_pty', f"=IF(OR(mx_at=1,TRIM('{t}'!$D$3&\"\")=\"\"),0,IFERROR(MATCH({esc(d3)},wd_name,0),0))", INT),
        ('mx_aux', '=IF(mx_at=1,mx_acc,mx_pty)', INT),
        ('mx_auxbad', f"=IF(AND(TRIM('{t}'!$D$3&\"\")<>\"\",mx_aux=0),1,0)", INT),
        ('mx_did', f"=IF(TRIM('{t}'!$F$3&\"\")=\"\",0,IFERROR(INDEX(bg_p,MATCH({esc(f3)},bg_cno,0)),-1))", INT),
        ('mx_d0', f"=MAX(年初日,IF(ISNUMBER('{t}'!$H$3),INT('{t}'!$H$3),年初日))", DATE),
        ('mx_d1', f"=MIN(DATE(选年,12,31),IF(ISNUMBER('{t}'!$J$3),INT('{t}'!$J$3),月末日))", DATE),
        ('mx_m0', '=MONTH(mx_d0)-1', INT),
        ('mx_cls', '=IF(mx_s=0,0,N(INDEX(yd_cls,mx_s)))', INT),
        ('mx_lb', '=IF(mx_cls>=4,年初日,0)', DATE),
        ('mx_lbym', '=IF(mx_cls>=4,c_y0,0)', INT),
        ('mx_auxv', '=IF(mx_aux>0,mx_aux,"<>-1")', None),
        ('mx_didv', '=IF(mx_did>0,mx_did,"<>-1")', None),
    ]
    hidden_names(ws, items, 'Y', 'Z', row0=2)


def build_mxd(ws, r):
    """明细底稿: keys of the voucher lines that match the 明细账 selection"""
    ws['A1'] = '明细底稿（隐藏）：每一张凭证的每一行分录，跟明细账选的科目（往来单位、合同）、日期对得上的，算一个排序键＝(日期－40000)×1E7＋来源行'
    head(ws, 7, 'A', '行', helper=True)
    for (s_, sl), col_ in MXC.items():
        head(ws, 7, col_, f'{s_}{sl}', helper=True)
    nmax = max(NROWS.values())
    srcs = {'zj': r.zj, 'ck': r.ck, 'kk': r.kk, 'dd': r.dd, 'gz': r.gz, 'sg': r.sg}
    for i in range(1, nmax + 1):
        row = D0 + i - 1
        helper(ws, row, 'A', i, INT)
        for s_, sl, v, subj, at, auxc, dk in MX_SLOTS:
            if i > NROWS[s_]:
                continue
            S = srcs[s_]
            ix = lambda k: f'INDEX({S(k)},{i})'
            if dk == 'd':
                d = ix('date_u')
            elif dk == 'post':
                d = ix('post_u')
            elif dk == 'am':
                d = f'DATE(INT({ix("aym")}/100),MOD({ix("aym")},100)+1,0)'
            else:
                d = f'DATE(INT({ix("ym")}/100),MOD({ix("ym")},100)+1,0)'
            if subj.startswith('#'):
                s_test = f'mx_s<>{S_[subj[1:]]}'
            elif subj == '@reb':
                s_test = 'mx_s<>退税科目'
            else:
                s_test = f'{ix(subj)}<>mx_s'
            if at is None:
                aux_test = 'mx_aux>0'
            elif at == 9:                              # 资金台帐 counter line: the peer account (内部转账) or the 往来单位
                aux_test = f'AND(mx_aux>0,{ix("a2")}<>mx_aux)'
            else:
                aux_test = f'AND(mx_aux>0,{ix(auxc)}<>mx_aux)'
            did = '0' if s_ == 'gz' else ix('did')
            key = f'({d}-40000)*10000000+{OFF[s_] + i * 10 + sl}'
            f = (f'=IF(OR(mx_s=0,mx_auxbad=1,mx_did<0),"",IF({s_test},"",IF(ABS({ix(v)})<0.005,"",IF({aux_test},"",'
                 f'IF(AND(mx_did>0,{did}<>mx_did),"",IF(OR({d}<mx_d0,{d}>mx_d1),"",{key}))))))')
            helper(ws, row, MXC[(s_, sl)], f, '0')
    # month-end revaluation lines: one per USD item per month, plus the 汇兑损益 line (item 0)
    for j in range(0, HX_LAST - HX_A0 + 2):
        row = D0 + j
        for m in range(1, 13):
            if j == 0:
                cond_s, v, aux_test = f'mx_s<>{S_["fx"]}', f'hxf_m{m}', 'mx_aux>0'
            else:
                hxr = HX_A0 + j - 1
                cond_s = f"'{HX}'!{HXc['s']}{hxr}<>mx_s"
                v = f"'{HX}'!{HXc['adj' + str(m)]}{hxr}"
                aux_test = f"AND(mx_aux>0,OR('{HX}'!{HXc['i']}{hxr}<>mx_aux,'{HX}'!{HXc['typ']}{hxr}<>IF(mx_at=1,1,2)))"
            d = f'DATE(选年,{m + 1},0)'
            key = f'({d}-40000)*10000000+{OFF["hx"] + j * 100 + m}'
            f = (f'=IF(OR(mx_s=0,mx_auxbad=1,mx_did<>0),"",IF({cond_s},"",IF(ABS({v})<0.005,"",IF({aux_test},"",'
                 f'IF(OR({d}<mx_d0,{d}>mx_d1),"",{key})))))')
            helper(ws, row, MXC[('hx', m)], f, '0')
    last_col = MXC[('hx', 12)]
    nm('mx_keys', f"'{MXD}'!$B${D0}:${last_col}${D0 + nmax - 1}")
    ROWS['mxd'] = dict(nmax=nmax)


def build_mx(ws, r):
    """明细账: opening balance, the lines in date order, running balance"""
    zj, ck, kk, dd, gz, sg = r.zj, r.ck, r.kk, r.dd, r.gz, r.sg
    ws.sheet_view.showGridLines = False
    title(ws, '明细账（选科目，可以再选往来单位或账户、出口合同号、起止日期；可以筛选）', 'J')
    note(ws, 'B3 选科目（下拉），D3 往来单位或账户（空着＝这个科目全部），F3 出口合同号（空着＝全部），H3、J3 起止日期（空＝首页选的年份 1 月 1 日到选的月末，'
             '只能在同一年里）。期初＝起始日期前一天的余额；下面按日期列每一笔分录（凭证号、摘要、对方信息），逐行算余额（借方为正）。最多列 '
             + str(N_MX) + ' 行；第 6 行有筛选。', 'J', height=48)
    widths(ws, {'A': 11, 'B': 26, 'C': 9, 'D': 16, 'E': 30, 'F': 12, 'G': 14, 'H': 14, 'I': 15, 'J': 6})
    for col_, lab in (('A', '科目'), ('C', '往来／账户'), ('E', '出口合同号'), ('G', '起始日期'), ('I', '截止日期')):
        plain(ws, 3, col_, lab).font = F_TOTAL
    inp(ws, 3, 'B', None)
    inp(ws, 3, 'D', None)
    inp(ws, 3, 'F', None)
    inp(ws, 3, 'H', None, DATE)
    inp(ws, 3, 'J', None, DATE)
    _sel_names(ws, r)
    ws.cell(4, 1, ('=IF(mx_s=0,"（B3 选一个科目）",INDEX(' + r.km('full') + ',mx_s)&IF(mx_aux>0,"　"&\'' + MXZ + '\'!$D$3,"")'
                   '&IF(mx_did>0,"　合同 "&\'' + MXZ + '\'!$F$3,"")&"　"&TEXT(mx_d0,"yyyy年m月d日")&" 至 "&TEXT(mx_d1,"yyyy年m月d日")'
                   '&IF(mx_auxbad=1,"　（往来单位／账户对不上）","")&IF(mx_did<0,"　（出口合同号对不上）",""))')).font = F_SECTION
    ws.merge_cells('A4:I4')
    heads(ws, 6, 'A', ['日期', '摘要', '凭证号', '往来单位／账户', '对方信息', '出口合同号', '借方', '贷方', '余额（借为正）'], height=30)
    # ---- opening balance (the day before mx_d0). 损益 subjects start the year at 0 (closed into 未分配利润); the others carry the
    # 开账 balance, every earlier voucher line and the revaluation to the last month end before mx_d0
    parts = []
    for s_, sl, v, subj, at, auxc, dk in MX_SLOTS:
        S = {'zj': zj, 'ck': ck, 'kk': kk, 'dd': dd, 'gz': gz, 'sg': sg}[s_]
        if dk in ('d', 'post'):
            dcol = S('date_u') if dk == 'd' else S('post_u')
            crit_ = f',{dcol},"<"&mx_d0,{dcol},">="&mx_lb'
        else:
            ymc = S('aym') if dk == 'am' else S('ym')
            crit_ = f',{ymc},"<"&(YEAR(mx_d0)*100+MONTH(mx_d0)),{ymc},">="&mx_lbym'
        if not subj.startswith('#') and subj != '@reb':
            crit_ += f',{S(subj)},mx_s'
        if at == 9:
            crit_ += f',{S("a2")},mx_auxv'
        elif at is not None:
            crit_ += f',{S(auxc)},mx_auxv'
        if s_ != 'gz':
            crit_ += f',{S("did")},mx_didv'
        term = f'SUMIFS({S(v)}{crit_})'
        if at is None:
            term = f'IF(mx_aux>0,0,{term})'
        if s_ == 'gz':
            term = f'IF(mx_did>0,0,{term})'
        if subj.startswith('#'):
            term = f'IF(mx_s<>{S_[subj[1:]]},0,{term})'
        elif subj == '@reb':
            term = f'IF(mx_s<>退税科目,0,{term})'
        parts.append(term)
    open_base = (f'IF(mx_aux=0,INDEX(yd_open,mx_s),IF(mx_at=1,IF(INDEX({r.acc("s")},mx_aux)=mx_s,INDEX({r.acc("open_c")},mx_aux),0),'
                 f'IF(mx_s={S_["ar"]},INDEX(wd_oarc,mx_aux),IF(mx_s={S_["ap"]},-INDEX(wd_oap,mx_aux),IF(mx_s={S_["adv"]},INDEX(wd_oadv,mx_aux),0)))'
                 f'+SUMIFS({r.qc("net")},{r.qc("s")},mx_s,{r.qc("aux")},mx_aux,{r.qc("ok")},1)))')
    cum_cols = f"'{HX}'!${HXc['cum0']}${HX_A0}:${HXc['cum12']}${HX_LAST}"
    hx_open = (f'SUMPRODUCT((hx_s=mx_s)*(((hx_i=mx_aux)*(hx_typ=IF(mx_at=1,1,2))+(mx_aux=0))>0)*INDEX({cum_cols},0,mx_m0+1))')
    fx_row = f"'{HX}'!${HXc['adj1']}${HX_LAST + 2}:${HXc['adj12']}${HX_LAST + 2}"
    fx_months = f"'{HX}'!${HXc['adj1']}$5:${HXc['adj12']}$5"
    fx_open = f'IF(AND(mx_s={S_["fx"]},mx_aux=0),SUMPRODUCT(({fx_months}<=mx_m0)*{fx_row}),0)'
    opening = (f'ROUND(IF(mx_did>0,0,IF(mx_cls>=4,{fx_open},{open_base}+{hx_open}))+{"+".join(parts)},2)')
    plain(ws, 7, 'B', '期初余额（起始日期前一天）').font = F_TOTAL
    plain(ws, 7, 'A', '=IF(mx_s=0,"",mx_d0)', DATE)
    plain(ws, 7, 'I', f'=IF(mx_s=0,"",{opening})', MONEY).font = F_TOTAL
    top = 8
    last = top + N_MX - 1
    hk = ['key', 'id', 'src', 'i', 'sl']
    HC_ = {k: CL(CI('L') + n) for n, k in enumerate(hk)}
    for k in hk:
        head(ws, 6, HC_[k], k, helper=True)
    srcs = {'zj': zj, 'ck': ck, 'kk': kk, 'dd': dd, 'gz': gz, 'sg': sg}
    for x in range(1, N_MX + 1):
        row = top + x - 1
        h = lambda k: f'${HC_[k]}{row}'
        helper(ws, row, HC_['key'], f'=IFERROR(SMALL(mx_keys,{x}),"")', '0')
        helper(ws, row, HC_['id'], f'=IF({h("key")}="","",MOD({h("key")},10000000))', INT)
        helper(ws, row, HC_['src'], f'=IF({h("id")}="",0,INT({h("id")}/1000000))', INT)
        helper(ws, row, HC_['i'], f'=IF({h("id")}="",0,IF({h("src")}=7,INT(MOD({h("id")},1000000)/100),INT(MOD({h("id")},1000000)/10)))', INT)
        helper(ws, row, HC_['sl'], f'=IF({h("id")}="",0,IF({h("src")}=7,MOD({h("id")},100),MOD({h("id")},10)))', INT)
        src_, i, sl = h('src'), h('i'), h('sl')
        ix = lambda sname, k: f'INDEX({srcs[sname](k)},{i})'
        # value of the line
        vals = []
        for sname in ('zj', 'ck', 'kk', 'dd', 'gz', 'sg'):
            cols = [x_[2] for x_ in MX_SLOTS if x_[0] == sname]
            vals.append(f'CHOOSE({sl},{",".join(ix(sname, v) for v in cols)})' if len(cols) > 1 else ix(sname, cols[0]))
        hxv = (f"IF({i}=0,INDEX('{HX}'!${HXc['adj1']}${HX_LAST + 2}:${HXc['adj12']}${HX_LAST + 2},1,{sl}),"
               f"INDEX('{HX}'!${HXc['adj1']}${HX_A0}:${HXc['adj12']}${HX_LAST},{i},{sl}))")
        val = f'IF({src_}=0,0,CHOOSE({src_},{",".join(vals)},{hxv}))'
        date = (f'IF({src_}=0,"",INT({h("key")}/10000000)+40000)')
        vno = (f'IF({src_}=0,"",CHOOSE({src_},IF({sl}>=5,"转-"&TEXT({ix("zj", "avn")},"000"),"记-"&TEXT({ix("zj", "vn")},"000")),'
               f'"转-"&TEXT(INDEX({ck("vn")},MAX(1,{ix("ck", "did")})),"000"),"转-"&TEXT({ix("kk", "vn")},"000"),'
               f'"转-"&TEXT({ix("dd", "vn")},"000"),"转-"&TEXT({ix("gz", "vn")},"000"),"转-"&TEXT({ix("sg", "vn")},"000"),"转-调汇"))')
        memo = (f'IF({src_}=0,"",CHOOSE({src_},IF({sl}>=5,IF({ix("zj", "acr")}=1,"预提：","预付转费用："),"")&{ix("zj", "memo")}&"",'
                f'"出口入账 "&INDEX({ck("cno")},MAX(1,{ix("ck", "did")}))&"",{ix("kk", "type")}&" "&{ix("kk", "note")}&"",'
                f'"代垫运费 "&{ix("dd", "note")}&"","计提工资",{ix("sg", "memo")}&"","月末调汇"))')
        pn = lambda idx_: f'IF({idx_}>0,INDEX({r.wl("name")},{idx_})&"","")'
        an = lambda idx_: f'IF({idx_}>0,INDEX({r.acc("name")},{idx_})&"","")'
        who = (f'IF({src_}=0,"",CHOOSE({src_},IF({sl}=1,{an(ix("zj", "acct_i"))},IF({ix("zj", "kind")}=1,{an(ix("zj", "peer_i"))},'
               f'{pn(ix("zj", "party_i"))})),IF({sl}=6,{pn(ix("ck", "sup_i"))},{pn(ix("ck", "cus_i"))}),'
               f'IF({sl}<=2,{pn(ix("kk", "cus_i"))},{pn(ix("kk", "sup_i"))}),{pn(ix("dd", "sup_i"))},"",{pn(ix("sg", "aux"))},'
               f'IF({i}=0,"",INDEX(hx_name,{i})&"")))')
        other = (f'IF({src_}=0,"",CHOOSE({src_},{ix("zj", "cat")}&" "&{ix("zj", "note")},{ix("ck", "e_dno")}&"",{ix("kk", "sup")}&"",'
                 f'{ix("dd", "cno")}&"",选年&"年"&MOD({ix("gz", "ym")},100)&"月","",""))')
        cno = (f'IF({src_}=0,"",CHOOSE({src_},{ix("zj", "cno")}&"",INDEX({ck("cno")},MAX(1,{ix("ck", "did")}))&"",{ix("kk", "cno")}&"",'
               f'{ix("dd", "cno")}&"","",{ix("sg", "cno")}&"",""))')
        helper(ws, row, 'K', f'={val}', MONEY)
        v_ = f'$K{row}'
        cells = {'A': (f'={date}', DATE), 'B': (f'={memo}', None), 'C': (f'={vno}', None), 'D': (f'={who}', None), 'E': (f'={other}', None),
                 'F': (f'={cno}', None), 'G': (f'=IF({src_}=0,"",IF({v_}>0,{v_},""))', MONEY),
                 'H': (f'=IF({src_}=0,"",IF({v_}<0,-{v_},""))', MONEY),
                 'I': (f'=IF({src_}=0,"",ROUND(I{row - 1}+{v_},2))', MONEY)}
        for col_, (fx_, fm_) in cells.items():
            plain(ws, row, col_, fx_, fm_).border = Border()
    ws.column_dimensions['K'].hidden = True
    for k in hk:
        ws.column_dimensions[HC_[k]].hidden = True
    ws.conditional_formatting.add(f'A{top}:I{last}', FormulaRule(formula=[f'$C{top}<>""'], border=BORDER))
    tot = last + 1
    total(ws, 5, 'F', '本期合计')
    total(ws, 5, 'G', f'=ROUND(SUM(G{top}:G{last}),2)', MONEY)
    total(ws, 5, 'H', f'=ROUND(SUM(H{top}:H{last}),2)', MONEY)
    total(ws, 5, 'I', f'=IF(mx_s=0,"",ROUND(N(I7)+G5-H5,2))', MONEY)
    plain(ws, 5, 'A', f'=IF(COUNT(mx_keys)>{N_MX},"超过 {N_MX} 行，只列了前 {N_MX} 行（把日期范围缩小）","期末余额＝期初＋借方－贷方")').font = F_WARN
    ws.merge_cells('A5:E5')
    ws.auto_filter.ref = f'A6:I{last}'
    ws.freeze_panes = 'A8'
    # 科目 dropdown: a local list of the 科目表 names (a validation list cannot point at the other book)
    helper(ws, 2, 'P', f"=COUNTIF('{YD}'!$C${D0}:$C${D0 + N_KMR - 1},\"?*\")", INT)
    nm('L_明细科目', f"OFFSET('{YD}'!$C${D0},0,0,MAX(1,'{MXZ}'!$P$2),1)")
    dvv = DataValidation(type='list', formula1='L_明细科目', allow_blank=True)
    dvv.showErrorMessage = False
    ws.add_data_validation(dvv)
    dvv.add('B3')
    ws.column_dimensions['P'].hidden = True
    ROWS['mx'] = dict(top=top, last=last)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

