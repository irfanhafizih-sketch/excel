"""Report book, hidden 底稿 sheets (part 2).
往来底稿: 每个往来单位：开账、年初、月初、月末的货款余额（正＝对方欠我们）、其他往来；本月、本年的应收增加、应付增加、收付款、票据、调整；账龄。
费用底稿: 费用登记一行对一行：本月、本年、开账以来摊到的金额（车辆设备分析、费用明细用）。
票据底稿: 承兑汇票台帐一行对一行：年初、月初、月末在不在手上，开出没兑付的，贴现托收没到账的；清单的排序键。
账户底稿: 每个资金账户的年初、月初、月末余额，本月、本年的收支和内部转账。
项目底稿: 每个项目本月、本年、开账以来的收入、成本（含内部服务）。
车辆底稿: 每台车辆设备本月、本年的收入、数量、按组的费用、折旧。
对账底稿: 往来对账单要列的行（11 个来源，按对账键一行接一行找）。
明细底稿: 项目明细要列的行（6 个来源）。"""
from rbaseyz import *
import ledgeryz as LA

N_DZ = 80 if SMALL else 400            # 往来对账单最多列几行
N_MX = 80 if SMALL else 300            # 项目明细最多列几行
N_LIST = 60 if SMALL else 300          # 报表里的清单最多几行


def guard(flag, body):
    return f'IF({flag},{body},0)'


# ===================================================================== 往来底稿
WS_SPEC = ([('j', '单位'), ('ok', '有效'), ('name', '名称'), ('type_i', '类型'), ('days', '账期'), ('h0', '开账货款'), ('o0', '开账其他往来'),
            ('fsr', '有收入登记'), ('fxs', '有销售'), ('fcg', '有采购'), ('ffy', '有费用登记'), ('fzj', '有收付款'), ('ftz', '有调整'), ('fpj', '有票据')]
           + [(f'{c}{p}', f'{c}{p}') for p in ('A', 'Y', 'M') for c in ('bill', 'buy', 'cash', 'pin', 'pout', 'adj')]
           + [('hs', '年初货款'), ('he', '月末货款'), ('hb', '月初货款'), ('os', '年初其他往来'), ('oe', '月末其他往来'), ('om', '本月其他往来'),
              ('oy', '本年其他往来'), ('s30', '30天'), ('s60', '60天'), ('s90', '90天'), ('s180', '180天'), ('sd', '账期内'),
              ('a1', '账龄30内'), ('a2', '31-60'), ('a3', '61-90'), ('a4', '91-180'), ('a5', '180以上'), ('due', '超过账期'),
              ('actc', '应收列'), ('kc', '应收累计'), ('acts', '应付列'), ('ks', '应付累计')])
WS = cols_of(WS_SPEC)


def build_wlg(ws, r):
    ws['A1'] = '往来底稿（隐藏）：每个往来单位：开账、年初、月初、月末的货款余额（正＝对方欠我们）、其他往来，A＝年初以前、Y＝本年、M＝本月的发生，账龄'
    for k, h in WS_SPEC:
        head(ws, 5, WS[k], h, helper=True)
    for j in range(1, N_DW + 1):
        rr = D0 + j - 1
        c = lambda k: f'{WS[k]}{rr}'
        ok = c('ok')
        f = {
            'j': j,
            'ok': f'=N(INDEX({r.dw("ok")},{j}))',
            'name': f'=IF({ok}=0,"",INDEX({r.dw("name")},{j})&"")',
            'type_i': f'=IF({ok}=0,0,N(INDEX({r.dw("type_i")},{j})))',
            'days': f'=IF({ok}=0,0,N(INDEX({r.dw("days_u")},{j})))',
            'h0': f'=IF({ok}=0,0,N(INDEX({r.dw("ar0")},{j}))-N(INDEX({r.dw("ap0")},{j})))',
            'o0': f'=IF({ok}=0,0,N(INDEX({r.dw("o0")},{j})))',
            'fsr': f'=IF({ok}=0,0,IF(COUNTIF({r.sr("p_i")},{j})>0,1,0))',
            'fxs': f'=IF({ok}=0,0,IF(COUNTIF({r.xs("p_i")},{j})+COUNTIF({r.xs("fp_i")},{j})>0,1,0))',
            'fcg': f'=IF({ok}=0,0,IF(COUNTIF({r.cg("p_i")},{j})+COUNTIF({r.cg("fp_u")},{j})>0,1,0))',
            'ffy': f'=IF({ok}=0,0,IF(COUNTIF({r.fy("p_i")},{j})>0,1,0))',
            'fzj': f'=IF({ok}=0,0,IF(COUNTIF({r.zj("hu")},{j})>0,1,0))',
            'ftz': f'=IF({ok}=0,0,IF(COUNTIF({r.tz("p_i")},{j})+COUNTIF({r.tz("q_i")},{j})>0,1,0))',
            'fpj': f'=IF({ok}=0,0,IF(COUNTIF({r.pj("f_i")},{j})+COUNTIF({r.pj("ho_i")},{j})>0,1,0))',
        }
        for p, (lo, hi) in (('A', ('1', '初序')), ('Y', ('年起序', '末序')), ('M', ('本月序', '本月序'))):
            mr = lambda rg: mrange(rg, lo, hi)
            f[f'bill{p}'] = '=' + (guard(c('fsr'), f'SUMIFS({r.sr("amt")},{r.sr("p_i")},{j},{r.sr("isin")},0,{mr(r.sr("mi"))})') + '+'
                                    + guard(c('fxs'), f'SUMIFS({r.xs("amt")},{r.xs("p_i")},{j},{mr(r.xs("mi"))})'))
            f[f'buy{p}'] = '=' + (guard(c('fxs'), f'SUMIFS({r.xs("fee")},{r.xs("fp_i")},{j},{mr(r.xs("mi"))})') + '+'
                                   + guard(c('fcg'), f'-SUMIFS({r.cg("hd")},{r.cg("p_i")},{j},{mr(r.cg("mi"))})'
                                                     f'+SUMIFS({r.cg("fee")},{r.cg("fp_u")},{j},{r.cg("fsk")},">0",{mr(r.cg("mi"))})') + '+'
                                   + guard(c('ffy'), f'SUMIFS({r.fy("tot")},{r.fy("p_i")},{j},{r.fy("ispre")},0,{mr(r.fy("mi"))})'))
            f[f'cash{p}'] = '=' + guard(c('fzj'), f'SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},"<=2",{mr(r.zj("mi"))})')
            f[f'pin{p}'] = '=' + guard(c('fpj'), f'-SUMIFS({r.pj("hg")},{r.pj("f_i")},{j},{r.pj("dir_i")},1,{mr(r.pj("mg"))})'
                                                 f'-SUMIFS({r.pj("ho")},{r.pj("ho_i")},{j},{r.pj("out_i")},4,{mr(r.pj("mo"))})')
            f[f'pout{p}'] = '=' + guard(c('fpj'), f'SUMIFS({r.pj("ho")},{r.pj("ho_i")},{j},{r.pj("out_i")},1,{mr(r.pj("mo"))})'
                                                  f'+SUMIFS({r.pj("hg")},{r.pj("f_i")},{j},{r.pj("dir_i")},2,{mr(r.pj("mg"))})')
            f[f'adj{p}'] = '=' + guard(c('ftz'), f'SUMIFS({r.tz("dh")},{r.tz("p_i")},{j},{mr(r.tz("mi"))})'
                                                 f'+SUMIFS({r.tz("dq")},{r.tz("q_i")},{j},{mr(r.tz("mi"))})')
        dlt = lambda p: f'({c("bill" + p)}-{c("buy" + p)}-{c("cash" + p)}-{c("pin" + p)}+{c("pout" + p)}+{c("adj" + p)})'
        f['hs'] = f'=IF({ok}=0,0,{c("h0")}+{dlt("A")})'
        f['he'] = f'=IF({ok}=0,0,{c("hs")}+{dlt("Y")})'
        f['hb'] = f'=IF({ok}=0,0,{c("he")}-{dlt("M")})'
        o_ = lambda lo, hi: guard(c('fzj'), f'SUMIFS({r.zj("net")},{r.zj("hu")},{j},{r.zj("eff")},{CT["往来款"]},{mrange(r.zj("mi"), lo, hi)})')
        f['os'] = f'=IF({ok}=0,0,{c("o0")}-{o_("1", "初序")})'
        f['oy'] = f'=IF({ok}=0,0,-{o_("年起序", "末序")})'
        f['om'] = f'=IF({ok}=0,0,-{o_("本月序", "本月序")})'
        f['oe'] = f'={c("os")}+{c("oy")}'
        cust = f'AND({ok}=1,OR({c("type_i")}=1,{c("type_i")}=3),{c("he")}>0.005)'
        for d, key in ((30, 's30'), (60, 's60'), (90, 's90'), (180, 's180'), (None, 'sd')):
            dd = f'{c("days")}' if d is None else str(d)
            win = lambda rg: f'{rg},">"&(月末-{dd}),{rg},"<="&月末'
            body = (guard(c('fsr'), f'SUMIFS({r.sr("amt")},{r.sr("p_i")},{j},{r.sr("isin")},0,{r.sr("ok")},1,{win(r.sr("date_u"))})') + '+'
                    + guard(c('fxs'), f'SUMIFS({r.xs("amt")},{r.xs("p_i")},{j},{r.xs("ok")},1,{win(r.xs("date_u"))})')
                    + f'+IF(开账日期-1>月末-{dd},MAX(0,{c("h0")}),0)')
            f[key] = f'=IF({cust},{body},0)'
        B = f'MAX(0,{c("he")})'
        mn = lambda k: f'MIN({B},MAX(0,{c(k)}))'
        f['a1'] = f'=IF({cust},{mn("s30")},0)'
        f['a2'] = f'=IF({cust},{mn("s60")}-{mn("s30")},0)'
        f['a3'] = f'=IF({cust},{mn("s90")}-{mn("s60")},0)'
        f['a4'] = f'=IF({cust},{mn("s180")}-{mn("s90")},0)'
        f['a5'] = f'=IF({cust},{B}-{mn("s180")},0)'
        f['due'] = f'=IF({cust},MAX(0,{B}-MAX(0,{c("sd")})),0)'
        any_ = lambda *ks: 'OR(' + ','.join(f'ABS({c(k)})>0.005' for k in ks) + ')'
        f['actc'] = f'=IF(AND({ok}=1,OR({c("type_i")}=1,{c("type_i")}=3),{any_("hs", "he", "billY", "cashY", "pinY", "adjY")}),1,0)'
        f['kc'] = f'={"0" if j == 1 else WS["kc"] + str(rr - 1)}+{c("actc")}'
        f['acts'] = f'=IF(AND({ok}=1,{c("type_i")}<>1,{any_("hs", "he", "buyY", "cashY", "poutY", "adjY")}),1,0)'
        f['ks'] = f'={"0" if j == 1 else WS["ks"] + str(rr - 1)}+{c("acts")}'
        for k, v in f.items():
            helper(ws, rr, WS[k], v, None if k == 'name' else INT if k in ('j', 'ok', 'type_i', 'days', 'actc', 'kc', 'acts', 'ks') or k.startswith('f')
                   else MONEY)
    for k, _ in WS_SPEC:
        nm(f'wlg_{k}', loc(ws.title, WS[k], D0, D0 + N_DW - 1))


# ===================================================================== 费用底稿（附在车辆底稿右边：费用登记一行对一行）
FD_SPEC = [('i', '行'), ('ok', '有效'), ('v', '车辆'), ('vg', '组'), ('cat', '类别'), ('bk', '版块'), ('s', '起'), ('e', '止'), ('mamt', '每月'),
           ('lamt', '最后一月'), ('recM', '本月摊'), ('recY', '本年摊')]


def overlap(s, e, mamt, lamt, a, b):
    """amount of a 费用登记 row (months s..e: mamt a month, lamt in month e) that falls in months a..b"""
    k = f'MAX(0,MIN({e},{b})-MAX({s},{a})+1)'
    return f'IF({k}=0,0,{k}*{mamt}+IF(AND({e}>={a},{e}<={b}),{lamt}-{mamt},0))'


# ===================================================================== 车辆底稿
CV_SPEC = ([('i', '车辆'), ('ok', '有效'), ('no', '编号'), ('name', '名称'), ('kind', '类型'), ('bk', '版块'), ('own', '归属'), ('drv', '司机'),
            ('fsr', '有收入'), ('fzj', '有资金台帐'), ('ffy', '有费用登记'), ('incM', '本月收入'), ('qtyM', '本月数量'), ('incY', '本年收入'),
            ('qtyY', '本年数量')]
           + [(f'g{g}M', f'本月{n_}') for g, n_ in enumerate(VG_NAMES, 1)] + [(f'g{g}Y', f'本年{n_}') for g, n_ in enumerate(VG_NAMES, 1)]
           + [('costM', '本月成本'), ('costY', '本年成本'), ('pfM', '本月利润'), ('pfY', '本年利润'), ('act', '列'), ('kk', '累计')])
CV = cols_of(CV_SPEC)
FDc = cols_of(FD_SPEC, start=len(CV_SPEC) + 2)


def build_cld(ws, r):
    ws['A1'] = ('车辆底稿（隐藏）：每台车辆设备：本月、本年的收入、数量、按组的费用（燃油、维修配件、路桥费、保险、人工、折旧、其他）；'
                '右边是费用底稿（费用登记一行对一行：本月、本年摊到的）')
    for k, h in CV_SPEC:
        head(ws, 5, CV[k], h, helper=True)
    for k, h in FD_SPEC:
        head(ws, 5, FDc[k], h, helper=True)
    # 费用底稿
    X = lambda k, row: r.cell(FY, FYc[k], row)
    last_m = lambda M: f'MIN({M},最后月序号)'
    for i in range(1, N_FY + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{FDc[k]}{rr}'
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'v': f'=IF({c("ok")}=0,0,MAX(0,N({X("v", er)})))',
            'vg': f'=IF({c("ok")}=0,0,N({X("vg", er)}))',
            'cat': f'=IF({c("ok")}=0,0,N({X("cat_i", er)}))',
            'bk': f'=IF({c("ok")}=0,0,N({X("bk_u", er)}))',
            's': f'=IF({c("ok")}=0,{FAR},N({X("s", er)}))',
            'e': f'=IF({c("ok")}=0,0,N({X("e", er)}))',
            'mamt': f'=IF({c("ok")}=0,0,N({X("mamt_u", er)}))',
            'lamt': f'=IF({c("ok")}=0,0,N({X("lamt", er)}))',
        }
        f['recM'] = f'=IF(OR({c("ok")}=0,本月序<1,本月序>最后月序号),0,{overlap(c("s"), c("e"), c("mamt"), c("lamt"), "本月序", "本月序")})'
        f['recY'] = f'=IF({c("ok")}=0,0,{overlap(c("s"), c("e"), c("mamt"), c("lamt"), "年起序", last_m("末序"))})'
        for k, v in f.items():
            helper(ws, rr, FDc[k], v, MONEY if k in ('mamt', 'lamt', 'recM', 'recY') else INT)
    for k, _ in FD_SPEC:
        nm(f'fyd_{k}', loc(ws.title, FDc[k], D0, D0 + N_FY - 1))
    # 车辆底稿
    Y = lambda k, row: r.cell(CLV, CLc[k], row)
    for i in range(1, N_CL + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{CV[k]}{rr}'
        ok = c('ok')
        f = {
            'i': i,
            'ok': f'=N({Y("ok", er)})',
            'no': f'=IF({ok}=0,"",{Y("no", er)}&"")',
            'name': f'=IF({ok}=0,"",{Y("name", er)}&"")',
            'kind': f'=IF({ok}=0,"",{Y("kind", er)}&"")',
            'bk': f'=IF({ok}=0,0,N({Y("bk_i", er)}))',
            'own': f'=IF({ok}=0,"",IF(TRIM({Y("own", er)}&"")="","自有",TRIM({Y("own", er)}&"")))',
            'drv': f'=IF({ok}=0,"",{Y("drv", er)}&"")',
            'fsr': f'=IF({ok}=0,0,IF(COUNTIF({r.sr("v")},{i})>0,1,0))',
            'fzj': f'=IF({ok}=0,0,IF(COUNTIF({r.zj("v")},{i})>0,1,0))',
            'ffy': f'=IF({ok}=0,0,IF(COUNTIF(fyd_v,{i})>0,1,0))',
            'incM': '=' + guard(c('fsr'), f'SUMIF({r.sr("vk")},{i}*100+本月序,{r.sr("amt")})'),
            'qtyM': '=' + guard(c('fsr'), f'SUMIF({r.sr("vk")},{i}*100+本月序,{r.sr("qty")})'),
            'incY': '=' + guard(c('fsr'), f'SUMIFS({r.sr("amt")},{krange(r.sr("vk"), i, "年起序", "末序")})'),
            'qtyY': '=' + guard(c('fsr'), f'SUMIFS({r.sr("qty")},{krange(r.sr("vk"), i, "年起序", "末序")})'),
        }
        dep = lambda p: f'INDEX(zcd_dep{p},{i})'
        for g in range(1, len(VG_NAMES) + 1):
            for p, zk, fk in (('M', f'{r.zj("vk")},{i}*100+本月序', 'recM'), ('Y', krange(r.zj('vk'), i, '年起序', '末序'), 'recY')):
                body = (guard(c('fzj'), f'SUMIFS({r.zj("amt")},{zk},{r.zj("vg")},{g})') + '+'
                        + guard(c('ffy'), f'SUMIFS(fyd_{fk},fyd_v,{i},fyd_vg,{g})'))
                if g == VG_NAMES.index('折旧') + 1:
                    body += f'+{dep(p.lower())}'
                f[f'g{g}{p}'] = f'=IF({ok}=0,0,{body})'
        f['costM'] = '=' + '+'.join(c(f'g{g}M') for g in range(1, len(VG_NAMES) + 1))
        f['costY'] = '=' + '+'.join(c(f'g{g}Y') for g in range(1, len(VG_NAMES) + 1))
        f['pfM'] = f'={c("incM")}-{c("costM")}'
        f['pfY'] = f'={c("incY")}-{c("costY")}'
        f['act'] = (f'=IF(AND({ok}=1,OR(ISNUMBER(MATCH({c("kind")},{{"货车","挂车","装载机","挖掘机","其他机械"}},0)),ABS({c("incY")})>0.005,'
                    f'ABS({c("costY")})>0.005)),1,0)')
        f['kk'] = f'={"0" if i == 1 else CV["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, CV[k], v, None if k in ('no', 'name', 'kind', 'own', 'drv') else
                   INT if k in ('i', 'ok', 'bk', 'act', 'kk') or k.startswith('f') else MONEY)
    for k, _ in CV_SPEC:
        nm(f'cld_{k}', loc(ws.title, CV[k], D0, D0 + N_CL - 1))


# ===================================================================== 票据底稿
PB_SPEC = [('i', '行'), ('ok', '有效'), ('dir', '方向'), ('amt', '票面'), ('due', '到期日'), ('mg', '收到月'), ('mo', '去向月'), ('out', '去向'),
           ('tr', '在途'),
           ('h0', '开账在手'), ('hs', '年初在手'), ('hb', '月初在手'), ('he', '月末在手'), ('pd0', '开账已兑付'), ('pds', '年初已兑付'),
           ('pdb', '月初已兑付'), ('pde', '月末已兑付'), ('cs0', '到账（年初）'), ('cse', '到账（月末）'),
           ('iss', '年初未兑付'), ('isb', '月初未兑付'), ('ise', '月末未兑付'), ('trs', '年初在途'), ('trb', '月初在途'), ('tre', '月末在途'),
           ('hk', '在手键'), ('ik', '未兑付键'), ('tk', '在途键')]
PB = cols_of(PB_SPEC)


def build_pjd(ws, r):
    ws['A1'] = '票据底稿（隐藏）：【承兑汇票台帐】一行对一行：开账、年初、月初、月末在不在手上，开出没兑付的，贴现托收没到账的；清单的排序键（到期日）'
    for k, h in PB_SPEC:
        head(ws, 5, PB[k], h, helper=True)
    X = lambda k, row: r.cell(PJ, PJc[k], row)
    for i in range(1, N_PJ + 1):
        rr = D0 + i - 1
        er = R0 + i - 1
        c = lambda k: f'{PB[k]}{rr}'
        ok = c('ok')
        hand = lambda M: f'IF(AND({ok}=1,{c("dir")}=1,{c("mg")}<={M},{c("mo")}>{M}),{c("amt")},0)'
        paid = lambda M: f'IF(AND({ok}=1,{c("dir")}=2),-SUMIFS({r.zj("net")},{r.zj("bl_i")},{i},{r.zj("eff")},{CT["票据兑付"]},{upto(r.zj("mi"), M)}),0)'
        cash = lambda M: f'IF(AND({ok}=1,{c("tr")}<>0),SUMIFS({r.zj("net")},{r.zj("bl_i")},{i},{r.zj("eff")},{CT["票据兑现"]},{upto(r.zj("mi"), M)}),0)'
        iss = lambda M, pdk: f'IF(AND({ok}=1,{c("dir")}=2,{c("mg")}<={M}),{c("amt")}-{c(pdk)},0)'
        trn = lambda M, csk: f'IF(AND({ok}=1,{c("tr")}<>0,{c("mo")}<={M}),{c("tr")}-{csk},0)'
        f = {
            'i': i,
            'ok': f'=N({X("ok", er)})',
            'dir': f'=IF({ok}=0,0,N({X("dir_i", er)}))',
            'amt': f'=IF({ok}=0,0,N({X("amt", er)}))',
            'due': f'=IF({ok}=0,0,INT(N({X("due", er)})))',
            'mg': f'=IF({ok}=0,-1,N({X("mg", er)}))',
            'mo': f'=IF({ok}=0,{FAR},N({X("mo", er)}))',
            'out': f'=IF({ok}=0,0,N({X("out_i", er)}))',
            'tr': f'=IF({ok}=0,0,N({X("tr", er)}))',
            'h0': '=' + hand('0'), 'hs': '=' + hand('初序'), 'hb': '=' + hand('月初序'), 'he': '=' + hand('末序'),
            'pd0': '=0', 'pds': '=' + paid('初序'), 'pdb': '=' + paid('月初序'), 'pde': '=' + paid('末序'),
            'cs0': '=' + cash('初序'), 'cse': '=' + cash('末序'),
        }
        f['iss'] = '=' + iss('初序', 'pds')
        f['isb'] = '=' + iss('月初序', 'pdb')
        f['ise'] = '=' + iss('末序', 'pde')
        f['trs'] = '=' + trn('初序', c('cs0'))
        f['trb'] = '=' + trn('月初序', cash('月初序'))
        f['tre'] = '=' + trn('末序', c('cse'))
        dk = f'N({X("dk", er)})'
        f['hk'] = f'=IF({c("he")}>0,{dk},0)'
        f['ik'] = f'=IF(ABS({c("ise")})>0.005,{dk},0)'
        f['tk'] = f'=IF(ABS({c("tre")})>0.005,{dk},0)'
        for k, v in f.items():
            helper(ws, rr, PB[k], v, INT if k in ('i', 'ok', 'dir', 'mg', 'mo', 'out') else DATE if k == 'due' else '0' if k in ('hk', 'ik', 'tk')
                   else MONEY)
    for k, _ in PB_SPEC:
        nm(f'pjd_{k}', loc(ws.title, PB[k], D0, D0 + N_PJ - 1))


# ===================================================================== 账户底稿
ZH_SPEC = [('a', '账户'), ('ok', '有效'), ('name', '名称'), ('type_i', '类型'), ('open', '期初'), ('bs', '年初余额'), ('bb', '月初余额'),
           ('be', '月末余额'), ('inm', '本月收入'), ('outm', '本月支出'), ('tim', '本月转入'), ('tom', '本月转出'),
           ('iny', '本年收入'), ('outy', '本年支出'), ('tiy', '本年转入'), ('toy', '本年转出'), ('act', '列'), ('kk', '累计')]
ZH = cols_of(ZH_SPEC)


def build_zhd(ws, r):
    ws['A1'] = '账户底稿（隐藏）：每个资金账户：年初、月初、月末余额，本月、本年的收支和内部转账'
    for k, h in ZH_SPEC:
        head(ws, 5, ZH[k], h, helper=True)
    T = CT['内部转账']
    for a in range(1, N_ACC + 1):
        rr = D0 + a - 1
        c = lambda k: f'{ZH[k]}{rr}'
        ok = c('ok')
        bal = lambda M: (f'IF({ok}=0,0,{c("open")}+SUMIFS({r.zj("net")},{r.zj("acc_i")},{a},{upto(r.zj("mi"), M)})'
                         f'-SUMIFS({r.zj("net")},{r.zj("peer_i")},{a},{r.zj("eff")},{T},{upto(r.zj("mi"), M)}))')
        f = {
            'a': a,
            'ok': f'=IF(AND(TRIM(INDEX({r.acc("name")},{a})&"")<>"",N(INDEX({r.acc("first")},{a}))=1),1,0)',
            'name': f'=IF({ok}=0,"",INDEX({r.acc("name")},{a})&"")',
            'type_i': f'=IF({ok}=0,0,N(INDEX({r.acc("type_i")},{a})))',
            'open': f'=IF({ok}=0,0,N(INDEX({r.acc("open")},{a})))',
            'bs': '=' + bal('初序'), 'bb': '=' + bal('月初序'), 'be': '=' + bal('末序'),
        }
        for t, crit in (('m', lambda rg: f'{rg},本月序'), ('y', lambda rg: mrange(rg, '年起序', '末序'))):
            G = lambda body: f'=IF({ok}=0,0,{body})'
            z = lambda cond: f'SUMIFS({r.zj("net")},{cond},{crit(r.zj("mi"))})'
            f[f'in{t}'] = G(z(f'{r.zj("acc_i")},{a},{r.zj("net")},">0",{r.zj("eff")},"<>{T}"'))
            f[f'out{t}'] = G('-' + z(f'{r.zj("acc_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},"<>{T}"'))
            f[f'ti{t}'] = G(z(f'{r.zj("acc_i")},{a},{r.zj("net")},">0",{r.zj("eff")},{T}') + '-'
                            + z(f'{r.zj("peer_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},{T}'))
            f[f'to{t}'] = G('-' + z(f'{r.zj("acc_i")},{a},{r.zj("net")},"<0",{r.zj("eff")},{T}') + '+'
                            + z(f'{r.zj("peer_i")},{a},{r.zj("net")},">0",{r.zj("eff")},{T}'))
        f['act'] = f'={ok}'
        f['kk'] = f'={"0" if a == 1 else ZH["kk"] + str(rr - 1)}+{c("act")}'
        for k, v in f.items():
            helper(ws, rr, ZH[k], v, None if k == 'name' else INT if k in ('a', 'ok', 'type_i', 'act', 'kk') else MONEY)
    for k, _ in ZH_SPEC:
        nm(f'zhd_{k}', loc(ws.title, ZH[k], D0, D0 + N_ACC - 1))


# ===================================================================== 项目底稿
XS_SPEC = ([('x', '项目'), ('ok', '有效'), ('name', '名称'), ('bk', '版块'), ('cust', '客户'), ('state', '状态'), ('cont', '合同金额'),
            ('start', '开始'), ('end', '结束')]
           + [(f'{k}{p}', f'{k}{p}') for p in ('M', 'Y', 'C') for k in ('rev', 'rin', 'cost', 'cin', 'gp')]
           + [('sk', '排序键')])
XSP = cols_of(XS_SPEC)


def build_xmd(ws, r):
    ws['A1'] = '项目底稿（隐藏）：每个项目 M＝本月、Y＝本年、C＝开账以来的收入（rin 其中内部服务）、成本（cin 其中内部服务）、毛利'
    for k, h in XS_SPEC:
        head(ws, 5, XSP[k], h, helper=True)
    Y = lambda k, row: r.cell(XM, XMc[k], row)
    for x in range(1, N_XM + 1):
        rr = D0 + x - 1
        er = R0 + x - 1
        c = lambda k: f'{XSP[k]}{rr}'
        ok = c('ok')
        f = {
            'x': x,
            'ok': f'=N({Y("ok", er)})',
            'name': f'=IF({ok}=0,"",{Y("name", er)}&"")',
            'bk': f'=IF({ok}=0,0,N({Y("bk_i", er)}))',
            'cust': f'=IF({ok}=0,"",{Y("cust", er)}&"")',
            'state': f'=IF({ok}=0,"",IF(TRIM({Y("state", er)}&"")="","进行中",TRIM({Y("state", er)}&"")))',
            'cont': f'=IF({ok}=0,0,N({Y("cont", er)}))',
            'start': f'=IF({ok}=0,0,N({Y("start", er)}))',
            'end': f'=IF({ok}=0,0,N({Y("end", er)}))',
        }
        for p, (lo, hi) in (('M', ('本月序', '本月序')), ('Y', ('年起序', '末序')), ('C', ('1', '末序'))):
            kr = lambda rg: krange(rg, x, lo, hi)
            f[f'rev{p}'] = (f'=IF({ok}=0,0,SUMIFS({r.sr("amt")},{kr(r.sr("xk"))})+SUMIFS({r.xs("amt")},{kr(r.xs("xk"))})'
                            f'+SUMIFS({r.tz("kamt")},{kr(r.tz("xk"))},{r.tz("typ")},1))')
            f[f'rin{p}'] = f'=IF({ok}=0,0,SUMIFS({r.sr("amt")},{kr(r.sr("xk"))},{r.sr("isin")},1))'
            f[f'cost{p}'] = (f'=IF({ok}=0,0,SUMIFS(xsd_cost,{kr("xsd_xk")})+SUMIFS({r.xs("fee")},{kr(r.xs("xk"))})'
                             f'+SUMIFS({r.zj("amt")},{kr(r.zj("xk"))})+SUMIFS({r.fy("tot")},{kr(r.fy("xk"))})'
                             f'+SUMIFS({r.tz("kamt")},{kr(r.tz("xk"))},{r.tz("typ")},2)+SUMIFS({r.sr("amt")},{kr(r.sr("ixk"))}))')
            f[f'cin{p}'] = f'=IF({ok}=0,0,SUMIFS({r.sr("amt")},{kr(r.sr("ixk"))}))'
            f[f'gp{p}'] = f'={c("rev" + p)}-{c("cost" + p)}'
        f['sk'] = f'=IF({ok}=1,{c("bk")}*1000+{x},0)'
        for k, v in f.items():
            helper(ws, rr, XSP[k], v, None if k in ('name', 'cust', 'state') else DATE if k in ('start', 'end') else
                   INT if k in ('x', 'ok', 'bk', 'sk') else MONEY)
    for k, _ in XS_SPEC:
        nm(f'xmd_{k}', loc(ws.title, XSP[k], D0, D0 + N_XM - 1))


# ===================================================================== 对账底稿
SRCS = [('sr', 'sk', 'p_i'), ('xs', 'sk', 'p_i'), ('xs', 'fsk', 'fp_i'), ('cg', 'sk', 'p_i'), ('cg', 'fsk', 'fp_u'), ('fy', 'sk', 'p_i'),
        ('tz', 'sk', 'p_i'), ('tz', 'qsk', 'q_i'), ('pj', 'gsk', 'f_i'), ('pj', 'osk', 'ho_i'), ('zj', 'sk', 'hu')]
SRC_OFF = ['sr', 'xs', 'xsf', 'cg', 'cgf', 'fy', 'tz', 'tzq', 'pjg', 'pjo', 'zj']
BIG = '9E+15'
DK_SPEC = [('k', '第几行')] + [(f's{n}', f'来源{n}') for n in range(1, len(SRCS) + 1)] + [('key', '对账键'), ('src', '来源'), ('row', '行')]
DK = cols_of(DK_SPEC)


def src_of(off):
    """来源序 1..11 from the offset part of a 对账键 (MOD(key,100000))"""
    out = str(len(SRC_OFF))
    for n in range(len(SRC_OFF) - 1, 0, -1):
        out = f'IF({off}<={SK_OFF[SRC_OFF[n]]},{n},{out})'
    return out


def build_dzd(ws, r):
    ws['A1'] = f'对账底稿（隐藏）：往来对账单要列的行：每一行找下一个对账键（日期×100000＋来源偏移＋行号；11 个来源），最多 {N_DZ} 行'
    for k, h in DK_SPEC:
        head(ws, 5, DK[k], h, helper=True)
    # 每个来源有没有这个单位（没有的不找）
    helper(ws, 2, 'A', '有没有')
    for n, (t, skc, uc) in enumerate(SRCS, 1):
        col_ = CL(1 + n)
        rng_ = getattr(r, t)
        helper(ws, 2, col_, f'=IF(对_单位序=0,0,IF(COUNTIF({rng_(uc)},对_单位序)>0,1,0))', INT)
        nm(f'dz_f{n}', f"'{ws.title}'!${col_}$2")
    for k in range(1, N_DZ + 1):
        rr = D0 + k - 1
        c = lambda x: f'{DK[x]}{rr}'
        prev = '0' if k == 1 else f'{DK["key"]}{rr - 1}'
        stop = 'FALSE' if k == 1 else f'{prev}=0'
        f = {'k': k}
        for n, (t, skc, uc) in enumerate(SRCS, 1):
            rng_ = getattr(r, t)
            sk = rng_(skc)
            f[f's{n}'] = (f'=IF(OR(dz_f{n}=0,{stop}),0,_xlfn.MINIFS({sk},{sk},">"&MAX({prev},对_起*100000),{sk},"<"&(对_止+1)*100000,'
                          f'{rng_(uc)},对_单位序))')
        mn = 'MIN(' + ','.join(f'IF({c(f"s{n}")}>0,{c(f"s{n}")},{BIG})' for n in range(1, len(SRCS) + 1)) + ')'
        f['key'] = f'=IF({mn}={BIG},0,{mn})'
        off = f'MOD({c("key")},100000)'
        f['src'] = f'=IF({c("key")}=0,0,{src_of(off)})'
        f['row'] = (f'=IF({c("key")}=0,0,{off}-CHOOSE({c("src")},' + ','.join(str(SK_OFF[o]) for o in SRC_OFF) + '))')
        for x, v in f.items():
            helper(ws, rr, DK[x], v, INT if x in ('k', 'src', 'row') else '0')
    for x, _ in DK_SPEC:
        nm(f'dzd_{x}', loc(ws.title, DK[x], D0, D0 + N_DZ - 1))


# ===================================================================== 明细底稿
MSRCS = [('sr', 'x', None), ('sr', 'ix', None), ('xs', 'x', None), ('zj', 'x', 'xk'), ('fy', 'x', 'xk'), ('tz', 'x', 'xk')]
MK_SPEC = [('k', '第几行')] + [(f's{n}', f'来源{n}') for n in range(1, len(MSRCS) + 1)] + [('key', '明细键'), ('src', '来源'), ('row', '行')]
MK = cols_of(MK_SPEC)


def build_mxd(ws, r):
    ws['A1'] = f'明细底稿（隐藏）：项目明细要列的行（收入登记、内部服务、销售出库、资金台帐、费用登记、往来调整），按明细键一行接一行找，最多 {N_MX} 行'
    for k, h in MK_SPEC:
        head(ws, 5, MK[k], h, helper=True)
    helper(ws, 2, 'A', '有没有')
    for n, (t, xc, need) in enumerate(MSRCS, 1):
        col_ = CL(1 + n)
        rng_ = getattr(r, t)
        helper(ws, 2, col_, f'=IF(明_项目序=0,0,IF(COUNTIF({rng_(xc)},明_项目序)>0,1,0))', INT)
        nm(f'mx_f{n}', f"'{ws.title}'!${col_}$2")
    for k in range(1, N_MX + 1):
        rr = D0 + k - 1
        c = lambda x: f'{MK[x]}{rr}'
        prev = '0' if k == 1 else f'{MK["key"]}{rr - 1}'
        stop = 'FALSE' if k == 1 else f'{prev}=0'
        f = {'k': k}
        for n, (t, xc, need) in enumerate(MSRCS, 1):
            rng_ = getattr(r, t)
            dk = rng_('dk')
            extra = f',{rng_(need)},">0"' if need else ''
            f[f's{n}'] = (f'=IF(OR(mx_f{n}=0,{stop}),0,_xlfn.MINIFS({dk},{dk},">"&MAX({prev},明_起*100000),{dk},"<"&(明_止+1)*100000,'
                          f'{rng_(xc)},明_项目序{extra}))')
        mn = 'MIN(' + ','.join(f'IF({c(f"s{n}")}>0,{c(f"s{n}")},{BIG})' for n in range(1, len(MSRCS) + 1)) + ')'
        f['key'] = f'=IF({mn}={BIG},0,{mn})'
        f['src'] = ('=IF(' + c('key') + '=0,0,' + ''.join(f'IF({c("key")}={c(f"s{n}")},{n},' for n in range(1, len(MSRCS)))
                    + str(len(MSRCS)) + ')' * len(MSRCS))
        off = f'MOD({c("key")},100000)'
        offs = {1: SK_OFF['sr'], 2: SK_OFF['sr'], 3: SK_OFF['xs'], 4: SK_OFF['zj'], 5: SK_OFF['fy'], 6: SK_OFF['tz']}
        f['row'] = f'=IF({c("key")}=0,0,{off}-CHOOSE({c("src")},' + ','.join(str(offs[n]) for n in range(1, 7)) + '))'
        for x, v in f.items():
            helper(ws, rr, MK[x], v, INT if x in ('k', 'src', 'row') else '0')
    for x, _ in MK_SPEC:
        nm(f'mxd_{x}', loc(ws.title, MK[x], D0, D0 + N_MX - 1))
