"""Hidden 底稿 sheets of the report book:
车次底稿 (TD): one row per 运费明细 row — local copies of the keys, the wage each trip carries (按趟 = the trip's own wage plus its
the 工资子表 or 保底+超趟 wage of its salary month ÷ his trips in it; 按趟 = the trip's own wage) and the 运费结算单 key;
对账底稿 (JD): 司机费用 未付 rows and 资金台帐 付欠款 rows of the supplier on 应付对账单;
列表 (LB): per company / customer / vehicle / driver / account the numbers the listing reports show, with a running count."""
from rbasewl import *
from layoutwl import _letters

TDc = dict(zip(['ym', 'co', 'pl', 'dr', 'cu', 'du', 'key', 'has', 'gm', 'wage', 'hs', 'sk', 'miss'], _letters(13)))
JDc = {'k': 'A'}
N_TD = N_YS


def _ex(r, sheet, cmap, k, er):
    """absolute single-cell reference into the entry book (relative ones would become shared formulas, and LibreOffice does not
    resolve an external reference inside a shared formula)"""
    return f"{r.X(sheet)}${cmap[k]}${er}"


def build_td(ws, r):
    C = TDc
    ws['A1'] = '车次底稿（自动，别改）：一行对【运费明细】一行'
    hdr = {'ym': '年月', 'co': '公司序', 'pl': '车辆序', 'dr': '驾驶员序', 'cu': '客户序', 'du': '日期', 'key': '排序键',
           'has': '有运费', 'gm': '工资计算行', 'wage': '这一趟工资', 'hs': '核算工资', 'sk': '结算单键', 'miss': '结算单没运费的'}
    for k, h in hdr.items():
        head(ws, D0 - 1, C[k], h, helper=True)
    gmode, gs_ = r.gj('mode'), r.gj('share')
    for t in range(N_TD):
        x = D0 + t
        er = R0 + t
        e = lambda k: _ex(r, YS, YSc, k, er)
        c = lambda k: f'{C[k]}{x}'
        filt = (f'OR(结算客户=0,{c("cu")}=结算客户),{c("co")}>=结算公司lo,{c("co")}<=结算公司hi,OR(结算车=0,{c("pl")}=结算车),'
                f'{c("du")}>=结算起,{c("du")}<=结算止')
        f = {
            'ym': f'=N({e("ym")})', 'co': f'=N({e("co_i")})', 'pl': f'=N({e("plate_i")})', 'dr': f'=N({e("drv_i")})',
            'cu': f'=N({e("cus_i")})', 'du': f'=N({e("du")})', 'key': f'=N({e("key")})',
            'has': f'=IF(ISNUMBER({e("amt")}),1,0)', 'gm': f'=N({e("gm")})', 'wage': f'=N({e("wage")})',
            'hs': (f'=IF({c("ym")}=0,0,IF(OR({c("dr")}=0,{c("gm")}=0),{c("wage")},IF(INDEX({gmode},{c("gm")})=3,{c("wage")},'
                   f'INDEX({gs_},{c("gm")}))))'),
            'sk': f'=IF(AND({c("ym")}>0,{c("has")}=1,{filt}),{c("key")},"")',
            'miss': f'=IF(AND({c("ym")}>0,{c("has")}=0,{filt}),1,0)',
        }
        for k, v in f.items():
            ws[c(k)] = v
    for k in C:
        nm(f'td_{k}', loc(TD, C[k], D0, D0 + N_TD - 1))


def build_jd(ws, r):
    ws['A1'] = '对账底稿（自动，别改）：前面一段对【司机费用】一行，后面一段对【资金台帐】一行；有键的是应付对账单要列的'
    head(ws, D0 - 1, 'A', '排序键', helper=True)
    for t in range(N_FY):
        er = R0 + t
        e = lambda k: _ex(r, FY, FYc, k, er)
        ws[f'A{D0 + t}'] = (f'=IF(AND(N({e("ym")})>0,N({e("payee_i")})=应付单位,应付单位>0,N({e("unpaid")})<>0,'
                            f'N({e("du")})>=应付起,N({e("du")})<=应付止),N({e("du")})*100000+{er},"")')
    for t in range(N_ZJ):
        er = R0 + t
        e = lambda k: _ex(r, ZJ, ZJc, k, er)
        ws[f'A{D0 + N_FY + t}'] = (f'=IF(AND(N({e("ym")})>0,N({e("sup_i")})=应付单位,应付单位>0,N({e("typ")})={T_PAY},'
                                   f'N({e("du")})>=应付起,N({e("du")})<=应付止),N({e("du")})*100000+50000+{er},"")')
    nm('jd_k', loc(JD, 'A', D0, D0 + N_FY + N_ZJ - 1))


# ===================================================================================== 列表
_lbcol = [1]
LBX = {}
# the 工资计算 columns the driver listings show (selected salary month) and the 13 rows per driver of 司机工资年度汇总
DK = ('label', 'mode', 's_adv', 's_fee', 's_left', 's_sadv', 's_n', 's_tripw', 's_bonus', 's_ded', 's_base', 's_due', 'tax', 's_netw',
      'note', 'wage', 'b0', 'b1')
GN_KEYS = ('s_adv', 's_fee', 's_left', 's_sadv', 's_n', 's_tripw', 's_bonus', 's_ded', 's_base', 's_due', 'tax', 's_netw', 'b1')


def lbc(key):
    """allocate the next 列表 column for key"""
    if key not in LBX:
        LBX[key] = _letters(1, _lbcol[0])[0]
        _lbcol[0] += 1
    return LBX[key]


def _cum(ws, key, flag, n):
    c, f = lbc(key), LBX[flag]
    for i in range(1, n + 1):
        x = D0 + i - 1
        ws[f'{c}{x}'] = f'={f}{x}' if i == 1 else f'={c}{x - 1}+{f}{x}'


def _name(ws, key, n, label):
    head(ws, D0 - 1, lbc(key), label, helper=True)
    nm(f'lb_{key}', loc(LB, LBX[key], D0, D0 + n - 1))


def build_lb(ws, r):
    LBX.clear()
    _lbcol[0] = 1
    ws['A1'] = '列表（自动，别改）：公司、往来单位、车辆、驾驶员、账户每个一行，报表要列的数和累计个数'
    sel = '选月键'
    ys, fy, zj, gj = r.ys, r.fy, r.zj, r.gj
    # ---- companies (dropdowns, titles)
    for i in range(1, N_GS + 1):
        x = D0 + i - 1
        ws[f'{lbc("co")}{x}'] = f'=INDEX({r.gs("name")},{i})&""'
        ws[f'{lbc("cofull")}{x}'] = f'=IF(INDEX({r.gs("full")},{i})&""="",INDEX({r.gs("name")},{i})&"",INDEX({r.gs("full")},{i})&"")'
    _name(ws, 'co', N_GS, '公司')
    _name(ws, 'cofull', N_GS, '公司全称')
    head(ws, D0 - 2, LBX['co'], '公司个数', helper=True)
    # ---- parties: names, customer / supplier dropdown lists, 运费结算表 numbers
    cy = f'{co(ys("co_i"))}'
    cz = f'{co(zj("co_i"))}'
    for i in range(1, N_DW + 1):
        x = D0 + i - 1
        g = lambda k: f'{LBX[k]}{x}'
        ws[f'{lbc("pn")}{x}'] = f'=INDEX({r.dw("name")},{i})&""'
        ws[f'{lbc("pt")}{x}'] = f'=INDEX({r.dw("type")},{i})&""'
        ws[f'{lbc("cf")}{x}'] = f'=IF(AND({g("pn")}<>"",{g("pt")}="客户"),1,0)'
        ws[f'{lbc("sf")}{x}'] = f'=IF(AND({g("pn")}<>"",{g("pt")}<>"客户"),1,0)'
        nz = f'IF({g("pn")}="",0,'
        ys_c = f'{ys("cus_i")},{i}'
        zjc = lambda t: f'{zj("cus_i")},{i},{zj("typ")},{t}'
        f = {
            'm0': (f'={nz}IF(公司选=0,N(INDEX({r.dw("ar0")},{i})),0)+SUMIFS({ys("amt")},{ys_c},{ys("ym")},">0",{ys("ym")},"<"&{sel},{cy})'
                   f'-SUMIFS({zj("net")},{zjc(T_RCV)},{zj("ym")},">0",{zj("ym")},"<"&{sel},{cz}))'),
            'n': f'={nz}COUNTIFS({ys_c},{ys("ym")},{sel},{cy}))',
            'qty': f'={nz}SUMIFS({ys("qty")},{ys_c},{ys("ym")},{sel},{cy}))',
            'amt': f'={nz}SUMIFS({ys("amt")},{ys_c},{ys("ym")},{sel},{cy}))',
            'rcv': f'={nz}SUMIFS({zj("net")},{zjc(T_RCV)},{zj("ym")},{sel},{cz}))',
            'yamt': f'={nz}SUMIFS({ys("amt")},{ys_c},{ys("ym")},">="&年初键,{ys("ym")},"<="&{sel},{cy}))',
            'yrcv': f'={nz}SUMIFS({zj("net")},{zjc(T_RCV)},{zj("ym")},">="&年初键,{zj("ym")},"<="&{sel},{cz}))',
            'rb': f'={nz}SUMIFS({ys("rb")},{ys_c},{ys("ym")},{sel},{cy}))',
            'rbpaid': f'={nz}-SUMIFS({zj("net")},{zjc(T_RB)},{zj("ym")},{sel},{cz}))',
            'rbo': (f'={nz}IF(公司选=0,N(INDEX({r.dw("rb0")},{i})),0)+SUMIFS({ys("rb")},{ys_c},{ys("ym")},">0",{ys("ym")},"<="&{sel},{cy})'
                    f'+SUMIFS({zj("net")},{zjc(T_RB)},{zj("ym")},">0",{zj("ym")},"<="&{sel},{cz}))'),
        }
        for k, v in f.items():
            ws[f'{lbc(k)}{x}'] = v
        ws[f'{lbc("m1")}{x}'] = f'={g("m0")}+{g("amt")}-{g("rcv")}'
        ws[f'{lbc("jf")}{x}'] = (f'=IF({g("pn")}="",0,IF(OR({g("n")}>0,ABS({g("m0")})+ABS({g("amt")})+ABS({g("rcv")})+ABS({g("yamt")})'
                                 f'+ABS({g("yrcv")})+ABS({g("rb")})+ABS({g("rbpaid")})+ABS({g("rbo")})>0.005),1,0))')
    for k in ('cf', 'sf', 'jf'):
        _cum(ws, k + 'c', k, N_DW)
    for i in range(1, N_DW + 1):
        x = D0 + i - 1
        ws[f'{lbc("clist")}{x}'] = f'=IFERROR(INDEX({LBX["pn"]}${D0}:{LBX["pn"]}${D0 + N_DW - 1},MATCH({i},{LBX["cfc"]}${D0}:{LBX["cfc"]}${D0 + N_DW - 1},0)),"")'
        ws[f'{lbc("slist")}{x}'] = f'=IFERROR(INDEX({LBX["pn"]}${D0}:{LBX["pn"]}${D0 + N_DW - 1},MATCH({i},{LBX["sfc"]}${D0}:{LBX["sfc"]}${D0 + N_DW - 1},0)),"")'
    for k, lab in [('pn', '单位'), ('pt', '类型'), ('cf', '客户'), ('sf', '非客户'), ('m0', '月初未收'), ('n', '趟数'), ('qty', '吨数'),
                   ('amt', '运费'), ('rcv', '收款'), ('yamt', '本年运费'), ('yrcv', '本年收款'), ('rb', '回扣'), ('rbpaid', '已付回扣'),
                   ('rbo', '回扣未付'), ('m1', '月末未收'), ('jf', '列出'), ('cfc', '客户累计'), ('sfc', '非客户累计'), ('jfc', '列出累计'),
                   ('clist', '客户清单'), ('slist', '供应商清单')]:
        _name(ws, k, N_DW, lab)
    # ---- vehicles: 单车月度汇总 (selected month) and the 12-month grid
    fyc, zjc_ = co(fy('co_i')), co(zj('co_i'))
    tdc = co('td_co')
    for i in range(1, N_CL + 1):
        x = D0 + i - 1
        g = lambda k: f'{LBX[k]}{x}'
        ws[f'{lbc("vn")}{x}'] = f'=INDEX({r.cl("plate")},{i})&""'
        ws[f'{lbc("vco")}{x}'] = f'=INDEX({r.cl("co")},{i})&""'
        ws[f'{lbc("vt")}{x}'] = f'=INDEX({r.cl("type")},{i})&""'
        nz = f'IF({g("vn")}="",0,'
        yv = f'{ys("plate_i")},{i},{ys("ym")},{sel},{cy}'
        fv = f'{fy("plate_i")},{i},{fy("ym")},{sel},{fyc}'
        zv = lambda lo, hi: f'{zj("plate_i")},{i},{zj("pl")},">={lo}",{zj("pl")},"<={hi}",{zj("ym")},{sel},{zjc_}'
        f = {
            'vnn': f'={nz}COUNTIFS({yv}))',
            'vqty': f'={nz}SUMIFS({ys("qty")},{yv}))',
            'vamt': f'={nz}SUMIFS({ys("amt")},{yv}))',
            'vrb': f'={nz}SUMIFS({ys("rb")},{yv})-SUMIFS({zj("net")},{zv(12, 12)}))',
            'vwage': f'={nz}SUMIFS(td_hs,td_pl,{i},td_ym,{sel},{tdc})-SUMIFS({zj("net")},{zv(3, 3)}))',
            'vfuel': f'={nz}SUMIFS({fy("fuel")},{fv})-SUMIFS({zj("net")},{zv(4, 4)}))',
            'vtoll': f'={nz}SUMIFS({fy("weigh")},{fv})+SUMIFS({fy("toll")},{fv})-SUMIFS({zj("net")},{zv(5, 5)}))',
            'vrep': f'={nz}SUMIFS({fy("repair")},{fv})-SUMIFS({zj("net")},{zv(6, 6)}))',
            'voth': (f'={nz}SUMIFS({fy("total")},{fv})-SUMIFS({fy("fuel")},{fv})-SUMIFS({fy("weigh")},{fv})-SUMIFS({fy("toll")},{fv})'
                     f'-SUMIFS({fy("repair")},{fv})-SUMIFS({zj("net")},{zv(7, 11)})-SUMIFS({zj("net")},{zv(13, 14)}))'),
        }
        for k, v in f.items():
            ws[f'{lbc(k)}{x}'] = v
        ws[f'{lbc("vcost")}{x}'] = f'={g("vrb")}+{g("vwage")}+{g("vfuel")}+{g("vtoll")}+{g("vrep")}+{g("voth")}'
        ws[f'{lbc("vgp")}{x}'] = f'={g("vamt")}-{g("vcost")}'
        # the first trip whose driver is in ④ (a driver not in ④ has td_dr 0, and INDEX(names, 0) would return the whole column)
        first = f'_xlfn.MINIFS(td_key,td_pl,{i},td_ym,{sel},td_key,">0",td_dr,">0",{tdc})'
        ws[f'{lbc("vdrv")}{x}'] = (f'=IF(OR({g("vnn")}=0,{first}=0),"",IFERROR(INDEX({r.dr("name")},INDEX(td_dr,MATCH({first},td_key,0)))&"",""))')
        ws[f'{lbc("vf")}{x}'] = (f'=IF({g("vn")}="",0,IF(OR({g("vnn")}>0,ABS({g("vamt")})+ABS({g("vcost")})>0.005),1,0))')
        for m in range(1, 13):                  # trip counts in 12 adjacent columns, then the margins in 12 more
            ym = f'(选年*100+{m})'
            ws[f'{lbc(f"vn{m}")}{x}'] = f'={nz}COUNTIFS({ys("plate_i")},{i},{ys("ym")},{ym},{cy}))'
        for m in range(1, 13):
            ym = f'(选年*100+{m})'
            yv = f'{ys("plate_i")},{i},{ys("ym")},{ym},{cy}'
            fv = f'{fy("plate_i")},{i},{fy("ym")},{ym},{fyc}'
            zv = f'{zj("plate_i")},{i},{zj("pl")},">=3",{zj("pl")},"<=14",{zj("ym")},{ym},{zjc_}'
            ws[f'{lbc(f"vg{m}")}{x}'] = (f'={nz}SUMIFS({ys("amt")},{yv})-SUMIFS({ys("rb")},{yv})-SUMIFS(td_hs,td_pl,{i},td_ym,{ym},{tdc})'
                                         f'-SUMIFS({fy("total")},{fv})+SUMIFS({zj("net")},{zv}))')
        ws[f'{lbc("vf12")}{x}'] = (f'=IF({g("vn")}="",0,IF(SUMPRODUCT(ABS({LBX["vg1"]}{x}:{LBX["vg12"]}{x}))'
                                   f'+SUM({LBX["vn1"]}{x}:{LBX["vn12"]}{x})>0.005,1,0))')
    for k in ('vf', 'vf12'):
        _cum(ws, k + 'c', k, N_CL)
    for k, lab in ([('vn', '车牌'), ('vco', '公司'), ('vt', '类型'), ('vnn', '趟数'), ('vqty', '吨数'), ('vamt', '运费'), ('vrb', '回扣'),
                    ('vwage', '工资'), ('vfuel', '燃油'), ('vtoll', '过磅路桥'), ('vrep', '维修'), ('voth', '其他'), ('vcost', '总支出'),
                    ('vgp', '毛利'), ('vdrv', '本月司机'), ('vf', '列出'), ('vf12', '全年列出'), ('vfc', '列出累计'),
                    ('vf12c', '全年累计')] + [(f'vn{m}', f'{m}月趟数') for m in range(1, 13)] +
                   [(f'vg{m}', f'{m}月毛利') for m in range(1, 13)]):
        _name(ws, k, N_CL, lab)
    # ---- drivers: 司机工资汇总 (the selected salary month) and 司机工资年度汇总 (12 salary months of 选年), all from the 工资计算 grid
    ratio = f"N({r.setting('warn')})"
    for i in range(1, N_DR + 1):
        x = D0 + i - 1
        g = lambda k: f'{LBX[k]}{x}'
        ws[f'{lbc("dname")}{x}'] = f'=INDEX({r.dr("name")},{i})&""'
        ws[f'{lbc("dgm")}{x}'] = f'=IF(OR({g("dname")}="",选月序<0,选月序>={NM}),0,{(i - 1) * NM}+选月序+1)'
        for k in DK:
            if k in ('label', 'note'):
                v = f'=IF({g("dgm")}=0,"",INDEX({gj(k)},{g("dgm")})&"")'
            else:
                v = f'=IF({g("dgm")}=0,0,INDEX({gj(k)},{g("dgm")}))'
            ws[f'{lbc("d_" + k)}{x}'] = v
        ws[f'{lbc("dlim")}{x}'] = f'=INDEX({r.dr("lim")},{i})'
        ws[f'{lbc("dwarn")}{x}'] = (f'=IF(OR({g("dname")}="",NOT(ISNUMBER({g("dlim")}))),"",IF({g("d_b1")}>{g("dlim")},"超过额度",'
                                    f'IF(AND({ratio}>0,{g("d_b1")}>={g("dlim")}*{ratio}),"接近额度","")))')
        ws[f'{lbc("df")}{x}'] = (f'=IF({g("dname")}="",0,IF(OR({g("d_mode")}=1,{g("d_s_n")}<>0,ABS({g("d_s_adv")})+ABS({g("d_s_fee")})'
                                 f'+ABS({g("d_s_sadv")})+ABS({g("d_wage")})+ABS({g("d_b0")})+ABS({g("d_b1")})>0.005),1,0))')
        ws[f'{lbc("dwf")}{x}'] = f'=IF(INDEX({r.dr("warn")},{i})&""<>"",1,0)'
        # 司机工资年度汇总: every salary month of 选年, 12 adjacent columns per item
        for key in GN_KEYS:
            for m in range(1, 13):
                mo = f'((选年-YEAR(开账))*12+{m}-MONTH(开账))'
                ws[f'{lbc(f"y_{key}{m}")}{x}'] = (f'=IF(OR({g("dname")}="",{mo}<0,{mo}>={NM}),0,'
                                                  f'INDEX({gj(key)},{(i - 1) * NM}+{mo}+1))')
        span = lambda key: f'SUMPRODUCT(ABS({LBX[f"y_{key}1"]}{x}:{LBX[f"y_{key}12"]}{x}))'
        ws[f'{lbc("yf")}{x}'] = f'=IF({g("dname")}="",0,IF({"+".join(span(k) for k in GN_KEYS)}>0.005,1,0))'
    for k in ('df', 'dwf', 'yf'):
        _cum(ws, k + 'c', k, N_DR)
    for k, lab in ([('dname', '驾驶员'), ('dgm', '工资计算行')] + [('d_' + k, k) for k in DK] +
                   [('dlim', '额度'), ('dwarn', '预警'), ('df', '列出'), ('dwf', '有预警'), ('yf', '全年列出'), ('dfc', '列出累计'),
                    ('dwfc', '预警累计'), ('yfc', '全年累计')] +
                   [(f'y_{key}{m}', f'{m}月{key}') for key in GN_KEYS for m in range(1, 13)]):
        _name(ws, k, N_DR, lab)
    # ---- accounts: balance at month end
    for i in range(1, N_ZH + 1):
        x = D0 + i - 1
        g = lambda k: f'{LBX[k]}{x}'
        ws[f'{lbc("an")}{x}'] = f'=INDEX({r.zh("name")},{i})&""'
        ws[f'{lbc("aco")}{x}'] = f'=INDEX({r.zh("co")},{i})&""'
        ws[f'{lbc("ab1")}{x}'] = (f'=IF({g("an")}="",0,N(INDEX({r.zh("open")},{i}))+SUMIFS({zj("net")},{zj("acct_i")},{i},{zj("ym")},">0",'
                                  f'{zj("ym")},"<="&{sel})-SUMIFS({zj("net")},{zj("opp_i")},{i},{zj("ym")},">0",{zj("ym")},"<="&{sel}))')
        ws[f'{lbc("anow")}{x}'] = f'=IF({g("an")}="",0,N(INDEX({r.zh("now")},{i})))'
        ws[f'{lbc("af")}{x}'] = f'=IF({g("an")}="",0,1)'
    _cum(ws, 'afc', 'af', N_ZH)
    for k, lab in [('an', '账户'), ('aco', '公司'), ('ab1', '月末余额'), ('anow', '现在余额'), ('af', '列出'), ('afc', '累计')]:
        _name(ws, k, N_ZH, lab)
    for c in LBX.values():
        ws.column_dimensions[c].width = 9
