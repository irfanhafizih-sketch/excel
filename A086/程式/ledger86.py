"""Hidden sheets of the A086 report book: 车次底稿 (one row per 车辆运输统计表 row: positions in 每日流水明细 and 线路明细,
the share of the vehicle's daily costs), 费用底稿 (one row per 每日费用登记 row), 收款底稿 (one row per 实收登记 row) and
列表 (day, route, 结算对象, vehicle and driver tables the visible sheets list from)."""
from rbase86 import *

TDc = dict(m='A', day='B', seq='C', pos='D', drv='E', dd='F', p='G', rk='H', pseq='I', ppos='J', inp='K', vds='L')
FDc = dict(m='A', solo='B', day='C', sseq='D', spos='E', vdkey='F')
SDc = dict(m='A', k='B')
# 列表: day table, route table, 结算对象 table, vehicle table, driver table (side by side, data from row D0)
DAYc = dict(d='A', trips='B', solo='C', start='D')
RTc = dict(zip(['name', 'obj', 'pay', 'rcnt', 'rstart', 'rsub', 'n', 'nx', 'net', 'amt', 'amt_own', 'tons', 'due', 'dedu', 'clr',
                'got', 'od', 'wage', 'loadfee', 'unload', 'vds', 'xk'], [CL(i) for i in range(6, 28)]))
OBc = dict(zip(['name', 'type', 'cycle', 'b0', 'n', 'tons', 'due', 'cash', 'fuel', 'ded', 'plus', 'done', 'od', 'nd', 'fopen', 'lrec',
                'act', 'k'] + [f'm{i}' for i in range(1, 13)] + ['ydone', 'yded', 'yk'], [CL(i) for i in range(29, 29 + 33)]))
_v0 = 29 + 33 + 1
VHc = dict(zip(['plate', 'own', 'k', 'amt', 'wage', 'lu', 'fuel', 'toll', 'oth', 'n', 'net', 'km', 'days', 'state', 'note'] +
               [f'g{i}' for i in range(1, 13)] + [f't{i}' for i in range(1, 13)], [CL(i) for i in range(_v0, _v0 + 39)]))
_d0 = _v0 + 39 + 1
DRc = dict(zip(['name', 'n', 'k', 'days', 'net', 'wage', 'plate'], [CL(i) for i in range(_d0, _d0 + 7)]))
NRT = N_XL + 1                    # 线路 rows + one row for trips whose 线路 is not recognised
NOB = N_OB + 1                    # 结算对象 rows + one row for the ones not recognised


def _names(sheet, cols, prefix, r0, r1):
    for k, c in cols.items():
        nm(f'{prefix}_{k}', loc(sheet, c, r0, r1))


def build_td(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '车次底稿：一行对【车辆运输统计表】一行（每日流水明细、线路明细的排位，车辆当天费用分摊）'
    heads(ws, 5, 'A', ['本月自有', '日', '当天第几', '流水排位', '司机', '司机当天第一趟', '明细选中', '线路组', '组内第几', '明细排位',
                       '期间自有', '车辆当天费用分摊'])
    r1 = D0 + N_YS - 1
    e0 = YS0 - D0
    E = lambda k, i: r.cell(YS, YSc[k], i + e0)
    for i in range(D0, r1 + 1):
        c = lambda k: f'{TDc[k]}{i}'
        top = lambda k: f'${TDc[k]}${D0}:{TDc[k]}{i}'
        du = E('date_u', i)
        f = {
            'm': f'=IF(AND({E("ym", i)}={"选月键"},{E("own", i)}=1),1,0)',
            'day': f'=IF({c("m")}=0,0,DAY({du}))',
            'seq': f'=IF({c("m")}=0,0,COUNTIFS({top("m")},1,{top("day")},{c("day")}))',
            'pos': f'=IF({c("m")}=0,0,INDEX(lb_start,{c("day")})+{c("seq")})',
            'drv': f'=IF({c("m")}=0,"",TRIM({E("driver", i)}&""))',
            'dd': (f'=IF(OR({c("m")}=0,{c("drv")}=""),0,IF(COUNTIFS({top("m")},1,{top("day")},{c("day")},{top("drv")},'
                   f'{esc(c("drv"))})=1,1,0))'),
            'p': (f'=IF(AND({E("ok", i)}=1,ISNUMBER({du})),IF(AND(N({du})>=明细起,N({du})<=明细止,'
                  f'OR(选线路序=0,{E("route_i", i)}=选线路序),OR(选对象序=0,{E("obj_i", i)}=选对象序),'
                  f'OR(选车牌="",TRIM({E("plate", i)}&"")=选车牌)),1,0),0)'),
            'rk': f'=IF({E("route_i", i)}>0,{E("route_i", i)},{NRT})',
            'pseq': f'=IF({c("p")}=0,0,IF(分组=1,COUNTIFS({top("p")},1,{top("rk")},{c("rk")}),COUNTIF({top("p")},1)))',
            'ppos': f'=IF({c("p")}=0,0,IF(分组=1,INDEX(lb_rstart,{c("rk")})+{c("pseq")},{c("pseq")}))',
            'inp': (f'=IF(AND({E("own", i)}=1,ISNUMBER({du})),IF(AND(N({du})>=期起,N({du})<=期止),1,0),0)'),
            'vds': (f'=IF({c("inp")}=0,0,SUMIFS({r.fy("total")},{r.fy("date_u")},{du},{r.fy("plate_i")},{E("plate_i", i)})/'
                    f'MAX(1,COUNTIFS({r.ys("date_u")},{du},{r.ys("plate_i")},{E("plate_i", i)},{r.ys("own")},1)))'),
        }
        for k, v in f.items():
            helper(ws, i, TDc[k], v, NUM2 if k == 'vds' else (None if k == 'drv' else INT))
    _names(TD, TDc, 'td', D0, r1)


def build_fd(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '费用底稿：一行对【每日费用登记】一行（当天没有趟次的，在每日流水明细那一天最后单独一行）'
    heads(ws, 5, 'A', ['本月', '当天没趟次', '日', '当天第几', '流水排位', '车辆当天键'])
    r1 = D0 + N_FY - 1
    e0 = R0 - D0
    E = lambda k, i: r.cell(FY, FYc[k], i + e0)
    for i in range(D0, r1 + 1):
        c = lambda k: f'{FDc[k]}{i}'
        top = lambda k: f'${FDc[k]}${D0}:{FDc[k]}{i}'
        f = {
            'm': f'=IF(AND({E("ok", i)}=1,{E("ym", i)}=选月键),1,0)',
            'solo': f'=IF(AND({c("m")}=1,{E("trip", i)}=0),1,0)',
            'day': f'=IF({c("m")}=0,0,DAY({E("date_u", i)}))',
            'sseq': f'=IF({c("solo")}=0,0,COUNTIFS({top("solo")},1,{top("day")},{c("day")}))',
            'spos': f'=IF({c("solo")}=0,0,INDEX(lb_start,{c("day")})+INDEX(lb_trips,{c("day")})+{c("sseq")})',
            'vdkey': f'=IF(AND({E("ok", i)}=1,ISNUMBER({E("date_u", i)})),{E("date_u", i)}*100+{E("plate_i", i)},0)',
        }
        for k, v in f.items():
            helper(ws, i, FDc[k], v, INT)
    _names(FD, FDc, 'fd', D0, r1)


def build_sd(ws, r):
    """收款底稿: running count of the 实收登记 rows in the selected month (实收统计 lists them)."""
    ws.sheet_state = 'hidden'
    ws['A1'] = '收款底稿：一行对【实收登记】一行（本月收款明细的排位）'
    heads(ws, 5, 'A', ['本月', '第几笔'])
    r1 = D0 + N_SS - 1
    e0 = R0 - D0
    for i in range(D0, r1 + 1):
        ok, ym = r.cell(SS, SSc['ok'], i + e0), r.cell(SS, SSc['ym'], i + e0)
        helper(ws, i, SDc['m'], f'=IF(AND({ok}=1,{ym}=选月键),1,0)', INT)
        helper(ws, i, SDc['k'], f'=N({SDc["k"]}{i - 1})+{SDc["m"]}{i}' if i > D0 else f'={SDc["m"]}{i}', INT)
    _names(SD, SDc, 'sd', D0, r1)



def build_lb(ws, r):
    ws.sheet_state = 'hidden'
    ws['A1'] = '列表：日、线路、结算对象、车辆、司机（报表从这里列）'
    ys, fy, ss = r.ys, r.fy, r.ss
    # ---- days of the selected month (每日流水明细: trips of a day first, then that day's cost-only rows)
    heads(ws, 5, DAYc['d'], ['日', '趟次', '只有费用', '前面几行'])
    for d in range(1, 32):
        i = D0 + d - 1
        helper(ws, i, DAYc['d'], d, INT)
        helper(ws, i, DAYc['trips'], f'=COUNTIFS(td_m,1,td_day,{d})', INT)
        helper(ws, i, DAYc['solo'], f'=COUNTIFS(fd_solo,1,fd_day,{d})', INT)
        prev = f'{DAYc["start"]}{i - 1}+{DAYc["trips"]}{i - 1}+{DAYc["solo"]}{i - 1}' if d > 1 else '0'
        helper(ws, i, DAYc['start'], f'={prev}', INT)
    nm('lb_start', loc(LB, DAYc['start'], D0, D0 + 30))
    nm('lb_trips', loc(LB, DAYc['trips'], D0, D0 + 30))
    # ---- 线路 (one row per 【基础资料】④线路 row; the last row = trips whose 线路 is not recognised)
    heads(ws, 5, RTc['name'], ['线路', '商户', '默认结算方式', '明细车次', '明细前面几行', '明细小计行', '期间车次', '外协车次', '净重',
                               '预估金额', '自有车预估金额', '计费吨位', '应收', '磅差扣款', '已结清', '实收', '逾期未结', '司机工资',
                               '装车费', '卸车费', '车辆当天费用分摊', '汇总第几'])
    per_ = per(ys('date_u'), '期起', '期止')
    for k in range(1, NRT + 1):
        i = D0 + k - 1
        c = lambda key: f'{RTc[key]}{i}'
        if k <= N_XL:
            x = XL0 + k - 1
            one = r.cell(JC, XLc['one'], x)
            helper(ws, i, RTc['name'], f'=IF({one}=1,TRIM({r.cell(JC, XLc["name"], x)}&""),"")')
            helper(ws, i, RTc['obj'], f'=IF({one}=1,TRIM({r.cell(JC, XLc["obj"], x)}&""),"")')
            helper(ws, i, RTc['pay'], f'=IF({one}=1,TRIM({r.cell(JC, XLc["pay"], x)}&""),"")')
            crit = f'{ys("route_i")},{k}'
        else:
            helper(ws, i, RTc['name'], '="（线路没认出来）"')
            helper(ws, i, RTc['obj'], '=""')
            helper(ws, i, RTc['pay'], '=""')
            crit = f'{ys("route_i")},0,{ys("ok")},1'
        has = f'{c("name")}=""'
        helper(ws, i, RTc['rcnt'], f'=IF({has},0,COUNTIFS(td_p,1,td_rk,{k}))', INT)
        prev = (f'{RTc["rstart"]}{i - 1}+IF({RTc["rcnt"]}{i - 1}>0,{RTc["rcnt"]}{i - 1}+1,0)' if k > 1 else '0')
        helper(ws, i, RTc['rstart'], f'={prev}', INT)
        helper(ws, i, RTc['rsub'], f'=IF(AND(分组=1,{c("rcnt")}>0),{c("rstart")}+{c("rcnt")}+1,0)', INT)
        S = lambda key, extra='': f'SUMIFS({ys(key)},{crit},{per_}{extra})'
        odc = f',{ys("duedate")},"<"&对账日'
        f = {
            'n': f'COUNTIFS({crit},{per_})',
            'nx': f'COUNTIFS({crit},{per_},{ys("own")},0)',
            'net': S('net'), 'amt': S('amt'), 'amt_own': S('amt', f',{ys("own")},1'), 'tons': S('tons'), 'due': S('due'),
            'dedu': S('dedu'), 'clr': S('clr'), 'got': S('got'),
            'od': f'{S("due", odc)}-{S("clr", odc)}',
            'wage': S('wage', f',{ys("own")},1'), 'loadfee': S('loadfee', f',{ys("own")},1'), 'unload': S('unload', f',{ys("own")},1'),
            'vds': f'SUMIFS(td_vds,td_rk,{k})',
        }
        for key, v in f.items():
            helper(ws, i, RTc[key], f'=IF({has},0,{v})', INT if key in ('n', 'nx') else NUM2)
        prevk = f'N({RTc["xk"]}{i - 1})' if k > 1 else '0'
        helper(ws, i, RTc['xk'], f'={prevk}+IF({c("n")}>0,1,0)', INT)
    _names(LB, RTc, 'rt', D0, D0 + NRT - 1)
    nm('lb_rstart', loc(LB, RTc['rstart'], D0, D0 + NRT - 1))
    nm('lb_rsub', loc(LB, RTc['rsub'], D0, D0 + NRT - 1))
    # ---- 结算对象 (one row per entry 结算对象 row): 运费结算表 (期起～期止) and 实收统计 (选年)
    heads(ws, 5, OBc['name'], ['结算对象', '类型', '结算周期', '期初未收', '本期车次', '计费吨位', '本期应收', '现金实收', '油卡', '扣款', '加价',
                               '结清', '逾期未结', '未到期', '最早未结', '最后收款', '有往来', '结算表第几'] +
          [f'{m}月实收' for m in range(1, 13)] + ['全年结清', '全年扣款', '实收统计第几'])
    for j in range(1, NOB + 1):
        i = D0 + j - 1
        x = OB0 + j - 1
        c = lambda key: f'{OBc[key]}{i}'
        if j <= N_OB:
            helper(ws, i, OBc['name'], f'=TRIM({r.cell(JC, JHc["obj"], x)}&"")')
            helper(ws, i, OBc['type'], f'=TRIM({r.cell(JC, JHc["obj_type"], x)}&"")')
            t, s_ = f'{ys("obj_i")},{j}', f'{ss("obj_i")},{j}'
        else:                                        # trips / receipts whose 结算对象 is not recognised
            helper(ws, i, OBc['name'], '="（结算对象认不出来）"')
            helper(ws, i, OBc['type'], '=""')
            t, s_ = f'{ys("obj_i")},0,{ys("ok")},1', f'{ss("obj_i")},0,{ss("ok")},1'
        has = f'{c("name")}=""'
        helper(ws, i, OBc['cycle'], f'=IF({has},"",IF({c("type")}="平台",IFERROR(INDEX({r.js("days")},MATCH({c("name")},{r.js("name")},0))&"天",""),'
                                    f'IFERROR(INDEX({r.js("days")},MATCH("线下",{r.js("type")},0))&"天","")))')
        tp, sp = f'{t},{per_}', f'{s_},{per(ss("date_u"), "期起", "期止")}'
        od = f'{ys("duedate")},"<"&对账日'
        nd = f'{ys("duedate")},">="&对账日'
        upto = f'{ys("date_u")},"<="&期止'
        f = {
            'b0': f'SUMIFS({ys("due")},{t},{ys("date_u")},"<"&期起)-SUMIFS({ss("done")},{s_},{ss("date_u")},"<"&期起)',
            'n': f'COUNTIFS({tp})', 'tons': f'SUMIFS({ys("tons")},{tp})', 'due': f'SUMIFS({ys("due")},{tp})',
            'cash': f'SUMIFS({ss("cash")},{sp})', 'fuel': f'SUMIFS({ss("fuel")},{sp})', 'ded': f'SUMIFS({ss("deduct")},{sp})',
            'plus': f'SUMIFS({ss("plus")},{sp})', 'done': f'SUMIFS({ss("done")},{sp})',
            'od': f'SUMIFS({ys("due")},{t},{upto},{od})-SUMIFS({ys("clr")},{t},{upto},{od})',
            'nd': f'SUMIFS({ys("due")},{t},{upto},{nd})-SUMIFS({ys("clr")},{t},{upto},{nd})',
            'fopen': f'_xlfn.MINIFS({ys("date_u")},{t},{ys("opn")},1,{upto})',
            'lrec': f'_xlfn.MAXIFS({ss("date_u")},{s_},{ss("date_u")},"<="&期止)',
            'act': (f'IF(OR(COUNTIFS({t},{upto})>0,COUNTIFS({s_},{ss("date_u")},"<="&期止)>0),1,0)'),
        }
        for key, v in f.items():
            helper(ws, i, OBc[key], f'=IF({has},0,{v})', DATE if key in ('fopen', 'lrec') else (INT if key in ('n', 'act') else NUM2))
        prevk = f'N({OBc["k"]}{i - 1})' if j > 1 else '0'
        helper(ws, i, OBc['k'], f'={prevk}+{c("act")}', INT)
        for m in range(1, 13):
            ymc = f'{ss("ym")},选年*100+{m}'
            helper(ws, i, OBc[f'm{m}'], f'=IF({has},0,SUMIFS({ss("cash")},{s_},{ymc})+SUMIFS({ss("fuel")},{s_},{ymc}))', NUM2)
        yr = per(ss('date_u'), '年初', '年末')
        helper(ws, i, OBc['ydone'], f'=IF({has},0,SUMIFS({ss("done")},{s_},{yr}))', NUM2)
        helper(ws, i, OBc['yded'], f'=IF({has},0,SUMIFS({ss("deduct")},{s_},{yr}))', NUM2)
        prevk = f'N({OBc["yk"]}{i - 1})' if j > 1 else '0'
        helper(ws, i, OBc['yk'], f'={prevk}+IF(AND(NOT({has}),COUNTIFS({s_},{yr})>0),1,0)', INT)
    _names(LB, OBc, 'ob2', D0, D0 + NOB - 1)
    # ---- 车辆 (one row per 【基础资料】②车辆 row): 单车月度汇总表 (选月 and the 12 months of 选年)
    heads(ws, 5, VHc['plate'], ['车牌号', '自有', '第几辆', '营业收入', '司机工资', '装卸车费', '能源费用', '过路费', '其他费用', '趟次', '净重',
                                '里程', '出勤天数', '车辆状态', '备注'] + [f'{m}月毛利' for m in range(1, 13)] + [f'{m}月趟次' for m in range(1, 13)])
    for v in range(1, N_CL + 1):
        i = D0 + v - 1
        x = CL0 + v - 1
        c = lambda key: f'{VHc[key]}{i}'
        helper(ws, i, VHc['plate'], f'=TRIM({r.cell(JC, CLc["plate"], x)}&"")')
        helper(ws, i, VHc['own'], f'=IF(AND({c("plate")}<>"",TRIM({r.cell(JC, CLc["type"], x)}&"")<>"外协",'
                                  f'COUNTIF(${VHc["plate"]}${D0}:{VHc["plate"]}{i},{esc(c("plate"))})=1),1,0)', INT)
        prevk = f'N({VHc["k"]}{i - 1})' if v > 1 else '0'
        helper(ws, i, VHc['k'], f'={prevk}+{c("own")}', INT)
        no = f'{c("own")}=0'
        t = f'{ys("plate_i")},{v},{ys("ym")},选月键'
        fm_ = f'{fy("plate_i")},{v},{fy("ym")},选月键'
        f = {
            'amt': f'SUMIFS({ys("amt")},{t})', 'wage': f'SUMIFS({ys("wage")},{t})',
            'lu': f'SUMIFS({ys("loadfee")},{t})+SUMIFS({ys("unload")},{t})',
            'fuel': f'SUMIFS({fy("fuel")},{fm_})', 'toll': f'SUMIFS({fy("toll")},{fm_})',
            'oth': '+'.join(f'SUMIFS({fy(k)},{fm_})' for k in ('park', 'repair', 'fine', 'misc')),
            'n': f'COUNTIFS({t})', 'net': f'SUMIFS({ys("net")},{t})', 'km': f'SUMIFS({fy("km")},{fm_})',
            'days': f'COUNTIFS({t},{ys("fv")},1)',
        }
        for key, val in f.items():
            helper(ws, i, VHc[key], f'=IF({no},0,{val})', INT if key in ('n', 'days') else NUM2)
        last_state = (f'MAX(_xlfn.MAXIFS({fy("date_u")},{fm_},{fy("state")},"故障维修"),'
                      f'_xlfn.MAXIFS({fy("date_u")},{fm_},{fy("state")},"停用"))')
        helper(ws, i, VHc['state'], f'=IF({no},"",IF(COUNTIFS({fm_},{fy("state")},"故障维修")+COUNTIFS({fm_},{fy("state")},"停用")>0,'
                                    f'"有"&IF(COUNTIFS({fm_},{fy("state")},"停用")>0,"停用","故障维修")&"（"&TEXT({last_state},"m.d")&"）",'
                                    f'TRIM({r.cell(JC, CLc["state"], x)}&"")))')
        helper(ws, i, VHc['note'], f'=IF({no},"",TRIM({r.cell(JC, CLc["note"], x)}&""))')
        for m in range(1, 13):
            tm = f'{ys("plate_i")},{v},{ys("ym")},选年*100+{m}'
            fmm = f'{fy("plate_i")},{v},{fy("ym")},选年*100+{m}'
            g = (f'SUMIFS({ys("amt")},{tm})-SUMIFS({ys("wage")},{tm})-SUMIFS({ys("loadfee")},{tm})-SUMIFS({ys("unload")},{tm})'
                 f'-SUMIFS({fy("total")},{fmm})')
            helper(ws, i, VHc[f'g{m}'], f'=IF({no},0,{g})', NUM2)
            helper(ws, i, VHc[f't{m}'], f'=IF({no},0,COUNTIFS({tm}))', INT)
    _names(LB, VHc, 'vh', D0, D0 + N_CL - 1)
    # ---- 司机 (entry 司机清单): 司机工资汇总 (选月)
    heads(ws, 5, DRc['name'], ['司机', '本月趟次', '第几个', '出车天数', '净重', '司机工资', '车辆（本月第一趟）'])
    for d in range(1, N_DR + 1):
        i = D0 + d - 1
        c = lambda key: f'{DRc[key]}{i}'
        helper(ws, i, DRc['name'], f'=TRIM({r.cell(JC, JHc["drv"], DR0 + d - 1)}&"")')
        has = f'{c("name")}=""'
        t = f'{ys("driver")},{c("name")},{ys("ym")},选月键,{ys("own")},1'
        helper(ws, i, DRc['n'], f'=IF({has},0,COUNTIFS({t}))', INT)
        prevk = f'N({DRc["k"]}{i - 1})' if d > 1 else '0'
        helper(ws, i, DRc['k'], f'={prevk}+IF({c("n")}>0,1,0)', INT)
        helper(ws, i, DRc['days'], f'=IF({c("n")}=0,0,COUNTIFS(td_dd,1,td_drv,{c("name")}))', INT)
        helper(ws, i, DRc['net'], f'=IF({c("n")}=0,0,SUMIFS({ys("net")},{t}))', NUM2)
        helper(ws, i, DRc['wage'], f'=IF({c("n")}=0,0,SUMIFS({ys("wage")},{t}))', NUM2)
        helper(ws, i, DRc['plate'], f'=IF({c("n")}=0,"",INDEX({ys("plate")},_xlfn.MINIFS({ys("rn")},{t})-{YS0 - 1})&"")')
    _names(LB, DRc, 'dr2', D0, D0 + N_DR - 1)
    # ---- dropdown lists for 线路明细 (local copies: a data validation cannot point at another book)
    return ws
