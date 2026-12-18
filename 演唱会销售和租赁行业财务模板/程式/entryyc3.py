"""Entry book light sheets, part 2: 资产登记, 费用登记, 往来调整, 工资表, 手工凭证."""
from ebaseyc import *
from entryyc2 import vidx, amt_ok, date_rows, light_rows


# ===================================================================== 资产登记
def build_zc(ws):
    C = ZCc
    r1 = PHYS[ZC]
    last = list_sheet(ws, ZC_SPEC, C, ZC_INPUT + ['seg', 'n', 'res', 'to', 'pre'], ZC_HIDDEN, r1,
                      f'{CO} · 资产登记（租赁用品、设备、车辆、办公设备；一批一行）',
                      '拿去出租的应援棒（租赁用品）、设备、车辆、办公设备：一批一行。来源：购入（填原值；填了供应商记欠他的，空着记应付设备款，付钱在'
                      '【资金台账】记付设备款）或库存转入（从【商品】的库存拿出来出租，原值按那个商品当月的加权平均单价算，要填租赁品种和数量）。'
                      '增加的下个月起按月折旧（原值×(1－残值率)÷月数，提满为止）；折旧月数、残值率、折旧计入、板块淡绿＝【基础资料】④ 类别的默认值。'
                      '开账前就有的：增加日期填当初买的日期，开账前已提淡绿＝按月数算到开账前（可以改）。报废、丢失、卖掉：填处置日期、处置数量'
                      '（空＝全部），处置的部分按净值算营业外支出（卖的钱在资金台账记处置资产收入）。',
                      {'no': 8, 'name': 16, 'cls': 9, 'seg': 7, 'prod': 14, 'src': 9, 'date': 11, 'qty': 8, 'cost': 12, 'sup': 13, 'n': 8,
                       'res': 8, 'to': 12, 'pre': 12, 'ddate': 11, 'dqty': 9, 'note': 16, 'tip': 40}, 'C4', TAB_BLUE, note_h=76, hdr_h=58,
                      fmts={'date': DATE_CN, 'ddate': DATE_CN, 'qty': QTYF, 'cost': MONEY, 'dqty': QTYF})
    inputs = [C[k] for k in ZC_INPUT]
    for r in light_rows(ZC):
        c = lambda k: f'{C[k]}{r}'
        ci, g, du = c('cls_i'), c('g'), c('du')
        dd = dday(c('ddate'))
        calc_cell(ws, r, C['no'], f'=IF({c("flag")}=0,"","ZC-"&TEXT(COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1),"000"))', GEN)
        calc_cell(ws, r, C['seg'], f'=IF({ci}>0,{chooser(SEGS, f"INDEX(资产板块,{ci})")},"")', GEN)
        calc_cell(ws, r, C['n'], f'=IF({ci}>0,INDEX(资产月数,{ci}),"")', INT)
        calc_cell(ws, r, C['res'], f'=IF({ci}>0,INDEX(资产残值率,{ci}),"")', RATE)
        calc_cell(ws, r, C['to'], f'=IF({ci}>0,{chooser(DEP_TO, f"INDEX(资产计入,{ci})")},"")', GEN)
        base = f'ROUND(N({c("cost")})*(1-{c("resu")}),2)'
        months = f'MAX(0,(YEAR(开账日)-YEAR({du}))*12+MONTH(开账日)-MONTH({du})-1)'
        calc_cell(ws, r, C['pre'], (f'=IF(AND({c("op")}=1,ISNUMBER({c("cost")}),{c("nu")}>0),'
                                    f'MIN({base},ROUND({base}/{c("nu")},2)*{months}),"")'), MONEY)
        sgc = seg_code(c('seg'))
        toc = code_of(c('to'), DEP_TO)
        rt = rate_of(c('res'))
        f = {'flag': flag_f(r, inputs),
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({du}=0,0,{mon(du)})',
             'op': f'=IF(AND({du}>0,{du}<开账日),1,0)',
             'g': f'=IF({c("flag")}=0,0,{vidx("商品", c("prod"))})',
             'cls_i': '=' + code_of(c('cls'), ASSET_CLS),
             'seg_i': f'=IF({sgc}=0,IF({ci}>0,INDEX(资产板块,{ci}),3),{sgc})',
             'src_i': f'=IF({tr(c("src"))}="",1,{code_of(c("src"), SRC_OPTS)})',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("sup"))})',
             'qu': f'=IF({tr(c("qty"))}="",1,IF(ISNUMBER({c("qty")}),{c("qty")},-1))',
             'nu': f'=IF(AND(ISNUMBER({c("n")}),N({c("n")})>=1),INT({c("n")}),-1)',
             'resu': f'=IF({rt}="",0,{rt})',
             'to_i': f'=IF({toc}=0,IF({ci}>0,INDEX(资产计入,{ci}),2),{toc})',
             'preu': f'=IF({c("op")}=1,IF(ISNUMBER({c("pre")}),{c("pre")},0),0)',
             'dmi': f'=IF({dd}>0,{mon(dd)},0)',
             'dfrac': (f'=IF({c("dmi")}=0,0,IF({tr(c("dqty"))}="",1,IF(AND(ISNUMBER({c("dqty")}),{c("qu")}>0),'
                       f'{c("dqty")}/{c("qu")},-1)))')}
        src_ok = (f'OR(AND({c("src_i")}=1,ISNUMBER({c("cost")}),N({c("cost")})>0),'
                  f'AND({c("src_i")}=2,{c("op")}=0,{g}>0))')
        disp_ok = (f'OR({tr(c("ddate"))}="",AND({dd}>0,{dd}>={du},{dd}>=开账日,{c("dmi")}<={N_MON},{c("dfrac")}>0,{c("dfrac")}<=1))')
        f['ok'] = (f'=IF(AND({tr(c("name"))}<>"",{ci}>0,{c("seg_i")}>0,{du}>0,OR({c("op")}=1,{c("mi")}<={N_MON}),{c("src_i")}>0,'
                   f'{src_ok},{g}>=0,{c("p")}>=0,{c("qu")}>0,{c("nu")}>=1,{c("resu")}>=0,{c("resu")}<1,{c("to_i")}>0,'
                   f'{c("preu")}>=0,{c("preu")}<=ROUND(N({c("cost")})*(1-{c("resu")}),2)+0.005,{disp_ok}),1,0)')
        f['tip'] = codechain([
            (f'{tr(c("name"))}=""', '没填名称'), (f'{ci}=0', '没选类别'), (f'{ci}<0', '类别只选 ' + '、'.join(ASSET_CLS)),
            (f'{c("seg_i")}<0', '板块只选 ' + '、'.join(SEGS)),
            (f'AND({tr(c("date"))}<>"",{du}=0)', DATE_BAD), (f'{du}=0', '没填增加日期'),
            (f'AND({c("op")}=0,{c("mi")}>{N_MON})', MON_MSG),
            (f'{c("src_i")}<0', '来源只选 ' + '、'.join(SRC_OPTS)),
            (f'AND({c("src_i")}=2,{c("op")}=1)', '开账前就有的不能选库存转入（选购入，填原值）'),
            (f'AND({c("src_i")}=2,{tr(c("prod"))}="")', '库存转入要填租赁品种（哪个商品）'),
            (f'{g}<0', '租赁品种不在【商品】或那一行有问题'),
            (f'AND({c("src_i")}=1,NOT(ISNUMBER({c("cost")})))', '购入要填原值'),
            (f'AND({c("src_i")}=1,N({c("cost")})<=0)', '原值要大于 0'),
            (f'{c("p")}<0', '供应商不在【往来单位】或那一行有问题'),
            (f'{c("qu")}<=0', '数量要大于 0（空着＝1）'),
            (f'{c("nu")}<1', '折旧月数要填 1 以上的数字'),
            (f'OR({c("resu")}<0,{c("resu")}>=1,AND({tr(c("res"))}<>"",{rt}=""))', '残值率要在 0～100% 之间'),
            (f'{toc}<0', '折旧计入只选 ' + '、'.join(DEP_TO)),
            (f'AND({c("op")}=1,{tr(c("pre"))}<>"",NOT(ISNUMBER({c("pre")})))', '开账前已提要填数字'),
            (f'AND({c("op")}=1,{c("preu")}>ROUND(N({c("cost")})*(1-{c("resu")}),2)+0.005)', '开账前已提比原值（扣残值）多'),
            (f'AND({tr(c("ddate"))}<>"",{dd}=0)', '处置日期不对'),
            (f'AND({dd}>0,{dd}<{du})', '处置日期比增加日期早'), (f'AND({dd}>0,{dd}<开账日)', '处置日期在开账以前（开账前处置的不用登记）'),
            (f'{c("dmi")}>{N_MON}', MON_MSG),
            (f'AND({c("dmi")}>0,OR({c("dfrac")}<=0,{c("dfrac")}>1))', '处置数量要在 0 到数量之间（空＝全部）'),
            (f'AND({tr(c("dqty"))}<>"",{c("dmi")}=0)', '注意：填了处置数量没填处置日期（不算处置）'),
            (f'AND({c("op")}=0,{tr(c("pre"))}<>"",ISNUMBER({c("pre")}))', '注意：开账以后买的不用填开账前已提（不算）'),
            (f'AND({c("src_i")}=2,{tr(c("cost"))}<>"")', '注意：库存转入按库存成本算，填的原值不算'),
            (f'AND({ci}=1,{tr(c("prod"))}="")', '注意：租赁用品没填租赁品种（租赁汇总看不到它的数量）')],
            empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZC_HIDDEN, {'tip': GEN, 'resu': '0.0000', 'preu': MONEY, 'dfrac': '0.0000'})
    finish(ws, C, ZC_HIDDEN, C['tip'], r1, last)
    dv(ws, ','.join(ASSET_CLS), f'{C["cls"]}{R0}:{C["cls"]}{r1}')
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    dv(ws, '=L_商品', f'{C["prod"]}{R0}:{C["prod"]}{r1}', warn=True)
    dv(ws, ','.join(SRC_OPTS), f'{C["src"]}{R0}:{C["src"]}{r1}')
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{r1}', warn=True)
    dv(ws, ','.join(DEP_TO), f'{C["to"]}{R0}:{C["to"]}{r1}')
    print_to_last(ws, [C['name'], C['date']], C['flag'], last)


# ===================================================================== 费用登记
def build_fy(ws):
    C = FYc
    r1 = PHYS[FY]
    last = list_sheet(ws, FY_SPEC, C, FY_INPUT + ['seg'], FY_HIDDEN, r1, f'{CO} · 费用登记（发生了还没付的、一次付几个月要分摊的）',
                      '发生了还没付钱的费用（物流月结、场地费后付…）：日期、欠谁（往来单位）、收支类别（费用类）、金额，记欠他的，付钱在【资金台账】记'
                      '「付供应商货款」冲掉。一次付几个月的（仓库房租一年）：摊销月数填几个月，从日期那个月起每个月摊一份（最后一个月补尾差）。'
                      '板块淡绿＝类别的默认板块。',
                      {'date': 11, 'seq': 6, 'party': 14, 'cat': 13, 'seg': 7, 'amt': 12, 'n': 9, 'memo': 22, 'note': 16, 'tip': 40}, 'C4',
                      TAB_BLUE, note_h=50, hdr_h=58, fmts={'date': DATE_CN, 'amt': MONEY, 'n': INT})
    inputs = [C[k] for k in FY_INPUT]
    for r in light_rows(FY):
        c = lambda k: f'{C[k]}{r}'
        cat = c('cat_i')
        calc_cell(ws, r, C['seg'], (f'=IF({cat}>0,IF(TRIM(INDEX(类别默认板块,{cat})&"")="","公共",'
                                    f'TRIM(INDEX(类别默认板块,{cat})&"")),"")'), GEN)
        sgc = seg_code(c('seg'))
        f = {'flag': flag_f(r, inputs),
             'seq': f'=IF({c("flag")}=0,"",COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1))',
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("party"))})',
             'cat_i': f'=IF({c("flag")}=0,0,{vidx("类别", c("cat"))})',
             'plc': f'=IF({cat}>0,INDEX(类别利润码,{cat}),0)',
             'seg_i': f'=IF({sgc}=0,3,{sgc})',
             'nu': f'=IF({tr(c("n"))}="",1,IF(AND(ISNUMBER({c("n")}),N({c("n")})>=1),INT({c("n")}),-1))'}
        is_fee = f'AND({cat}>0,INDEX(类别类型码,MAX(1,{cat}))={CT["费用"]})'
        f['ok'] = (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{c("p")}>0,{is_fee},ISNUMBER({c("amt")}),N({c("amt")})<>0,'
                   f'{c("nu")}>=1,{c("seg_i")}>0),1,0)')
        f['tip'] = codechain(date_rows(FY, c('du'), c('mi'), c('date')) + [
            (f'{tr(c("party"))}=""', '没填往来单位（欠谁的）'), (f'{c("p")}<0', '往来单位不在【往来单位】或那一行有问题'),
            (f'{tr(c("cat"))}=""', '没选收支类别'), (f'{cat}<0', '收支类别不在【收支类别】或那一行有问题'),
            (f'NOT({is_fee})', '收支类别要选费用类的'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'N({c("amt")})=0', '金额是 0'),
            (f'{c("nu")}<1', '摊销月数要填 1 以上的整数'), (f'{c("seg_i")}<0', '板块只选 ' + '、'.join(SEGS)),
            (f'{c("mi")}+{c("nu")}-1>{N_MON}', '注意：摊销超过这套账的月份（后面的不算）'),
            (f'N({c("amt")})<0', '注意：金额是负数（冲减费用）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, FY_HIDDEN, {'tip': GEN, 'seq': INT})
    finish(ws, C, FY_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{r1}', warn=True)
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    print_to_last(ws, [C['date'], C['amt']], C['flag'], last)


# ===================================================================== 往来调整
def build_wt(ws):
    C = WTc
    r1 = PHYS[WT]
    last = list_sheet(ws, WT_SPEC, C, WT_INPUT + ['seg'], WT_HIDDEN, r1, f'{CO} · 往来调整（不经过账户的冲抵）',
                      '不动钱、只冲往来的：押金抵应收（客户的押金抵他欠的租金、货款）、销售折让（少收客户的）、坏账核销（收不回来的）、供应商折让'
                      '（供应商少收的，冲成本）、应付核销（不用付了，算营业外收入）、押金没收转收入。金额填正数，板块淡绿＝按类型。',
                      {'date': 11, 'seq': 6, 'kind': 13, 'party': 16, 'amt': 12, 'seg': 7, 'note': 28, 'tip': 40}, 'C4', TAB_BLUE,
                      note_h=50, hdr_h=46, fmts={'date': DATE_CN, 'amt': MONEY})
    inputs = [C[k] for k in WT_INPUT]
    for r in light_rows(WT):
        c = lambda k: f'{C[k]}{r}'
        ki = c('kind_i')
        calc_cell(ws, r, C['seg'], f'=IF({ki}>0,{chooser(WT_SEG, ki)},"")', GEN)
        sgc = seg_code(c('seg'))
        dflt = 'CHOOSE({},{})'.format(ki, ','.join(str(SEGS.index(x) + 1 if x else 0) for x in WT_SEG))
        f = {'flag': flag_f(r, inputs),
             'seq': f'=IF({c("flag")}=0,"",COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1))',
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("party"))})',
             'kind_i': '=' + code_of(c('kind'), WT_KINDS),
             'seg_i': f'=IF({ki}<=1,0,IF({sgc}=0,{dflt},{sgc}))'}
        f['ok'] = (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},{ki}>0,{c("p")}>0,ISNUMBER({c("amt")}),N({c("amt")})>0,'
                   f'OR({ki}=1,{c("seg_i")}>0)),1,0)')
        f['tip'] = codechain(date_rows(WT, c('du'), c('mi'), c('date')) + [
            (f'{ki}=0', '没选类型'), (f'{ki}<0', '类型只选 ' + '、'.join(WT_KINDS)),
            (f'{tr(c("party"))}=""', '没填往来单位'), (f'{c("p")}<0', '往来单位不在【往来单位】或那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'N({c("amt")})<=0', '金额填正数'),
            (f'AND({ki}>1,{c("seg_i")}<0)', '板块只选 ' + '、'.join(SEGS))], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, WT_HIDDEN, {'tip': GEN, 'seq': INT})
    finish(ws, C, WT_HIDDEN, C['tip'], r1, last)
    dv(ws, ','.join(WT_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{r1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    print_to_last(ws, [C['date'], C['amt']], C['flag'], last)


# ===================================================================== 工资表
def build_gz(ws):
    C = GZc
    r1 = PHYS[GZ]
    last = list_sheet(ws, GZ_SPEC, C, GZ_INPUT + ['base', 'ssp', 'ssc'], GZ_HIDDEN, r1, f'{CO} · 工资表（一人一月一行）',
                      '每个月每个人一行：工资月份（那个月任一天）、员工，基本工资、社保淡绿＝员工表的。提成不用填：报表本按业绩自动算、月底自动计提'
                      '（【员工业绩】【工资汇总】看得到），这里的应发、实发不含自动提成；提成要另外加减的填「提成调整」。工资算在工资月份，发工资在'
                      '【资金台账】记（发工资，员工栏填他；工资、提成一起发），交社保个税记「交社保个税」。同一个人同一个月只认上面那一行。',
                      {'month': 13, 'seq': 6, 'emp': 10, 'base': 11, 'allow': 10, 'bonus': 10, 'cadj': 11, 'ded': 9, 'gross': 12, 'ssp': 10,
                       'tax': 9, 'net': 12, 'ssc': 10, 'note': 16, 'tip': 40}, 'D4', TAB_BLUE, note_h=50, hdr_h=58,
                      fmts={'month': MONTH_CN, 'allow': MONEY, 'bonus': MONEY, 'cadj': MONEY, 'ded': MONEY, 'tax': MONEY})
    inputs = [C[k] for k in GZ_INPUT]
    for r in light_rows(GZ):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        e = c('e')
        for k, name in (('base', '员工基本工资'), ('ssp', '员工社保个人'), ('ssc', '员工社保公司')):
            calc_cell(ws, r, C[k], f'=IF({e}>0,N(INDEX({name},{e})),"")', MONEY)
        nums = amt_ok(*(c(k) for k in ('base', 'allow', 'bonus', 'cadj', 'ded', 'ssp', 'tax', 'ssc')))
        f = {'flag': flag_f(r, inputs),
             'seq': f'=IF({c("flag")}=0,"",COUNTIF(${C["flag"]}${HR}:{C["flag"]}{r},1))',
             'du': f'=IF({c("flag")}=0,0,{dday(c("month"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'e': f'=IF({c("flag")}=0,0,{vidx("员工", c("emp"))})',
             'gross': f'=IF({c("flag")}=0,"",N({c("base")})+N({c("allow")})+N({c("bonus")})+N({c("cadj")})-N({c("ded")}))',
             'net': f'=IF({c("flag")}=0,"",N({c("gross")})-N({c("ssp")})-N({c("tax")}))',
             'seg_i': f'=IF({e}>0,INDEX(员工板块码,{e}),0)',
             'to_i': f'=IF({e}>0,INDEX(员工计入码,{e}),0)',
             'kx': f'=IF(AND({e}>0,{c("mi")}>0),{e}*1000+{c("mi")},0)'}
        dup = f'AND({c("kx")}>0,COUNTIF({col("kx")},{c("kx")})>1)'
        f['ok'] = f'=IF(AND({c("du")}>0,{c("mi")}>=1,{c("mi")}<={N_MON},{e}>0,{nums},NOT({dup})),1,0)'
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",{c("du")}=0)', DATE_BAD), (f'{c("du")}=0', '没填工资月份'),
            (f'{c("mi")}<1', '工资月份在开账以前（不算）'), (f'{c("mi")}>{N_MON}', MON_MSG),
            (f'{tr(c("emp"))}=""', '没填员工'), (f'{e}<0', '员工不在【员工】或那一行有问题'),
            (f'NOT({nums})', '工资、社保、个税要填数字'),
            (dup, '这个人这个月上面已经有一行了（只认上面那一行）'),
            (f'N({c("net")})<0', '注意：实发是负数')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GZ_HIDDEN, {'tip': GEN, 'seq': INT, 'gross': MONEY, 'net': MONEY})
    finish(ws, C, GZ_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_员工', f'{C["emp"]}{R0}:{C["emp"]}{r1}', warn=True)
    print_to_last(ws, [C['month'], C['emp']], C['flag'], last)


# ===================================================================== 手工凭证
AUX_CODE = {'h': 1, 'unit': 1, 'unit0': 2, '': 0, 'seg': 3}


def build_sg(ws):
    C = SGc
    r1 = PHYS[SG]
    last = list_sheet(ws, SG_SPEC, C, SG_INPUT, SG_HIDDEN, r1, f'{CO} · 手工凭证（别的表记不了的分录）',
                      '计提税费、更正、重分类这种：一行一个分录（日期、凭证号＝这个月第几号、摘要、科目、借方或贷方）。同一个月同一个凭证号的几行是一张凭证，'
                      '借方合计要等于贷方合计，不平的整张不算。往来科目要填往来单位，损益科目选板块（空＝公共）。钱的进出记在【资金台账】，'
                      '不要在这里记银行、现金。',
                      {'date': 11, 'vno': 9, 'memo': 22, 'km': 26, 'party': 14, 'seg': 7, 'dr': 12, 'cr': 12, 'note': 16, 'tip': 40}, 'D4',
                      TAB_BLUE, note_h=50, hdr_h=46, fmts={'date': DATE_CN, 'vno': INT, 'dr': MONEY, 'cr': MONEY})
    inputs = [C[k] for k in SG_INPUT]
    aux = 'CHOOSE({},{})'.format('{ko}', ','.join(str(AUX_CODE[a]) for _t, _k, a in SG_KM))
    for r in light_rows(SG):
        c = lambda k: f'{C[k]}{r}'
        col = lambda k: f'${C[k]}${HR}:{C[k]}{r}'
        ko = c('ko')
        ax = aux.format(ko=f'MAX(1,{ko})')
        sgc = seg_code(c('seg'))
        nums = amt_ok(c('dr'), c('cr'))
        one = f'(N({c("dr")})<>0)+(N({c("cr")})<>0)=1'
        unit_ok = f'OR({ax}=0,{ax}=3,AND({ax}=1,{c("p")}>0),AND({ax}=2,{c("p")}>=0))'
        f = {'flag': flag_f(r, inputs),
             'du': f'=IF({c("flag")}=0,0,{dday(c("date"))})',
             'mi': f'=IF({c("du")}=0,0,{mon(c("du"))})',
             'ko': f'=IF({tr(c("km"))}="",0,IFERROR(MATCH({tr(c("km"))},手工科目,0),-1))',
             'p': f'=IF({c("flag")}=0,0,{vidx("单位", c("party"))})',
             'seg_i': f'=IF(AND({ko}>0,{ax}=3),IF({sgc}=0,3,{sgc}),0)',
             'amt': f'=IF({c("flag")}=0,0,N({c("dr")})-N({c("cr")}))',
             'rok': (f'=IF(AND({c("du")}>=开账日,{c("mi")}<={N_MON},ISNUMBER({c("vno")}),N({c("vno")})>=1,N({c("vno")})<=999,'
                     f'INT(N({c("vno")}))=N({c("vno")}),{ko}>0,{unit_ok},{c("seg_i")}>=0,{nums},{one}),1,0)'),
             'gk': f'=IF(AND({c("du")}>0,ISNUMBER({c("vno")}),N({c("vno")})>=1),{c("mi")}*1000+INT(N({c("vno")})),0)'}
        f['gsum'] = f'=IF({c("gk")}=0,0,ROUND(SUMIFS({whole(SG, C["amt"])},{whole(SG, C["gk"])},{c("gk")}),2))'
        f['gbad'] = f'=IF({c("gk")}=0,0,COUNTIFS({whole(SG, C["gk"])},{c("gk")},{whole(SG, C["rok"])},0))'
        f['ok'] = f'=IF(AND({c("rok")}=1,ABS({c("gsum")})<0.005,{c("gbad")}=0),1,0)'
        f['ln'] = f'=IF({c("ok")}=1,COUNTIFS({col("gk")},{c("gk")}),0)'
        f['tip'] = codechain(date_rows(SG, c('du'), c('mi'), c('date')) + [
            (f'NOT(ISNUMBER({c("vno")}))', '凭证号要填数字（这个月第几号）'),
            (f'OR(N({c("vno")})<1,N({c("vno")})>999,INT(N({c("vno")}))<>N({c("vno")}))', '凭证号填 1～999 的整数'),
            (f'{tr(c("km"))}=""', '没选科目'), (f'{ko}<0', '科目从下拉选'),
            (f'AND({ax}=1,{tr(c("party"))}="")', '这个科目要填往来单位'), (f'{c("p")}<0', '往来单位不在【往来单位】或那一行有问题'),
            (f'{c("seg_i")}<0', '板块只选 ' + '、'.join(SEGS)),
            (f'NOT({nums})', '借方、贷方要填数字'), (f'NOT({one})', '借方、贷方只填一个（不是 0）'),
            (f'ABS({c("gsum")})>=0.005', '这张凭证（同月同号的几行）借贷不平，整张不算'),
            (f'{c("gbad")}>0', '这张凭证别的行有红字，整张不算'),
            (f'{tr(c("memo"))}=""', '注意：没填摘要'),
            (f'AND({ax}=0,{tr(c("party"))}<>"")', '注意：这个科目不用往来单位（不算）'),
            (f'AND({ax}<>3,{tr(c("seg"))}<>"")', '注意：只有损益科目才用板块（不算）')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, SG_HIDDEN, {'tip': GEN, 'amt': MONEY, 'gsum': MONEY})
    finish(ws, C, SG_HIDDEN, C['tip'], r1, last)
    dv(ws, '=L_手工科目', f'{C["km"]}{R0}:{C["km"]}{r1}')
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
    dv(ws, ','.join(SEGS), f'{C["seg"]}{R0}:{C["seg"]}{r1}')
    print_to_last(ws, [C['date'], C['km']], C['flag'], last)
