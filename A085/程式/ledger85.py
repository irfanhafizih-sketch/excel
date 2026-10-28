"""A085 report book, hidden 底稿 sheets.
项目底稿: one row per 项目台账 row: 已收、成本（按来源）、已确认收入、应收（负＝预收）、未完工成本 at 月末, 年初 and 开账; this month / year;
          the 完工结算损益表 period; list flags and running counts (k-th listed = MATCH(k, 累计, 0)); the dropdown list.
单位底稿: one row per 往来单位: 应付（正＝我们欠他，负＝预付）、质保金、其他往来 at 年初 / 月初 / 月末, this month / year, invoices.
月度底稿: row 0 = from 开账 to the day before 年初, rows 1..12 = the months of the 首页 year: every line of the 利润表.
借款底稿: one row per loan: month-end balances of the 首页 year, interest accrued (按月计提: 月末余额×年利率÷12), paid, owed.
结算底稿: sort keys (date×10000 + row) of the rows on the 完工结算单 (增减项, 收款) and on the 项目成本明细 (材料, 工费, 扣款,
          项目费用, 提成).
对账底稿: sort keys of the rows on the 往来对账单 (date×100000 + offset + row; 材料采购 0, 项目工费 5000, 供应商扣款 8000, 资金台帐 9000)."""
from rbase85 import *

DZ_OFF = {'cg': 0, 'gf': 5000, 'kk': 8000, 'zj': 9000}
assert N_CG <= 5000 and N_GF <= 3000 and N_KK <= 1000 and N_ZJ <= 6000 * 1 and 9000 + N_ZJ < 100000

XMD_COLS = [('i', '序'), ('name', '项目'), ('cus', '客户'), ('no', '合同编号'), ('sign', '签单日期'), ('mode', '装修方式'),
            ('designer', '设计师'), ('manager', '客户经理'), ('pm', '项目经理'), ('tel', '电话'), ('price', '合同造价'), ('dfee', '设计费'),
            ('std', '标准产值'), ('disc', '优惠合计'), ('start', '开工日期'), ('done', '完工日期'), ('sd', '确认日'), ('inv', '要票'),
            ('base', '合同＋设计费'), ('rec0', '开账前已收'), ('c0', '开账前成本'),
            ('chg', '增减项（到月末）'), ('rcv', '已收（到月末）'), ('mat', '材料'), ('lab', '工费'), ('ded', '扣款冲减'), ('exp', '项目费用'),
            ('com', '提成'), ('pm_mat', '主辅材未付（参考）'), ('pm_lab', '施工费未付（参考）'), ('cost', '成本合计（到月末）'), ('total', '应收总额（到月末）'), ('recog', '已确认收入'), ('ar', '应收余额（负＝预收）'),
            ('wip', '未完工成本'), ('st', '状态码（月末）'),
            ('chg_y0', '增减项（年初）'), ('rcv_y0', '已收（年初）'), ('cost_y0', '成本（年初）'), ('ar_y0', '应收（年初）'), ('wip_y0', '未完工（年初）'),
            ('ar_o', '应收（开账）'), ('wip_o', '未完工（开账）'),
            ('rcv_m', '本月收款'), ('rcv_y', '本年收款'), ('inv_m1', '已开票（到月末）'), ('inv_m', '本月开票'), ('last_rcv', '最近收款'),
            ('days', '完工天数'), ('act_xh', '列项目汇总'), ('k_xh', '累计·项目汇总'), ('act_ys', '列应收'), ('k_ys', '累计·应收'),
            ('act_fp', '列发票'), ('k_fp', '累计·发票'),
            ('in_ws', '期间完工'), ('w_chg', '增减项（止）'), ('w_mat', '材料（止）'), ('w_lab', '工费（止）'), ('w_ded', '扣款（止）'),
            ('w_exp', '项目费用（止）'), ('w_com', '提成（止）'), ('k_ws', '累计·完工'), ('kx', '累计·名称'), ('dd', '项目下拉')]
XMDc = cols_of(XMD_COLS)
XMD_TEXT = {'name', 'cus', 'no', 'mode', 'designer', 'manager', 'pm', 'tel', 'dd'}
XMD_DATE = {'sign', 'start', 'done', 'sd', 'last_rcv'}
XMD_INT = {'i', 'inv', 'st', 'days', 'act_xh', 'k_xh', 'act_ys', 'k_ys', 'act_fp', 'k_fp', 'in_ws', 'k_ws', 'kx'}

DWD_COLS = [('i', '序'), ('name', '名称'), ('type_i', '类型码'), ('cat', '材料类别'), ('contact', '联系人'), ('phone', '电话'),
            ('bank', '开户行及账号'), ('apo', '期初应付净额'), ('ret0', '期初质保金'), ('o0', '期初其他往来'),
            ('py', '年初前应付变动'), ('pm', '月初前应付变动'), ('ret_py', '年初前质保金变动'), ('ret_p1', '到月末质保金变动'),
            ('o_py', '年初前其他往来变动'), ('o_p1', '到月末其他往来变动'),
            ('m_pur', '本月采购'), ('m_lab', '本月工费'), ('m_ded', '本月扣款'), ('m_pay', '本月付款'), ('m_ret', '本月质保金变动'),
            ('m_o', '本月其他往来变动'), ('y_pur', '本年采购'), ('y_lab', '本年工费'), ('y_ded', '本年扣款'), ('y_pay', '本年付款'),
            ('ap_y0', '年初应付'), ('ap_m0', '月初应付'), ('ap_m1', '月末应付'), ('ret_y0', '年初质保金'), ('ret_m1', '月末质保金'),
            ('o_y0', '年初其他往来'), ('o_m1', '月末其他往来'), ('apx_y0', '年初应付（含负质保金）'), ('retp_y0', '年初质保金（正）'),
            ('apx_m1', '月末应付（含负质保金）'), ('retp_m1', '月末质保金（正）'),
            ('inv_need', '要票的采购（到月末）'), ('inv_got', '已收票（到月末）'), ('inv_m', '本月收票'), ('last_pay', '最近付款'),
            ('act_yf', '列应付'), ('k_yf', '累计·应付'), ('act_fp', '列发票'), ('k_fp', '累计·发票'), ('ka', '累计·名称'), ('dd', '单位下拉')]
DWDc = cols_of(DWD_COLS)
DWD_TEXT = {'name', 'cat', 'contact', 'phone', 'bank', 'dd'}
DWD_DATE = {'last_pay'}
DWD_INT = {'i', 'type_i', 'act_yf', 'k_yf', 'act_fp', 'k_fp', 'ka'}

YDD_COLS = [('m', '月'), ('d0', '起'), ('d1', '止'), ('rv_base', '完工项目合同＋设计费'), ('rv_chg', '增减项'), ('rv', '工程收入（完工结算）'),
            ('ko', '供应商扣款收入'), ('oi', '其他业务收入'), ('sales', '营业收入'),
            ('c_mat', '材料'), ('c_lab', '项目工费'), ('c_exp', '项目费用'), ('c_com', '提成（项目）'), ('c_ded', '供应商扣款冲减'),
            ('c_c0', '开账前成本'), ('c_wage', '工资（计入营业成本的部门）'), ('cogs', '营业成本'), ('gross', '毛利'),
            ('w1', '工资提成·销售'), ('w2', '工资提成·管理'), ('e_sell', '销售费用'), ('e_admin', '管理费用'), ('e_int', '计提利息'),
            ('e_fee', '收付款手续费'), ('e_fin', '财务费用'), ('e_tax', '税金及附加'), ('op', '营业利润'), ('nin', '营业外收入'),
            ('nout', '营业外支出'), ('pbt', '利润总额'), ('e_it', '所得税'), ('net', '净利润'),
            ('n_done', '完工项目数'), ('n_sign', '签单数'), ('sign_amt', '签单合同额'), ('rcv', '收客户款'), ('pay', '付材料款工费'),
            ('cash_in', '收入（不含内部转账）'), ('cash_out', '支出（不含内部转账）')]
YDDc = cols_of(YDD_COLS)
YDD_N = 13                # row 0 (年前) + 12 months

JKD_COLS = ([('i', '序'), ('no', '借款编号'), ('lender', '出借方'), ('bdate', '借款日期'), ('amt', '合同金额'), ('rate', '年利率'),
             ('due', '到期日'), ('mode', '计提'), ('bal0', '开账时余额'), ('acc_pre', '年前计提利息')]
            + [(f'b{m}', f'{m}月末余额') for m in range(1, 13)] + [(f'a{m}', f'{m}月计提') for m in range(1, 13)]
            + [('bal_y0', '年初余额'), ('bal_m0', '月初余额'), ('lent_m', '本月借入'), ('rep_m', '本月还本'), ('bal_m1', '月末余额'),
               ('lent_y', '本年借入'), ('rep_y', '本年还本'), ('lent_all', '累计借入'), ('paid_y0', '年初前已付利息'), ('paid_y', '本年已付利息'),
               ('paid_m1', '到月末已付利息'), ('acc_y', '本年计提'), ('int_y', '本年利息'), ('due_y0', '年初应付利息'), ('due_m1', '月末应付利息'),
               ('status', '状态'), ('act', '列'), ('k', '累计')])
JKDc = cols_of(JKD_COLS)
JKD_TEXT = {'no', 'lender', 'status'}
JKD_DATE = {'bdate', 'due'}
JKD_INT = {'i', 'mode', 'act', 'k'}


def wrap(name_cell, body):
    return f'=IF({name_cell}="",0,{body})'


def p_moves(r, i, crit):
    """the cost pieces of project i; crit(rng) gives the date criteria"""
    return dict(
        mat=f'SUMIFS({r.cg("net_u")},{r.cg("proj_i")},{i},{crit(r.cg("date_u"))})',
        lab=f'SUMIFS({r.gf("cost_u")},{r.gf("proj_i")},{i},{crit(r.gf("date_u"))})',
        ded=f'SUMIFS({r.kk("cost_u")},{r.kk("proj_i")},{i},{crit(r.kk("date_u"))})',
        exp=f'-SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["项目费用"]},{crit(r.zj("date_u"))})',
        com=f'SUMIFS({r.tc("amt_u")},{r.tc("proj_i")},{i},{crit(r.tc("mu"))})',
    )


def build_xmd(ws, r):
    C = XMDc
    ws['A1'] = '项目底稿（隐藏）：每个项目一行；应收正数＝客户欠我们（完工确认了还没收的），负数＝预收（没完工收的钱）；月份看首页'
    for k, h in XMD_COLS:
        head(ws, 5, C[k], h, helper=True)
    r1 = D0 + N_XM - 1
    for i in range(1, N_XM + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        rng_ = lambda k: f'${C[k]}${D0}:${C[k]}${r1}'
        x = lambda k: f'INDEX({r.xm(k)},{i})'
        n = c('name')
        m1 = p_moves(r, i, lambda rng: upto(rng, '月末'))
        y0 = p_moves(r, i, lambda rng: upto(rng, '年初日'))
        w1 = p_moves(r, i, lambda rng: upto(rng, '结算表止'))
        sd = c('sd')
        f = {
            'i': i,
            'name': f'=IF(N({x("one")})=1,TRIM({x("name")}&""),"")',     # a repeated name: only its first row
            'cus': f'=TRIM({x("cus")}&"")',
            'no': f'=TRIM({x("no")}&"")',
            'sign': f'=IF(ISNUMBER({x("sign")}),INT({x("sign")}),0)',
            'mode': f'=TRIM({x("mode")}&"")',
            'designer': f'=TRIM({x("designer")}&"")',
            'manager': f'=TRIM({x("manager")}&"")',
            'pm': f'=TRIM({x("pm")}&"")',
            'tel': f'=TRIM({x("tel")}&"")',
            'price': f'=N({x("price")})',
            'dfee': f'=N({x("dfee")})',
            'std': f'=N({x("std")})',
            'disc': f'=N({x("d_cash")})+N({x("d_gift")})+N({x("d_extra")})',
            'start': f'=IF(ISNUMBER({x("start")}),INT({x("start")}),0)',
            'done': f'=IF(ISNUMBER({x("done")}),INT({x("done")}),0)',
            'sd': f'=IF({n}="",0,N({x("sd")}))',
            'inv': f'=IF(TRIM({x("inv")}&"")="是",1,0)',
            'base': f'=IF({n}="",0,{c("price")}+{c("dfee")})',
            'rec0': f'=IF({n}="",0,N({x("rec0")}))',
            'c0': f'=IF(OR({n}="",AND({sd}>0,{sd}<开账日期)),0,N({x("cost0")}))',
            'chg': wrap(n, f'SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{i},{upto(r.zx("date_u"), "月末")})'),
            'rcv': wrap(n, f'{c("rec0")}+SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["客户款"]},{upto(r.zj("date_u"), "月末")})'),
            'mat': wrap(n, m1['mat']), 'lab': wrap(n, m1['lab']), 'ded': wrap(n, m1['ded']), 'exp': wrap(n, m1['exp']),
            'com': wrap(n, m1['com']),
            'pm_mat': wrap(n, f'{c("mat")}+SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["材料款"]},{upto(r.zj("date_u"), "月末")})'),
            'pm_lab': wrap(n, f'SUMIFS({r.gf("pay_u")},{r.gf("proj_i")},{i},{upto(r.gf("date_u"), "月末")})+SUMIFS({r.zj("gross")},'
                              f'{r.zj("proj_i")},{i},{r.zj("kind")},{K["工费"]},{upto(r.zj("date_u"), "月末")})'),
            'cost': f'=ROUND({c("c0")}+{c("mat")}+{c("lab")}+{c("ded")}+{c("exp")}+{c("com")},2)',
            'total': f'={c("base")}+{c("chg")}',
            'recog': f'=IF(AND({sd}>0,{sd}<=月末),{c("total")},0)',
            'ar': f'=ROUND({c("recog")}-{c("rcv")},2)',
            'wip': f'=IF(AND({sd}>0,{sd}<=月末),0,{c("cost")})',
            'st': f'=IF({n}="",0,IF(AND({sd}>0,{sd}<=月末),3,IF(AND({c("start")}>0,{c("start")}<=月末),2,1)))',
            'chg_y0': wrap(n, f'SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{i},{upto(r.zx("date_u"), "年初日")})'),
            'rcv_y0': wrap(n, f'{c("rec0")}+SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["客户款"]},'
                              f'{upto(r.zj("date_u"), "年初日")})'),
            'cost_y0': wrap(n, f'ROUND({c("c0")}+{y0["mat"]}+{y0["lab"]}+{y0["ded"]}+{y0["exp"]}+{y0["com"]},2)'),
            'ar_y0': f'=ROUND(IF(AND({sd}>0,{sd}<=年初日),{c("base")}+{c("chg_y0")},0)-{c("rcv_y0")},2)',
            'wip_y0': f'=IF(AND({sd}>0,{sd}<=年初日),0,{c("cost_y0")})',
            'ar_o': wrap(n, f'ROUND(IF(AND({sd}>0,{sd}<开账日期),{c("base")}+SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{i},'
                            f'{before(r.zx("date_u"), "开账日期")}),0)-{c("rec0")},2)'),
            'wip_o': f'={c("c0")}',
            'rcv_m': wrap(n, f'SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["客户款"]},{per(r.zj("date_u"), "月初", "月末")})'),
            'rcv_y': wrap(n, f'SUMIFS({r.zj("gross")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["客户款"]},{per(r.zj("date_u"), "年初", "月末")})'),
            'inv_m1': wrap(n, f'SUMIFS({r.xp("amt_u")},{r.xp("proj_i")},{i},{upto(r.xp("date_u"), "月末")})'),
            'inv_m': wrap(n, f'SUMIFS({r.xp("amt_u")},{r.xp("proj_i")},{i},{per(r.xp("date_u"), "月初", "月末")})'),
            'last_rcv': wrap(n, f'_xlfn.MAXIFS({r.zj("date_u")},{r.zj("proj_i")},{i},{r.zj("kind")},{K["客户款"]},{upto(r.zj("date_u"), "月末")})'),
            'days': f'=IF({c("st")}=3,月末-{sd},0)',
            'act_xh': (f'=IF(AND({n}<>"",OR({c("sign")}=0,{c("sign")}<=月末),OR({sd}=0,{sd}>=年初,ABS({c("ar")})>0.005,{c("rcv_y")}<>0)),1,0)'),
            'k_xh': f'={prev("k_xh")}+{c("act_xh")}',
            'act_ys': f'=IF(AND({n}<>"",{c("ar")}>0.005),1,0)',
            'k_ys': f'={prev("k_ys")}+{c("act_ys")}',
            'act_fp': (f'=IF(AND({n}<>"",OR({c("inv")}=1,ABS({c("inv_m1")})>0.005),OR({c("sign")}=0,{c("sign")}<=月末),'
                       f'NOT(AND({sd}>0,{sd}<年初,ABS({c("total")}-{c("inv_m1")})<=0.005,ABS({c("rcv")}-{c("inv_m1")})<=0.005))),1,0)'),
            'k_fp': f'={prev("k_fp")}+{c("act_fp")}',
            'in_ws': f'=IF(AND({n}<>"",{sd}>=MAX(开账日期,结算表起),{sd}<=结算表止),1,0)',
            'w_chg': f'=IF({c("in_ws")}=0,0,SUMIFS({r.zx("amt_u")},{r.zx("proj_i")},{i},{upto(r.zx("date_u"), "结算表止")}))',
            'w_mat': f'=IF({c("in_ws")}=0,0,{w1["mat"]})', 'w_lab': f'=IF({c("in_ws")}=0,0,{w1["lab"]})',
            'w_ded': f'=IF({c("in_ws")}=0,0,{w1["ded"]})', 'w_exp': f'=IF({c("in_ws")}=0,0,{w1["exp"]})',
            'w_com': f'=IF({c("in_ws")}=0,0,{w1["com"]})',
            'k_ws': f'={prev("k_ws")}+{c("in_ws")}',
            'kx': f'={prev("kx")}+IF({n}<>"",1,0)',
            'dd': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("kx")},0))&"","")',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in XMD_TEXT else DATE if k in XMD_DATE else INT if k in XMD_INT else MONEY)
    for k, _ in XMD_COLS:
        nm(f'xmd_{k}', loc(ws.title, C[k], D0, r1))
    nm('xmd_list', f"OFFSET('{ws.title}'!${C['dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['kx']}${D0}:${C['kx']}${r1})),1)")
    widths(ws, {C['name']: 16})


def u_moves(r, i, crit):
    """the pieces that move one unit's 应付 (ap), 质保金 (ret) and 其他往来 (o); crit(rng) gives the date criteria"""
    zg = lambda kind: f'SUMIFS({r.zj("gross")},{r.zj("unit_i")},{i},{r.zj("kind")},{kind},{crit(r.zj("date_u"))})'
    return dict(
        pur=f'SUMIFS({r.cg("net_u")},{r.cg("sup_i")},{i},{crit(r.cg("date_u"))})',
        lab=f'SUMIFS({r.gf("pay_u")},{r.gf("unit_i")},{i},{crit(r.gf("date_u"))})',
        ded=f'SUMIFS({r.kk("amt_u")},{r.kk("unit_i")},{i},{crit(r.kk("date_u"))})',
        pay=f'-{zg(K["材料款"])}-{zg(K["工费"])}',
        ret=(f'SUMIFS({r.gf("ret_u")},{r.gf("unit_i")},{i},{crit(r.gf("date_u"))})+SUMIFS({r.kk("ret_u")},{r.kk("unit_i")},{i},'
             f'{crit(r.kk("date_u"))})+{zg(K["质保金"])}'),
        o=f'-{zg(K["往来"])}',
    )


def ap_delta(m):
    return f'{m["pur"]}+{m["lab"]}-{m["ded"]}-({m["pay"]})'


def build_dwd(ws, r):
    C = DWDc
    ws['A1'] = '单位底稿（隐藏）：每个往来单位一行；应付正数＝我们欠他，负数＝我们预付；质保金＝扣着他的；其他往来正数＝他欠我们；月份看首页'
    for k, h in DWD_COLS:
        head(ws, 5, C[k], h, helper=True)
    r1 = D0 + N_DW - 1
    for i in range(1, N_DW + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        rng_ = lambda k: f'${C[k]}${D0}:${C[k]}${r1}'
        x = lambda k: f'INDEX({r.dw(k)},{i})'
        n = c('name')
        py = u_moves(r, i, lambda rng: before(rng, '年初'))
        pm = u_moves(r, i, lambda rng: before(rng, '月初'))
        p1 = u_moves(r, i, lambda rng: upto(rng, '月末'))
        mo = u_moves(r, i, lambda rng: per(rng, '月初', '月末'))
        yr = u_moves(r, i, lambda rng: per(rng, '年初', '月末'))
        f = {
            'i': i,
            'name': f'=IF(N({x("one")})=1,TRIM({x("name")}&""),"")',     # a repeated name: only its first row
            'type_i': f'=N({x("type_i")})',
            'cat': f'=TRIM({x("cat")}&"")',
            'contact': f'=TRIM({x("contact")}&"")',
            'phone': f'=TRIM({x("phone")}&"")',
            'bank': f'=TRIM({x("bank")}&"")',
            'apo': f'=IF({n}="",0,N({x("apo")}))',
            'ret0': f'=IF({n}="",0,N({x("ret0")}))',
            'o0': f'=IF({n}="",0,N({x("o0")}))',
            'py': wrap(n, ap_delta(py)), 'pm': wrap(n, ap_delta(pm)),
            'ret_py': wrap(n, py['ret']), 'ret_p1': wrap(n, p1['ret']),
            'o_py': wrap(n, py['o']), 'o_p1': wrap(n, p1['o']),
            'm_pur': wrap(n, mo['pur']), 'm_lab': wrap(n, mo['lab']), 'm_ded': wrap(n, mo['ded']), 'm_pay': wrap(n, mo['pay']),
            'm_ret': wrap(n, mo['ret']), 'm_o': wrap(n, mo['o']),
            'y_pur': wrap(n, yr['pur']), 'y_lab': wrap(n, yr['lab']), 'y_ded': wrap(n, yr['ded']), 'y_pay': wrap(n, yr['pay']),
            'ap_y0': f'=ROUND({c("apo")}+{c("py")},2)',
            'ap_m0': f'=ROUND({c("apo")}+{c("pm")},2)',
            'ap_m1': f'=ROUND({c("ap_m0")}+{c("m_pur")}+{c("m_lab")}-{c("m_ded")}-{c("m_pay")},2)',
            'ret_y0': f'=ROUND({c("ret0")}+{c("ret_py")},2)',
            'ret_m1': f'=ROUND({c("ret0")}+{c("ret_p1")},2)',
            'o_y0': f'=ROUND({c("o0")}+{c("o_py")},2)',
            'o_m1': f'=ROUND({c("o0")}+{c("o_p1")},2)',
            'apx_y0': f'={c("ap_y0")}+MIN(0,{c("ret_y0")})',
            'retp_y0': f'=MAX(0,{c("ret_y0")})',
            'apx_m1': f'={c("ap_m1")}+MIN(0,{c("ret_m1")})',
            'retp_m1': f'=MAX(0,{c("ret_m1")})',
            'inv_need': wrap(n, f'SUMIFS({r.cg("net_u")},{r.cg("sup_i")},{i},{r.cg("inv_u")},1,{upto(r.cg("date_u"), "月末")})'),
            'inv_got': wrap(n, f'SUMIFS({r.jp("amt_u")},{r.jp("unit_i")},{i},{upto(r.jp("date_u"), "月末")})'),
            'inv_m': wrap(n, f'SUMIFS({r.jp("amt_u")},{r.jp("unit_i")},{i},{per(r.jp("date_u"), "月初", "月末")})'),
            'last_pay': wrap(n, f'_xlfn.MAXIFS({r.zj("date_u")},{r.zj("unit_i")},{i},{r.zj("kind")},">={K["材料款"]}",'
                                f'{r.zj("kind")},"<={K["质保金"]}",{upto(r.zj("date_u"), "月末")})'),
            'act_yf': (f'=IF(AND({n}<>"",OR(ABS({c("ap_y0")})+ABS({c("ap_m1")})+ABS({c("ret_y0")})+ABS({c("ret_m1")})+ABS({c("o_y0")})'
                       f'+ABS({c("o_m1")})>0.005,{c("y_pur")}<>0,{c("y_lab")}<>0,{c("y_ded")}<>0,{c("y_pay")}<>0)),1,0)'),
            'k_yf': f'={prev("k_yf")}+{c("act_yf")}',
            'act_fp': f'=IF(AND({n}<>"",OR(ABS({c("inv_need")})>0.005,ABS({c("inv_got")})>0.005)),1,0)',
            'k_fp': f'={prev("k_fp")}+{c("act_fp")}',
            'ka': f'={prev("ka")}+IF({n}<>"",1,0)',
            'dd': f'=IFERROR(INDEX({rng_("name")},MATCH({i},{rng_("ka")},0))&"","")',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in DWD_TEXT else DATE if k in DWD_DATE else INT if k in DWD_INT else MONEY)
    for k, _ in DWD_COLS:
        nm(f'dwd_{k}', loc(ws.title, C[k], D0, r1))
    nm('dwd_list', f"OFFSET('{ws.title}'!${C['dd']}${D0},0,0,MAX(1,MAX('{ws.title}'!${C['ka']}${D0}:${C['ka']}${r1})),1)")
    widths(ws, {C['name']: 16})


def build_jkd(ws, r):
    C = JKDc
    ws['A1'] = '借款底稿（隐藏）：每笔借款一行；按月计提的每月利息＝月末余额×年利率÷12（开账那个月起）；年份、月份看首页'
    for k, h in JKD_COLS:
        head(ws, 5, C[k], h, helper=True)
    r1 = D0 + N_JK - 1
    zj = r.zj
    for i in range(1, N_JK + 1):
        rr = D0 + i - 1
        c = lambda k: f'{C[k]}{rr}'
        prev = lambda k: '0' if i == 1 else f'{C[k]}{rr - 1}'
        x = lambda k: f'INDEX({r.jk(k)},{i})'
        n = c('no')
        g = lambda kind, crit: f'SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{kind},{crit})'
        f = {
            'i': i,
            'no': f'=TRIM({x("no")}&"")',
            'lender': f'=TRIM({x("lender")}&"")',
            'bdate': f'=IF(ISNUMBER({x("bdate")}),INT({x("bdate")}),0)',
            'amt': f'=N({x("amt")})',
            'rate': f'=N({x("rate")})',
            'due': f'=IF(ISNUMBER({x("due")}),INT({x("due")}),0)',
            'mode': f'=IF({n}="",0,N({x("mode_i")}))',
            'bal0': f'=IF({n}="",0,N({x("bal0")}))',
            'acc_pre': (f'=IF(OR({c("mode")}=0,年前月序<1),0,{c("rate")}/12*({c("bal0")}*年前月序+SUMPRODUCT(({zj("loan_i")}={i})'
                        f'*({zj("kind")}={K["借款本金"]})*({zj("mi")}<=年前月序)*{zj("gross")}*(年前月序+1-{zj("mi")}))))'),
        }
        for m in range(1, 13):
            me = f'DATE(选年,{m + 1},0)'
            f[f'b{m}'] = (f'=IF(OR({n}="",{me}<开账日期,{me}>计提到),0,{c("bal0")}+{g(K["借款本金"], upto(zj("date_u"), me))})')
            f[f'a{m}'] = f'=IF({c("mode")}=1,{c("rate")}/12*{c(f"b{m}")},0)'
        acc_y = '+'.join(f'IF({m}<=选月,{c(f"a{m}")},0)' for m in range(1, 13))
        f.update({
            'bal_y0': wrap(n, f'{c("bal0")}+{g(K["借款本金"], upto(zj("date_u"), "年初-1"))}'),
            'bal_m0': wrap(n, f'{c("bal0")}+{g(K["借款本金"], upto(zj("date_u"), "月初-1"))}'),
            'lent_m': wrap(n, f'SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},">0",'
                              f'{per(zj("date_u"), "月初", "月末")})'),
            'rep_m': wrap(n, f'-SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},"<0",'
                             f'{per(zj("date_u"), "月初", "月末")})'),
            'bal_m1': f'=ROUND({c("bal_m0")}+{c("lent_m")}-{c("rep_m")},2)',
            'lent_y': wrap(n, f'SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},">0",'
                              f'{per(zj("date_u"), "年初", "月末")})'),
            'rep_y': wrap(n, f'-SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},"<0",'
                             f'{per(zj("date_u"), "年初", "月末")})'),
            'lent_all': wrap(n, f'SUMIFS({zj("gross")},{zj("loan_i")},{i},{zj("kind")},{K["借款本金"]},{zj("gross")},">0",'
                                f'{upto(zj("date_u"), "月末")})'),
            'paid_y0': wrap(n, f'-{g(K["借款利息"], upto(zj("date_u"), "年初-1"))}'),
            'paid_y': wrap(n, f'-{g(K["借款利息"], per(zj("date_u"), "年初", "月末"))}'),
            'paid_m1': f'={c("paid_y0")}+{c("paid_y")}',
            'acc_y': f'={acc_y}',
            'int_y': f'=IF({c("mode")}=1,{c("acc_y")},{c("paid_y")})',
            'due_y0': f'=IF({c("mode")}=1,{c("acc_pre")}-{c("paid_y0")},0)',
            'due_m1': f'=IF({c("mode")}=1,{c("acc_pre")}+{c("acc_y")}-{c("paid_m1")},0)',
            'status': (f'=IF({n}="","",IF(AND({c("bal_m1")}<=0.005,OR({c("bal0")}>0,{c("lent_all")}>0)),"已还清",'
                       f'IF({c("due")}=0,"未到期",IF({c("due")}<=月末,"已到期",IF({c("due")}-月末<=提醒天数,"快到期","未到期")))))'),
            'act': (f'=IF(AND({n}<>"",OR(ABS({c("bal_y0")})>0.005,ABS({c("bal_m1")})>0.005,{c("lent_y")}<>0,{c("rep_y")}<>0,'
                    f'{c("paid_y")}<>0,ABS({c("due_m1")})>0.005)),1,0)'),
            'k': f'={prev("k")}+{c("act")}',
        })
        for k, v in f.items():
            helper(ws, rr, C[k], v, None if k in JKD_TEXT else DATE if k in JKD_DATE else INT if k in JKD_INT
                   else RATE if k == 'rate' else MONEY)
    for k, _ in JKD_COLS:
        nm(f'jkd_{k}', loc(ws.title, C[k], D0, r1))


def build_ydd(ws, r):
    C = YDDc
    ws['A1'] = '月度底稿（隐藏）：第一行＝开账到首页年份年初前一天，下面 12 行＝首页年份每个月；利润表每一行'
    for k, h in YDD_COLS:
        head(ws, 5, C[k], h, helper=True)
    zj = r.zj
    for n_ in range(YDD_N):
        rr = D0 + n_
        c = lambda k: f'{C[k]}{rr}'
        d0, d1 = c('d0'), c('d1')
        P = lambda rng: per(rng, d0, d1)
        pl = lambda item: f'SUMIFS({zj("gross")},{zj("pl_i")},{PL[item]},{P(zj("date_u"))})'
        wage = lambda ln: (f'SUMIFS({r.gz("cost")},{r.gz("line_i")},{ln},{P(r.gz("mu"))})'
                           f'+SUMIFS({r.tc("amt_u")},{r.tc("proj_i")},0,{r.tc("line_i")},{ln},{P(r.tc("rd"))})')
        f = {
            'm': n_,
            'd0': '=开账日期' if n_ == 0 else f'=MAX(开账日期,DATE(选年,{n_},1))',
            'd1': '=年初-1' if n_ == 0 else f'=DATE(选年,{n_ + 1},0)',
            'rv_base': f'=SUMIFS(xmd_base,{P("xmd_sd")})',
            'rv_chg': f'=SUMIFS({r.zx("amt_u")},{P(r.zx("rd"))})',
            'rv': f'={c("rv_base")}+{c("rv_chg")}',
            'ko': f'=SUMIFS({r.kk("inc_u")},{P(r.kk("rd"))})',
            'oi': f'={pl("其他业务收入")}',
            'sales': f'={c("rv")}+{c("ko")}+{c("oi")}',
            'c_mat': f'=SUMIFS({r.cg("net_u")},{P(r.cg("rd"))})',
            'c_lab': f'=SUMIFS({r.gf("cost_u")},{P(r.gf("rd"))})',
            'c_exp': f'=-SUMIFS({zj("gross")},{zj("kind")},{K["项目费用"]},{P(zj("rd"))})',
            'c_com': f'=SUMIFS({r.tc("amt_u")},{r.tc("proj_i")},">0",{P(r.tc("rd"))})',
            'c_ded': f'=SUMIFS({r.kk("cost_u")},{P(r.kk("rd"))})',
            'c_c0': f'=SUMIFS(xmd_c0,{P("xmd_sd")})',
            'c_wage': f'={wage(LINE["营业成本"])}',
            'cogs': f'={c("c_mat")}+{c("c_lab")}+{c("c_exp")}+{c("c_com")}+{c("c_ded")}+{c("c_c0")}+{c("c_wage")}',
            'gross': f'={c("sales")}-{c("cogs")}',
            'w1': f'={wage(LINE["销售费用"])}',
            'w2': f'={wage(LINE["管理费用"])}',
            'e_sell': f'=-{pl("销售费用")}+{c("w1")}',
            'e_admin': f'=-{pl("管理费用")}+{c("w2")}',
            'e_int': '=SUM(jkd_acc_pre)' if n_ == 0 else f'=SUM(jkd_a{n_})',
            'e_fee': f'=SUMIFS({zj("fee_u")},{P(zj("date_u"))})',
            'e_fin': f'=-{pl("财务费用")}+{c("e_fee")}+{c("e_int")}',
            'e_tax': f'=-{pl("税金及附加")}',
            'op': f'={c("gross")}-{c("e_sell")}-{c("e_admin")}-{c("e_fin")}-{c("e_tax")}',
            'nin': f'={pl("营业外收入")}',
            'nout': f'=-{pl("营业外支出")}',
            'pbt': f'={c("op")}+{c("nin")}-{c("nout")}',
            'e_it': f'=-{pl("所得税")}',
            'net': f'={c("pbt")}-{c("e_it")}',
            'n_done': f'=COUNTIFS({P("xmd_sd")})',
            'n_sign': f'=COUNTIFS({P("xmd_sign")})',
            'sign_amt': f'=SUMIFS(xmd_price,{P("xmd_sign")})',
            'rcv': f'=SUMIFS({zj("gross")},{zj("kind")},{K["客户款"]},{P(zj("date_u"))})',
            'pay': f'=-SUMIFS({zj("gross")},{zj("kind")},">={K["材料款"]}",{zj("kind")},"<={K["质保金"]}",{P(zj("date_u"))})',
            'cash_in': f'=SUMIFS({zj("gross")},{zj("gross")},">0",{zj("kind")},"<>{K["内部转账"]}",{P(zj("date_u"))})',
            'cash_out': f'=-SUMIFS({zj("gross")},{zj("gross")},"<0",{zj("kind")},"<>{K["内部转账"]}",{P(zj("date_u"))})',
        }
        for k, v in f.items():
            helper(ws, rr, C[k], v, INT if k in ('m', 'n_done', 'n_sign') else DATE if k in ('d0', 'd1') else MONEY)
    for k, _ in YDD_COLS:
        nm(f'ydd_{k}', loc(ws.title, C[k], D0, D0 + YDD_N - 1))
    ROWS['ydd'] = dict(row0=D0, cols=C)


JSD_SRC = [  # column, entry sheet range prefix, rows, selector, condition (k = entry row number)
    ('A', 'zx', N_ZX, '选结算项目序'), ('B', 'zjr', N_ZJ, '选结算项目序'),
    ('C', 'cg', N_CG, '选成本项目序'), ('D', 'gf', N_GF, '选成本项目序'), ('E', 'kk', N_KK, '选成本项目序'),
    ('F', 'zje', N_ZJ, '选成本项目序'), ('G', 'tc', N_TC, '选成本项目序')]


def build_jsd(ws, r):
    """结算底稿: one column per source; the key of entry row j (date×10000 + j) when it belongs on the statement, else ""."""
    ws['A1'] = '结算底稿（隐藏）：完工结算单（增减项、收款）和项目成本明细（材料、工费、扣款、项目费用、提成）要列的行（排序键＝日期×10000＋行号）'
    assert max(n for _, _, n, _ in JSD_SRC) < 10000
    heads_ = {'A': '增减项', 'B': '收款', 'C': '材料', 'D': '工费', 'E': '扣款', 'F': '项目费用', 'G': '提成'}
    for col_, h in heads_.items():
        head(ws, 5, col_, h, helper=True)
    for col_, src, nrows, sel in JSD_SRC:
        for j in range(1, nrows + 1):
            I = lambda rng: f'INDEX({rng},{j})'
            if src == 'zx':
                f = f'=IF({I(r.zx("proj_i"))}<>{sel},"",IF({I(r.zx("ok"))}=1,{I(r.zx("date_u"))}*10000+{j},""))'
            elif src == 'zjr':
                f = f'=IF({I(r.zj("kind"))}<>{K["客户款"]},"",IF({I(r.zj("proj_i"))}={sel},{I(r.zj("date_u"))}*10000+{j},""))'
            elif src == 'cg':
                f = f'=IF({I(r.cg("proj_i"))}<>{sel},"",IF({I(r.cg("ok"))}=1,{I(r.cg("date_u"))}*10000+{j},""))'
            elif src == 'gf':
                f = f'=IF({I(r.gf("proj_i"))}<>{sel},"",IF(AND({I(r.gf("ok"))}=1,{I(r.gf("ret"))}=0),{I(r.gf("date_u"))}*10000+{j},""))'
            elif src == 'kk':
                f = f'=IF({I(r.kk("proj_i"))}<>{sel},"",IF({I(r.kk("cost_u"))}<>0,{I(r.kk("date_u"))}*10000+{j},""))'
            elif src == 'zje':
                f = f'=IF({I(r.zj("kind"))}<>{K["项目费用"]},"",IF({I(r.zj("proj_i"))}={sel},{I(r.zj("date_u"))}*10000+{j},""))'
            else:
                f = f'=IF({I(r.tc("proj_i"))}<>{sel},"",IF({I(r.tc("ok"))}=1,{I(r.tc("mu"))}*10000+{j},""))'
            helper(ws, D0 + j - 1, col_, f, '0')
        nm(f'jsd_{col_}', loc(ws.title, col_, D0, D0 + nrows - 1))
    widths(ws, {c: 14 for c in heads_})


def build_dzd(ws, r):
    """对账底稿: A = keys of the 往来对账单 rows of the chosen unit and period: 材料采购 rows, then 项目工费, 供应商扣款, 资金台帐
    (材料款、工费、质保金、往来); key = date×100000 + offset + row."""
    ws['A1'] = '对账底稿（隐藏）：往来对账单要列的行（排序键＝日期×100000＋来源＋行号；同一天先采购、工费、扣款，再付款）'
    head(ws, 5, 'A', '往来对账单', helper=True)
    sel, d0, d1 = '选对账单位序', '对账起', '对账止'
    row = D0
    for src, nrows in (('cg', N_CG), ('gf', N_GF), ('kk', N_KK), ('zj', N_ZJ)):
        off = DZ_OFF[src]
        for j in range(1, nrows + 1):
            I = lambda k: f'INDEX({getattr(r, src)(k)},{j})'
            if src == 'cg':
                who, ok = I('sup_i'), f'{I("ok")}=1'
            elif src == 'zj':
                who = I('unit_i')
                ok = (f'OR({I("kind")}={K["材料款"]},{I("kind")}={K["工费"]},{I("kind")}={K["质保金"]},{I("kind")}={K["往来"]})')
            else:
                who, ok = I('unit_i'), f'{I("ok")}=1'
            f = (f'=IF({who}<>{sel},"",IF(AND({ok},{I("date_u")}>={d0},{I("date_u")}<={d1}),{I("date_u")}*100000+{off + j},""))')
            helper(ws, row, 'A', f, '0')
            row += 1
    nm('dzd_key', loc(ws.title, 'A', D0, row - 1))
    widths(ws, {'A': 16})
