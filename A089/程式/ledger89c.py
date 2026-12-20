"""Report book (第四版) hidden 底稿: 库存底稿 (每个商品每个月的一次加权平均，所有商业一起), 商业底稿 (每个商业每个月的商业费用：测算或
费用单，分到每一笔销售的系数), 月度底稿 (利润表每一行 × 开账起每个月). Only products / 商业 in the lists and months up to the last record
compute anything."""
from rbase89 import *
from ledger89a import price_at

SD_FEES = FY_FEES          # 管理费、发票费、高开费1、高开费2、快递费、纸张费


def build_kd(ws, r):
    def row(i, rr, c):
        p = (i - 1) // NM + 1
        k = (i - 1) % NM + 1
        prev = lambda key: f'{KDC[key]}{rr - 1}'
        on = c('on')
        f = {'p': p, 'k': k, 'on': f'=IF(AND(INDEX(sp_first,{p})=1,{k}<=MAX(1,报_lastk)),1,0)'}
        key = p * 100 + k
        if k == 1:
            f['qo'] = f'=IF({on}=1,SUMIF(qk_p,{p},qk_q),0)'
            f['vo'] = f'=IF({on}=1,{c("qo")}*{price_at("cost", str(p), "报_开账日")},0)'
        else:
            f['qo'] = f'=IF({on}=1,{prev("qc")},0)'
            f['vo'] = f'=IF({on}=1,{prev("vc")},0)'
        f['qin'] = f'=IF({on}=1,SUMIF(gm_skm,{key},gm_sq),0)'
        f['vin'] = f'=IF({on}=1,SUMIF(gm_skm,{key},gm_snet),0)'
        back = prev('avg') if k > 1 else '0'
        f['avg'] = (f'=IF({on}=0,0,IF({c("qo")}+{c("qin")}>0,({c("vo")}+{c("vin")})/({c("qo")}+{c("qin")}),IF({c("qin")}>0,'
                    f'{c("vin")}/{c("qin")},IF({back}>0,{back},{price_at("cost", str(p), f"EOMONTH(报_开账日,{k - 1})")}))))')
        f['qout'] = f'=IF({on}=1,SUMIF(xm_skm,{key},xm_qty),0)'
        f['vout'] = f'={c("qout")}*{c("avg")}'
        f['qc'] = f'={c("qo")}+{c("qin")}-{c("qout")}'
        f['vc'] = f'={c("vo")}+{c("vin")}-{c("vout")}'
        return f
    keys = ['p', 'k', 'on', 'qo', 'vo', 'qin', 'vin', 'avg', 'qout', 'vout', 'qc', 'vc']
    global KDC
    KDC = {k: CL(j + 1) for j, k in enumerate(keys)}
    ws.sheet_state = 'hidden'
    table(ws, 'kd', keys, N_SP * NM, row)
    # opening stock value (开账那天): every product's 期初数量 × 开账那天的进货价
    nm('报_期初库存', f"SUMIFS('{KD}'!${KDC['vo']}$2:${KDC['vo']}${N_SP * NM + 1},'{KD}'!${KDC['k']}$2:${KDC['k']}${N_SP * NM + 1},1)")


def build_sd(ws, r):
    def row(i, rr, c):
        b = (i - 1) // NM + 1
        k = (i - 1) % NM + 1
        S = lambda key: f'INDEX(sy_{key},{b})'
        key = b * 100 + k
        f = {'b': b, 'k': k, 'on': f'=IF(AND(INDEX(sy_first,{b})=1,{k}<=MAX(1,报_lastk)),1,0)', 'mend': f'=EOMONTH(报_开账日,{k - 1})'}
        on = f'{c("on")}=1'
        xs = lambda col_: f'SUMIF(xm_sbk,{key},xm_{col_})'
        name = f'INDEX(sy_name,{b})'
        # 管理费基数: 出库金额 (销售的票面) / 进货金额 (采购) / 提款金额 (资金录入收货款、对象填这个商业) / 高开金额 (售价－进价)
        f['b1'] = (f'=IF({on},CHOOSE({S("b1")},{xs("b1")},SUMIF(gm_bk,{key},gm_net),'
                   f'SUMIFS(zm_rcv,zm_ok_obj,{esc(name)},zm_k,{k}),{xs("b1")}),0)')
        f['b2'] = f'=IF({on},{xs("b2")},0)'
        f['b3'] = f'=IF({on},{xs("b3")},0)'
        f['np'] = f'=IF({on},{xs("pf")},0)'
        f['ex'] = f'=IF({on},{xs("exp")},0)'
        f['f1'] = f'={S("r1")}*{c("b1")}'
        f['f2'] = f'={S("r2")}*{c("b2")}'
        b3 = f'MAX(0,{c("b3")})'
        f['f3a'] = f'=IF({S("t3")}>0,MIN({b3},{S("t3")})*{S("r3a")},IF({S("r3b")}>0,0,{b3}*{S("r3a")}))'
        f['f3b'] = f'=IF({S("t3")}>0,MAX(0,{b3}-{S("t3")})*{S("r3b")},{b3}*{S("r3b")})'
        f['f5'] = f'={c("ex")}'
        f['f6'] = f'={S("paper")}*{c("np")}'
        f['calc'] = '=' + '+'.join(c(x) for x in SD_FEES)
        f['er3'] = f'=IF({c("b3")}>0,({c("f3a")}+{c("f3b")})/{c("b3")},0)'
        bk = b * 1000 + k
        for n in SD_FEES:
            f['y' + n] = f'=IF({on},SUMIF(fy_bk,{bk},fy_{n}),0)'
        f['bill'] = f'=IF({on},COUNTIFS(fy_bk,{bk},fy_has,1),0)'
        f['ytot'] = '=' + '+'.join(c('y' + n) for n in SD_FEES)
        f['fee'] = f'=ROUND(IF({c("bill")}>0,{c("ytot")},{c("calc")}),2)'
        f['xcalc'] = f'=IF({on},{xs("feec")},0)'
        f['factor'] = f'=IF({c("xcalc")}>0,{c("fee")}/{c("xcalc")},0)'
        f['unal'] = f'=IF({c("xcalc")}>0,0,{c("fee")})'
        return f
    keys = (['b', 'k', 'on', 'mend', 'b1', 'b2', 'b3', 'np', 'ex'] + SD_FEES + ['calc', 'er3'] + ['y' + n for n in SD_FEES]
            + ['bill', 'ytot', 'fee', 'xcalc', 'factor', 'unal'])
    ws.sheet_state = 'hidden'
    table(ws, 'sd', keys, N_SY * NM, row, fmts={'mend': DATE})


PL_LINES = [  # (name, key, kind) her 营业利润表 lines 1..25
    ('营业收入', 'inc', 'sum'), ('  销售收入', 'sales', None), ('  营业返利', 'rebate', None), ('  其他收入', 'oinc', None),
    ('营业成本', 'cost', 'sum'), ('  物料成本', 'mat', None), ('  配送成本', 'dist', None), ('  返点成本', 'rpt', None),
    ('营业费用', 'exp', 'sum')] + [(f'  {n}', f'e{i}', None) for i, n in enumerate(PL_EXP_ITEMS, 1)] + [
    ('利润总额（亏损以“-”号填列）', 'profit', 'profit')]
GROUPS = {'inc': ['sales', 'rebate', 'oinc'], 'cost': ['mat', 'dist', 'rpt'],
          'exp': [f'e{i}' for i in range(1, len(PL_EXP_ITEMS) + 1)]}


def build_md(ws, r):
    """月度底稿: k = 1..NM (开账那个月＝1)"""
    pli = lambda name: PLI[name]

    def row(i, rr, c):
        k = i
        on = f'{c("on")}=1'
        t = lambda typ: f'SUMIF(tm_tk,{TT[typ] * 100 + k},tm_v)'
        pl = lambda item: f'SUMIF(zm_plk,{pli(item) * 100 + k},zm_plv)'
        f = {'k': k, 'y': f'=YEAR(EOMONTH(报_开账日,{k - 1}))', 'm': f'=MONTH(EOMONTH(报_开账日,{k - 1}))',
             'mend': f'=EOMONTH(报_开账日,{k - 1})', 'on': f'=IF({k}<=MAX(1,报_lastk),1,0)'}
        f['sales'] = f'=IF({on},SUMIF(xm_k,{k},xm_amt)-{t("客户折让")},0)'
        f['rebate'] = f'=IF({on},{pl("营业返利")}+{t("厂家返利")},0)'
        f['oinc'] = f'=IF({on},{pl("其他收入")},0)'
        f['mat'] = f'=IF({on},SUMIF(xm_k,{k},xm_cost),0)'
        f['dist'] = f'=IF({on},SUMIF(sd_k,{k},sd_fee)+{t("商业费用调整")}+{pl("配送成本")},0)'
        f['rpt'] = (f'=IF({on},SUMIF(xm_k,{k},xm_rb)+SUMIF(hm_k,{k},hm_v)+{pl("返点成本")}-{t("业务员扣款")}'
                    f'+{t("业务员补发")},0)')
        for j, n in enumerate(PL_EXP_ITEMS, 1):
            extra = ''
            if n == '薪酬':
                extra = f'+SUMIF(wm_k,{k},wm_v)'
            elif n == '坏账损失':
                extra = f'+{t("坏账核销")}'
            f[f'e{j}'] = f'=IF({on},{pl(n)}{extra},0)'
        for g, ks in GROUPS.items():
            f[g] = '=' + '+'.join(c(x) for x in ks)
        f['profit'] = f'={c("inc")}-{c("cost")}-{c("exp")}'
        # the parts the product / customer tables cannot put on a row (销售毛利 = sales − mat − dist − rpt)
        f['gm'] = f'={c("sales")}-{c("mat")}-{c("dist")}-{c("rpt")}'
        return f
    keys = (['k', 'y', 'm', 'mend', 'on', 'sales', 'rebate', 'oinc', 'mat', 'dist', 'rpt']
            + [f'e{j}' for j in range(1, len(PL_EXP_ITEMS) + 1)] + ['inc', 'cost', 'exp', 'profit', 'gm'])
    ws.sheet_state = 'hidden'
    table(ws, 'md', keys, NM, row, fmts={'mend': DATE})
