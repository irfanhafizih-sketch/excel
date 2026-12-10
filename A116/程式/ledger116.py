"""Report book, hidden part 1: the mirrors (one row per entry row), 列表 (the master lists as text: 往来单位, 员工, 账户, 收支类别) and
月度底稿 (one row per month from 开账: every 利润表 line for 版块一, 版块二, 公共 and 合计, the 公共 share given to the two businesses, the
stock each business holds, the change of the 超市卡 balance owed to card holders)."""
from rbase116 import *


# ===================================================================== mirrors
def build_mirrors(s, r):
    for sh in MIRRORS:
        mirror(s[sh], r, sh)
    mirror_extra(s[LPM], LPM, [('rmo', lambda x: f'=IF({mref(LPM, "hk", x)}>0,MOD({mref(LPM, "hk", x)},1000),0)'),
                               ('hu', lambda x: f'=IF({mref(LPM, "hk", x)}>0,INT({mref(LPM, "hk", x)}/10000),0)')])
    mirror_extra(s[SKM], SKM, [('hu', lambda x: f'=IF({mref(SKM, "hk", x)}>0,INT({mref(SKM, "hk", x)}/10000),0)')])
    mirror_extra(s[CGM], CGM, [('hu', lambda x: f'=IF({mref(CGM, "hk", x)}>0,INT({mref(CGM, "hk", x)}/10000),0)'),
                               ('eu', lambda x: f'=IF({mref(CGM, "ek2", x)}>0,INT({mref(CGM, "ek2", x)}/10000),0)'),
                               ('pend', lambda x: f'={mref(CGM, "amtu", x)}+{mref(CGM, "tpu", x)}'),
                               ('esk', lambda x: f'=IF({mref(CGM, "ek2", x)}>0,{mref(CGM, "du", x)}*100000+{SK_OFF["cg"]}+{x - D0 + 1},0)')])
    mirror_extra(s[ZJM], ZJM, [('hu', lambda x: f'=IF({mref(ZJM, "hk", x)}>0,INT({mref(ZJM, "hk", x)}/10000),0)'),
                               ('pls', lambda x: f'=IF({mref(ZJM, "pk", x)}>0,INT({mref(ZJM, "pk", x)}/100000),0)'),
                               ('eu', lambda x: f'=IF({mref(ZJM, "ek", x)}>0,INT({mref(ZJM, "ek", x)}/10000),0)'),
                               ('esk', lambda x: f'=IF({mref(ZJM, "ek", x)}>0,{mref(ZJM, "du", x)}*100000+{SK_OFF["zj"]}+{x - D0 + 1},0)')])
    mirror_extra(s[TZM], TZM, [('hu', lambda x: f'=IF({mref(TZM, "hk", x)}>0,INT({mref(TZM, "hk", x)}/10000),0)')])
    for sh, p in ((XXM, 'xxm'), (JXM, 'jxm')):
        mirror_extra(s[sh], sh, [('iu', lambda x, sh=sh: f'=IF({mref(sh, "ik", x)}>0,INT({mref(sh, "ik", x)}/10000),0)'),
                                 ('is', lambda x, sh=sh: f'=IF({mref(sh, "ik", x)}>0,MOD(INT({mref(sh, "ik", x)}/1000),10),0)')])


# ===================================================================== 列表（主档的文字）
LBc = dict(j='A', dw='B', dwok='C', dwt='D', dws='E', days='F', yg='H', ygok='I', ygs='J', acc='L', acct='M', acco='N', cat='P', catt='Q',
           catg='R', catok='S')


def build_lb(ws, r):
    C = LBc
    ws['A1'] = '主档的文字（往来单位、员工、资金账户、收支类别；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in C.items():
        helper(ws, 5, col_, k)
    for i in range(N_DW):
        x = D0 + i
        er = R0 + i
        ws.cell(x, 1, i + 1)
        ws[f'{C["dw"]}{x}'] = f'={r.cell(DW, DWc["name"], er)}&""'
        ws[f'{C["dwok"]}{x}'] = f'=N({r.cell(DW, DWc["ok"], er)})'
        ws[f'{C["dwt"]}{x}'] = f'=N({r.cell(DW, DWc["type_i"], er)})'
        ws[f'{C["dws"]}{x}'] = f'=N({r.cell(DW, DWc["seg_i"], er)})'
        ws[f'{C["days"]}{x}'] = f'=N({r.cell(DW, DWc["days_u"], er)})'
    for i in range(N_YG):
        x = D0 + i
        er = R0 + i
        ws[f'{C["yg"]}{x}'] = f'={r.cell(YG, YGc["name"], er)}&""'
        ws[f'{C["ygok"]}{x}'] = f'=N({r.cell(YG, YGc["ok"], er)})'
        ws[f'{C["ygs"]}{x}'] = f'=N({r.cell(YG, YGc["seg_i"], er)})'
    for i in range(N_ACC):
        x = D0 + i
        er = ACC0 + i
        ws[f'{C["acc"]}{x}'] = f'={r.cell(JC, ACCc["name"], er)}&""'
        ws[f'{C["acct"]}{x}'] = f'=N({r.cell(JC, JCh["acctype"], er)})'
        ws[f'{C["acco"]}{x}'] = f'=N({r.cell(JC, ACCc["open"], er)})'
    for i in range(N_CAT):
        x = D0 + i
        er = CAT0 + i
        ws[f'{C["cat"]}{x}'] = f'={r.cell(JC, CATc["name"], er)}&""'
        ws[f'{C["catt"]}{x}'] = f'=N({r.cell(JC, JCh["cattype"], er)})'
        ws[f'{C["catg"]}{x}'] = f'=N({r.cell(JC, JCh["catgs"], er)})'
        ws[f'{C["catok"]}{x}'] = f'=N({r.cell(JC, JCh["catfirst"], er)})'
    for i, f in enumerate(('=版块1', '=版块2', '公共')):
        ws[f'U{D0 + i}'] = f
    nm('版块清单报', loc(LB, 'U', D0, D0 + 2))
    for k, n in (('dw', N_DW), ('dwok', N_DW), ('dwt', N_DW), ('dws', N_DW), ('days', N_DW), ('yg', N_YG), ('ygok', N_YG), ('ygs', N_YG),
                 ('acc', N_ACC), ('acct', N_ACC), ('acco', N_ACC), ('cat', N_CAT), ('catt', N_CAT), ('catg', N_CAT), ('catok', N_CAT)):
        nm(f'lb_{k}', loc(LB, C[k], D0, D0 + n - 1))


# ===================================================================== 月度底稿
BASE_ITEMS = ['r1', 'r2', 'r3', 'r4', 'r5', 'r6', 'c1', 'c2', 'c3', 'c4', 'c5', 'e1', 'e2', 'e3', 'e4', 'e5', 'o1', 'o2', 'o3', 'it']
DERIVED = {'rev': '{r1}+{r2}-{r3}+{r4}-{r5}+{r6}', 'cogs': '{c1}-{c2}+{c3}-{c4}+{c5}', 'gp': '{rev}-{cogs}',
           'op': '{gp}-{e1}-{e2}-{e3}-{e4}-{e5}', 'pbt': '{op}+{o1}+{o2}-{o3}', 'np': '{pbt}-{it}'}
ITEMS = BASE_ITEMS[:6] + ['rev'] + BASE_ITEMS[6:11] + ['cogs', 'gp'] + BASE_ITEMS[11:16] + ['op'] + BASE_ITEMS[16:19] + ['pbt', 'it', 'np']
YC = {}                  # 月度底稿 column of each name


def _base(item, s, m):
    """the formula of one base item for 版块 s in month m (m = the cell with the month number)"""
    zp = lambda g: f'SUMIF(zjm_pk,({s}*100+{g})*1000+{m},zjm_pa)'
    tz = lambda t: f'SUMIF(tzm_ak,({t}*10+{s})*1000+{m},tzm_amtu)'
    biz = s in (1, 2)
    if item == 'r1':
        return f'SUMIF(lpm_rmo,{m},lpm_amtu)' if s == 1 else '0'
    if item == 'r2':
        return f'IF(报_卡收入方式=1,SUMIF(dhm_mi,{m},dhm_amtu),SUMIF(skm_mi,{m},skm_pu))' if s == 2 else '0'
    if item == 'r3':
        return f'IF(报_卡收入方式=1,SUMIF(skm_mi,{m},skm_fu)-SUMIF(skm_mi,{m},skm_pu),0)' if s == 2 else '0'
    if item == 'r4':
        return f'IF(报_卡收入方式=1,{tz(TT["超市卡过期转收入"])},0)' if s == 2 else '0'
    if item == 'r5':
        return tz(TT['销售折让']) if biz else '0'
    if item == 'r6':
        return zp(8)
    if item == 'c1':
        return f'SUMIF(cgm_gk,{s}*1000+{m},cgm_amtu)' if biz else '0'
    if item == 'c2':
        return f'{YC[f"k_{s}"]}{{x}}-{{prevk{s}}}' if biz else '0'
    if item == 'c3':
        return f'SUMIF(cgm_gk,{s}*1000+{m},cgm_tpu)' if biz else '0'
    if item == 'c4':
        return tz(TT['采购返利']) if biz else '0'
    if item == 'c5':
        return zp(1)
    if item == 'e1':
        return f'SUMIF(gzm_wk,{s}*1000+{m},gzm_costu)'
    if item in ('e2', 'e3', 'e4', 'e5'):
        return zp(int(item[1]))
    if item == 'o1':
        return zp(9)
    if item == 'o2':
        return zp(10) + (f'+{tz(TT["应付核销"])}' if biz else '')
    if item == 'o3':
        return zp(6) + (f'+{tz(TT["坏账核销"])}' if biz else '')
    if item == 'it':
        return zp(7)
    raise KeyError(item)


def build_ydd(ws, r):
    YC.clear()
    cols = ['m', 'mon', 'k_1', 'k_2']
    for it in ITEMS:
        for s in (1, 2, 3):
            cols.append(f'{it}_{s}')
        cols.append(f't_{it}')
    cols += ['sh_1', 'sh_2', 'al_1', 'al_2', 'al_3', 'npa_1', 'npa_2', 'npa_3', 'cl', 'kbal']
    for i, k in enumerate(cols):
        YC[k] = CL(1 + i)
    ws['A1'] = '月度底稿：开账起每个月一行（利润表每一行 × 版块一、版块二、公共、合计；别改）'
    ws['A1'].font = F_NOTE
    for k, col_ in YC.items():
        helper(ws, 5, col_, k)
        nm(f'ydd_{k}', loc(YDD, col_, D0, D0 + N_MON - 1))
    # 期初库存、开账时的超市卡余额（兑换时：欠持卡人的）
    helper(ws, 2, 'A', '期初库存')
    for s in (1, 2):
        helper(ws, 2, YC[f'k_{s}'], f'=SUMIFS(qcm_amtu,qcm_it,{QI["库存商品"]},qcm_seg_i,{s})', MONEY)
        nm(f'期初库存{s}', f"'{YDD}'!${YC[f'k_{s}']}$2")
    helper(ws, 3, 'A', '开账时卡余额')
    helper(ws, 3, YC['kbal'], '=SUMIFS(skm_fu,skm_ok,1,skm_mi,"<1")-SUMIFS(skm_preu,skm_ok,1,skm_mi,"<1")', MONEY)
    nm('开账卡余额', f"'{YDD}'!${YC['kbal']}$3")
    for i in range(N_MON):
        x = D0 + i
        m = f'$A{x}'
        ws.cell(x, 1, i + 1)
        ws[f'{YC["mon"]}{x}'] = f'=DATE(YEAR(开账日期),MONTH(开账日期)+{i},1)'
        ws[f'{YC["mon"]}{x}'].number_format = DATE
        for s in (1, 2):
            key = f'{s}*1000+{m}'
            prev = f'期初库存{s}' if i == 0 else f'{YC[f"k_{s}"]}{x - 1}'
            ws[f'{YC[f"k_{s}"]}{x}'] = f'=IF(COUNTIF(kum_key,{key})>0,SUMIF(kum_key,{key},kum_amt),{prev})'
        for s in (1, 2, 3):
            vals = {}
            for it in BASE_ITEMS:
                f = _base(it, s, m)
                if it == 'c2' and s in (1, 2):
                    prev = f'期初库存{s}' if i == 0 else f'{YC[f"k_{s}"]}{x - 1}'
                    f = f.replace('{x}', str(x)).replace(f'{{prevk{s}}}', prev)
                ws[f'{YC[f"{it}_{s}"]}{x}'] = '=' + f
                vals[it] = f'{YC[f"{it}_{s}"]}{x}'
            for it, expr in DERIVED.items():
                ws[f'{YC[f"{it}_{s}"]}{x}'] = '=' + expr.format(**{k: v for k, v in vals.items()})
                vals[it] = f'{YC[f"{it}_{s}"]}{x}'
        for it in ITEMS:
            ws[f'{YC[f"t_{it}"]}{x}'] = '=' + '+'.join(f'{YC[f"{it}_{s}"]}{x}' for s in (1, 2, 3))
        rv = lambda s: f'MAX(0,{YC[f"rev_{s}"]}{x})'
        tot = f'({rv(1)}+{rv(2)})'
        ws[f'{YC["sh_1"]}{x}'] = f'=CHOOSE(报_分摊方式码,0,IF({tot}>0,{rv(1)}/{tot},0),报_版块一比例)'
        ws[f'{YC["sh_2"]}{x}'] = f'=CHOOSE(报_分摊方式码,0,IF({tot}>0,{rv(2)}/{tot},0),1-报_版块一比例)'
        np3 = f'{YC["np_3"]}{x}'
        ws[f'{YC["al_1"]}{x}'] = f'={np3}*{YC["sh_1"]}{x}'
        ws[f'{YC["al_2"]}{x}'] = f'={np3}*{YC["sh_2"]}{x}'
        ws[f'{YC["al_3"]}{x}'] = f'=-({YC["al_1"]}{x}+{YC["al_2"]}{x})'
        for s in (1, 2, 3):
            ws[f'{YC[f"npa_{s}"]}{x}'] = f'={YC[f"np_{s}"]}{x}+{YC[f"al_{s}"]}{x}'
        ws[f'{YC["cl"]}{x}'] = (f'=IF(报_卡收入方式=1,SUMIF(skm_mi,{m},skm_fu)-SUMIF(dhm_mi,{m},dhm_amtu)'
                                f'-SUMIF(tzm_ak,{TT["超市卡过期转收入"] * 10 + 2}*1000+{m},tzm_amtu),0)')
        ws[f'{YC["kbal"]}{x}'] = (f'=SUMIF(skm_mi,{m},skm_fu)-SUMIF(dhm_mi,{m},dhm_amtu)'
                                  f'-SUMIF(tzm_ak,{TT["超市卡过期转收入"] * 10 + 2}*1000+{m},tzm_amtu)')
        for k in YC:
            if k not in ('m', 'mon'):
                ws[f'{YC[k]}{x}'].number_format = '0.00'
