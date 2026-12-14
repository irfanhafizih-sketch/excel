"""Entry book, 项目 (项目订单): one row per project / order. Revenue (合同金额＋增减项) counts on the 交付日期; the costs written to the
project in 资金台帐 (费用), 费用登记, 采购入库 (用在哪个项目) and 库存调整 (领用) wait in 在做项目 till then and go into 项目成本 that month."""
from ebase import *
from calc import idx, dval, numok, skey, wild
from e_core import vidx, dyn
import guide


def proj_of(x):
    """项目 position by 编号 first, then by 名称 (0 blank, −1 not there or not valid)"""
    k = esc(f'"#"&TRIM({x}&"")')
    m1, m2 = f'MATCH({k},项目编号键,0)', f'MATCH({k},项目名称键,0)'
    return f'IF({tr(x)}="",0,IFERROR(IF(INDEX(项目有效,{m1})=1,{m1},-1),IFERROR(IF(INDEX(项目有效,{m2})=1,{m2},-1),-1)))'


def names():
    t = PJ_T
    nm('项目编号键', t.rng('ck'))
    nm('项目名称键', t.rng('nk'))
    nm('项目有效', t.rng('ok'))
    nm('L_项目', dyn(PJ, t.c['code'], t.r0, t.r1))


def build_pj(ws):
    t = PJ_T
    C = t.c
    inputs = ['code', 'name', 'unit', 'sdate', 'amt', 'chg', 'ddate', 'c0', 'r0', 'sales', 'note']
    list_sheet(t, ws, f'{IND_NAME} · {PJ}（一个项目一行；交付那天算收入，记到这个项目的成本那个月一起算）', guide.PJ_NOTE(),
               dict(code=11, name=22, unit=19, ch=max(11, CH_W), co=11, sdate=12, amt=13, chg=12, ddate=13, c0=13, r0=13, sales=8, note=16, tip=30),
               inputs, 'C4', TAB_PURPLE, note_h=78, hdr_h=44,
               fmts=dict(code=TEXT, sdate=DATE, amt=MONEY, chg=MONEY, ddate=DATE, c0=MONEY, r0=MONEY))
    for r in range(t.r0, t.r1 + 1):
        g = lambda k: f'{C[k]}{r}'
        f = {}
        f['ck'] = f'=IF({tr(g("code"))}="","",{skey(g("code"))})'
        f['nk'] = f'=IF({tr(g("name"))}="","",{skey(g("name"))})'
        f['cfirst'] = f'=IF({g("ck")}="",0,IF(IFERROR(MATCH({esc(g("ck"))},${C["ck"]}${t.r0}:${C["ck"]}${t.r1},0),0)={r - t.r0 + 1},1,0))'
        f['nfirst'] = f'=IF({g("nk")}="",1,IF(IFERROR(MATCH({esc(g("nk"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0),0)={r - t.r0 + 1},1,0))'
        f['ui'] = '=' + vidx(g('unit'), '单位', '单位有效')
        f['chi'] = f'=IF({tr(g("ch"))}="",0,{idx(g("ch"), "收入项目")})'
        f['ddu'] = '=' + dval(g('ddate'))
        f['dm'] = f'=IF({g("ddu")}=0,0,IF({g("ddu")}<开账日,-1,{mon(g("ddu"))}))'
        f['c0u'] = f'=N({g("c0")})'
        f['r0u'] = f'=N({g("r0")})'
        f['bci'] = ('=' + vidx(g('co'), '公司', '公司有效')) if MULTI else '=1'
        nums = numok(g('chg'), g('c0'), g('r0'))
        cross = (f'AND({g("ck")}<>"",ISNUMBER(MATCH({esc(g("ck"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0)),'
                 f'IFERROR(MATCH({esc(g("ck"))},${C["nk"]}${t.r0}:${C["nk"]}${t.r1},0),0)<>{r - t.r0 + 1})')
        bad_name = f'OR({wild(g("code"))},{wild(g("name"))})'
        f['ok'] = (f'=IF(AND({g("cfirst")}=1,{g("nfirst")}=1,NOT({cross}),NOT({bad_name}),{g("ui")}>0,{g("chi")}>0,ISNUMBER({g("amt")}),'
                   f'{nums},{g("dm")}>=0,{g("dm")}<={N_MON},{g("bci")}>0),1,0)')
        f['rev'] = f'=IF({g("ok")}=1,N({g("amt")})+N({g("chg")}),0)'
        put(ws, t, r, f, fmts=dict(rev=MONEY, c0u=MONEY, r0u=MONEY))
        calc_cell(ws, r, C['ch'], (f'=IF({tr(g("code"))}="","",IF({g("ui")}>0,IF(INDEX(单位收入项目,{g("ui")})>0,'
                                   f'INDEX(收入项目,INDEX(单位收入项目,{g("ui")})),INDEX(收入项目,1)),INDEX(收入项目,1))&"")'), GEN)
        if MULTI:
            calc_cell(ws, r, C['co'], f'=IF({tr(g("code"))}="","",INDEX(公司,1)&"")', GEN)
        any_ = f'COUNTA({g("name")},{g("unit")},{g("amt")},{g("ddate")},{g("c0")})>0'
        chain = [(bad_name, WILD_MSG),
                 (f'AND({tr(g("code"))}="",{any_})', '没填项目编号'),
                 (f'AND({g("ck")}<>"",{g("cfirst")}=0)', '项目编号重复（只认第一个）'),
                 (f'{g("nfirst")}=0', '项目名称重复（只认第一个；同名的在名称里加上区别）'),
                 (cross, '编号跟别的项目的名称一样（认不出是哪个）'),
                 (f'AND({g("ck")}<>"",{tr(g("unit"))}="")', '没填客户'),
                 (f'{g("ui")}<0', '客户不在【往来单位】表里'),
                 (f'AND({g("ck")}<>"",{g("chi")}<=0)', '收入项目要选【基础资料】的收入项目'),
                 (f'AND({g("ck")}<>"",NOT(ISNUMBER({g("amt")})))', '合同金额要填数字'),
                 (f'NOT({nums})', '增减项、开账前的成本和收款要填数字'),
                 (f'AND({tr(g("ddate"))}<>"",{g("ddu")}=0)', DATE_BAD),
                 (f'AND({tr(g("sdate"))}<>"",NOT(ISNUMBER({g("sdate")})))', DATE_BAD),
                 (f'{g("dm")}<0', '（开账以前交付的，不用登记；不算）'),
                 (f'{g("dm")}>{N_MON}', MON_MSG)]
        if MULTI:
            chain.append((f'AND({g("ck")}<>"",{g("bci")}<=0)', '公司不在【基础资料】的公司里'))
        chain += [(f'AND({g("ddu")}>0,ISNUMBER({g("sdate")}),{g("ddu")}<N({g("sdate")}))', '注意：交付日期比签订日期早'),
                  (f'AND({g("ok")}=1,{g("ddu")}=0,N({g("r0")})>N({g("amt")})+N({g("chg")}))', '注意：开账前收的钱比合同金额多')]
        auto(ws, r, C['tip'], codechain(chain))
    dv(ws, '=L_单位', f'{C["unit"]}{t.r0}:{C["unit"]}{t.r1}', stop=False)
    dv(ws, '=L_收入项目', f'{C["ch"]}{t.r0}:{C["ch"]}{t.r1}')
    if MULTI:
        dv(ws, '=L_公司', f'{C["co"]}{t.r0}:{C["co"]}{t.r1}')
    finish(ws, t)
    print_to_last(ws, t, ['code'])


BUILDERS = {PJ: build_pj}
TIPS = {PJ: [PJ_T.c['tip']]}
