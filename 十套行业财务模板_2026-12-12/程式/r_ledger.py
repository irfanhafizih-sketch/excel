"""Report book, hidden sheets: the mirrors (+ the posting columns of every source row), 存货底稿 (每个商品每月一次加权平均),
月度底稿 (利润表每一行 × 开账起每个月), 往来底稿 (每个往来单位的余额、账龄、本年发生、每月新旧账), 账户底稿 (每个账户的余额和进出)."""
from rbase import *
from calc import esc, tr

NCH = 10                 # 收入项目 lines on 利润表 (the rest goes into one line)


def specs():
    MIRRORS.clear()
    SLOTS.clear()
    SPREADS.clear()
    spec(ACM, FT(JC, {'name': JC_ACC['name'], 'ok': JC_H['acc_ok'], 'type': JC_H['acc_type'], 'co': JC_H['acc_co'],
                      'open': JC_ACC['open']}, JC0, N_ACC), 'acm', ['ok', 'type', 'co', 'open'], text=['name'])
    spec(CTM, FT(JC, {'name': JC_CAT['name'], 'ok': JC_H['cat_ok'], 'type': JC_H['cat_type'], 'pl': JC_H['cat_pl'],
                      'plname': JC_CAT['pl']}, JC0, N_CAT), 'ctm', ['ok', 'type', 'pl'], text=['name', 'plname'])
    if MULTI:
        spec(COM, FT(JC, {'name': JC_CO[0], 'ok': JC_H['co_ok']}, JC0, 8), 'lb_co', ['ok'], text=['name'])
    if LISTS:
        c = {k: JC_LST[k] for k, _, _, _ in LISTS if k != 'chloc'}
        nums = []
        if 'ch_loc' in JC_H:
            c['chloc'] = JC_H['ch_loc']
            nums = ['chloc']
        spec(LSM, FT(JC, c, JC0, N_LST), 'lsm', nums, text=[k for k in c if k != 'chloc'])
    if HAS_PROJ:
        spec(PJM, PJ_T, 'pjm', ['ok', 'ui', 'chi', 'ddu', 'dm', 'rev', 'c0u', 'r0u', 'bci', 'err'], text=['code', 'name'])
    spec(DWM, DW_T, 'dwm', ['ok', 'tc', 'termu', 'invu', 'h0', 'o0', 'ni0', 'nr0', 'err'] + (['chi'] if HAS_CH else [])
         + (['sprice', 'mprice'] if HAS_STORE else []), text=['name'])
    spec(ZJM, ZJ_T, 'zjm', ['ok', 'du', 'mi', 'a', 'pe', 'net', 'ci', 'ct', 'ui', 'bm', 'co', 'bci', 'ai', 'cls', 'err'] + (['pi'] if HAS_PROJ else []))
    spec(FYM_, FY_T, 'fym', ['ok', 'du', 'mi', 'ui', 'ci', 'ct', 'bm', 'em', 'amtu', 'monthly', 'bci', 'err'] + (['pi'] if HAS_PROJ else []))
    spec(TZM, TZ_T, 'tzm', ['ok', 'du', 'mi', 'ui', 'tc', 'amtu', 'bci', 'err'])
    spec(FPM, FP_T, 'fpm', ['ok', 'du', 'mi', 'di', 'ui', 'totu', 'bci', 'amt', 'tax', 'err'])
    spec(QCM, QC_T, 'qcm', ['ok', 'it', 'ui', 'amtu', 'err'])
    if HAS_FA:
        spec(ZCM, ZC_T, 'zcm', ['ok', 'du', 'bm', 'costu', 'rateu', 'mu', 'a0', 'sm', 'rem', 'monthly', 'em', 'dm', 'dpu', 'use_i', 'ui',
                                'bci', 'err'], text=['code', 'name', 'cat'])
    if HAS_INV:
        q0s = [f'q0_{i}' for i in range(1, NLOC + 1)]
        spec(SPM, SP_T, 'spm', ['ok', 'q0', 'v0u', 'cls', 'buy', 'sell', 'safe', 'err'] + q0s + (['kgv', 'ytc', 'stdv'] if YIELD else []),
             text=['code', 'name', 'spec', 'unit', 'cat'])
        spec(CGM, CG_T, 'cgm', ['ok', 'du', 'mi', 'ui', 'ii', 'qu', 'amtu', 'li', 'invu', 'bci', 'err'] + (['pi'] if HAS_PROJ else []))
        spec(XSM, XS_T, 'xsm', ['ok', 'du', 'mi', 'ui', 'chi', 'ii', 'qu', 'amtu', 'li', 'invu', 'bci', 'err'])
        spec(KTM, KT_T, 'ktm', ['ok', 'du', 'mi', 'tc', 'ii', 'qu', 'lfi', 'lti', 'amtu', 'hv', 'bci', 'err'] + (['pi'] if HAS_PROJ else []))
    if QUOTE:
        spec(BJM, BJ_T, 'bjm', ['ok', 'err'])
    if HAS_PROD:
        spec(SCM, SC_T, 'scm', ['ok', 'du', 'mi', 'tc', 'ii', 'kc', 'qu', 'li', 'cf', 'bci', 'err'], text=['batch'] if YIELD else [])
    if HAS_STORE:
        spec(STM, ST_T, 'stm', ['ok', 'du', 'mi', 'tc', 'ui', 'li', 'qu', 'sq', 'qin', 'qout', 'qmv', 'tday', 'err'])
    if HAS_SVC:
        spec(SVM, SV_T, 'svm', ['ok', 'du', 'mi', 'ui', 'chi', 'qu', 'amtu', 'invu', 'bci', 'err'], text=['no', 'sales'])


MIRROR_ORDER = lambda: list(MIRRORS)


def build_mirrors(wb, r):
    for sh in MIRRORS:
        ws = wb.create_sheet(sh)
        ws.sheet_state = 'hidden'
        mirror(ws, r, sh)
        EXTRAS.get(sh, lambda ws_: None)(ws)


def _f(sheet, *keys):
    return lambda x: [mc(sheet, k, x) for k in keys]


def _acm(ws):
    g = lambda k, x: mc(ACM, k, x)
    extra(ws, ACM, [('ao', lambda x: f'=IF({g("ok", x)}=1,{g("open", x)},0)')], MONEY)
    slot(ACM, 'ao', CASH, 'j', 0, None)
    slot(ACM, 'ao', OPEN, 0, 0, None, -1)


def _ctm(ws):
    pass


def _dwm(ws):
    g = lambda k, x: mc(DWM, k, x)
    extra(ws, DWM, [('uh', lambda x: f'=IF({g("ok", x)}=1,{g("h0", x)},0)'), ('uo', lambda x: f'=IF({g("ok", x)}=1,{g("o0", x)},0)')], MONEY)
    slot(DWM, 'uh', UNIT, 'j', 0, None)
    slot(DWM, 'uo', OTH, 'j', 0, None)
    slot(DWM, 'uh', OPEN, 0, 0, None, -1)
    slot(DWM, 'uo', OPEN, 0, 0, None, -1)


def _pr(sheet, mon):
    """the month a project cost counts (项目交付那个月 or later; 0 = the project is not delivered yet)"""
    g = lambda k, x: mc(sheet, k, x)
    return lambda x: (f'=IF({g("pj", x)}>0,IF(INDEX(pjm_dm,{g("pj", x)})>=1,MAX({g(mon, x)},INDEX(pjm_dm,{g("pj", x)})),0),0)')


def _zjm(ws):
    g = lambda k, x: mc(ZJM, k, x)
    k2 = lambda x: (f'=IF({g("ok", x)}=0,0,IF({g("cls", x)}=0,{SUSP},CHOOSE({g("ct", x)},{UNIT},{UNIT},{PREP},{PREP},{OTH},{LOAN},{CAP},'
                    f'{DRAW},IF({g("ai", x)}>0,{FAP},{UNIT}),{CASH})))')
    if HAS_PROJ:
        extra(ws, ZJM, [
            ('pj', lambda x: f'=IF(AND({g("ok", x)}=1,{g("cls", x)}=1,{g("ct", x)}={T_FY},{g("pi", x)}>0),{g("pi", x)},0)'),
            ('pjr', lambda x: f'=IF(AND({g("ok", x)}=1,{g("ct", x)}={T_SK},{g("pi", x)}>0),{g("pi", x)},0)'),
            ('e3', lambda x: f'=IF({g("pj", x)}>0,{g("pj", x)},{g("ci", x)})'),
            ('pr', _pr(ZJM, 'bm')),
        ])
    e2 = lambda x: (f'=IF(OR({g("ok", x)}=0,{g("cls", x)}=0),0,CHOOSE({g("ct", x)},{g("ui", x)},{g("ui", x)},{g("ci", x)},{g("ci", x)},'
                    f'{g("ui", x)},{g("ui", x)},0,0,IF({g("ai", x)}>0,{g("ai", x)},{g("ui", x)}),{g("pe", x)}))')
    extra(ws, ZJM, [
        ('v', lambda x: f'=IF({g("ok", x)}=1,{g("net", x)},0)'),
        ('k2', k2), ('e2', e2),
        ('c2', lambda x: f'=IF(AND({g("ct", x)}={T_NZ},{g("pe", x)}>0),INDEX(acm_co,{g("pe", x)}),{g("bci", x)})'),
        ('k3', lambda x: (f'=IF(AND({g("ok", x)}=1,{g("cls", x)}=1,OR({g("ct", x)}={T_FY},{g("ct", x)}={T_QS})),'
                          + (f'IF({g("pj", x)}>0,{WIP},INDEX(ctm_pl,{g("ci", x)})),0)' if HAS_PROJ else f'INDEX(ctm_pl,{g("ci", x)}),0)'))),
        ('k4', lambda x: f'=IF({mc(ZJM, "k3", x)}>0,{PREP},0)'),
    ] + ([('pv', lambda x: f'=IF({g("pr", x)}>0,{g("v", x)},0)'), ('pjv', lambda x: f'=IF({g("pj", x)}>0,-{g("v", x)},0)')] if HAS_PROJ else []))
    extra(ws, ZJM, [('iv', lambda x: (f'=IF({g("ok", x)}=1,IF({g("cls", x)}=1,IF({g("ct", x)}={T_FY},IF({g("ui", x)}>0,'
                                      f'IF(INDEX(dwm_invu,{g("ui", x)})=1,-{g("net", x)},0),0),0),0),0)'))], MONEY)
    slot(ZJM, 'v', CASH, 'a', 'mi', 'co')
    slot(ZJM, 'v', 'k2', 'e2', 'mi', 'c2', -1)
    slot(ZJM, 'v', 'k3', 'e3' if HAS_PROJ else 'ci', 'bm', 'bci', -1)
    slot(ZJM, 'v', 'k4', 'ci', 'bm', 'bci', 1)
    if HAS_PROJ:
        slot(ZJM, 'pv', WIP, 'pj', 'pr', 'bci', 1)
        slot(ZJM, 'pv', PROJ, 'ci', 'pr', 'bci', -1)


def _fym(ws):
    g = lambda k, x: mc(FYM_, k, x)
    if HAS_PROJ:
        extra(ws, FYM_, [('pj', lambda x: f'=IF(AND({g("ok", x)}=1,{g("ct", x)}={T_FY},{g("pi", x)}>0),{g("pi", x)},0)'),
                         ('pr', _pr(FYM_, 'bm'))])
    nopj = (lambda x: f'{g("pj", x)}=0,') if HAS_PROJ else (lambda x: '')
    extra(ws, FYM_, [
        ('fa', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)}*IF({g("ct", x)}={T_FY},1,-1),0)'),
        ('fm', lambda x: f'=IF(AND({nopj(x)}{g("ok", x)}=1),{g("monthly", x)}*IF({g("ct", x)}={T_FY},1,-1),0)'),
        ('fk', lambda x: f'=IF({g("ok", x)}=1,INDEX(ctm_pl,{g("ci", x)}),0)'),
        ('fe', lambda x: f'=MIN({g("em", x)},最后月序号)'),
        ('fcE', lambda x: f'={g("fm", x)}*MAX(0,MIN({g("fe", x)},末序)-{g("bm", x)}+1)'),
        ('fcB', lambda x: f'={g("fm", x)}*MAX(0,MIN({g("fe", x)},初序)-{g("bm", x)}+1)'),
    ])
    extra(ws, FYM_, [('iv', lambda x: (f'=IF({g("ok", x)}=1,IF({g("ct", x)}={T_FY},IF({g("ui", x)}>0,'
                                       f'IF(INDEX(dwm_invu,{g("ui", x)})=1,{g("amtu", x)},0),0),0),0)'))], MONEY)
    slot(FYM_, 'fa', UNIT, 'ui', 'mi', 'bci', -1)
    slot(FYM_, 'fa', PREP, 'ci', 'mi', 'bci', 1)
    spread(FYM_, 'fm', 'fk', 'ci', 'bm', 'fe', 'bci', 1, 'fcE', 'fcB')
    spread(FYM_, 'fm', PREP, 'ci', 'bm', 'fe', 'bci', -1, 'fcE', 'fcB')
    if HAS_PROJ:        # 记到项目的（不分摊）: into 在做项目 in the 归属月份, out to 项目成本 when the project is delivered
        extra(ws, FYM_, [('fmp', lambda x: f'=IF({g("pj", x)}>0,{g("fa", x)},0)'), ('pv', lambda x: f'=IF({g("pr", x)}>0,{g("fa", x)},0)')],
              MONEY)
        slot(FYM_, 'fmp', WIP, 'pj', 'bm', 'bci', 1)
        slot(FYM_, 'fmp', PREP, 'ci', 'bm', 'bci', -1)
        slot(FYM_, 'pv', WIP, 'pj', 'pr', 'bci', -1)
        slot(FYM_, 'pv', PROJ, 'ci', 'pr', 'bci', 1)


def _tzm(ws):
    g = lambda k, x: mc(TZM, k, x)
    extra(ws, TZM, [
        ('ta', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)}*IF({g("tc", x)}=3,-1,1),0)'),
        ('tk', lambda x: f'=IF({g("ok", x)}=1,CHOOSE({g("tc", x)},{RADJ},{ADM},{OCOST}),0)'),
        ('te', lambda x: f'=IF({g("ok", x)}=1,CHOOSE({g("tc", x)},0,{E_BAD},{E_REB}),0)'),
    ])
    slot(TZM, 'ta', UNIT, 'ui', 'mi', 'bci', -1)
    slot(TZM, 'ta', 'tk', 'te', 'mi', 'bci', 1)


def _qcm(ws):
    g = lambda k, x: mc(QCM, k, x)
    extra(ws, QCM, [
        ('qa', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)}*CHOOSE({g("it", x)},-1,1,1,-1,-1,1,-1,1,-1,-1),0)'),
        ('qk', lambda x: (f'=IF({g("ok", x)}=1,CHOOSE({g("it", x)},{LOAN},{LOAN},{OTH},{OTH},{TAX},{PREP},{PREP},{OTA},{OTL},{CAP}),0)')),
        ('qe', lambda x: f'=IF(AND({g("ok", x)}=1,{g("it", x)}<=4),{g("ui", x)},0)'),
    ])
    slot(QCM, 'qa', 'qk', 'qe', 0, None)
    slot(QCM, 'qa', OPEN, 0, 0, None, -1)


def _zcm(ws):
    g = lambda k, x: mc(ZCM, k, x)
    use_chain = ','.join(str(PL_CODE[FA_USE_NAME[u]]) for u in FA_USE)
    extra(ws, ZCM, [
        ('zo', lambda x: f'=IF(AND({g("ok", x)}=1,{g("bm", x)}=0),1,0)'),
        ('zb', lambda x: f'=IF(AND({g("ok", x)}=1,{g("bm", x)}>=1),1,0)'),
        ('zoc', lambda x: f'={g("costu", x)}*{g("zo", x)}'),
        ('zoa', lambda x: f'={g("a0", x)}*{g("zo", x)}'),
        ('zacq', lambda x: f'={g("costu", x)}*{g("zb", x)}'),
        ('zk2', lambda x: f'=IF({g("ui", x)}>0,{UNIT},{FAP})'),
        ('ze2', lambda x: f'=IF({g("ui", x)}>0,{g("ui", x)},A{x})'),
        ('zm', lambda x: f'=IF({g("ok", x)}=1,{g("monthly", x)},0)'),
        ('ze', lambda x: f'=IF({g("ok", x)}=1,MIN({g("em", x)},最后月序号),0)'),
        ('zdk', lambda x: f'=IF({g("ok", x)}=1,CHOOSE({g("use_i", x)},{use_chain}),0)'),
        ('zcE', lambda x: f'={g("zm", x)}*MAX(0,MIN({g("ze", x)},末序)-{g("sm", x)}+1)'),
        ('zcB', lambda x: f'={g("zm", x)}*MAX(0,MIN({g("ze", x)},初序)-{g("sm", x)}+1)'),
        ('zd', lambda x: f'=IF(AND({g("ok", x)}=1,{g("dm", x)}>=1),1,0)'),
        ('accd', lambda x: f'={g("a0", x)}+{g("zm", x)}*MAX(0,MIN({g("ze", x)},{g("dm", x)})-{g("sm", x)}+1)'),
        ('zdc', lambda x: f'={g("costu", x)}*{g("zd", x)}'),
        ('zda', lambda x: f'={g("accd", x)}*{g("zd", x)}'),
        ('zdp', lambda x: f'={g("dpu", x)}*{g("zd", x)}'),
        ('zgl', lambda x: f'=({g("costu", x)}-{g("accd", x)}-{g("dpu", x)})*{g("zd", x)}'),
    ])
    slot(ZCM, 'zoc', FAV, 'j', 0, None)
    slot(ZCM, 'zoa', FAD, 'j', 0, None, -1)
    slot(ZCM, 'zoc', OPEN, 0, 0, None, -1)
    slot(ZCM, 'zoa', OPEN, 0, 0, None, 1)
    slot(ZCM, 'zacq', FAV, 'j', 'bm', 'bci')
    slot(ZCM, 'zacq', 'zk2', 'ze2', 'bm', 'bci', -1)
    slot(ZCM, 'zdc', FAV, 'j', 'dm', 'bci', -1)
    slot(ZCM, 'zda', FAD, 'j', 'dm', 'bci', 1)
    slot(ZCM, 'zdp', FAP, 'j', 'dm', 'bci', 1)
    slot(ZCM, 'zgl', NOE, E_DISP, 'dm', 'bci', 1)
    spread(ZCM, 'zm', FAD, 'j', 'sm', 'ze', 'bci', -1, 'zcE', 'zcB')
    spread(ZCM, 'zm', 'zdk', E_DEP, 'sm', 'ze', 'bci', 1, 'zcE', 'zcB')
    extra(ws, ZCM, [('fapE', lambda x: f'=IF({g("ok", x)}<>1,0,{QE(FAP, ent=f"A{x}")})'),
                    ('fapB', lambda x: f'=IF({g("ok", x)}<>1,0,{QB(FAP, ent=f"A{x}")})')], MONEY)


def _spm(ws):
    g = lambda k, x: mc(SPM, k, x)
    extra(ws, SPM, [('sv', lambda x: f'=IF({g("ok", x)}=1,{g("v0u", x)},0)'), ('sq', lambda x: f'=IF({g("ok", x)}=1,{g("q0", x)},0)'),
                    ('sk', lambda x: f'=IF({g("cls", x)}=1,{INVM},{INVP})'),
                    ('catix', lambda x: f'=IF(OR({g("ok", x)}<>1,{g("cat", x)}=""),0,IFERROR(MATCH({g("cat", x)},lsm_icat,0),0))')])
    slot(SPM, 'sv', 'sk', 'j', 0, None)
    slot(SPM, 'sv', OPEN, 0, 0, None, -1)


def _avg(ii, mi):
    return f'INDEX(chd_avg,({ii}-1)*{N_MON}+{mi})'


def _cgm(ws):
    g = lambda k, x: mc(CGM, k, x)
    if HAS_PROJ:        # 用在哪个项目: straight into 在做项目 (not the warehouse)
        extra(ws, CGM, [('pj', lambda x: f'=IF(AND({g("ok", x)}=1,{g("pi", x)}>0),{g("pi", x)},0)'), ('pr', _pr(CGM, 'mi'))])
    nopj = (lambda x: f',{g("pj", x)}=0') if HAS_PROJ else (lambda x: '')
    pjk = (lambda x: f'IF({g("pj", x)}>0,{WIP},') if HAS_PROJ else (lambda x: 'IF(FALSE,0,')
    pje = (lambda x: f'IF({g("pj", x)}>0,{g("pj", x)},') if HAS_PROJ else (lambda x: 'IF(FALSE,0,')
    extra(ws, CGM, [
        ('pa', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)},0)'),
        ('pq', lambda x: f'=IF(AND({g("ok", x)}=1{nopj(x)}),{g("qu", x)},0)'),
        ('pk', lambda x: f'=IF({g("ok", x)}=0,0,{pjk(x)}IF({g("ii", x)}>0,INDEX(spm_sk,{g("ii", x)}),{OCOST})))'),
        ('pe', lambda x: f'={pje(x)}IF({g("ii", x)}>0,{g("ii", x)},{E_FEE}))'),
        ('ikm', lambda x: f'=IF(AND({g("ok", x)}=1,{g("ii", x)}>0{nopj(x)}),{g("ii", x)}*100+{g("mi", x)},0)'),
    ])
    slot(CGM, 'pa', 'pk', 'pe', 'mi', 'bci')
    slot(CGM, 'pa', UNIT, 'ui', 'mi', 'bci', -1)
    if HAS_PROJ:
        extra(ws, CGM, [('pp', lambda x: f'=IF({g("pr", x)}>0,{g("pa", x)},0)'), ('pja', lambda x: f'=IF({g("pj", x)}>0,{g("pa", x)},0)')], MONEY)
        slot(CGM, 'pp', WIP, 'pj', 'pr', 'bci', -1)
        slot(CGM, 'pp', PROJ, E_PMAT, 'pr', 'bci', 1)


def _xsm(ws):
    g = lambda k, x: mc(XSM, k, x)
    extra(ws, XSM, [
        ('sa', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)},0)'),
        ('sq', lambda x: f'=IF({g("ok", x)}=1,{g("qu", x)},0)'),
        ('ikm', lambda x: f'=IF(AND({g("ok", x)}=1,{g("ii", x)}>0),{g("ii", x)}*100+{g("mi", x)},0)'),
        ('cost', lambda x: f'=IF({g("ikm", x)}>0,{g("sq", x)}*{_avg(g("ii", x), g("mi", x))},0)'),
        ('sk', lambda x: f'=IF({g("ikm", x)}>0,INDEX(spm_sk,{g("ii", x)}),0)'),
        ('xcat', lambda x: f'=IF({g("ikm", x)}>0,INDEX(spm_catix,{g("ii", x)}),0)'),
    ])
    slot(XSM, 'sa', UNIT, 'ui', 'mi', 'bci')
    slot(XSM, 'sa', REV, 'chi', 'mi', 'bci', -1)
    slot(XSM, 'cost', COGS, 'chi', 'mi', 'bci')
    slot(XSM, 'cost', 'sk', 'ii', 'mi', 'bci', -1)


def _ktm(ws):
    g = lambda k, x: mc(KTM, k, x)
    av = lambda x: _avg(g('ii', x), g('mi', x))
    if HAS_PROJ:        # 领用 to a project: into 在做项目 instead of 物料领用
        extra(ws, KTM, [('pj', lambda x: f'=IF(AND({g("ok", x)}=1,{g("tc", x)}>{len(KT_BASE)},{g("pi", x)}>0),{g("pi", x)},0)'),
                        ('pr', _pr(KTM, 'mi'))])
    extra(ws, KTM, [
        ('kd', lambda x: f'=IF({g("ok", x)}=1,CHOOSE({g("tc", x)},{",".join(str(k) for k in KT_DIR)}),0)'),
        ('kent', lambda x: (f'=IF(AND({g("ok", x)}=1,{g("tc", x)}>{len(KT_BASE)}),{E_USE},{E_ADJ})' if KT_EXTRA else f'={E_ADJ}')),
        ('ikm', lambda x: f'=IF({g("kd", x)}<>0,{g("ii", x)}*100+{g("mi", x)},0)'),
        ('kqv', lambda x: f'=IF(AND({g("kd", x)}=1,{g("hv", x)}=1),{g("qu", x)},0)'),
        ('kv', lambda x: f'=IF(AND({g("kd", x)}=1,{g("hv", x)}=1),{g("amtu", x)},0)'),
        ('kqf', lambda x: f'=IF(AND({g("kd", x)}=1,{g("hv", x)}=0),{g("qu", x)},0)'),
        ('kqo', lambda x: f'=IF({g("kd", x)}=-1,{g("qu", x)},0)'),
        ('kval', lambda x: (f'=IF({g("kd", x)}=0,0,IF({g("kd", x)}=1,IF({g("hv", x)}=1,{g("amtu", x)},{g("qu", x)}*{av(x)}),'
                            f'-{g("qu", x)}*{av(x)}))')),
        ('kk', lambda x: f'=IF({g("kd", x)}<>0,INDEX(spm_sk,{g("ii", x)}),0)'),
        ('qin', lambda x: f'=IF(AND({g("ok", x)}=1,OR({g("tc", x)}=1,{g("kd", x)}=1)),{g("qu", x)},0)'),
        ('qout', lambda x: f'=IF(AND({g("ok", x)}=1,OR({g("tc", x)}=1,{g("kd", x)}=-1)),{g("qu", x)},0)'),
    ])
    slot(KTM, 'kval', 'kk', 'ii', 'mi', 'bci')
    if HAS_PROJ:
        extra(ws, KTM, [('kk2', lambda x: f'=IF({g("pj", x)}>0,{WIP},{OCOST})'),
                        ('ke2', lambda x: f'=IF({g("pj", x)}>0,{g("pj", x)},{g("kent", x)})'),
                        ('kp', lambda x: f'=IF({g("pr", x)}>0,{g("kval", x)},0)'),
                        ('pjk', lambda x: f'=IF({g("pj", x)}>0,-{g("kval", x)},0)')])
        slot(KTM, 'kval', 'kk2', 'ke2', 'mi', 'bci', -1)
        slot(KTM, 'kp', WIP, 'pj', 'pr', 'bci', 1)
        slot(KTM, 'kp', PROJ, E_PMAT, 'pr', 'bci', -1)
    else:
        slot(KTM, 'kval', OCOST, 'kent', 'mi', 'bci', -1)


def _scm(ws):
    """生产记录: material issues (valued at the 料价底稿 average: the pass without production, so no circular reference) and output
    (valued at the month's 生产底稿 unit cost); the output postings are registered in build_scd(), after its Q() formulas"""
    g = lambda k, x: mc(SCM, k, x)
    extra(ws, SCM, [
        ('sq', lambda x: f'=IF({g("ok", x)}=1,IF({g("tc", x)}=1,{g("qu", x)},IF({g("tc", x)}=3,-{g("qu", x)},0)),0)'),
        ('ikm', lambda x: f'=IF(AND({g("ok", x)}=1,OR({g("tc", x)}=1,{g("tc", x)}=3)),{g("ii", x)}*100+{g("mi", x)},0)'),
        ('mv', lambda x: f'=IF({g("ikm", x)}>0,{g("sq", x)}*INDEX(chm_avg,({g("ii", x)}-1)*{N_MON}+{g("mi", x)}),0)'),
        ('kk', lambda x: f'=IF({g("ok", x)}=1,INDEX(spm_sk,{g("ii", x)}),0)'),
        ('wq', lambda x: f'=IF(AND({g("ok", x)}=1,{g("tc", x)}=2),{g("qu", x)}*{g("cf", x)},0)'),
        ('pkm', lambda x: f'=IF(AND({g("ok", x)}=1,{g("tc", x)}=2),{g("ii", x)}*100+{g("mi", x)},0)'),
        ('pq', lambda x: f'=IF({g("pkm", x)}>0,{g("qu", x)},0)'),
        ('pv', lambda x: f'=IF({g("pkm", x)}>0,{g("wq", x)}*INDEX(scd_unit,{g("mi", x)}),0)'),
    ])
    slot(SCM, 'mv', 'kk', 'ii', 'mi', 'bci', -1)
    slot(SCM, 'mv', WIP, None, 'mi', 'bci', 1)


def _pjm(ws):
    """项目: revenue on the 交付 month; the cost from before 开账 waits in 在做项目 from 开账 day"""
    g = lambda k, x: mc(PJM, k, x)
    extra(ws, PJM, [
        ('rv', lambda x: f'=IF(AND({g("ok", x)}=1,{g("dm", x)}>=1),{g("rev", x)},0)'),
        ('c0v', lambda x: f'=IF({g("ok", x)}=1,{g("c0u", x)},0)'),
        ('c0r', lambda x: f'=IF(AND({g("ok", x)}=1,{g("dm", x)}>=1),{g("c0u", x)},0)'),
        ('invp', lambda x: f'=IF({g("ok", x)}=1,INDEX(dwm_invu,{g("ui", x)}),0)'),
    ], MONEY)
    slot(PJM, 'rv', UNIT, 'ui', 'dm', 'bci')
    slot(PJM, 'rv', REV, 'chi', 'dm', 'bci', -1)
    slot(PJM, 'c0v', WIP, 'j', 0, None)
    slot(PJM, 'c0v', OPEN, 0, 0, None, -1)
    slot(PJM, 'c0r', WIP, 'j', 'dm', None, -1)
    slot(PJM, 'c0r', PROJ, E_P0, 'dm', 'bci')


def _svm(ws):
    g = lambda k, x: mc(SVM, k, x)
    extra(ws, SVM, [('sa', lambda x: f'=IF({g("ok", x)}=1,{g("amtu", x)},0)')], MONEY)
    slot(SVM, 'sa', UNIT, 'ui', 'mi', 'bci')
    slot(SVM, 'sa', REV, 'chi', 'mi', 'bci', -1)


EXTRAS = {ACM: _acm, DWM: _dwm, ZJM: _zjm, FYM_: _fym, TZM: _tzm, QCM: _qcm, ZCM: _zcm, SPM: _spm, CGM: _cgm, XSM: _xsm, KTM: _ktm,
          SCM: _scm, PJM: _pjm, SVM: _svm}


# ===================================================================== 存货底稿
CH_COLS = ['i', 'm', 'key', 'act', 'oq', 'ov', 'iq', 'iv', 'fq', 'avg', 'xq', 'cq', 'cv']


def build_chd(wb, sheet=CHD, pre='chd', prod_in=True):
    """每个商品 × 开账起每个月一行：月初、入库（有金额的、没金额的）、平均单价、出库、月末。只参照上一行（同一个商品上个月）和镜像，没有循环参照。
    生产：料价底稿（pre='chm'）不算产出入库，领料按它的单价（原料、包材不会有产出，单价跟存货底稿一样）；存货底稿再加产出入库。"""
    ws = wb.create_sheet(sheet)
    ws.sheet_state = 'hidden'
    ws['A1'] = ('每个商品每个月一行：单价＝(月初金额＋本月入库金额)÷(月初数量＋本月入库数量)；出库按这个单价（不四舍五入，加起来正好等于库存减少）'
                + ('（料价底稿：不算产出入库，只给领料算单价）' if not prod_in else ''))
    ws['A1'].font = F_NOTE
    C = {k: CL(1 + i) for i, k in enumerate(CH_COLS)}
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
    n_items = SP_T.n
    n = n_items * N_MON
    for k, c_ in C.items():
        nm(f'{pre}_{k}', loc(sheet, c_, D0, D0 + n - 1))
    sc_act = f',COUNTIF(scm_ii,{{i}})>0' if HAS_PROD else ''
    sc_in_q = '+SUMIF(scm_pkm,{key},scm_pq)' if (HAS_PROD and prod_in) else ''
    sc_in_v = '+SUMIF(scm_pkm,{key},scm_pv)' if (HAS_PROD and prod_in) else ''
    sc_out = '+SUMIF(scm_ikm,{key},scm_sq)' if HAS_PROD else ''
    for i in range(1, n_items + 1):
        for m in range(1, N_MON + 1):
            x = D0 + (i - 1) * N_MON + m - 1
            g = lambda k: f'{C[k]}{x}'
            p = lambda k: f'{C[k]}{x - 1}'
            ws.cell(x, 1, i)
            ws.cell(x, 2, m)
            ws.cell(x, 3, f'={g("i")}*100+{g("m")}')
            if m == 1:
                act = (f'=IF(INDEX(spm_ok,{g("i")})<>1,0,IF(OR(INDEX(spm_sq,{g("i")})<>0,INDEX(spm_sv,{g("i")})<>0,'
                       f'COUNTIF(cgm_ii,{g("i")})>0,COUNTIF(xsm_ii,{g("i")})>0,COUNTIF(ktm_ii,{g("i")})>0{sc_act.format(i=g("i"))}),1,0))')
                ws.cell(x, 4, act)
                ws.cell(x, 5, f'=IF({g("act")}=0,0,INDEX(spm_sq,{g("i")}))')
                ws.cell(x, 6, f'=IF({g("act")}=0,0,INDEX(spm_sv,{g("i")}))')
                prev_avg = (f'IF(INDEX(spm_sq,{g("i")})>0,INDEX(spm_sv,{g("i")})/INDEX(spm_sq,{g("i")}),'
                            f'N(INDEX(spm_buy,{g("i")})))')
            else:
                ws.cell(x, 4, f'={p("act")}')
                ws.cell(x, 5, f'={p("cq")}')
                ws.cell(x, 6, f'={p("cv")}')
                prev_avg = p('avg')
            ws.cell(x, 7, f'=IF({g("act")}=0,0,SUMIF(cgm_ikm,{g("key")},cgm_pq)+SUMIF(ktm_ikm,{g("key")},ktm_kqv){sc_in_q.format(key=g("key"))})')
            ws.cell(x, 8, f'=IF({g("act")}=0,0,SUMIF(cgm_ikm,{g("key")},cgm_pa)+SUMIF(ktm_ikm,{g("key")},ktm_kv){sc_in_v.format(key=g("key"))})')
            ws.cell(x, 9, f'=IF({g("act")}=0,0,SUMIF(ktm_ikm,{g("key")},ktm_kqf))')
            ws.cell(x, 10, (f'=IF({g("act")}=0,0,IF(ROUND({g("oq")}+{g("iq")},6)>0,({g("ov")}+{g("iv")})/({g("oq")}+{g("iq")}),'
                            f'IF({g("iq")}>0,{g("iv")}/{g("iq")},{prev_avg})))'))
            ws.cell(x, 11, f'=IF({g("act")}=0,0,SUMIF(xsm_ikm,{g("key")},xsm_sq)+SUMIF(ktm_ikm,{g("key")},ktm_kqo){sc_out.format(key=g("key"))})')
            ws.cell(x, 12, f'={g("oq")}+{g("iq")}+{g("fq")}-{g("xq")}')
            ws.cell(x, 13, f'={g("ov")}+{g("iv")}+({g("fq")}-{g("xq")})*{g("avg")}')


# ===================================================================== 生产底稿
SCD_COLS = ['m', 'matl', 'mfg', 'wq', 'carry', 'pool', 'unit', 'awip', 'amfg', 'wipE']


def build_scd(wb):
    """每个月一行：领料成本、制造费用（不含分出去的）、产出折算量、上月留下的在产品、本月生产总成本、单位成本；分配的分录在这里登记
    （在 Q() 公式写好以后，所以制造费用这一栏不会加到自己分出去的那一笔）"""
    ws = wb.create_sheet(SCD)
    ws.sheet_state = 'hidden'
    ws['A1'] = '生产底稿：每个月的生产总成本＝上月留下的在产品＋领料＋制造费用，按产出的数量×分配系数分给产品；那个月没有产出，领料留在在产品、制造费用留在利润表'
    ws['A1'].font = F_NOTE
    C = {k: CL(2 + i) for i, k in enumerate(SCD_COLS)}
    MIRRORS[SCD] = dict(t=None, prefix='scd', keys=[], text=[], cols=dict(C), n=N_MON)
    helper(ws, 5, 'A', '月序')
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
        nm(f'scd_{k}', loc(SCD, c_, D0, D0 + N_MON - 1))
    for m in range(1, N_MON + 1):
        x = D0 + m - 1
        g = lambda k: f'{C[k]}{x}'
        p = lambda k: f'{C[k]}{x - 1}'
        ws.cell(x, 1, m)
        ws.cell(x, CI(C['m']), m)
        ws.cell(x, CI(C['matl']), f'=SUMIF(scm_mi,{m},scm_mv)')
        ws.cell(x, CI(C['mfg']), f'=({Q(MFG, ent=("<", 900), m=m, co=False)})+({Q(MFG, ent=E_DEP, m=m, co=False)})')
        ws.cell(x, CI(C['wq']), f'=SUMIF(scm_mi,{m},scm_wq)')
        ws.cell(x, CI(C['carry']), '=0' if m == 1 else f'=IF({p("wq")}>0,0,{p("carry")}+{p("matl")})')
        ws.cell(x, CI(C['pool']), f'=IF({g("wq")}>0,{g("carry")}+{g("matl")}+{g("mfg")},0)')
        ws.cell(x, CI(C['unit']), f'=IF({g("wq")}>0,{g("pool")}/{g("wq")},0)')
        ws.cell(x, CI(C['awip']), f'=IF({g("wq")}>0,{g("carry")}+{g("matl")},0)')
        ws.cell(x, CI(C['amfg']), f'=IF({g("wq")}>0,{g("mfg")},0)')
        ws.cell(x, CI(C['wipE']), f'={g("carry")}+{g("matl")}-{g("awip")}')
    slot(SCD, 'awip', WIP, None, 'm', None, -1)
    slot(SCD, 'amfg', MFG, E_ALLOC, 'm', None, -1)
    slot(SCM, 'pv', 'kk', 'ii', 'mi', 'bci', 1)


# ===================================================================== 月度底稿
YD = []                  # (key, header, formula builder fn(m) -> formula body)


def yd_cols():
    cols = [('m', '月序', None)]
    for k in range(1, NCH + 1):
        cols.append((f'rev{k}', f'收入项目{k}', lambda m, k=k: f'-({Q(REV, ent=k, m=m)})'))
    cols += [('revall', '营业收入（收入项目合计）', lambda m: f'-({Q(REV, m=m)})'),
             ('orev', '其他业务收入', lambda m: f'-({Q(OREV, m=m)})'),
             ('radj', '销售折让抹零', lambda m: Q(RADJ, m=m))]
    for k in range(1, NCH + 1):
        cols.append((f'cogs{k}', f'销售成本{k}', lambda m, k=k: Q(COGS, ent=k, m=m)))
    cols += [('cogs', '销售成本', lambda m: Q(COGS, m=m)),
             ('fee', '进货运费差价', lambda m: Q(OCOST, ent=E_FEE, m=m)),
             ('adj', '盘亏报损', lambda m: Q(OCOST, ent=E_ADJ, m=m)),
             ('reb', '采购返利', lambda m: Q(OCOST, ent=E_REB, m=m)),
             ('use', '物料领用', lambda m: Q(OCOST, ent=E_USE, m=m)),
             ('ocat', '其他营业成本', lambda m: Q(OCOST, ent=('<', 900), m=m)),
             ('mfg', '制造费用（没分出去的）', lambda m: Q(MFG, m=m)),
             ('proj', '项目成本', lambda m: Q(PROJ, m=m)),
             ('taxf', '税金及附加', lambda m: Q(TAXF, m=m)),
             ('sell', '销售费用', lambda m: Q(SELL, m=m)),
             ('adm', '管理费用', lambda m: Q(ADM, m=m)),
             ('fin', '财务费用', lambda m: Q(FIN, m=m)),
             ('oinc', '其他收益', lambda m: f'-({Q(OINC, m=m)})'),
             ('noi', '营业外收入', lambda m: f'-({Q(NOI, m=m)})'),
             ('noe', '营业外支出', lambda m: Q(NOE, m=m)),
             ('itax', '所得税', lambda m: Q(ITAX, m=m))]
    cols += [('rev', '营业收入', None), ('cost', '营业成本', None), ('gross', '毛利', None), ('op', '营业利润', None),
             ('tot', '利润总额', None), ('np', '净利润', None)]
    return cols


def build_ydd(wb):
    ws = wb.create_sheet(YDD)
    ws.sheet_state = 'hidden'
    ws['A1'] = '利润表每一行 × 开账起每个月（按首页选的公司）'
    ws['A1'].font = F_NOTE
    cols = yd_cols()
    C = {k: CL(1 + i) for i, (k, _, _) in enumerate(cols)}
    YD[:] = cols
    for k, h, _ in cols:
        helper(ws, 5, C[k], h)
        nm(f'ydd_{k}', loc(YDD, C[k], D0, D0 + N_MON - 1))
    for m in range(1, N_MON + 1):
        x = D0 + m - 1
        g = lambda k: f'{C[k]}{x}'
        ws.cell(x, 1, m)
        for k, h, fn in cols:
            if fn:
                ws.cell(x, CI(C[k]), f'={fn(g("m"))}')
        ws.cell(x, CI(C['rev']), f'={g("revall")}+{g("orev")}-{g("radj")}')
        ws.cell(x, CI(C['cost']), '=' + '+'.join(g(k) for k in ('cogs', 'fee', 'adj', 'reb', 'use', 'ocat', 'mfg', 'proj')))
        ws.cell(x, CI(C['gross']), f'={g("rev")}-{g("cost")}')
        ws.cell(x, CI(C['op']), f'={g("gross")}-{g("taxf")}-{g("sell")}-{g("adm")}-{g("fin")}')
        ws.cell(x, CI(C['tot']), f'={g("op")}+{g("oinc")}+{g("noi")}-{g("noe")}')
        ws.cell(x, CI(C['np']), f'={g("tot")}-{g("itax")}')


def ydm(k, m):
    """月度底稿 column k at month m (0 outside the book)"""
    return f'IF(AND({m}>=1,{m}<={N_MON}),INDEX(ydd_{k},{m}),0)'


def ydy(k):
    """月度底稿 column k summed over the selected year up to the selected month"""
    return f'SUMIFS(ydd_{k},ydd_m,">="&年起序,ydd_m,"<="&末序)'


def ydc(k, t='末序'):
    """月度底稿 column k from 开账 to month t"""
    return f'SUMIFS(ydd_{k},ydd_m,"<="&{t})'


# ===================================================================== 往来底稿
WL = {}                  # key -> column letter
# what a customer owes from (销售、服务收入、项目交付) and what we owe a supplier from (采购): (镜像前缀, 金额, 日期, 月序, 要开票)
SALE_SRC = ([('xsm', 'sa', 'du', 'mi', 'invu')] if HAS_INV else []) + ([('svm', 'sa', 'du', 'mi', 'invu')] if HAS_SVC else []) \
    + ([('pjm', 'rv', 'ddu', 'dm', 'invp')] if HAS_PROJ else [])
BUY_SRC = [('cgm', 'pa', 'du', 'mi', 'invu')] if HAS_INV else []
# invoices expected from suppliers: purchases marked 是否收票＝是, plus 费用登记 and expenses paid in 资金台帐 whose 往来单位 has
# 默认开票＝是 (the iv columns are already 0 when no invoice is expected)
INV_BUY_SRC = BUY_SRC + [('fym', 'iv', 'du', 'mi', None), ('zjm', 'iv', 'du', 'mi', None)]


def build_wld(wb):
    ws = wb.create_sheet(WLD)
    ws.sheet_state = 'hidden'
    ws['A1'] = '每个往来单位一行：余额（月末、年初）、账龄、本年发生、每月新旧账（客户）'
    ws['A1'].font = F_NOTE
    n = DW_T.n
    keys = ['j', 'name', 'tc', 'act', 'hE', 'hB', 'oE', 'oB', 'lE', 'lB', 'arE', 'preE', 'ppE', 'apE', 'ohE', 'olE', 'arB', 'preB', 'ppB',
            'apB', 'ohB', 'olB', 'term', 's30', 's60', 's90', 'sterm', 'a30', 'a60', 'a90', 'a90p', 'over', 'lastr', 'ysale', 'yrec',
            'ybuy', 'ypay', 'yadj', 'p30', 'p60', 'p90', 'pterm', 'pover',
            'needi', 'gotI', 'needr', 'gotR', 'ni0', 'nr0', 'myi', 'mgi', 'myr', 'mgr',
            'fAR', 'cAR', 'fAP', 'cAP', 'fO', 'cO', 'fI', 'cI', 'fR', 'cR', 'fL', 'cL']
    keys += [f'R{i}' for i in range(1, 13)] + [f'A{i}' for i in range(1, 13)] + [f'D{i}' for i in range(1, 13)]
    C = {k: CL(1 + i) for i, k in enumerate(keys)}
    WL.update(C)
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
        nm(f'wld_{k}', loc(WLD, c_, D0, D0 + n - 1))
    cond = ',zjm_co,公司条件' if MULTI else ''
    for j in range(1, n + 1):
        x = D0 + j - 1
        g = lambda k: f'{C[k]}{x}'
        f = {}
        f['j'] = j
        f['name'] = f'=INDEX(dwm_name,{j})&""'
        f['tc'] = f'=IF(INDEX(dwm_ok,{j})=1,INDEX(dwm_tc,{j}),0)'
        acts = [f'INDEX(dwm_h0,{j})<>0', f'INDEX(dwm_o0,{j})<>0', f'COUNTIF(zjm_ui,{j})>0', f'COUNTIF(fym_ui,{j})>0', f'COUNTIF(tzm_ui,{j})>0',
                f'COUNTIF(qcm_qe,{j})>0', f'INDEX(dwm_ni0,{j})<>0', f'INDEX(dwm_nr0,{j})<>0', f'COUNTIF(fpm_ui,{j})>0']
        acts += [f'COUNTIF({m_}_ui,{j})>0' for m_ in dict.fromkeys(s_[0] for s_ in SALE_SRC + BUY_SRC)]
        if HAS_FA:
            acts.append(f'COUNTIF(zcm_ui,{j})>0')
        f['act'] = f'=IF({g("tc")}=0,0,IF(OR({",".join(acts)}),1,0))'
        z = lambda body: f'=IF({g("act")}=0,0,{body})'
        f['hE'] = z(QE(UNIT, ent=j))
        f['hB'] = z(QB(UNIT, ent=j))
        f['oE'] = z(QE(OTH, ent=j))
        f['oB'] = z(QB(OTH, ent=j))
        f['lE'] = z(QE(LOAN, ent=j))
        f['lB'] = z(QB(LOAN, ent=j))
        for s in 'EB':
            h = g('h' + s)
            tc = g('tc')
            f['ar' + s] = f'=IF(OR({tc}=1,{tc}=3),MAX(0,{h}),0)'
            f['pre' + s] = f'=IF({tc}=1,MAX(0,-{h}),0)'
            f['pp' + s] = f'=IF({tc}=2,MAX(0,{h}),0)'
            f['ap' + s] = f'=IF(OR({tc}=2,{tc}=3),MAX(0,-{h}),0)'
            f['oh' + s] = f'=IF({tc}>=4,MAX(0,{h}),0)'
            f['ol' + s] = f'=IF({tc}>=4,MAX(0,-{h}),0)'
        f['term'] = f'=IF({g("tc")}=0,0,INDEX(dwm_termu,{j}))'
        win = lambda src, days: '+'.join(f'SUMIFS({m_}_{a_},{m_}_ui,{j},{m_}_{d_},">"&(月末-{days}),{m_}_{d_},"<="&月末)'
                                         for m_, a_, d_, mo_, iv_ in src) or '0'
        sw = lambda days: win(SALE_SRC, days)
        pw = lambda days: win(BUY_SRC, days)
        fyw = lambda days: f'SUMIFS(fym_fa,fym_ui,{j},fym_du,">"&(月末-{days}),fym_du,"<="&月末)'
        f['s30'] = z(sw(30))
        f['s60'] = z(sw(60))
        f['s90'] = z(sw(90))
        f['sterm'] = z(sw(g('term')))
        hp = f'MAX(0,{g("hE")})'
        f['a30'] = f'=MIN({hp},{g("s30")})'
        f['a60'] = f'=MIN({hp},{g("s60")})-MIN({hp},{g("s30")})'
        f['a90'] = f'=MIN({hp},{g("s90")})-MIN({hp},{g("s60")})'
        f['a90p'] = f'={hp}-MIN({hp},{g("s90")})'
        f['over'] = f'={hp}-MIN({hp},MAX(0,{g("sterm")}))'
        f['lastr'] = z(f'_xlfn.MAXIFS(zjm_du,zjm_ui,{j},zjm_ct,{T_SK},zjm_ok,1,zjm_mi,"<="&末序)')
        yr = f'zjm_mi,">="&年起序,zjm_mi,"<="&末序'
        yy = lambda src: '+'.join(f'SUMIFS({m_}_{a_},{m_}_ui,{j},{m_}_{mo_},">="&年起序,{m_}_{mo_},"<="&末序)'
                                  for m_, a_, d_, mo_, iv_ in src) or '0'
        f['ysale'] = z(yy(SALE_SRC))
        f['ybuy'] = z(yy(BUY_SRC))
        f['yrec'] = z(f'SUMIFS(zjm_v,zjm_ui,{j},zjm_k2,{UNIT},zjm_v,">0",{yr})')
        f['ypay'] = z(f'-SUMIFS(zjm_v,zjm_ui,{j},zjm_k2,{UNIT},zjm_v,"<0",{yr})')
        f['yadj'] = z(f'SUMIFS(tzm_ta,tzm_ui,{j},tzm_mi,">="&年起序,tzm_mi,"<="&末序)+SUMIFS(fym_fa,fym_ui,{j},fym_mi,">="&年起序,fym_mi,"<="&末序)')
        ap = f'MAX(0,-{g("hE")})'
        f['p30'] = z(f'{pw(30)}+{fyw(30)}')
        f['p60'] = z(f'{pw(60)}+{fyw(60)}')
        f['p90'] = z(f'{pw(90)}+{fyw(90)}')
        f['pterm'] = z(f'{pw(g("term"))}+{fyw(g("term"))}')
        f['pover'] = f'={ap}-MIN({ap},MAX(0,{g("pterm")}))'
        # invoices (to the selected month end; 公司条件 on the company columns)
        ic = lambda m: f',{m}_bci,公司条件' if MULTI else ''
        f['ni0'] = f'=IF({g("tc")}=0,0,INDEX(dwm_ni0,{j}))'
        f['nr0'] = f'=IF({g("tc")}=0,0,INDEX(dwm_nr0,{j}))'
        need = lambda src, mcrit: '+'.join(f'SUMIFS({m_}_{a_},{m_}_ui,{j}' + (f',{m_}_{iv_},1' if iv_ else '')
                                          + f',{m_}_{mo_},{mcrit}{ic(m_)})' for m_, a_, d_, mo_, iv_ in src) or '0'
        f['needi'] = z(need(SALE_SRC, '"<="&末序'))
        f['needr'] = z(need(INV_BUY_SRC, '"<="&末序'))
        f['myi'] = z(need(SALE_SRC, '本月序'))
        f['myr'] = z(need(INV_BUY_SRC, '本月序'))
        f['gotI'] = z(f'SUMIFS(fpm_totu,fpm_ui,{j},fpm_di,1,fpm_ok,1,fpm_mi,"<="&末序{ic("fpm")})')
        f['gotR'] = z(f'SUMIFS(fpm_totu,fpm_ui,{j},fpm_di,2,fpm_ok,1,fpm_mi,"<="&末序{ic("fpm")})')
        f['mgi'] = z(f'SUMIFS(fpm_totu,fpm_ui,{j},fpm_di,1,fpm_ok,1,fpm_mi,本月序{ic("fpm")})')
        f['mgr'] = z(f'SUMIFS(fpm_totu,fpm_ui,{j},fpm_di,2,fpm_ok,1,fpm_mi,本月序{ic("fpm")})')
        # list flags
        f['fAR'] = f'=IF(AND(OR({g("tc")}=1,{g("tc")}=3),OR(ABS({g("hE")})>0.005,ABS({g("hB")})>0.005,{g("ysale")}<>0,{g("yrec")}<>0)),1,0)'
        f['fAP'] = f'=IF(AND(OR({g("tc")}=2,{g("tc")}=3),OR(ABS({g("hE")})>0.005,ABS({g("hB")})>0.005,{g("ybuy")}<>0,{g("ypay")}<>0,{g("yadj")}<>0)),1,0)'
        f['fO'] = (f'=IF(AND({g("tc")}>0,OR(ABS({g("oE")})>0.005,ABS({g("oB")})>0.005,AND({g("tc")}>=4,ABS({g("hE")})>0.005))),1,0)')
        f['fL'] = f'=IF(AND({g("tc")}>0,OR(ABS({g("lE")})>0.005,ABS({g("lB")})>0.005)),1,0)'
        f['fI'] = f'=IF(AND({g("tc")}>0,OR({g("ni0")}+{g("needi")}<>0,{g("gotI")}<>0)),1,0)'
        f['fR'] = f'=IF(AND({g("tc")}>0,OR({g("nr0")}+{g("needr")}<>0,{g("gotR")}<>0)),1,0)'
        for fk, ck in (('fAR', 'cAR'), ('fAP', 'cAP'), ('fO', 'cO'), ('fI', 'cI'), ('fR', 'cR'), ('fL', 'cL')):
            f[ck] = f'={g(fk)}' if j == 1 else f'={C[ck]}{x - 1}+{g(fk)}'
        # 每月新旧账 (客户): R = 收款, A = 上月底的余额, D = 旧账收回
        isc = f'OR({g("tc")}=1,{g("tc")}=3)'
        for i in range(1, 13):
            mm = ym(i)
            f[f'R{i}'] = f'=IF(AND({g("act")}=1,{isc}),SUMIFS(zjm_v,zjm_ui,{j},zjm_ct,{T_SK},zjm_mi,{mm}{cond}),0)'
            f[f'A{i}'] = f'=IF(AND({g("act")}=1,{isc},{g(f"R{i}")}>0),{Q(UNIT, ent=j, t=f"({mm}-1)", co=True)},0)'
            f[f'D{i}'] = f'=IF({g(f"R{i}")}<=0,0,MIN({g(f"R{i}")},MAX(0,{g(f"A{i}")})))'
        for k, v in f.items():
            c_ = ws.cell(x, CI(C[k]), v)


def build_zhd(wb):
    """每个账户一行：月初、月末、年初余额，本月（本年）收入、支出、转入、转出，每月进出（选的那一年 1～12 月）"""
    ws = wb.create_sheet(ZHD)
    ws.sheet_state = 'hidden'
    ws['A1'] = '每个账户一行（余额、进出）'
    ws['A1'].font = F_NOTE
    keys = ['j', 'name', 'ok', 'type', 'co', 'balE', 'balB', 'balM', 'min', 'mout', 'mtin', 'mtout', 'yin', 'yout', 'ytin', 'ytout', 'f',
            'c'] + [f'in{i}' for i in range(1, 13)] + [f'out{i}' for i in range(1, 13)]
    C = {k: CL(1 + i) for i, k in enumerate(keys)}
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
        nm(f'zhd_{k}', loc(ZHD, c_, D0, D0 + N_ACC - 1))
    for j in range(1, N_ACC + 1):
        x = D0 + j - 1
        g = lambda k: f'{C[k]}{x}'
        f = {'j': j, 'name': f'=INDEX(acm_name,{j})&""', 'ok': f'=INDEX(acm_ok,{j})', 'type': f'=INDEX(acm_type,{j})',
             'co': f'=INDEX(acm_co,{j})'}
        z = lambda body: f'=IF({g("ok")}<>1,0,{body})'
        f['balE'] = z(QE(CASH, ent=j))
        f['balB'] = z(QB(CASH, ent=j))
        f['balM'] = z(f'IF(本月序<1,{QE(CASH, ent=j)},{Q(CASH, ent=j, t="(末序-1)", co=False)})')
        mm = 'zjm_mi,本月序'
        yy = 'zjm_mi,">="&年起序,zjm_mi,"<="&末序'
        for pre, per in (('m', mm), ('y', yy)):
            f[pre + 'in'] = z(f'SUMIFS(zjm_v,zjm_a,{j},zjm_v,">0",zjm_pe,0,{per})')
            f[pre + 'out'] = z(f'-SUMIFS(zjm_v,zjm_a,{j},zjm_v,"<0",zjm_pe,0,{per})')
            f[pre + 'tin'] = z(f'SUMIFS(zjm_v,zjm_a,{j},zjm_v,">0",zjm_pe,">0",{per})-SUMIFS(zjm_v,zjm_pe,{j},zjm_v,"<0",{per})')
            f[pre + 'tout'] = z(f'-SUMIFS(zjm_v,zjm_a,{j},zjm_v,"<0",zjm_pe,">0",{per})+SUMIFS(zjm_v,zjm_pe,{j},zjm_v,">0",{per})')
        if MULTI:
            f['f'] = f'=IF(AND({g("ok")}=1,OR(选公司=0,{g("co")}=选公司)),1,0)'
        else:
            f['f'] = f'=IF({g("ok")}=1,1,0)'
        f['c'] = f'={g("f")}' if j == 1 else f'={C["c"]}{x - 1}+{g("f")}'
        for i in range(1, 13):
            m = ym(i)
            f[f'in{i}'] = z(f'SUMIFS(zjm_v,zjm_a,{j},zjm_v,">0",zjm_mi,{m})-SUMIFS(zjm_v,zjm_pe,{j},zjm_v,"<0",zjm_mi,{m})')
            f[f'out{i}'] = z(f'-SUMIFS(zjm_v,zjm_a,{j},zjm_v,"<0",zjm_mi,{m})+SUMIFS(zjm_v,zjm_pe,{j},zjm_v,">0",zjm_mi,{m})')
        for k, v in f.items():
            ws.cell(x, CI(C[k]), v)


# ===================================================================== 类别底稿
LB_KEYS = None


def build_lbd(wb):
    """每个收支类别一行：现金（资金台帐按月份：流入、流出），权责（利润表按归属月份），待摊／预提余额，各张表要列的旗标"""
    global LB_KEYS
    ws = wb.create_sheet('类别底稿')
    ws.sheet_state = 'hidden'
    ws['A1'] = '每个收支类别一行：现金流入流出（资金台帐、按付款月份）、权责金额（按归属月份）、待摊预提余额'
    ws['A1'].font = F_NOTE
    keys = (['c', 'name', 'type', 'ok', 'posM', 'negM', 'posY', 'negY', 'accM', 'accY', 'prepE', 'prepB', 'fI', 'cI', 'fE', 'cE', 'fF',
             'cF', 'fJ', 'cJ'] + [f'pos{i}' for i in range(1, 13)] + [f'neg{i}' for i in range(1, 13)] + [f'acc{i}' for i in range(1, 13)])
    LB_KEYS = keys
    C = {k: CL(1 + i) for i, k in enumerate(keys)}
    for k, c_ in C.items():
        helper(ws, 5, c_, k)
        nm(f'lbd_{k}', loc('类别底稿', c_, D0, D0 + N_CAT - 1))
    cond = ',zjm_co,公司条件' if MULTI else ''
    for c in range(1, N_CAT + 1):
        x = D0 + c - 1
        g = lambda k: f'{C[k]}{x}'
        f = {'c': c, 'name': f'=INDEX(ctm_name,{c})&""', 'type': f'=IF(INDEX(ctm_ok,{c})=1,INDEX(ctm_type,{c}),0)',
             'ok': f'=INDEX(ctm_ok,{c})'}
        z = lambda body: f'=IF({g("ok")}<>1,0,{body})'
        cash = lambda per, sgn: f'{"-" if sgn < 0 else ""}SUMIFS(zjm_v,zjm_ci,{c},zjm_v,"{">0" if sgn > 0 else "<0"}",{per}{cond})'
        f['posM'] = z(cash('zjm_mi,本月序', 1))
        f['negM'] = z(cash('zjm_mi,本月序', -1))
        f['posY'] = z(cash('zjm_mi,">="&年起序,zjm_mi,"<="&末序', 1))
        f['negY'] = z(cash('zjm_mi,">="&年起序,zjm_mi,"<="&末序', -1))
        acc = lambda m: f'({Q(OREV, ent=c, m=m)})+({Q([(">=", 52), ("<=", 74)], ent=c, m=m)})'
        sgn = f'IF({g("type")}={T_QS},-1,1)'
        f['accM'] = z(f'{sgn}*({acc("本月序")})')
        f['accY'] = '=' + '+'.join(f'IF(选月>={i},{C[f"acc{i}"]}{x},0)' for i in range(1, 13))
        f['prepE'] = z(QE(PREP, ent=c))
        f['prepB'] = z(QB(PREP, ent=c))
        t = g('type')
        f['fI'] = f'=IF(OR({t}={T_QS},{t}={T_WL}),1,0)'
        f['fE'] = f'=IF(OR({t}={T_FK},{t}={T_FY},{t}={T_ZC},{t}={T_WL}),1,0)'
        f['fF'] = f'=IF(OR({t}={T_FY},{t}={T_QS}),1,0)'
        f['fJ'] = f'=IF(OR({t}={T_JK},{t}={T_TR},{t}={T_TQ}),1,0)'
        for fk, ck in (('fI', 'cI'), ('fE', 'cE'), ('fF', 'cF'), ('fJ', 'cJ')):
            f[ck] = f'={g(fk)}' if c == 1 else f'={C[ck]}{x - 1}+{g(fk)}'
        for i in range(1, 13):
            m = ym(i)
            f[f'pos{i}'] = z(cash(f'zjm_mi,{m}', 1))
            f[f'neg{i}'] = z(cash(f'zjm_mi,{m}', -1))
            f[f'acc{i}'] = z(f'IF(AND({m}>=1,{m}<={N_MON}),{sgn}*({acc(m)}),0)')
        for k, v in f.items():
            ws.cell(x, CI(C[k]), v)
