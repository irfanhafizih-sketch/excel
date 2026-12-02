"""A097 book 2 — 工程合同: 公司设置, 往来单位, 项目档案, 合同台账, 产值确认, 成本登记, 往来调整, 期初往来, 期初余额,
销项发票 / 进项发票 (电子税务局导出的整张表贴进来), 合同列表 (hidden: lists for the drop-downs, settings worked out), 提示文字.
Every row works out small numeric keys; the report book sums them. Keys of the 对方 side (借方键 / 贷方键) use the same coding as
资金台帐's 对方键: (kind*100000 + 公司序*1000 + entity)*1000 + 月序, so one SUMIFS range covers all three sources."""
from base97 import *
from presets97 import COST_CLASS_NOTES, SETTINGS

B = 2
OPEN, Y0 = '开账日2', '开账年2'


def kkey(kind, ci, ent, mo):
    return f'(({kind}*{K_KIND}+{ci}*1000+{ent})*{KM}+{mo})'


def mo2(d):
    return f'IF(AND(ISNUMBER({d}),{d}>=36526,{d}<73051),IF({d}>={OPEN},(YEAR({d})-{Y0})*12+MONTH({d}),0),0)'


def dateok(d):
    return f'AND(ISNUMBER({d}),{d}>=36526,{d}<73051)'


def opt_first(col_, r, r0, name_cell):
    """1 when the text in name_cell is not blank and appears for the first time from r0 down to r"""
    return f'IF({tr(name_cell)}="",0,IF(COUNTIF(${col_}${r0}:{col_}{r},{name_cell})=1,1,0))'


# ===================================================================== 公司设置
def build_cs(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '工程合同 · 公司设置（开账日期、收入口径、税金口径、公司、成本分类）', COc['tip'])
    note(ws, '① 开账日期：三本从这一天开始记（资金台帐的账户余额、合同的「开账前累计」、期初往来都是这一天的状态）。收入确认口径：'
             '产值（按【产值确认】每个月报的产值）、开票（按销项发票）、收款（收到钱才算收入），每个合同可以自己改。税金口径：实缴＝资金台帐交的税'
             '就是那个月的税金（默认）；估算＝按发票算增值税（销项－进项）、附加、印花、所得税。预计税费是她原来项目汇总的算法（工程利润用）。'
             '② 公司：最多 16 家，资金台帐的账户、项目、合同都选这里的简称；全称要跟发票上的一样（贴发票时按全称认公司）。③ 成本分类固定这 12 类。',
         COc['tip'], height=70)
    ws.freeze_panes = 'A5'
    section(ws, 3, '① 设置', 1)
    section(ws, 3, '② 公司（最多 16 家）', CIx(COc['short']))
    section(ws, 3, '③ 成本分类', CIx(CCc['name']))
    head(ws, 4, 'A', '项目')
    head(ws, 4, 'B', '值')
    head(ws, 4, 'C', '说明')
    for k, h in CO_SPEC:
        head(ws, 4, COc[k], h)
    for k, h in CC_SPEC:
        head(ws, 4, CCc[k], h)
    ws.row_dimensions[4].height = 36
    notes = {'open': '这一天以前的流水、产值不算（填在开账前累计、期初）', 'basis': '产值／开票／收款', 'taxmode': '实缴／估算',
             'title': '印在报表抬头', 'vr': '增值税只按产值的这一部分算（她的算法 20%）', 'vt': '13%', 'fj': '附加＝增值税×10%',
             'fjh': '小规模／小微减半＝50%', 'sl': '水利建设基金', 'slh': '', 'yh': '0.03%', 'yhh': '减半＝50%', 'lr': '估算利润率',
             'sd': '小型微利 5%'}
    import datetime as dt
    for k, label, v in SET_ROWS:
        r = SETr[k]
        plain(ws, r, 'A', label)
        if k == 'open':
            val = dt.datetime(2026, 1, 1)
            fmt = DATE
        elif k in ('basis', 'taxmode', 'title'):
            val = v if v != '' else None
            fmt = None
        else:
            val = v
            fmt = '0.00%' if v < 0.01 else '0%'
        inp(ws, r, SET_V, val, fmt)
        plain(ws, r, 'C', notes.get(k, ''))
    dv(ws, ','.join(BASES), f'{SET_V}{SETr["basis"]}')
    dv(ws, ','.join(TAXMODES), f'{SET_V}{SETr["taxmode"]}')
    widths(ws, {'A': 24, 'B': 12, 'C': 30, 'D': 2, COc['short']: 10, COc['full']: 26, COc['payer']: 11, COc['rate']: 9,
                COc['fj']: 8, COc['yh']: 8, COc['yhh']: 9, COc['sd']: 8, COc['note']: 16, COc['tip']: 28, 'O': 2,
                CCc['name']: 12, CCc['note']: 22})
    C = COc
    for i in range(N_CO):
        r = CO0 + i
        for k in ('short', 'full', 'payer', 'rate', 'fj', 'yh', 'yhh', 'sd', 'note'):
            inp(ws, r, C[k], None, {'rate': '0%', 'fj': '0%', 'yh': '0.00%', 'yhh': '0%', 'sd': '0%'}.get(k))
        c = lambda k: f'{C[k]}{r}'
        chain = codechain(B, [
            (f'COUNTIF(${C["short"]}${CO0}:{C["short"]}{r},{c("short")})>1', '公司简称重复'),
            (wild(c('short')), WILD_MSG),
            (f'AND({tr(c("short"))}<>"",{tr(c("full"))}="")', '注意：没填全称（贴发票时认不出这家公司）'),
        ])
        auto(ws, r, C['tip'], f'=IF({tr(c("short"))}="","",IF({chain}=0,"",INDEX(提示2,{chain})&""))')
    tip_rules(ws, C['tip'], CO0, CO1)
    dv(ws, '一般纳税人,小规模纳税人', f'{C["payer"]}{CO0}:{C["payer"]}{CO1}')
    for i, name in enumerate(COST_CLASSES):
        r = CC0 + i
        plain(ws, r, CCc['name'], name)
        plain(ws, r, CCc['note'], COST_CLASS_NOTES.get(name, ''))
    nm('公司简称', loc(ws.title, C['short'], CO0, CO1), B)
    nm('公司全称', loc(ws.title, C['full'], CO0, CO1), B)
    nm('公司税率', loc(ws.title, C['rate'], CO0, CO1), B)
    nm('成本分类名', loc(ws.title, CCc['name'], CC0, CC1), B)


# ===================================================================== 往来单位
def build_un(ws):
    C = UNc
    hidden = ['oi', 'first']
    last = list_head(ws, UN_SPEC, C, hidden, '工程合同 · 往来单位（客户、供应商、分包、个人、我们自己的公司）',
                     '资金台帐的「对方名称」、合同的合同方、成本登记的供应商、发票的购方／销方都对这里的名称。开票名称＝发票上的全称（贴发票时按它认；'
                     '空＝跟名称一样）。对应公司：这个单位就是我们 16 家公司之一才选（例如安徽语荟）：跟自己公司的往来＝自己账户之间转账，'
                     '跟别的公司的往来＝公司间往来（合计时抵掉）。默认项目：进项发票没选项目时用。名称不能重复，不能有 * ? ~。',
                     {'name': 22, 'full': 28, 'type': 9, 'own': 12, 'dpj': 16, 'note': 22, 'tip': 34}, TAB_ORANGE)
    for r in range(UN0, UN1 + 1):
        for k in ('name', 'full', 'type', 'own', 'dpj', 'note'):
            inp(ws, r, C[k])
        c = lambda k: f'{C[k]}{r}'
        f = {
            'oi': f'=IF({tr(c("own"))}="",0,IFERROR(MATCH({tr(c("own"))},公司简称,0),-1))',
            'first': '=' + opt_first(C['name'], r, UN0, c('name')),
        }
        chain = codechain(B, [
            (f'AND({tr(c("name"))}<>"",{c("first")}=0)', '名称重复（只认上面那个）'),
            (wild(c('name')), WILD_MSG),
            (f'{c("oi")}=-1', '对应公司不在【公司设置】'),
            (f'AND({tr(c("dpj"))}<>"",ISNA(MATCH({tr(c("dpj"))},项目名称,0)))', '注意：默认项目不在【项目档案】'),
        ])
        f['tip'] = f'=IF({tr(c("name"))}="","",IF({chain}=0,"",INDEX(提示2,{chain})&""))'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, UN1, last, tipcol=C['tip'], book=2)
    dv(ws, ','.join(UN_TYPES), f'{C["type"]}{UN0}:{C["type"]}{UN1}')
    dv(ws, '=L2_公司', f'{C["own"]}{UN0}:{C["own"]}{UN1}')
    dv(ws, '=L2_项目', f'{C["dpj"]}{UN0}:{C["dpj"]}{UN1}', warn=True)
    for k in ('name', 'full', 'oi', 'first'):
        nm({'name': '往来名称', 'full': '往来全称', 'oi': '往来对应公司序', 'first': '往来首个'}[k], loc(ws.title, C[k], UN0, UN1), B)


# ===================================================================== 项目档案
def build_pj(ws):
    C = PJc
    hidden = ['ci', 'first']
    last = list_head(ws, PJ_SPEC, C, hidden, '工程合同 · 项目档案（一个工程一行）',
                     '一个工程一行：项目名称（资金台帐的项目名称、合同、产值、成本都选这里的）、所属公司（合同的签约公司默认带这家）、负责人、'
                     '地址、开工竣工日期、状态。一个项目可以有几个合同（不同的合同方，或不同的签约公司），合同在【合同台账】登记。'
                     '公司共同的支出项目名称空着，或者建一个「综合」项目。名称不能重复，不能有 * ? ~。',
                     {'name': 20, 'co': 10, 'mgr': 9, 'addr': 20, 'start': 12, 'done': 12, 'state': 8, 'note': 20, 'nh': 7,
                      'tip': 30}, TAB_ORANGE)
    for r in range(PJ0, PJ1 + 1):
        for k in ('name', 'co', 'mgr', 'addr', 'start', 'done', 'state', 'note'):
            inp(ws, r, C[k], None, DATE if k in ('start', 'done') else None)
        c = lambda k: f'{C[k]}{r}'
        f = {
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'nh': f'=IF({tr(c("name"))}="","",COUNTIF(合同_pv,ROW()-{PJ0 - 1}))',
            'first': '=' + opt_first(C['name'], r, PJ0, c('name')),
        }
        chain = codechain(B, [
            (f'AND({tr(c("name"))}<>"",{c("first")}=0)', '项目名称重复（只认上面那个）'),
            (wild(c('name')), WILD_MSG),
            (f'{c("ci")}=0', '没选所属公司'),
            (f'{c("ci")}=-1', '所属公司不在【公司设置】'),
        ])
        f['tip'] = f'=IF({tr(c("name"))}="","",IF({chain}=0,"",INDEX(提示2,{chain})&""))'
        put(ws, r, C, f, hidden, {'nh': CNT})
    finish(ws, C, hidden, PJ1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_公司', f'{C["co"]}{PJ0}:{C["co"]}{PJ1}')
    dv(ws, ','.join(PJ_STATES), f'{C["state"]}{PJ0}:{C["state"]}{PJ1}')
    nm('项目名称', loc(ws.title, C['name'], PJ0, PJ1), B)
    nm('项目公司序', loc(ws.title, C['ci'], PJ0, PJ1), B)
    nm('项目首个', loc(ws.title, C['first'], PJ0, PJ1), B)


# ===================================================================== 合同台账
def build_ht(ws):
    C = HTc
    hidden = ['pi', 'ui', 'ci', 'ok', 'key', 'pk', 'pv', 'cu', 'fb', 'bc', 'code']
    last = list_head(ws, HT_SPEC, C, hidden, '工程合同 · 合同台账（一个合同一行）',
                     '一个合同一行：项目、合同方（客户，往来单位里的名称）、签约公司（淡绿＝项目的公司，可改）。同一家公司、同一个项目、同一个合同方'
                     '只登记一行（补充协议的金额加进来）：资金台帐「收工程款」按 公司＋项目＋对方名称 找到这个合同（对方名称对不上时，这家公司'
                     '在这个项目只有一个合同就算它）。收入口径（淡绿＝默认）、税率（淡绿＝公司的）可以改。开账前累计＝开账日以前的产值、开票、'
                     '收款、成本（报表的累计数、应收要用）。质保金额（淡绿）＝结算金额（没有用合同金额）×质保金比例。',
                     {'no': 12, 'pj': 16, 'party': 18, 'co': 9, 'kind': 9, 'sign': 12, 'amt': 14, 'rate': 7, 'basis': 7, 'settle': 14,
                      'sdate': 12, 'qr': 7, 'qamt': 12, 'qdue': 12, 'terms': 18, 'ov': 13, 'oi': 13, 'orc': 13, 'oc': 13, 'state': 8,
                      'note': 18, 'tip': 36}, TAB_ORANGE, note_h=70)
    for r in range(HT0, HT1 + 1):
        c = lambda k: f'{C[k]}{r}'
        for k in ('no', 'pj', 'party', 'kind', 'sign', 'amt', 'settle', 'sdate', 'qr', 'qdue', 'terms', 'ov', 'oi', 'orc', 'oc',
                  'state', 'note'):
            inp(ws, r, C[k], None, DATE if k in ('sign', 'sdate', 'qdue') else (MONEY0 if k in ('amt', 'settle', 'ov', 'oi', 'orc', 'oc')
                                                                                  else ('0%' if k == 'qr' else None)))
        calc_cell(ws, r, C['co'], f'=IF({c("pi")}<1,"",IF(INDEX(项目公司序,{c("pi")})>0,INDEX(公司简称,INDEX(项目公司序,{c("pi")}))&"",""))', GEN)
        calc_cell(ws, r, C['rate'], f'=IF({c("ci")}<1,"",IF(ISNUMBER(INDEX(公司税率,{c("ci")})),INDEX(公司税率,{c("ci")}),0.13))', '0%')
        calc_cell(ws, r, C['basis'], f'=IF({tr(c("pj"))}="","",INDEX(L2_口径清单,默认口径码)&"")', GEN)
        calc_cell(ws, r, C['qamt'], f'=IF(N({c("qr")})=0,"",ROUND(IF(N({c("settle")})<>0,N({c("settle")}),N({c("amt")}))*N({c("qr")}),2))',
                  MONEY0)
        pk = f'{c("pi")}*1000+MAX({c("ui")},0)'
        f = {
            'pi': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},项目名称,0),-1))',
            'ui': f'=IF({tr(c("party"))}="",0,IFERROR(MATCH({tr(c("party"))},往来名称,0),-1))',
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'ok': (f'=IF(AND({c("pi")}>0,{c("ui")}>0,{c("ci")}>0,COUNTIFS(${C["pi"]}${HT0}:{C["pi"]}{r},{c("pi")},'
                   f'${C["ui"]}${HT0}:{C["ui"]}{r},{c("ui")},${C["ci"]}${HT0}:{C["ci"]}{r},{c("ci")})=1),1,0)'),
            'key': f'=IF({c("ok")}=1,({c("ci")}*1000+{c("pi")})*1000+{c("ui")},0)',
            'pk': f'=IF({c("ok")}=1,{pk},0)',
            'pv': f'=IF({c("ok")}=1,{c("pi")},0)',
            'cu': f'=IF({c("ok")}=1,{c("ci")}*1000+{c("ui")},0)',
            'fb': (f'=IF({c("ok")}<>1,0,IF(COUNTIFS(${C["pv"]}${HT0}:${C["pv"]}${HT1},{c("pi")},${C["ci"]}${HT0}:${C["ci"]}${HT1},{c("ci")},'
                   f'${C["ok"]}${HT0}:${C["ok"]}${HT1},1)=1,({c("ci")}*1000+{c("pi")})*1000,0))'),
            'bc': f'=IF({c("ok")}<>1,0,IFERROR(MATCH({tr(c("basis"))},L2_口径清单,0),默认口径码))',
        }
        chain = codechain(B, [
            (f'AND({tr(c("pj"))}="",OR({tr(c("party"))}<>"",{tr(c("amt"))}<>""))', '没填项目名称（这个合同不算）'),
            (f'{c("pi")}=-1', '项目不在【项目档案】（这个合同不算）'),
            (f'AND({tr(c("pj"))}<>"",{c("ui")}=0)', '没填合同方（这个合同不算）'),
            (f'{c("ui")}=-1', '合同方不在【往来单位】（这个合同不算）'),
            (f'AND({tr(c("pj"))}<>"",{c("ci")}=0)', '没有签约公司（项目也没选公司）'),
            (f'{c("ci")}=-1', '签约公司不在【公司设置】'),
            (f'AND({c("pi")}>0,{c("ui")}>0,{c("ci")}>0,{c("ok")}=0)', '同一家公司、同一个项目、同一个合同方已经登记过（只认上面那个；补充协议的金额加进那一行）'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '合同金额要填数字'),
            (f'AND({tr(c("basis"))}<>"",ISNA(MATCH({tr(c("basis"))},L2_口径清单,0)))', '注意：收入口径填 产值／开票／收款（按默认算）'),
            (f'AND({c("ok")}=1,N({c("ov")})=0,N({c("oi")})=0,N({c("orc")})<>0,{c("bc")}=1)',
             '注意：开账前收了款但没填开账前累计产值（应收会是负数＝预收）'),
        ])
        f['code'] = '=' + chain
        f['tip'] = f'=IF({c("code")}=0,"",INDEX(提示2,{c("code")})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, HT1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_项目', f'{C["pj"]}{HT0}:{C["pj"]}{HT1}', warn=True)
    dv(ws, '=L2_往来', f'{C["party"]}{HT0}:{C["party"]}{HT1}', warn=True)
    dv(ws, '=L2_公司', f'{C["co"]}{HT0}:{C["co"]}{HT1}')
    dv(ws, ','.join(HT_KINDS), f'{C["kind"]}{HT0}:{C["kind"]}{HT1}', warn=True)
    dv(ws, ','.join(BASES), f'{C["basis"]}{HT0}:{C["basis"]}{HT1}')
    dv(ws, ','.join(HT_STATES), f'{C["state"]}{HT0}:{C["state"]}{HT1}', warn=True)
    ws.freeze_panes = 'D4'
    for k in ('no', 'pi', 'ui', 'ci', 'ok', 'key', 'pk', 'pv', 'cu', 'fb', 'bc', 'amt', 'settle', 'qamt', 'qdue', 'ov', 'oi', 'orc', 'oc',
              'rate', 'state', 'pj', 'party', 'co', 'sign', 'kind', 'sdate'):
        nm(f'合同_{k}', loc(ws.title, C[k], HT0, HT1), B)


def contract_of(c, pi_ref, ui_ref, no_ref, pj_text):
    """合同序 from 合同编号 (if typed) or 项目＋合同方 (one contract with that pair) or the project's only contract"""
    return (f'IF({tr(no_ref)}<>"",IFERROR(MATCH({tr(no_ref)},合同_no,0)*(INDEX(合同_ok,MATCH({tr(no_ref)},合同_no,0))=1),0),'
            f'IF({pi_ref}<1,0,IF({ui_ref}>0,IF(COUNTIF(合同_pk,{pi_ref}*1000+{ui_ref})=1,MATCH({pi_ref}*1000+{ui_ref},合同_pk,0),0),'
            f'IF(AND({ui_ref}=0,COUNTIF(合同_pv,{pi_ref})=1),MATCH({pi_ref},合同_pv,0),0))))')


# ===================================================================== 产值确认
def build_cz(ws):
    C = CZc
    hidden = ['pi', 'ui', 'hi', 'mo', 'ci', 'ok', 'kv', 'rk', 'code']
    last = list_head(ws, CZ_SPEC, C, hidden, '工程合同 · 产值确认（每个合同每个月报的产值）',
                     '每个合同每个月一行：日期（那个月的月末）、项目、合同方（这个项目只有一个合同可以空着）、本期产值（含税，那个月新增的，'
                     '不是累计；调减填负数）。同一个项目、同一个合同方有两家公司各签一个合同的，填合同编号。收入口径＝产值的合同按这里算收入；'
                     '别的口径的合同也照样看得到产值（工程利润、应收按产值）。开账日以前的产值不在这里填，填在合同的「开账前累计产值」。',
                     {'date': 14, 'pj': 18, 'party': 18, 'no': 14, 'amt': 14, 'note': 26, 'tip': 40}, TAB_ORANGE)
    for r in range(CZ0, CZ1 + 1):
        for k in ('date', 'pj', 'party', 'no', 'amt', 'note'):
            inp(ws, r, C[k], None, DATE if k == 'date' else (MONEY0 if k == 'amt' else None))
        c = lambda k: f'{C[k]}{r}'
        f = {
            'pi': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},项目名称,0),-1))',
            'ui': f'=IF({tr(c("party"))}="",0,IFERROR(MATCH({tr(c("party"))},往来名称,0),-1))',
            'hi': '=' + contract_of(c, c('pi'), c('ui'), c('no'), c('pj')),
            'mo': '=' + mo2(c('date')),
            'ci': f'=IF({c("hi")}<1,0,INDEX(合同_ci,{c("hi")}))',
            'ok': f'=IF(AND({c("hi")}>0,{c("mo")}>0,ISNUMBER({c("amt")})),1,0)',
            'kv': f'=IF({c("ok")}=1,{c("hi")}*{KM}+{c("mo")},0)',
            'rk': f'=IF(AND({c("ok")}=1,INDEX(合同_bc,MAX(1,{c("hi")}))=1),{c("ci")}*{KM}+{c("mo")},0)',
        }
        content = f'OR({tr(c("pj"))}<>"",{tr(c("amt"))}<>"")'
        chain = codechain(B, [
            (f'AND({content},{tr(c("date"))}="")', '没填日期（这一行不算）'),
            (f'AND({tr(c("date"))}<>"",NOT({dateok(c("date"))}))', '日期不对（这一行不算）'),
            (f'AND({content},{c("mo")}=0)', '（开账以前的不算：填在合同的开账前累计产值）'),
            (f'AND({content},{c("pi")}=0)', '没填项目名称（这一行不算）'),
            (f'{c("pi")}=-1', '项目不在【项目档案】（这一行不算）'),
            (f'{c("ui")}=-1', '合同方不在【往来单位】（这一行不算）'),
            (f'AND({tr(c("no"))}<>"",{c("hi")}=0)', '合同编号在【合同台账】找不到（这一行不算）'),
            (f'AND({content},{c("hi")}=0,{c("ui")}=0)', '这个项目有几个合同：合同方填一下（这一行不算）'),
            (f'AND({content},{c("hi")}=0)', '这个项目、合同方找不到合同（或者有两个，填合同编号）（这一行不算）'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '本期产值要填数字（这一行不算）'),
        ])
        f['code'] = '=' + chain
        f['tip'] = f'=IF({c("code")}=0,"",INDEX(提示2,{c("code")})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, CZ1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_项目', f'{C["pj"]}{CZ0}:{C["pj"]}{CZ1}', warn=True)
    dv(ws, '=L2_往来', f'{C["party"]}{CZ0}:{C["party"]}{CZ1}', warn=True)
    for k in ('kv', 'rk', 'amt', 'ok', 'code', 'hi', 'mo'):
        nm(f'产值_{k}', loc(ws.title, C[k], CZ0, CZ1), B)


# ===================================================================== 成本登记
def build_cb(ws):
    C = CBc
    hidden = ['ci', 'pi', 'ui', 'cci', 'mo', 'ok', 'kp', 'kd', 'kcr', 'code']
    last = list_head(ws, CB_SPEC, C, hidden, '工程合同 · 成本登记（发生了、还没付的成本：材料到货、分包结算）',
                     '已经发生、还没付钱的成本才在这里登记（例如材料月结、分包结算单）：日期、项目（公司共同的成本空着）、供应商／分包、'
                     '公司（淡绿＝项目的公司）、成本分类、金额（含税）。登记了就算成本、记欠这个供应商的应付；以后付钱时资金台帐用「付供应商款」'
                     '（冲应付，不再算成本）。当场付清的成本直接在资金台帐用项目成本类别记，不用来这里登记（不然算两次）。',
                     {'date': 12, 'pj': 18, 'party': 18, 'co': 9, 'cc': 10, 'amt': 14, 'inv': 7, 'memo': 26, 'tip': 40}, TAB_ORANGE)
    for r in range(CB0, CB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        for k in ('date', 'pj', 'party', 'cc', 'amt', 'inv', 'memo'):
            inp(ws, r, C[k], None, DATE if k == 'date' else (MONEY0 if k == 'amt' else None))
        calc_cell(ws, r, C['co'], f'=IF({c("pi")}<1,"",IF(INDEX(项目公司序,{c("pi")})>0,INDEX(公司简称,INDEX(项目公司序,{c("pi")}))&"",""))', GEN)
        f = {
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'pi': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},项目名称,0),-1))',
            'ui': f'=IF({tr(c("party"))}="",0,IFERROR(MATCH({tr(c("party"))},往来名称,0),-1))',
            'cci': f'=IF({tr(c("cc"))}="",0,IFERROR(MATCH({tr(c("cc"))},成本分类名,0),-1))',
            'mo': '=' + mo2(c('date')),
            'ok': f'=IF(AND({c("mo")}>0,{c("ci")}>0,{c("ui")}>0,{c("cci")}>0,ISNUMBER({c("amt")})),1,0)',
            'kp': f'=IF(AND({c("ok")}=1,{c("pi")}>0),({c("pi")}*100+{c("cci")})*{KM}+{c("mo")},0)',
            'kd': f'=IF({c("ok")}=1,{kkey(KIND_PL, c("ci"), c("cci"), c("mo"))},0)',
            'kcr': f'=IF({c("ok")}=1,{kkey(KIND_AP, c("ci"), c("ui"), c("mo"))},0)',
        }
        content = f'OR({tr(c("party"))}<>"",{tr(c("amt"))}<>"")'
        chain = codechain(B, [
            (f'AND({content},{tr(c("date"))}="")', '没填日期（这一行不算）'),
            (f'AND({tr(c("date"))}<>"",NOT({dateok(c("date"))}))', '日期不对（这一行不算）'),
            (f'AND({content},{c("mo")}=0)', '（开账以前的不算：开账时欠的填在【期初往来】）'),
            (f'AND({content},{c("ui")}=0)', '没填供应商（这一行不算）'),
            (f'{c("ui")}=-1', '供应商不在【往来单位】（这一行不算）'),
            (f'AND({content},{c("ci")}=0)', '没有公司（项目空着就要选公司）（这一行不算）'),
            (f'{c("ci")}=-1', '公司不在【公司设置】（这一行不算）'),
            (f'AND({content},{c("cci")}=0)', '没选成本分类（这一行不算）'),
            (f'{c("cci")}=-1', '成本分类不对（这一行不算）'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字（这一行不算）'),
            (f'{c("pi")}=-1', '注意：项目不在【项目档案】（算公司共同成本）'),
        ])
        f['code'] = '=' + chain
        f['tip'] = f'=IF({c("code")}=0,"",INDEX(提示2,{c("code")})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, CB1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_项目', f'{C["pj"]}{CB0}:{C["pj"]}{CB1}', warn=True)
    dv(ws, '=L2_往来', f'{C["party"]}{CB0}:{C["party"]}{CB1}', warn=True)
    dv(ws, '=L2_公司', f'{C["co"]}{CB0}:{C["co"]}{CB1}')
    dv(ws, '=成本分类名', f'{C["cc"]}{CB0}:{C["cc"]}{CB1}')
    dv(ws, '有,无', f'{C["inv"]}{CB0}:{C["inv"]}{CB1}', warn=True)
    for k in ('kp', 'kd', 'kcr', 'amt', 'ok', 'code'):
        nm(f'成本_{k}', loc(ws.title, C[k], CB0, CB1), B)


# ===================================================================== 往来调整
def build_tz(ws):
    C = TZc
    hidden = ['ki', 'ci', 'hi', 'pi', 'ui', 'ti', 'mo', 'ok', 'kd', 'kcr', 'kp', 'rk', 'code']
    last = list_head(ws, TZ_SPEC, C, hidden, '工程合同 · 往来调整（不经过资金账户的冲账）',
                     '没有钱进出账户、但要冲账的：代付劳务＝客户直接把钱付给了我们的劳务（冲这个合同的应收，算这个项目的劳务成本，计入空着＝劳务分包）；'
                     '其他方式收款＝合同的钱收到了、但没进这些账户（冲应收，先挂待查）；往来转费用／往来转收入＝往来单位的余额转成费用或收入'
                     '（例如保理、贴现被扣的费用：往来单位填银行或贴现方，计入选财务费用）；抵账＝客户的应收和供应商的应付互相抵（往来单位填供应商）。'
                     '公司（淡绿）＝合同或项目的公司。金额都填正数。',
                     {'date': 12, 'kind': 11, 'pj': 16, 'party': 16, 'no': 12, 'unit': 16, 'co': 9, 'to': 13, 'amt': 13, 'memo': 24,
                      'tip': 40},
                     TAB_ORANGE, note_h=70)
    for r in range(TZ0, TZ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        for k in ('date', 'kind', 'pj', 'party', 'no', 'unit', 'to', 'amt', 'memo'):
            inp(ws, r, C[k], None, DATE if k == 'date' else (MONEY0 if k == 'amt' else None))
        calc_cell(ws, r, C['co'], (f'=IF({c("hi")}>0,INDEX(公司简称,INDEX(合同_ci,{c("hi")}))&"",IF({c("pi")}<1,"",'
                                   f'IF(INDEX(项目公司序,{c("pi")})>0,INDEX(公司简称,INDEX(项目公司序,{c("pi")}))&"","")))'), GEN)
        k_ = c('ki')
        needs_h = f'OR({k_}=1,{k_}=2,{k_}=5)'
        needs_u = f'OR({k_}=3,{k_}=4,{k_}=5)'
        f = {
            'ki': f'=IF({tr(c("kind"))}="",0,IFERROR(MATCH({tr(c("kind"))},L2_调整类型,0),-1))',
            'pi': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},项目名称,0),-1))',
            'hi': (f'=IF({needs_h},{contract_of(c, c("pi"), "IF(" + tr(c("party")) + "=\"\",0,IFERROR(MATCH(" + tr(c("party")) + ",往来名称,0),-1))", c("no"), c("pj"))},0)'),
            'ui': f'=IF({tr(c("unit"))}="",0,IFERROR(MATCH({tr(c("unit"))},往来名称,0),-1))',
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'ti': (f'=IF({tr(c("to"))}="",IF({k_}=1,4,IF({k_}=3,{PL_ITEM0 + 4},IF({k_}=4,{PL_ITEM0 + 5},0))),'
                   f'IFERROR(MATCH({tr(c("to"))},成本分类名,0),IFERROR({PL_ITEM0}+MATCH({tr(c("to"))},L2_利润表项目,0),-1)))'),
            'mo': '=' + mo2(c('date')),
        }
        ok = (f'AND({c("mo")}>0,{k_}>0,{c("ci")}>0,ISNUMBER({c("amt")}),OR(NOT({needs_h}),{c("hi")}>0),OR(NOT({needs_u}),{c("ui")}>0),'
              f'OR({k_}=2,{k_}=5,{c("ti")}>0),OR({k_}<>1,AND({c("ti")}>=1,{c("ti")}<={N_CC})),'
              f'OR(NOT({needs_h}),{c("ci")}=INDEX(合同_ci,MAX(1,{c("hi")}))))')
        f['ok'] = f'=IF({ok},1,0)'
        ci, mo = c('ci'), c('mo')
        ar = kkey(KIND_AR, ci, c('hi'), mo)
        pl = kkey(KIND_PL, ci, c('ti'), mo)
        wl = kkey(KIND_WL, ci, c('ui'), mo)
        ap = kkey(KIND_AP, ci, c('ui'), mo)
        dq = kkey(KIND_BS, ci, BS_DQ, mo)
        # debit / credit side of each kind (amount always positive)
        f['kd'] = f'=IF({c("ok")}<>1,0,CHOOSE({k_},{pl},{dq},{pl},{wl},{ap}))'
        f['kcr'] = f'=IF({c("ok")}<>1,0,CHOOSE({k_},{ar},{ar},{wl},{pl},{ar}))'
        f['kp'] = (f'=IF(AND({c("ok")}=1,OR({k_}=1,{k_}=3),{c("pi")}>0),({c("pi")}*100+IF({c("ti")}<={N_CC},{c("ti")},{N_CC + 1}))'
                   f'*{KM}+{mo},0)')
        f['rk'] = (f'=IF(AND({c("ok")}=1,{needs_h},{c("hi")}>0),IF(INDEX(合同_bc,MAX(1,{c("hi")}))=3,{ci}*{KM}+{mo},0),0)')
        content = f'OR({tr(c("kind"))}<>"",{tr(c("amt"))}<>"")'
        chain = codechain(B, [
            (f'AND({content},{tr(c("date"))}="")', '没填日期（这一行不算）'),
            (f'AND({tr(c("date"))}<>"",NOT({dateok(c("date"))}))', '日期不对（这一行不算）'),
            (f'AND({content},{c("mo")}=0)', '（开账以前的不算）'),
            (f'AND({content},{k_}=0)', '没选调整类型（这一行不算）'),
            (f'{k_}=-1', '调整类型不对（这一行不算）'),
            (f'AND({needs_h},{c("pi")}=0)', '这种调整要填项目名称（这一行不算）'),
            (f'{c("pi")}=-1', '项目不在【项目档案】（这一行不算）'),
            (f'AND({needs_h},{c("hi")}=0)', '找不到合同：合同方或合同编号填一下（这一行不算）'),
            (f'AND({needs_h},{c("hi")}>0,{c("ci")}<>INDEX(合同_ci,MAX(1,{c("hi")})))', '公司跟合同的签约公司不一样（这一行不算）'),
            (f'AND({needs_u},{c("ui")}=0)', '这种调整要填往来单位（这一行不算）'),
            (f'{c("ui")}=-1', '往来单位不在【往来单位】（这一行不算）'),
            (f'AND({content},{c("ci")}<1)', '没有公司（这一行不算）'),
            (f'{c("ti")}=-1', '计入不对：选成本分类或利润表项目（这一行不算）'),
            (f'AND({k_}=1,{c("ti")}>{N_CC})', '代付劳务的计入要选成本分类（这一行不算）'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字（这一行不算）'),
            (f'AND({c("ok")}=1,N({c("amt")})<0)', '注意：金额是负数（反方向冲）'),
        ])
        f['code'] = '=' + chain
        f['tip'] = f'=IF({c("code")}=0,"",INDEX(提示2,{c("code")})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, TZ1, last, tipcol=C['tip'], book=2)
    dv(ws, ','.join(TZ_KINDS), f'{C["kind"]}{TZ0}:{C["kind"]}{TZ1}')
    dv(ws, '=L2_项目', f'{C["pj"]}{TZ0}:{C["pj"]}{TZ1}', warn=True)
    dv(ws, '=L2_往来', f'{C["party"]}{TZ0}:{C["party"]}{TZ1}', warn=True)
    dv(ws, '=L2_往来', f'{C["unit"]}{TZ0}:{C["unit"]}{TZ1}', warn=True)
    dv(ws, '=L2_公司', f'{C["co"]}{TZ0}:{C["co"]}{TZ1}')
    dv(ws, '=L2_计入', f'{C["to"]}{TZ0}:{C["to"]}{TZ1}')
    for k in ('kd', 'kcr', 'kp', 'rk', 'amt', 'ok', 'code', 'hi', 'mo', 'ki'):
        nm(f'调整_{k}', loc(ws.title, C[k], TZ0, TZ1), B)


# ===================================================================== 期初往来、期初余额
def build_qw(ws):
    C = QWc
    hidden = ['ci', 'ui', 'ok']
    last = list_head(ws, QW_SPEC, C, hidden, '工程合同 · 期初往来（开账那天每家公司跟每个往来单位的余额）',
                     '开账那天还欠供应商的（应付，负数＝预付给他的）和其他往来（借出去、借进来的钱、押金：正＝他欠我们，负＝我们欠他）。'
                     '客户的应收不在这里填：填在合同的开账前累计产值（开票）和开账前累计收款。一家公司、一个单位一行。',
                     {'co': 10, 'unit': 20, 'ap': 16, 'ow': 16, 'note': 26, 'tip': 32}, TAB_ORANGE)
    for r in range(QW0, QW1 + 1):
        for k in ('co', 'unit', 'ap', 'ow', 'note'):
            inp(ws, r, C[k], None, MONEY0 if k in ('ap', 'ow') else None)
        c = lambda k: f'{C[k]}{r}'
        f = {
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'ui': f'=IF({tr(c("unit"))}="",0,IFERROR(MATCH({tr(c("unit"))},往来名称,0),-1))',
            'ok': f'=IF(AND({c("ci")}>0,{c("ui")}>0),1,0)',
        }
        content = f'OR({tr(c("unit"))}<>"",{tr(c("ap"))}<>"",{tr(c("ow"))}<>"")'
        chain = codechain(B, [
            (f'AND({content},{c("ci")}=0)', '没选公司（这一行不算）'),
            (f'{c("ci")}=-1', '公司不在【公司设置】（这一行不算）'),
            (f'AND({content},{c("ui")}=0)', '没填往来单位（这一行不算）'),
            (f'{c("ui")}=-1', '往来单位不在【往来单位】（这一行不算）'),
            (f'OR(AND({tr(c("ap"))}<>"",NOT(ISNUMBER({c("ap")}))),AND({tr(c("ow"))}<>"",NOT(ISNUMBER({c("ow")}))))', '金额要填数字'),
            (f'AND({c("ok")}=1,COUNTIFS(${C["ci"]}${QW0}:{C["ci"]}{r},{c("ci")},${C["ui"]}${QW0}:{C["ui"]}{r},{c("ui")})>1)',
             '注意：这家公司、这个单位上面已经有一行（加在一起算）'),
        ])
        f['tip'] = f'=IF({chain}=0,"",INDEX(提示2,{chain})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, QW1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_公司', f'{C["co"]}{QW0}:{C["co"]}{QW1}')
    dv(ws, '=L2_往来', f'{C["unit"]}{QW0}:{C["unit"]}{QW1}', warn=True)
    for k in ('ci', 'ui', 'ok', 'ap', 'ow'):
        nm(f'期初往来_{k}', loc(ws.title, C[k], QW0, QW1), B)


def build_qy(ws):
    C = QYc
    hidden = ['ci', 'ii', 'ok']
    last = list_head(ws, QY_SPEC, C, hidden, '工程合同 · 期初余额（开账那天的其他余额）',
                     '开账那天每家公司的固定资产（原值－已提折旧）、借款、应交税费、实收资本、其他资产负债，一项一行（金额都填正数）。'
                     '账户的钱在【资金台帐】的账户设置填，客户的应收在合同的开账前累计，供应商和往来在【期初往来】。'
                     '开账那天的未分配利润自动倒算（资产－负债－实收资本）。',
                     {'co': 10, 'item': 12, 'amt': 16, 'note': 30, 'tip': 30}, TAB_ORANGE)
    for r in range(QY0, QY1 + 1):
        for k in ('co', 'item', 'amt', 'note'):
            inp(ws, r, C[k], None, MONEY0 if k == 'amt' else None)
        c = lambda k: f'{C[k]}{r}'
        f = {
            'ci': f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},公司简称,0),-1))',
            'ii': f'=IF({tr(c("item"))}="",0,IFERROR(MATCH({tr(c("item"))},L2_期初项目,0),-1))',
            'ok': f'=IF(AND({c("ci")}>0,{c("ii")}>0,ISNUMBER({c("amt")})),1,0)',
        }
        content = f'OR({tr(c("item"))}<>"",{tr(c("amt"))}<>"")'
        chain = codechain(B, [
            (f'AND({content},{c("ci")}<1)', '没选对公司（这一行不算）'),
            (f'AND({content},{c("ii")}<1)', '项目选 固定资产／短期借款／长期借款／应交税费／实收资本／其他资产／其他负债（这一行不算）'),
            (f'AND({tr(c("amt"))}<>"",NOT(ISNUMBER({c("amt")})))', '金额要填数字（这一行不算）'),
        ])
        f['tip'] = f'=IF({chain}=0,"",INDEX(提示2,{chain})&"")'
        put(ws, r, C, f, hidden)
    finish(ws, C, hidden, QY1, last, tipcol=C['tip'], book=2)
    dv(ws, '=L2_公司', f'{C["co"]}{QY0}:{C["co"]}{QY1}')
    dv(ws, ','.join(QY_ITEMS), f'{C["item"]}{QY0}:{C["item"]}{QY1}')
    for k in ('ci', 'ii', 'ok', 'amt'):
        nm(f'期初余额_{k}', loc(ws.title, C[k], QY0, QY1), B)


# ===================================================================== 销项发票、进项发票
def build_fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    r0, r1 = (XX0, XX1) if xx else (JX0, JX1)
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'工程合同 · {kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'每家公司在电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（带表头），'
             '贴到这张表 A4，下一次、下一家公司接着往下贴（同一张票重复贴只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算'
             f'基础信息；作废的不算，红字发票（负数）照算）。右边自动认出开票日期、金额、税额，按{"销方" if xx else "购方"}名称（全称）对到我们哪家公司、'
             f'按{"购方" if xx else "销方"}名称对到往来单位；对不上的在「对应单位」「我方公司」手选。项目（空＝自动：'
             + ('这家客户在这家公司只有一个合同就是那个合同的项目' if xx else '往来单位的默认项目') + '）不对就手选。',
         C['tip'], height=78)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for cc in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(cc)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': '对应客户\n（手选；空＝自动）' if xx else '对应供应商\n（手选；空＝自动）'}
    for k, h in FP_SPEC:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {C['pick']: 14, C['copick']: 10, C['pjpick']: 14, C['party']: 14, C['co']: 9, C['pj']: 14, C['date_u']: 16,
                C['amt']: 13, C['tax']: 12, C['total']: 13, C['use']: 6, C['tip']: 44})
    for r in range(r0, r1 + 1):
        inp(ws, r, C['pick'])
        inp(ws, r, C['copick'])
        inp(ws, r, C['pjpick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    for r in range(r0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == r0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            'no': (f'=IF({c("is_hdr")}=1,"",IF(TRIM({v("no")}&""&{v("code")}&""&{v("no2")}&"")="","",'
                   f'"#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&""))))'),
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("data")}=0,"",{num(v("amt"))})',
            'tax': f'=IF({c("data")}=0,"",{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"",OR({num(v("amt"))}<>0,{num(v("tax"))}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,"",IF({c("p_total")}>0,{num(v("total"))},{num(v("amt"))}+{num(v("tax"))}))',
            'dkey': (f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT(N({c("amt")}),"0.00")&"|"&TEXT(N({c("tax")}),"0.00"))'),
        })
        dup = f'COUNTIF(${C["dkey"]}$3:{C["dkey"]}{r - 1},{esc(c("dkey"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${r0}:${C["no"]}${r1},{esc(c("no"))},${C["fmt"]}${r0}:${C["fmt"]}${r1},"基础",'
                 f'${C["data"]}${r0}:${C["data"]}${r1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(N({c("date_u")})=0,0,IF({c("date_u")}<{OPEN},0,IF({void},0,IF({dup},0,'
                    f'IF({basic},0,IF({c("ci")}<1,0,1)))))))')
        pk = tr(c('pick'))
        contain = f'IFERROR(LOOKUP(2,1/(ISNUMBER(SEARCH(往来名称,{c("other")}))*(LEN(往来名称)>=2)),ROW(往来名称)-{UN0 - 1}),0)'
        f['ui'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({pk},往来名称,0),-1),IF({c("other")}="",0,'
                   f'IFERROR(MATCH({esc(c("other"))},往来全称,0),IFERROR(MATCH({esc(c("other"))},往来名称,0),{contain})))))')
        f['party'] = f'=IF({c("ui")}<1,"",INDEX(往来名称,{c("ui")})&"")'
        cp = tr(c('copick'))
        f['ci'] = (f'=IF({c("data")}=0,0,IF({cp}<>"",IFERROR(MATCH({cp},公司简称,0),-1),IF({c("ours")}="",0,'
                   f'IFERROR(MATCH({esc(c("ours"))},公司全称,0),IFERROR(MATCH({esc(c("ours"))},公司简称,0),0)))))')
        f['co'] = f'=IF({c("ci")}<1,"",INDEX(公司简称,{c("ci")})&"")'
        pp = tr(c('pjpick'))
        if xx:
            f['hi'] = (f'=IF(OR({c("ci")}<1,{c("ui")}<1),0,IF({pp}<>"",IFERROR(MATCH(({c("ci")}*1000+MATCH({pp},项目名称,0))*1000+{c("ui")},'
                       f'合同_key,0),0),IF(COUNTIF(合同_cu,{c("ci")}*1000+{c("ui")})=1,MATCH({c("ci")}*1000+{c("ui")},合同_cu,0),0)))')
            f['pi'] = (f'=IF({pp}<>"",IFERROR(MATCH({pp},项目名称,0),-1),IF({c("hi")}>0,INDEX(合同_pi,{c("hi")}),0))')
        else:
            f['hi'] = '=0'
            f['pi'] = (f'=IF({pp}<>"",IFERROR(MATCH({pp},项目名称,0),-1),IF({c("ui")}<1,0,'
                       f'IFERROR(MATCH(INDEX(L2_往来默认项目,{c("ui")})&"",项目名称,0),0)))')
        f['pj'] = f'=IF({c("pi")}<1,"",INDEX(项目名称,{c("pi")})&"")'
        f['mo'] = f'=IF({c("use")}<>1,0,{mo2(c("date_u"))})'
        f['ded'] = (f'=IF({c("use")}<>1,0,IF(ISNUMBER(FIND("专用",{c("kind")})),1,0))' if not xx else '=0')
        f['kt'] = f'=IF({c("mo")}>0,{c("ci")}*{KM}+{c("mo")},0)'
        f['kh'] = f'=IF(AND({c("mo")}>0,{c("hi")}>0),{c("hi")}*{KM}+{c("mo")},0)' if xx else '=0'
        f['kpj'] = f'=IF(AND({c("mo")}>0,{c("pi")}>0),{c("pi")}*{KM}+{c("mo")},0)'
        f['rk'] = (f'=IF(AND({c("mo")}>0,{c("hi")}>0),IF(INDEX(合同_bc,MAX(1,{c("hi")}))=2,{c("ci")}*{KM}+{c("mo")},0),0)' if xx else '=0')
        chain = codechain(B, [
            (f'N({c("date_u")})=0', '开票日期认不出来（这行不算）'),
            (f'{c("date_u")}<{OPEN}', '（开账以前开的票，不算）'),
            (void, '（作废的票，不算）'),
            (dup, '（重复贴的，不算）'),
            (basic, '（这张票的基础信息已经贴了，明细不重复算）'),
            (f'{c("ci")}=-1', '手选的公司不在【公司设置】（这行不算）'),
            (f'{c("ci")}=0', f'{"销方" if xx else "购方"}名称对不上我们的公司：在「我方公司」手选，或到【公司设置】填公司全称（这行不算）'),
            (f'{c("ui")}=-1', '注意：手选的单位不在【往来单位】（只算税费）'),
            (f'{c("ui")}=0', f'注意：{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或在【往来单位】填开票名称（只算税费）'),
            (f'{c("pi")}=-1', '注意：手选的项目不在【项目档案】'),
        ] + ([
            (f'AND({pp}<>"",{c("hi")}=0)', '注意：这个项目没有这家客户在这家公司的合同（合同的已开票算不到）'),
            (f'AND({pp}="",{c("hi")}=0,COUNTIF(合同_cu,{c("ci")}*1000+{c("ui")})>1)', '注意：这家客户在这家公司有几个合同：项目手选一下'),
            (f'AND({pp}="",{c("hi")}=0)', '注意：这家客户在这家公司没有合同（只算税费、发票汇总）'),
        ] if xx else []) + [
            (f'ABS(N({c("amt")})+N({c("tax")})-N({c("total")}))>0.05', '注意：金额＋税额≠价税合计'),
        ])
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",IF({chain}=0,"",INDEX(提示2,{chain})&"")))'
        f['err'] = f'=IF(AND({c("data")}=1,{chain}>0,{chain}<200),1,0)'
        text_keys = ('no', 'other', 'ours', 'status', 'kind', 'goods', 'fmt', 'dkey')
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in text_keys else INTF)
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEYF, 'amt': MONEYF, 'tax': MONEYF, 'use': USE_FMT}.get(k))
    tip_rules(ws, C['tip'], r0, r1)
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L2_往来', f'{C["pick"]}{r0}:{C["pick"]}{r1}', warn=True)
    dv(ws, '=L2_公司', f'{C["copick"]}{r0}:{C["copick"]}{r1}')
    dv(ws, '=L2_项目', f'{C["pjpick"]}{r0}:{C["pjpick"]}{r1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
    print_to_last(ws, 2, C['tip'], r0, r1, ['A', 'B', 'C'], titles=False)
    p = '销项' if xx else '进项'
    for k in ('use', 'kt', 'kh', 'kpj', 'rk', 'amt', 'tax', 'total', 'ded', 'err', 'data', 'ci', 'ui', 'pi', 'mo'):
        nm(f'{p}_{k}', loc(ws.title, C[k], r0, r1), B)


# ===================================================================== 合同列表 (hidden): settings worked out, drop-down lists
def build_cl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '工程合同 · 合同列表（下拉清单和设置，不要改）').font = F_SECTION
    v = lambda k: f"'{CS}'!${SET_V}${SETr[k]}"
    items = [
        (OPEN, f'=IF(ISNUMBER({v("open")}),INT({v("open")}),DATE(2026,1,1))', DATE),
        (Y0, f'=YEAR({OPEN})', INTF),
        ('默认口径码', f'=IFERROR(MATCH({tr(v("basis"))},L2_口径清单,0),1)', INTF),
        ('税金口径码', f'=IFERROR(MATCH({tr(v("taxmode"))},L2_税金口径清单,0),1)', INTF),
    ]
    hidden_names(ws, items, 'A', 'B', B, row0=3)
    lists = [('L2_口径清单', BASES), ('L2_税金口径清单', TAXMODES), ('L2_调整类型', TZ_KINDS), ('L2_利润表项目', PL_ITEMS),
             ('L2_计入', COST_CLASSES + PL_ITEMS), ('L2_期初项目', QY_ITEMS)]
    for j, (name, vals) in enumerate(lists):
        col_ = CL(4 + j)
        head(ws, 2, col_, name, helper=True)
        for i, t in enumerate(vals):
            helper(ws, 3 + i, col_, t)
        nm(name, loc(ws.title, col_, 3, 3 + len(vals) - 1), B)
    # dynamic lists (company / project / unit names): count of filled rows
    dyn = [('L2_公司', CS, COc['short'], CO0, CO1), ('L2_项目', PJ, PJc['name'], PJ0, PJ1), ('L2_往来', UN, UNc['name'], UN0, UN1)]
    for i, (name, sheet, col_, a, b) in enumerate(dyn):
        r = 10 + i
        rng_ = loc(sheet, col_, a, b)
        helper(ws, r, 'A', 'n_' + name)
        helper(ws, r, 'B', f'=IFERROR(LOOKUP(2,1/(LEN({rng_})>0),ROW({rng_}))-{a}+1,0)', INTF)
        nm('n2_' + name[3:], f"'{ws.title}'!$B${r}", B)
        nm(name, f"OFFSET('{sheet}'!${col_}${a},0,0,MAX(1,n2_{name[3:]}),1)", B)
    nm('L2_往来默认项目', loc(UN, UNc['dpj'], UN0, UN1), B)
    widths(ws, {'A': 14, 'B': 12, 'D': 10, 'E': 10, 'F': 12, 'G': 16, 'H': 14, 'I': 12})


def finish_ct(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    head(ws, 1, 'A', '码', helper=True)
    head(ws, 1, 'B', '提示文字', helper=True)
    msg_table(ws, B, 'A', 'B', 2, '提示2')
    widths(ws, {'A': 6, 'B': 70})


def build_con(wb, merged):
    import guide97
    ws = {}
    for name in CON_ORDER:
        ws[name] = wb.create_sheet(name)
    guide97.guide_con(ws[CG])
    build_cs(ws[CS])
    build_un(ws[UN])
    build_pj(ws[PJ])
    build_ht(ws[HT])
    build_cz(ws[CZ])
    build_cb(ws[CB])
    build_tz(ws[TZ])
    build_qw(ws[QW])
    build_qy(ws[QY])
    build_fp(ws[XX], '销项')
    build_fp(ws[JX], '进项')
    build_cl(ws[CLS])
    finish_ct(ws[CT])
    for name in (HT, CZ, CB, TZ):
        date_widths(ws[name])
    for name in CON_HIDDEN:
        ws[name].sheet_state = 'hidden'
    return ws
