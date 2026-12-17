"""Entry book, part 5: 运维登记 (what the platform's 运营明细 does not have: 设备在线率, 故障次数 and a note on what changed that month;
one station one month a row). The report book's 站点月度趋势 shows them next to the platform's figures."""
from ebase114 import *


def build_yw(ws):
    C = YWc
    fm = {'mon': MONTH_CN, 'on': '0.0%', 'flt': INT}
    last = list_sheet(ws, YW_SPEC, C, YW_INPUT, YW_HIDDEN, YW1, f'{CO} 充电站 · 运维登记（平台没有的：设备在线率、故障次数、备注；一个站点一个月一行）',
                      '平台的运营明细没有设备在线率、故障次数，要看单站趋势的就在这里补：站点、月份（那个月哪天都可以）、设备在线率（98% 或 0.98）、'
                      '故障次数、备注（异动原因：调价、故障、竞品、活动…）。一个站点一个月只记一行（第二行不算）；没有的空着，报表就空着，不会当成 0。',
                      {'st': 26, 'mon': 13, 'on': 12, 'flt': 10, 'note': 46, 'tip': 40},
                      'B4', TAB_BLUE, note_h=44, hdr_h=58, fmts=fm)
    for r in range(R0, YW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        sti, mu = c('st_i'), c('mu')
        content = f'OR({tr(c("st"))}<>"",{tr(c("mon"))}<>"",{tr(c("on"))}<>"",{tr(c("flt"))}<>"",{tr(c("note"))}<>"")'
        md = mon(mu)
        x = c('on')                     # 0.98 / 98 / "98%" → 0.98；1 ＝ 100%；"150%" → 1.5（不对）
        t = f'IFERROR(VALUE(SUBSTITUTE({tr(x)},"%","")),"")'
        txt = f'IF(ISNUMBER({t}),IF(ISNUMBER(FIND("%",{x}&"")),{t}/100,IF({t}>1,{t}/100,{t})),"")'
        onv = f'IF({tr(x)}="","",IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),{txt}))'
        key = c('key')
        okc = (f'AND({sv(sti)},{mu}>=开账日,{md}<={N_MON},{c("first")}=1,OR({tr(c("on"))}="",AND({onv}<>"",N({onv})<=1,N({onv})>=0)),'
               f'{numok(c("flt"))})')
        f = {
            'st_i': '=' + st_of(c('st')),
            'mu': f'=IF(ISNUMBER({c("mon")}),DATE(YEAR({c("mon")}),MONTH({c("mon")}),1),0)',
            'mi': f'=IF(AND({sti}>0,{mu}>=开账日),{md},0)',
            'key': f'=IF(AND({sti}>0,{c("mi")}>=1,{c("mi")}<={N_MON}),{sti}*1000+{c("mi")},0)',
            'first': (f'=IF({key}=0,0,IF(COUNTIF(${C["key"]}${R0}:{C["key"]}{r},{key})=1,1,0))'),
            'ok': f'=IF({content},IF({okc},1,0),0)',
            'onu': f'=IF(AND({c("ok")}=1,{tr(c("on"))}<>""),{onv},"")',
            'fltu': f'=IF(AND({c("ok")}=1,ISNUMBER({c("flt")})),{c("flt")},"")',
        }
        f['tip'] = codechain([
            (f'{tr(c("st"))}=""', '没填站点'),
            (f'{sti}<0', '站点不在【站点信息】'),
            (f'NOT({sv(sti)})', '【站点信息】这个站点那一行有问题'),
            (f'AND({tr(c("mon"))}<>"",NOT(ISNUMBER({c("mon")})))', '月份要填日期（那个月哪天都可以）'),
            (f'{mu}=0', '没填月份'),
            (f'{mu}<开账日', '（开账以前的，不算）'),
            (f'{md}>{N_MON}', MON_MSG),
            (f'{c("first")}=0', '这个站点这个月上面已经有一行了（只算第一行）'),
            (f'AND({tr(c("on"))}<>"",OR({onv}="",N({onv})>1,N({onv})<0))', '设备在线率要填 0～100%（98% 或 0.98）'),
            (f'NOT({numok(c("flt"))})', '故障次数要填数字'),
            (f'AND({tr(c("on"))}="",{tr(c("flt"))}="",{tr(c("note"))}="")', '注意：只填了站点、月份（没有在线率、故障次数、备注）'),
        ], empty_if=f'NOT({content})')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, YW_HIDDEN, {'mu': DATE, 'onu': '0.0000', 'fltu': '0', 'key': '0'})
    finish(ws, C, YW_HIDDEN, C['tip'], YW1, last)
    print_to_last(ws, [C['st'], C['mon']], C['err'], last, YW1)
    dv(ws, '=L_站点', f'{C["st"]}{R0}:{C["st"]}{YW1}', warn=True)
