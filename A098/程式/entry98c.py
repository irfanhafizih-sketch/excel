"""A098 录入本（三）：资金台帐（所有账户混合登记，每一行即时算这个账户的余额）、固定资产、填写说明、提示文字，和产生整本录入本。
资金台帐的余额：这个账户上一笔的余额＋这一行的收入－支出（往上找同一个账户的上一笔，先找 300 行，A089 的做法）；内部转账的对方账户
另一栏（隐藏）记它这一行以后的余额，所以对方账户的下一笔也接得上。"""
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase98 import *
from presets98 import RETAIL
import entry98
import entry98b
import guide98


def catof(name, fallback=None):
    fb = fallback or name
    return f'IF(ISNUMBER(MATCH("{name}",类别,0)),"{name}","{fb}")'


# ───────────────────────────── 资金台帐
def sheet_zj(ws):
    c = ZJc
    last = list_sheet(ws, ZJ_SPEC, c, ZJ_HIDDEN, ZJ1, '资金台帐（所有账户收支混合登记，一笔一行）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      f'收客户的钱填「客户」（零售不记名的空着＝{RETAIL}；国补政府补贴到账填「国补补贴」），付供应商的钱填「供应商」：收支类别（淡绿）'
                      '自动带收货款、收国补补贴、付货款，冲应收应付（一天的零售收款可以一个账户记一行）。填了对方账户＝内部转账（存现、提现、账户之间转钱：'
                      '转出的账户记一行支出，对方账户选转进去的，不用记两行）。房租、工资、水电、税费、借款、股东投入……从下拉选收支类别；员工借支、押金这种'
                      '往来款，往来对象填是谁的。表头有筛选：可以按账户、客户、供应商、收支类别筛。红字的行要改：钱照样算在账户上，分类先算「待查」。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 12, 'acct': 15, 'memo': 26, 'inc': 12, 'out': 12, 'bal': 13, 'cus': 15, 'sup': 15, 'cat': 13, 'peer': 14,
                       'obj': 12, 'note': 16, 'tip': 40, **{k: 8 for k in ZJ_HIDDEN}},
                      'D4', TAB_ORANGE, note_h=86, hdr_h=58)
    B = lambda k, r: f'{c[k]}{r}'
    L_, M_, F_, P_ = c['key'], c['pkey'], c['bal'], c['pbal']

    def prev_bal(key, prow, r):
        opening = f'N(INDEX(账户期初,{key}))'
        if r == R0:
            return opening
        i = f'{prow}-{R0 - 1}'
        return (f'IF({prow}=0,{opening},IF(INDEX(${L_}${R0}:{L_}{r - 1},{i})={key},INDEX(${F_}${R0}:{F_}{r - 1},{i}),'
                f'INDEX(${P_}${R0}:{P_}{r - 1},{i})))')

    for r in range(R0, ZJ1 + 1):
        for k in ZJ_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'inc': MONEY0, 'out': MONEY0}.get(k))
        b = lambda k: B(k, r)
        d, a, inc, out = b('date'), tr(b('acct')), b('inc'), b('out')
        cus, sup, peer = tr(b('cus')), tr(b('sup')), tr(b('peer'))
        du, ai, pi, ok = b('du'), b('ai'), b('pi'), b('ok')
        helper(ws, r, c['du'], '=' + dateval(d), INT)
        apos = f'MATCH({esc(a)},账户,0)'
        helper(ws, r, c['ai'], f'=IF({a}="",IF(INDEX(账户有效,1)=1,1,0),IF(IFERROR(INDEX(账户有效,{apos}),0)=1,{apos},-1))', INT)
        ppos = f'MATCH({esc(peer)},账户,0)'
        helper(ws, r, c['pi'], f'=IF({peer}="",0,IF(IFERROR(INDEX(账户有效,{ppos}),0)=1,IF({ppos}={ai},-2,{ppos}),-1))', INT)
        helper(ws, r, c['ok'], (f'=IF(AND({du}>0,{du}>=N(开账日),{ai}>0,OR({inc}&""<>"",{out}&""<>""),OR({inc}&""="",{out}&""=""),'
                                f'OR({inc}&""="",ISNUMBER({inc})),OR({out}&""="",ISNUMBER({out}))),1,0)'), INT)
        helper(ws, r, L_, f'=IF({ok}=1,{ai},"")')
        helper(ws, r, M_, f'=IF(AND({ok}=1,{pi}>0),{pi},"")')
        helper(ws, r, c['prow'], f'=IF({b("key")}="",0,{prev_row(L_, b("key"), r, R0, ZJ_WIN, two=M_)})', INT)
        helper(ws, r, c['pprow'], f'=IF({b("pkey")}="",0,{prev_row(L_, b("pkey"), r, R0, ZJ_WIN, two=M_)})', INT)
        auto(ws, r, F_, f'=IF({b("key")}="","",{prev_bal(b("key"), b("prow"), r)}+N({inc})-N({out}))', MONEY0)
        helper(ws, r, P_, f'=IF({b("pkey")}="","",{prev_bal(b("pkey"), b("pprow"), r)}-N({inc})+N({out}))', MONEY0)
        ci_raw = lookup_pos('客户键', '客户有效', cus)
        guess = (f'IF({peer}<>"",{catof("内部转账")},IF({cus}<>"",IF(AND(国补单位序>0,{ci_raw}=国补单位序),{catof("收国补补贴", "收货款")},'
                 f'IF(N({out})>0,{catof("退客户款", "收货款")},{catof("收货款")})),IF(N({inc})>0,{catof("供应商退款", "付货款")},'
                 f'{catof("付货款")})))')
        calc_cell(ws, r, c['cat'], f'=IF(AND({peer}="",{cus}="",{sup}=""),IF(N({inc})>0,{catof("收货款")},""),{guess})', GEN)
        cat = tr(b('cat'))
        cpos = f'MATCH({esc(cat)},类别,0)'
        cti, ct = b('cti'), b('ct')
        helper(ws, r, c['cti'], f'=IF({cat}="",0,IF(IFERROR(INDEX(类别有效,{cpos}),0)=1,{cpos},-1))', INT)
        helper(ws, r, c['ct'], f'=IF({cti}>0,INDEX(类别类型码,{cti}),0)', INT)
        helper(ws, r, c['it'], f'=IF({cti}>0,INDEX(类别项目码,{cti}),0)', INT)
        helper(ws, r, c['ci'], f'=IF({cus}="",IF({ct}={CT["收货款"]},零售客户序,0),MAX(0,{ci_raw}))', INT)
        helper(ws, r, c['si'], f'=IF({sup}="",0,MAX(0,{lookup_pos("供应商键", "供应商有效", sup)}))', INT)
        helper(ws, r, c['net'], f'=IF({ok}=1,N({inc})-N({out}),0)', MONEY0)
        helper(ws, r, c['cls'], (f'=IF({ok}=0,0,IF({b("pkey")}<>"",{CT["内部转账"]},IF({ct}={CT["收货款"]},{CT["收货款"]},'
                                 f'IF({ct}={CT["付货款"]},IF({sup}<>"",{CT["付货款"]},0),IF(AND({ct}>={CT["费用"]},{ct}<={CT["购置资产"]}),{ct},0)))))'),
               INT)
        tip = b('tip')
        neg = f'AND({b("key")}<>"",N({F_}{r})<-0.005,IFERROR(INDEX(账户类型码,{ai}),0)<>{ACC_TYPES.index("个人卡") + 1})'
        pairs = [(f'AND({tr(d)}<>"",{du}=0)', '日期不对（例如 2026-12-01）'),
                 (f'{du}=0', '没填日期'),
                 (f'{du}<N(开账日)', '（开账以前的不算：开账那天账上的钱填在【基础资料】② 账户的期初余额）'),
                 (f'{ai}=-1', '账户不在【基础资料】② 的账户表里'),
                 (f'{ai}=0', '【基础资料】② 还没有账户'),
                 (f'OR(AND({inc}&""<>"",NOT(ISNUMBER({inc}))),AND({out}&""<>"",NOT(ISNUMBER({out}))))', '金额要填数字'),
                 (f'AND({inc}&""<>"",{out}&""<>"")', '一行只填收入或支出一边'),
                 (f'AND({inc}&""="",{out}&""="")', '没填金额'),
                 (f'{pi}=-1', '对方账户不在【基础资料】② 的账户表里'),
                 (f'{pi}=-2', '对方账户跟本账户一样'),
                 (f'{cat}=""', '收支类别没选（房租、工资、水电、税费…从下拉选）'),
                 (f'{cti}=-1', '收支类别不在【基础资料】③ 的表里（或那一行有红字）'),
                 (f'AND({ct}={CT["内部转账"]},{pi}<=0)', '内部转账要填对方账户'),
                 (f'AND({pi}>0,{ct}<>{CT["内部转账"]})', '填了对方账户的，收支类别要选内部转账'),
                 (f'AND({cus}<>"",{sup}<>"")', '客户、供应商只填一个'),
                 (f'AND({ct}={CT["付货款"]},{sup}="")', '付货款要填供应商'),
                 (f'AND({cus}<>"",{ct}<>{CT["收货款"]})', '注意：填了客户，收支类别不是收货款（客户的应收不冲）'),
                 (f'AND({sup}<>"",{ct}<>{CT["付货款"]})', '注意：填了供应商，收支类别不是付货款（应付不冲）'),
                 (f'AND({ct}={CT["收货款"]},{cus}<>"",{ci_raw}<=0)', '注意：客户不在【客户】表里（应收汇总算在「其他客户」）'),
                 (f'AND({ct}={CT["付货款"]},{sup}<>"",{b("si")}=0)', '注意：供应商不在【供应商】表里（应付汇总算在「其他供应商」）'),
                 (neg, '注意：这个账户记到这一行余额是负数（漏记了收入，或者先记了后面的支出）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if='LEN(' + '&'.join(b(k) for k in ZJ_INPUT) + ')=0'))
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
    dv(ws, '=账户下拉', f'{c["acct"]}{R0}:{c["acct"]}{ZJ1}')
    dv(ws, '=账户下拉', f'{c["peer"]}{R0}:{c["peer"]}{ZJ1}')
    dv(ws, '=客户下拉', f'{c["cus"]}{R0}:{c["cus"]}{ZJ1}', warn=True, error='不在【客户】表里（照样可以用，应收汇总算在「其他客户」）')
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{ZJ1}', warn=True, error='不在【供应商】表里（照样可以用，应付汇总算在「其他供应商」）')
    dv(ws, '=类别下拉', f'{c["cat"]}{R0}:{c["cat"]}{ZJ1}')
    finish(ws, c, ZJ_HIDDEN, c['tip'], ZJ1, last)
    print_to_last(ws, [c['date'], c['inc'], c['out']], 'BA', last, ZJ1)


# ───────────────────────────── 固定资产
def sheet_fa(ws):
    c = FAc
    last = list_sheet(ws, FA_SPEC, c, FA_HIDDEN, FA1, '固定资产（一项一行，按月提折旧）',
                      '送货车、电脑、收银设备、货架、空调样机区的装修等一项一行：名称、购入日期、原值。折旧按直线法：月折旧＝原值×(1－残值率)÷折旧月数，'
                      '购入的下个月开始提，提满为止（最后一个月放尾差）；折旧月数、残值率空着＝【基础资料】的默认（60 个月、5%）。开账以前买的照样登：'
                      '开账前已提折旧填开账那天已经提了多少（空着＝按月自动算），从开账那个月接着提。卖掉、报废了填处置日期：那个月起不再提，净值记营业外支出，'
                      '卖的钱在资金台帐记「处置资产收入」。买资产付的钱在资金台帐记「购置资产」（开账以后买的没付完的算应付设备款）。折旧进管理费用。',
                      {'seq': 6, 'name': 20, 'kind': 12, 'date': 12, 'cost': 13, 'life': 9, 'salv': 8, 'pre': 14, 'dd': 12, 'note': 18,
                       'mdep': 11, 'tip': 40, **{k: 8 for k in FA_HIDDEN}},
                      'C4', TAB_BLUE, note_h=72, hdr_h=58)
    B = lambda k, r: f'{c[k]}{r}'
    mopen = '(YEAR(开账日)*12+MONTH(开账日))'
    for r in range(R0, FA1 + 1):
        for k in FA_INPUT:
            inp(ws, r, c[k], None, {'date': DATE, 'cost': MONEY0, 'salv': '0%', 'pre': MONEY0, 'dd': DATE}.get(k))
        b = lambda k: B(k, r)
        S, D = b('du'), b('dd_u')
        auto(ws, r, c['seq'], f'=IF({tr(b("name"))}="","",ROW()-{R0 - 1})', INT)
        helper(ws, r, c['du'], '=' + dateval(b('date')), INT)
        helper(ws, r, c['ms'], f'=IF({S}>0,YEAR({S})*12+MONTH({S}),0)', INT)
        helper(ws, r, c['n'], f'=IF(AND(ISNUMBER({b("life")}),N({b("life")})>0),INT({b("life")}),默认月数)', INT)
        helper(ws, r, c['sv'], f'=IF(ISNUMBER({b("salv")}),{pct(b("salv"))},默认残值率)', '0%')
        helper(ws, r, c['cap'], f'=ROUND(N({b("cost")})*(1-{b("sv")}),2)', MONEY0)
        helper(ws, r, c['dd_u'], '=' + dateval(b('dd')), INT)
        helper(ws, r, c['md'], f'=IF({D}>0,YEAR({D})*12+MONTH({D}),999999)', INT)
        helper(ws, r, c['ok'], f'=IF(AND({b("err")}=0,{S}>0,ISNUMBER({b("cost")}),N({b("cost")})>0,OR({D}=0,{D}>=N(开账日))),1,0)', INT)
        auto(ws, r, c['mdep'], f'=IF({b("ok")}=1,ROUND({b("cap")}/{b("n")},2),"")', MONEY0)
        helper(ws, r, c['p0'], (f'=IF(AND({b("ok")}=1,{S}<N(开账日)),IF(ISNUMBER({b("pre")}),{b("pre")},MIN({b("cap")},N({b("mdep")})*MAX(0,'
                                f'MIN({mopen}-1,{b("md")}-1)-{b("ms")}))),0)'), MONEY0)
        helper(ws, r, c['bm'], f'=MAX({b("ms")},{mopen}-1)', INT)
        nm_, pre, sv = tr(b('name')), b('pre'), b('salv')
        pairs = [(f'{nm_}=""', '资产名称没填'),
                 (f'AND({tr(b("date"))}<>"",{S}=0)', '购入日期不对（例如 2026-12-01）'),
                 (f'{S}=0', '没填购入日期'),
                 (f'OR(NOT(ISNUMBER({b("cost")})),N({b("cost")})<=0)', '原值要填正数'),
                 (f'AND({b("life")}&""<>"",NOT(AND(ISNUMBER({b("life")}),N({b("life")})>0)))', '折旧月数填正数（例如 60）'),
                 (f'AND({sv}&""<>"",NOT(AND(ISNUMBER({sv}),N({sv})>=0,{pct(sv)}<1)))', '残值率填 0%～99%'),
                 (f'AND({pre}&""<>"",{S}>=N(开账日))', '开账以后买的不用填开账前已提折旧'),
                 (f'AND({pre}&""<>"",OR(NOT(ISNUMBER({pre})),N({pre})<0))', '开账前已提折旧要填数字'),
                 (f'N({pre})>{b("cap")}+0.005', '开账前已提折旧比可提总额（原值×(1－残值率)）还多'),
                 (f'AND({tr(b("dd"))}<>"",{D}=0)', '处置日期不对'),
                 (f'AND({D}>0,{D}<{S})', '处置日期比购入日期早'),
                 (f'AND({D}>0,{D}<N(开账日))', '（开账以前已经处置了，不算）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=f'LEN({b("name")}&{b("date")}&{b("cost")}&{b("dd")})=0'))
        helper(ws, r, c['err'], f'=IF({red_of(b("tip"))},1,0)', INT)
    dv(ws, FA_KINDS, f'{c["kind"]}{R0}:{c["kind"]}{FA1}', warn=True)
    finish(ws, c, FA_HIDDEN, c['tip'], FA1, last)
    print_to_last(ws, [c['name']], 'Z', last, FA1)


def sheet_guide(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '填写说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    r = 3
    for kind, text in guide98.ENTRY_GUIDE:
        cell = ws.cell(r, 2, text)
        if kind == 'h':
            cell.font = F_SECTION
            ws.row_dimensions[r].height = 22
        else:
            cell.font = F_PLAIN
            cell.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 16 * (1 + int(text_width(text) // 118)))
        r += 1


def sheet_msg(ws):
    ws.sheet_state = 'hidden'
    for i, m in enumerate(MSGS, 1):
        ws.cell(i, 1, m)
    nm('提示', f"'{MSG}'!$A$1:$A${len(MSGS)}")


def build_entry():
    MSGS[1:] = []
    NAMES.clear()
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    for s in ENTRY_SHEETS:
        wb.create_sheet(s)
    sheet_guide(wb[GD])
    entry98.sheet_jc(wb[JC])
    USED.clear()
    for s, fn in ((SP, entry98.sheet_sp), (KH, lambda w: entry98.sheet_party(w, 'kh')), (GY, lambda w: entry98.sheet_party(w, 'gy')),
                  (XS, entry98b.sheet_xs), (JH, entry98b.sheet_jh), (ZJ, sheet_zj), (TZ, entry98b.sheet_tz), (WT, entry98b.sheet_wt),
                  (FA, sheet_fa)):
        fn(wb[s])
        fit_tips(wb[s])
    entry98.sheet_jc_helpers(wb[JC])
    sheet_msg(wb[MSG])
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(XS)
    return wb
