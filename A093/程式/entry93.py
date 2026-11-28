"""A093 录入本：填写说明、基础资料、供应商、进货明细、提示文字（隐藏）。
问题提示公式只算编号，文字在隐藏的「提示文字」；红＝要改（这一行不算）、橙「注意」＝看一下、灰＝说明；淡绿＝自动算的预设值，可以直接改。"""
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Alignment, Font
from ebase93 import *
from presets93 import ITEMS, WAYS, UNITS, SETTINGS
import guide93

NAMES = {}


def nm(name, ref):
    check_name(name)
    assert NAMES.get(name, ref) == ref, (name, NAMES[name], ref)
    NAMES[name] = ref
    return name


# ───────────────────────────── 基础资料
def sheet_jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '基础资料', 'I')
    note(ws, '① 设置：公司名称、制单人印在对账单上。② 项目＝供应商的分类（照她汇总表的「项目」，【供应商】从这里选，首页按项目汇总）。'
             '③ 结算方式、④ 单位是下拉清单的选项，可以加、可以改；清单里没有的也可以直接打。', 'I', height=40)
    for c, t in (('A', '① 设置'), ('D', '② 项目（供应商的分类）'), ('G', '③ 结算方式'), ('I', '④ 单位')):
        section(ws, 3, t, c)
    heads(ws, 4, 'A', ['项目', '内容'])
    heads(ws, 4, 'D', ['项目', '说明'])
    head(ws, 4, 'G', '结算方式')
    head(ws, 4, 'I', '单位')
    ws.row_dimensions[4].height = 22
    for k, r in SET.items():
        plain(ws, r, 'A', SET_LABELS[k], wrap=True)
        inp(ws, r, 'B', SETTINGS.get(k))
        ws.cell(r, 2).alignment = A_WRAP
        ws.row_dimensions[r].height = 30
    for i in range(N_XM):
        r = XM0 + i
        inp(ws, r, 'D', ITEMS[i][0] if i < len(ITEMS) else None)
        inp(ws, r, 'E', (ITEMS[i][1] or None) if i < len(ITEMS) else None)
    for i in range(N_WAY):
        inp(ws, WAY0 + i, 'G', WAYS[i] if i < len(WAYS) else None)
    for i in range(N_UNIT):
        inp(ws, UNIT0 + i, 'I', UNITS[i] if i < len(UNITS) else None)
    widths(ws, {'A': 30, 'B': 46, 'C': 2, 'D': 22, 'E': 22, 'F': 2, 'G': 12, 'H': 2, 'I': 10})
    ws.freeze_panes = 'A5'
    # 隐藏的辅助格（报表本读这些）
    J = lambda k: jh_(k)
    vals = {'最后记录日': f'=IFERROR(_xlfn.MAXIFS({J("du")},{J("ok")},1),0)',
            '最早记录日': f'=IFERROR(_xlfn.MINIFS({J("du")},{J("ok")},1),0)',
            '进货笔数': f'=COUNTIF({J("ok")},1)',
            '进货红字': f'=SUM({J("err")})',
            '进货注意': f'=COUNTIF({J("tip")},"注意*")',
            '供应商红字': f'=COUNTIF({gy_("tip")},"?*")-COUNTIF({gy_("tip")},"注意*")',
            '供应商家数': f'=COUNTIF({gy_("ok")},1)',
            '项目个数': f'=COUNTA($D${XM0}:$D${XM1})'}
    for i, k in enumerate(HC_ITEMS):
        r = 5 + i
        helper(ws, r, HC_LABEL, k)
        helper(ws, r, HC, vals[k], DATE if '日' in k else INT)
    for c in (HC_LABEL, HC):
        ws.column_dimensions[c].hidden = True
    nm('项目清单', f"'{JC}'!$D${XM0}:$D${XM1}")
    lx = f"LOOKUP(2,1/(LEN('{JC}'!$D${XM0}:$D${XM1})>0),ROW('{JC}'!$D${XM0}:$D${XM1}))"
    nm('项目下拉', f"OFFSET('{JC}'!$D${XM0},0,0,MAX(1,IFERROR({lx},{XM0})-{XM0 - 1}),1)")
    lw = f"LOOKUP(2,1/(LEN('{JC}'!$G${WAY0}:$G${WAY1})>0),ROW('{JC}'!$G${WAY0}:$G${WAY1}))"
    nm('结算方式下拉', f"OFFSET('{JC}'!$G${WAY0},0,0,MAX(1,IFERROR({lw},{WAY0})-{WAY0 - 1}),1)")
    lu = f"LOOKUP(2,1/(LEN('{JC}'!$I${UNIT0}:$I${UNIT1})>0),ROW('{JC}'!$I${UNIT0}:$I${UNIT1}))"
    nm('单位下拉', f"OFFSET('{JC}'!$I${UNIT0},0,0,MAX(1,IFERROR({lu},{UNIT0})-{UNIT0 - 1}),1)")


# ───────────────────────────── 供应商
def sheet_gy(ws):
    c = GYc
    last = list_sheet(ws, GY_SPEC, c, GY_HIDDEN, GY1, '供应商',
                      '一家一行（她汇总表的「供应商名称、项目、税点、收款方式、收款单位、账号、开户行」）。名称要跟【进货明细】填的一模一样，'
                      '不能重复（重复的只认上面那一行）。税点：对账金额要另外加的税（7% 填 7% 或 0.07），报表本的税额＝对账金额×税点；不含税就空着。'
                      '停用的供应商不用删，留着以前的明细才查得到。',
                      {'seq': 6, 'name': 22, 'item': 18, 'tax': 12, 'way': 11, 'payee': 30, 'acct': 25, 'bank': 32, 'contact': 9,
                       'phone': 13, 'note': 26, 'tip': 36, 'key': 10, 'first': 6, 'ok': 6, 'taxv': 8},
                      'C4', TAB_BLUE, note_h=48, hdr_h=78)
    B = lambda k, r: f'{c[k]}{r}'
    for r in range(R0, GY1 + 1):
        for k in GY_INPUT:
            inp(ws, r, c[k], None, {'tax': RATE, 'acct': TEXT, 'phone': TEXT}.get(k))
        n = B('name', r)
        key = B('key', r)
        auto(ws, r, c['seq'], f'=IF({tr(n)}="","",ROW()-{R0 - 1})', INT)
        helper(ws, r, c['key'], f'={tr(n)}')
        helper(ws, r, c['first'], f'=IF({key}="",0,IF(IFERROR(MATCH({esc(key)},${c["key"]}${R0}:${c["key"]}${GY1},0),0)=ROW()-{R0 - 1},1,0))')
        helper(ws, r, c['ok'], f'=IF(AND({key}<>"",NOT({red_of(B("tip", r))})),1,0)')
        t = rate_of(B('tax', r))
        helper(ws, r, c['taxv'], f'=IF({t}="",0,{t})', '0.0000')
        blank = 'LEN(' + '&'.join(B(k, r) for k in GY_INPUT) + ')=0'
        item = B('item', r)
        pairs = [(f'{key}=""', '没填供应商名称（这一行别的栏有内容）'),
                 (wild(key), '名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'),
                 (f'{B("first", r)}=0', '名称跟上面的重复了（只认上面那一行，进货明细都算在上面那一家）'),
                 (f'AND({tr(B("tax", r))}<>"",{t}="")', '税点要填数字（例如 7% 或 0.07）'),
                 (f'AND({tr(item)}<>"",COUNTIF(项目清单,{esc(tr(item))})=0)', '注意：项目不在【基础资料】② 的清单里（首页按项目汇总时算在「其他」）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    dv(ws, '=项目下拉', f'{c["item"]}{R0}:{c["item"]}{GY1}', warn=True, error='不在【基础资料】② 的项目清单里（照样可以用，首页算在「其他」）')
    dv(ws, '=结算方式下拉', f'{c["way"]}{R0}:{c["way"]}{GY1}', warn=True, error='不在【基础资料】③ 的清单里（照样可以用）')
    finish(ws, c, GY_HIDDEN, c['tip'], GY1, last)
    print_to_last(ws, [c['name']], 'Z', last, GY1)
    nm('供应商键', gy_('key'))
    nm('供应商有效', gy_('ok'))
    lg = f"LOOKUP(2,1/(LEN({gy_('name')})>0),ROW({gy_('name')}))"
    nm('供应商下拉', f"OFFSET('{GY}'!${c['name']}${R0},0,0,MAX(1,IFERROR({lg},{R0})-{R0 - 1}),1)")


# ───────────────────────────── 进货明细
def sheet_jh(ws):
    c = JHc
    last = list_sheet(ws, JH_SPEC, c, JH_HIDDEN, JH1, '进货明细',
                      '一笔来货一行（照送货单、对方的对账单录；退货、扣款、抹零写负数）。★ 要填：日期、供应商（跟【供应商】的名称一样，可以从下拉选）、'
                      '金额。淡绿格是自动算的，可以直接改：结算数量＝数量（扣了空差、损耗才改），金额＝结算数量×单价（四舍五入到分；对方单子上的金额'
                      '不一样就照对方的改）。删掉了淡绿格的公式，从上一行拉下来就有。右边「这一行的问题」红字的行不算进报表，改好就算。',
                      {'date': 12, 'sup': 18, 'doc': 17, 'style': 11, 'name': 30, 'color': 13, 'pcs': 9, 'qty': 11, 'sqty': 11, 'unit': 7,
                       'price': 10, 'amt': 13, 'note': 26, 'tip': 36, 'du': 9, 's': 6, 'ok': 6, 'key': 16, 'mk': 12, 'err': 5},
                      'C4', TAB_ORANGE, note_h=58, hdr_h=62)
    B = lambda k, r: f'{c[k]}{r}'
    fmts = {'date': DATE, 'doc': TEXT, 'style': TEXT, 'color': TEXT, 'pcs': NUM, 'qty': NUM, 'price': PRICE}
    for r in range(R0, JH1 + 1):
        for k in JH_INPUT:
            inp(ws, r, c[k], None, fmts.get(k))
        calc_cell(ws, r, c['sqty'], f'=IF(ISNUMBER({B("qty", r)}),{B("qty", r)},"")', NUM)
        calc_cell(ws, r, c['amt'], f'=IF(AND(ISNUMBER({B("sqty", r)}),ISNUMBER({B("price", r)})),'
                                   f'ROUND({B("sqty", r)}*{B("price", r)},2),"")', MONEY0)
        du, s_, amt, sq, pr = B('du', r), B('s', r), B('amt', r), B('sqty', r), B('price', r)
        helper(ws, r, c['du'], '=' + dateval(B('date', r)), INT)
        sup = tr(B('sup', r))
        pos = f'IFERROR(MATCH({esc(sup)},供应商键,0),0)'
        helper(ws, r, c['s'], f'=IF({sup}="",0,IF({pos}=0,-1,IF(INDEX(供应商有效,MAX(1,{pos}))=1,{pos},-1)))', INT)
        tip = B('tip', r)
        helper(ws, r, c['ok'], f'=IF(AND({du}>0,{s_}>0,ISNUMBER({amt}),NOT({red_of(tip)})),1,0)', INT)
        helper(ws, r, c['key'], f'=IF({B("ok", r)}=1,{s_}*{KEY_S}+{du}*{KEY_D}+ROW()-{R0 - 1},0)', '0')
        helper(ws, r, c['mk'], f'=IF({B("ok", r)}=1,{s_}*1000000+YEAR({du})*100+MONTH({du}),0)', '0')
        helper(ws, r, c['err'], f'=IF({red_of(tip)},1,0)', INT)
        blank = 'LEN(' + '&'.join(B(k, r) for k in ['date', 'sup', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'sqty', 'unit',
                                                     'price', 'amt', 'note']) + ')=0'
        diff = f'IF(AND(ISNUMBER({sq}),ISNUMBER({pr}),ISNUMBER({amt})),ABS({amt}-ROUND({sq}*{pr},2))>={AMT_TOL},FALSE)'
        pairs = [(f'AND({tr(B("date", r))}<>"",{du}=0)', '日期不对（要填日期，例如 2026-10-08）'),
                 (f'{du}=0', '没填日期'),
                 (f'{sup}=""', '没填供应商'),
                 (f'{s_}=-1', '供应商不在【供应商】表里（先到【供应商】加上，名称要一模一样；那一行有红字的也不算）'),
                 (f'NOT({numok(B("pcs", r), B("qty", r), sq, pr, amt)})', '条数、数量、结算数量、单价、金额要填数字'),
                 (f'NOT(ISNUMBER({amt}))', '没有金额（填金额，或者填结算数量和单价）'),
                 (diff, '注意：金额跟「结算数量×单价」差 1 元以上（对方抹零、扣款，还是填错了？）')]
        auto(ws, r, c['tip'], codechain(pairs, empty_if=blank))
    dv(ws, '=供应商下拉', f'{c["sup"]}{R0}:{c["sup"]}{JH1}', warn=True,
       error='不在【供应商】表里：先到【供应商】加上（不然这一行不算）')
    dv(ws, '=单位下拉', f'{c["unit"]}{R0}:{c["unit"]}{JH1}', warn=True, error='不在【基础资料】④ 的单位清单里（照样可以用）')
    finish(ws, c, JH_HIDDEN, c['tip'], JH1, last)
    print_to_last(ws, [c['date'], c['sup'], c['amt']], 'AB', last, JH1)
    for k in ('tip', 'du', 'ok', 'err'):
        nm(f'进货_{k}', jh_(k))


def sheet_guide(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '填写说明', 'B')
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 120
    r = 3
    for kind, text in guide93.ENTRY_GUIDE:
        cell = ws.cell(r, 2, text)
        if kind == 'h':
            cell.font = F_SECTION
            ws.row_dimensions[r].height = 22
        else:
            cell.font = F_PLAIN
            cell.alignment = A_WRAP
            ws.row_dimensions[r].height = max(18, 16 * (1 + len(text) // 62))
        r += 1


def sheet_msg(ws):
    ws.sheet_state = 'hidden'
    for i, m in enumerate(MSGS, 1):
        ws.cell(i, 1, m)
    nm('提示', f"'{MSG}'!$A$1:$A${len(MSGS)}")


def build_entry():
    MSGS[1:] = []
    NAMES.clear()
    wb = Workbook()
    wb.remove(wb.active)
    for s in ENTRY_SHEETS:
        wb.create_sheet(s)
    sheet_guide(wb[GD])
    sheet_jc(wb[JC])
    sheet_gy(wb[GY])
    sheet_jh(wb[JH])
    sheet_msg(wb[MSG])
    for k, v in NAMES.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    wb.active = wb.sheetnames.index(JH)
    return wb
