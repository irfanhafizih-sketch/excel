"""Build the A048 report book (A048-2_报表本.xlsx): ext=True reads the entry book through an external link ('[1]表名'!),
ext=False uses local references (merged copy for the LibreOffice check). Same reports, rows and columns as her 2026-08 book;
only the sources follow the new entry columns (费用三级 → 报表明细 instead of 费用二级, 成本分类 instead of 费用一级)."""
from openpyxl.workbook.defined_name import DefinedName
from rbase48 import *
from mid48 import *
import mid48

INC_ROWS = [('1.1', '工程款', '工程款'), ('1.2', '银行贷款', '银行贷款'), ('1.3', '退回保证金', '退回保证金'), ('1.4', '往来', '往来'),
            ('1.5', '政策补贴/返还', '政策补贴/返还'), ('1.6', '取现（医社保）', '取现'), ('1.7', '其他收入', '其他收入')]
COST10 = [('2.1', '人工费', '人工费'), ('2.2', '材料费', '材料费'), ('2.3', '机械费', '机械使用费'), ('2.4', '其他直接费', '其他直接费'),
          ('2.5', '间接费用', '间接费用'), ('2.6', '固定资产折旧费', '固定资产折旧费'), ('2.7', '低值易耗品摊销', '低值易耗品摊销'),
          ('2.8', '税金', '税金及附加'), ('2.9', '上级管理成本', '上级管理成本'), ('2.10', '财务费用', '财务费用-项目资金占用')]


def spec73():
    """rows 5..77 of 经营报表 / 本月账号汇总: (row, 序号, 项目, kind, arg)"""
    out = [(5, '1', '主营业务收入', 'sum', (6, 12))]
    out += [(6 + i, s, l, 'inc', b) for i, (s, l, b) in enumerate(INC_ROWS)]
    out += [(13, '2', '主营业务成本', 'sum', (14, 23))]
    out += [(14 + i, s, l, 'cat', c) for i, (s, l, c) in enumerate(COST10)]
    out += [(24, '3', '主营业务税金及附加', 'taxcat', None)]
    out += [(25 + i, f'3.{i + 1}', t, 'l3', t) for i, t in enumerate(TAX_LINES)]
    out += [(33, '4', '主营业务利润', 'f', '{c}5-{c}13-{c}24'), (34, '5', '其他业务利润', 'blank', None),
            (35, '6', '销售费用', 'cat', '销售费用'), (36, '7', '管理费用', 'cat', '管理费用')]
    out += [(37 + i, f'7.{i + 1}', MGMT_LABELS.get(t, t), 'rep', t) for i, t in enumerate(MGMT_LINES)]
    out += [(65, '8', '财务费用', 'fin', None), (66, '8.1', '利息收入', 'intinc', None), (67, '8.2', '手续费', 'rep', '手续费'),
            (68, '8.3', '贷款利息', 'l3', '贷款利息'), (69, '9', '营业利润', 'f', '{c}33+{c}34-{c}35-{c}36-{c}65'),
            (70, '9.1', '投资收益', 'blank', None), (71, '9.2', '补贴收入', 'blank', None), (72, '9.3', '营业外收入', 'blank', None),
            (73, '9.4', '营业外支出', 'cat', '营业外支出'), (74, '10', '利润总额', 'f', '{c}69+{c}70+{c}71+{c}72-{c}73'),
            (75, '10.1', '所得税', 'l3', CIT), (76, '10.2', '少数股东权益', 'blank', None), (77, '11', '净利润', 'f', '{c}74-{c}75-{c}76')]
    return out


SPEC73 = spec73()
assert [s[0] for s in SPEC73] == list(range(5, 78))


def _q(x):
    return f'"{x}"'


# ===================================================================== 本月账号汇总
def build_zh(wb, r_):
    ws = wb.create_sheet(ZH)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '本月账号汇总　|　自动生成（资金口径）· 原「本月各账户收支汇总」版式，期间随首页起止日期变动', 'P')
    ws['B3'] = '="本期各账户收支汇总  "&TEXT(起始日,"yyyy-mm-dd")&" 至 "&TEXT(截止日,"yyyy-mm-dd")&"   （公司整体口径，不受项目筛选影响）"'
    ws['B3'].font = F_SECTION
    heads(ws, 4, 'B', ['序号', '项    目', '合计'], height=30)
    accs = 'EFGHIJKLMNOP'
    for i, col_ in enumerate(accs):
        src = r_.cell(JC, ACCc['name'], ACC0 + i)
        head(ws, 4, col_, f'=IF({src}&""="","",{src}&"")')
    zd, zi, zo = r_.zj('date_u'), r_.zj('inc'), r_.zj('out')
    p = per(zd, '起始日', '截止日')
    acct = r_.zj('acct')

    def cellf(kind, arg, c):
        a = f'{acct},{c}$4'
        if kind == 'inc':
            return f'SUMIFS({zi},{p},{r_.zj("biz")},{_q(arg)},{a})'
        if kind == 'cat':
            return f'SUMIFS({zo},{p},{r_.zj("cat")},{_q(arg)},{a})'
        if kind == 'l3':
            return f'SUMIFS({zo},{p},{r_.zj("l3")},{_q(arg)},{a})'
        if kind == 'rep':
            return f'SUMIFS({zo},{p},{r_.zj("rep")},{_q(arg)},{a})'
        if kind == 'taxcat':
            return f'SUMIFS({zo},{p},{r_.zj("cat")},{_q(TAX_CAT)},{a})-{c}75'
        if kind == 'fin':
            return f'SUMIFS({zo},{p},{r_.zj("cat")},"财务费用",{a})-{c}66'
        if kind == 'intinc':
            return f'SUMIFS({zi},{p},{r_.zj("rep")},{_q(INTEREST)},{a})'
        if kind == 'sum':
            return '+'.join(f'{c}{k}' for k in range(arg[0], arg[1] + 1))
        if kind == 'f':
            return arg.format(c=c)
        raise ValueError(kind)
    rows = [(r, s, l, k, a) for r, s, l, k, a in SPEC73]
    rows += [(78, '', '还款', 'out', '还款'), (79, '', '保证金', 'out', '保证金'), (80, '', '往来', 'out', '往来'),
             (81, '', '期初余额', 'open', None), (82, '', '收入合计', 'f', '{c}5+{c}70+{c}71+{c}72'),
             (83, '', '支出合计', 'f', '{c}13+{c}24+{c}35+{c}36+{c}65+{c}73+{c}75+{c}76+{c}78+{c}79+{c}80'),
             (84, '', '余额', 'f', '{c}81+{c}82-{c}83'), (85, '', '账户余额（按流水直接汇总）', 'flow', None),
             (86, '', '差异', 'f', 'ROUND({c}84-{c}85,2)')]
    bold = {5, 13, 24, 33, 35, 36, 65, 69, 74, 77, 82, 83, 84, 85, 86}
    for r, s, l, k, a in rows:
        plain(ws, r, 'B', s)
        lab = plain(ws, r, 'C', l)
        if r in bold:
            lab.font = F_TOTAL
        for c in accs:
            if k == 'blank':
                f = None
            elif k == 'out':
                f = f'SUMIFS({zo},{p},{r_.zj("biz")},{_q(a)},{acct},{c}$4)'
            elif k == 'open':
                f = f'SUMIFS({r_.qc("amt")},{r_.qc("type")},"资金账户",{r_.qc("obj")},{c}$4,{r_.qc("cut_u")},"<="&起始日)'
            elif k == 'flow':
                f = f'{c}81+SUMIFS({zi},{p},{acct},{c}$4)-SUMIFS({zo},{p},{acct},{c}$4)'
            else:
                f = cellf(k, a, c)
            cell = num_cell(ws, r, c, None if f is None else f'=IF({c}$4="","",{f})', bold=r in bold)
            if k == 'blank':
                cell.fill, cell.font = FILL_INPUT, F_INPUT
        tot_cell(ws, r, 'D', f'=SUM(E{r}:P{r})')
    cf_bad(ws, 'D86:P86', 'AND(ISNUMBER(D86),ROUND(D86,2)<>0)')
    c = ws.cell(88, 2, '「余额」＝期初＋按业务性质、成本分类归类的收支；「账户余额」＝期初＋这个账户期间全部流水。两者「差异」应为 0；'
                       '不为 0 说明有流水的业务性质、成本分类没选或选错，到录入本【资金流水】按「问题提示」筛选红字的行改掉。'
                       '「其他业务利润、投资收益、补贴收入、营业外收入、少数股东权益」是手填的（淡黄格）。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.merge_cells('B88:P88')
    ws.row_dimensions[88].height = 44
    widths(ws, {'A': 2, 'B': 6, 'C': 24, 'D': 16, **{c: 15 for c in accs}})
    ws.freeze_panes = 'D5'
    landscape(ws)


# ===================================================================== 经营报表
def build_jy(wb, r_):
    ws = wb.create_sheet(JY)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '经营报表　|　自动生成（权责发生制）· 沿用原财务管理系统 73 行科目结构与 1-12 月版式', 'Z')
    c = ws['B2']
    c.value = ('口径提示：「1 主营业务收入」沿用原结构，含银行贷款/往来/取现等资金类流入，是「经营收支全景表」；真实经营损益请看【利润表】。'
               '1.1 工程款＝权责发生制确认收入（收入确认），1.2-1.7 和 8.1 利息收入取自资金流水，成本费用取自成本费用归集；'
               '管理费用明细按费用三级的「报表明细」（原费用二级）。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.merge_cells('B2:U2')
    ws.row_dimensions[2].height = 30
    plain(ws, 3, 'B', '所属期：')
    plain(ws, 3, 'C', '=查询年&"年"')
    plain(ws, 3, 'E', '项目范围：')
    plain(ws, 3, 'F', '=项目筛选')
    plain(ws, 3, 'K', '单位：元')
    plain(ws, 3, 'P', '制表日期：')
    plain(ws, 3, 'Q', '=TODAY()', DATE)
    heads(ws, 4, 'B', ['序号', '项    目', '本年累计数', '上年累计数', '同比增长', '成本占比'], height=30)
    months = [CL(8 + i) for i in range(12)]           # H..S
    for i, m in enumerate(months):
        head(ws, 4, m, f'{i + 1}月')
    head(ws, 4, 'T', '月平均')
    head(ws, 4, 'U', '口径说明')
    zd, cd, sd = r_.zj('date_u'), cb('发生日期'), sr('确认日期')

    def src(kind, arg, lo, hi):
        """formula for one cell; lo/hi = date bounds (>= lo, < hi)"""
        zp = f'{zd},">="&{lo},{zd},"<"&{hi},{r_.zj("proj")},项目条件'
        cp = f'{cd},">="&{lo},{cd},"<"&{hi},{cb("项目名称")},项目条件'
        if kind == 'inc':
            if arg == '工程款':
                return f'SUMIFS({sr("本期含税收入")},{sd},">="&{lo},{sd},"<"&{hi},{sr("项目名称")},项目条件)'
            return f'SUMIFS({r_.zj("inc")},{zp},{r_.zj("biz")},{_q(arg)})'
        if kind == 'cat':
            return f'SUMIFS({cb("计入成本含税金额")},{cp},{cb("成本分类")},{_q(arg)})'
        if kind == 'l3':
            return f'SUMIFS({cb("计入成本含税金额")},{cp},{cb("费用三级")},{_q(arg)})'
        if kind == 'rep':
            return f'SUMIFS({cb("计入成本含税金额")},{cp},{cb("报表明细（原费用二级）")},{_q(arg)})'
        if kind == 'taxcat':
            return f'SUMIFS({cb("计入成本含税金额")},{cp},{cb("成本分类")},{_q(TAX_CAT)})'
        if kind == 'fin':
            return f'SUMIFS({cb("计入成本含税金额")},{cp},{cb("成本分类")},"财务费用")'
        if kind == 'intinc':
            return f'SUMIFS({r_.zj("inc")},{zp},{r_.zj("rep")},{_q(INTEREST)})'
        raise ValueError(kind)
    notes = {'sum': '小计=下级合计', 'inc': '收入类｜取自：资金流水（资金口径）', 'cat': '成本费用类｜取自：成本费用归集（权责发生制）',
             'l3': '成本费用类｜取自：成本费用归集（权责发生制）', 'rep': '成本费用类｜按费用三级的报表明细（原费用二级）',
             'taxcat': '按成本分类汇总（≥下方明细之和，差额为未细分部分）｜取自：成本费用归集', 'fin': '按成本分类汇总｜取自：成本费用归集',
             'intinc': '收入类｜取自：资金流水（费用三级「利息收入」）', 'f': '公式计算', 'blank': '手工填列（淡黄格）'}
    bold = {5, 13, 24, 33, 35, 36, 65, 69, 74, 77}
    for r, s, l, k, a in SPEC73:
        plain(ws, r, 'B', s)
        lab = plain(ws, r, 'C', l)
        if r in bold:
            lab.font = F_TOTAL
        for mi, col_ in enumerate(months + ['E']):
            if col_ == 'E':
                lo, hi = 'DATE(上年,1,1)', 'DATE(上年+1,1,1)'
            else:
                lo, hi = f'DATE(查询年,{mi + 1},1)', f'DATE(查询年,{mi + 2},1)'
            if k == 'blank':
                f = None if col_ != 'E' else None
            elif k == 'sum':
                f = '=' + '+'.join(f'{col_}{x}' for x in range(a[0], a[1] + 1))
            elif k == 'f':
                f = '=' + a.format(c=col_)
            elif k == 'taxcat':
                f = f'={src(k, a, lo, hi)}-{col_}75'
            elif k == 'fin':
                f = f'={src(k, a, lo, hi)}-{col_}66'
            else:
                f = '=' + src(k, a, lo, hi)
            cell = num_cell(ws, r, col_, f, bold=r in bold)
            if k == 'blank':
                cell.fill, cell.font = FILL_INPUT, F_INPUT
        tot_cell(ws, r, 'D', f'=SUM(H{r}:S{r})')
        num_cell(ws, r, 'F', f'=IFERROR((D{r}-E{r})/E{r},"")', PCT2)
        num_cell(ws, r, 'G', f'=IFERROR(D{r}/$D$5,"")', PCT2)
        num_cell(ws, r, 'T', f'=D{r}/12')
        n = plain(ws, r, 'U', notes['inc' if k == 'inc' and a != '工程款' else k] if not (k == 'inc' and a == '工程款')
                  else '收入类｜取自：收入确认（权责发生制）')
        n.font = F_HELPER
    heads(ws, 4, 'Y', ['季度', '净利润'])
    qs = [(5, '第一季度', '=H77+I77+J77'), (6, '第二季度', '=K77+L77+M77'), (7, '第三季度', '=N77+O77+P77'),
          (8, '第四季度', '=Q77+R77+S77'), (10, '上半年', '=Z5+Z6'), (11, '下半年', '=Z7+Z8'), (12, '全年', '=D77')]
    for r, lab, f in qs:
        plain(ws, r, 'Y', lab)
        num_cell(ws, r, 'Z', f)
    widths(ws, {'A': 2, 'B': 6, 'C': 22, 'D': 15, 'E': 15, 'F': 9, 'G': 9, **{m: 14 for m in months}, 'T': 14, 'U': 36, 'V': 2,
                'W': 2, 'X': 2, 'Y': 10, 'Z': 14})
    ws.freeze_panes = 'D5'
    landscape(ws)


# ===================================================================== 利润表
def build_lr(wb, r_):
    ws = wb.create_sheet(LR)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '利润表　|　自动生成（权责发生制 · 含税管理口径）· 原表 13 项 / 71 行结构', 'I')
    plain(ws, 3, 'B', '所属期间：')
    plain(ws, 3, 'C', '=查询年&"年"')
    plain(ws, 3, 'E', '单位：元')
    plain(ws, 3, 'F', '项目范围：')
    plain(ws, 3, 'G', '=项目筛选')
    heads(ws, 4, 'B', ['序号', '摘要', '栏次', '金额（含税口径）', '累计付款', '累计未付款', '备注', '补充：不含税金额'], height=30)
    J = lambda r: f"='{JY}'!D{r}"
    rows = [
        (5, '1', '项目收入', '1=1.1+1.2+1.3+1.4', '=SUM(E6:E9)', None),
        (6, '1.1', '其中：销售收入', None, J(6), '权责发生制确认收入（含税），取自【收入确认】'),
        (7, '1.2', '      挂靠费收入', None, f"=SUMIFS('{GK}'!$U${D0}:$U${D0 + N_HT - 1},'{GK}'!$C${D0}:$C${D0 + N_HT - 1},项目条件,"
                                            f"'{GK}'!$E${D0}:$E${D0 + N_HT - 1},查询年)",
         '挂靠项目已收管理费；按「项目结算年份＝查询年份」确认，随项目筛选'),
        (8, '1.3', '      政府补贴/返还', None, J(10), None),
        (9, '1.4', '      其他收入', None, J(12), None),
        (10, '2', '项目成本', '2=2.1+2.2+…+2.10-2.11-2.12', '=SUM(E11:E20)-E21-E22', None),
    ]
    for i, (s, l, cat) in enumerate(COST10):
        rows.append((11 + i, s, l if s != '2.10' else '财务费用-资金占用费用', None, J(14 + i),
                     {'2.8': '发票税点及劳务税点', '2.10': '资金占用费用'}.get(s)))
    rows += [(21, '2.11', '减：代付款1', None, 'IN', '手工填列'), (22, '2.12', '减：代付款2', None, 'IN', '手工填列'),
             (23, '3', '项目利润', '3=1-2', '=E5-E10', None),
             (24, '4', '税金及附加', '4=4.1+…+4.8', J(24), '已交给税局的税费；总额按成本分类「应交税费-申报缴纳」汇总，下方 4.1-4.8 为税种明细')]
    rows += [(25 + i, f'4.{i + 1}', t, None, J(25 + i), None) for i, t in enumerate(TAX_LINES)]
    rows += [(33, '5', '销售费用', '5=5.1+5.2', '=SUM(E34:E35)', None), (34, '5.1', '其中：商品维修费', None, 'IN', '手工填列'),
             (35, '5.2', '广告费和业务宣传费', None, J(35), None),
             (36, '6', '管理费用', '6=6.1+6.2+…+6.28', J(36), '总额按成本分类「管理费用」汇总，下方 6.1-6.28 按费用三级的报表明细，差额为未细分部分')]
    rows += [(37 + i, f'6.{i + 1}', MGMT_LABELS.get(t, t), None, J(37 + i), None) for i, t in enumerate(MGMT_LINES)]
    rows += [(65, '7', '营业利润', '7=3-4-5-6-财务费用', f"=E23-E24-E33-E36-'{JY}'!D65",
              '原表未单列财务费用，为避免漏计已在此扣减（金额见下方「补充：财务费用」行及【经营报表】第8行）'),
             (66, '8', '加：营业外收入', None, J(72), None), (67, '9', '减：营业外支出', None, J(73), None),
             (68, '10', '税收滞纳金', None, 'IN', '手工填列'), (69, '11', '利润总额', '11=7+8-9-10', '=E65+E66-E67-E68', None),
             (70, '12', '减：所得税费用', None, J(75), None), (71, '13', '净利润', '13=11-12', '=E69-E70', None),
             (72, '补充', '财务费用（已在第7行营业利润中扣减）', None, J(65),
              '取自【经营报表】8 财务费用＝成本分类「财务费用」合计；2.10 为项目资金占用费（成本分类「财务费用-项目资金占用」），二者不重复'),
             (74, '', '净利率', None, '=IFERROR(E71/E5,"")', '净利润÷项目收入（原表误用了财务费用）')]
    bold = {5, 10, 23, 24, 33, 36, 65, 69, 71}
    zd, cd = r_.zj('date_u'), cb('发生日期')
    lo, hi = 'DATE(查询年,1,1)', 'DATE(查询年+1,1,1)'
    for r, s, l, d, f, h in rows:
        plain(ws, r, 'B', s)
        lab = plain(ws, r, 'C', l)
        if r in bold:
            lab.font = F_TOTAL
        plain(ws, r, 'D', d)
        if f == 'IN':
            inp(ws, r, 'E', None, MONEY)
        else:
            num_cell(ws, r, 'E', f, PCT2 if r == 74 else MONEY, bold=r in bold)
        hc = plain(ws, r, 'H', h)
        hc.font, hc.alignment = F_HELPER, A_WRAP
    for i, (s, l, cat) in enumerate(COST10):
        r = 11 + i
        num_cell(ws, r, 'F', f'=SUMIFS({r_.zj("out")},{zd},">="&{lo},{zd},"<"&{hi},{r_.zj("proj")},项目条件,{r_.zj("cat")},{_q(cat)})')
        num_cell(ws, r, 'G', f'=E{r}-F{r}')
        num_cell(ws, r, 'I', f'=SUMIFS({cb("计入成本不含税金额")},{cd},">="&{lo},{cd},"<"&{hi},{cb("项目名称")},项目条件,'
                             f'{cb("成本分类")},{_q(cat)})')
    widths(ws, {'A': 2, 'B': 6, 'C': 30, 'D': 22, 'E': 16, 'F': 14, 'G': 14, 'H': 50, 'I': 16})
    ws.freeze_panes = 'E5'
    landscape(ws, portrait=True)


# ===================================================================== 本年现金流量表
def build_xl(wb, r_):
    ws = wb.create_sheet(XL)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '本年现金流量表　|　自动生成（收付实现制/资金口径）· 原表结构与 1-12 月版式', 'O')
    c = ws['A2']
    c.value = '口径提示：本表为公司整体资金收付全景（收付实现制），不受首页「项目筛选」影响。'
    c.font = F_NOTE
    ws.merge_cells('A2:O2')
    plain(ws, 3, 'A', '编制单位：')
    plain(ws, 3, 'B', f'={r_.setting("name")}&""')
    plain(ws, 3, 'G', '所属期：')
    plain(ws, 3, 'H', '=查询年&"年"')
    plain(ws, 3, 'K', '单位：元')
    plain(ws, 3, 'M', '制表日期：')
    plain(ws, 3, 'N', '=TODAY()', DATE)
    heads(ws, 4, 'A', ['费用项目', '摘要', '本年累计'] + [f'{i}月' for i in range(1, 13)], height=30)
    months = [CL(4 + i) for i in range(12)]           # D..O
    zd, zi, zo = r_.zj('date_u'), r_.zj('inc'), r_.zj('out')
    rows = [(5 + i, '现金流入' if i == 0 else None, l, 'inc', b) for i, (s, l, b) in enumerate(INC_ROWS)]
    rows[0] = (5, '现金流入', '工程款', 'inc', '工程款')
    rows[5] = (10, None, '取现', 'inc', '取现')
    rows += [(12, None, '现金流入合计', 'sumr', (5, 11))]
    outs = [('人工费', 'cat', '人工费'), ('材料费', 'cat', '材料费'), ('机械费', 'cat', '机械使用费'), ('其他直接费', 'cat', '其他直接费'),
            ('间接费用', 'cat', '间接费用'), ('固定资产折旧费', 'cat', '固定资产折旧费'), ('低值易耗品摊销', 'cat', '低值易耗品摊销'),
            ('税金', 'tax', None), ('上级管理成本', 'cat', '上级管理成本')]
    rows += [(13 + i, '现金流出\n-项目支出' if i == 0 else None, l, k, a) for i, (l, k, a) in enumerate(outs)]
    rows += [(22, None, '小计', 'sumr', (13, 21))]
    rows += [(23, '现金流出\n-管理支出', '财务费用', 'fin', '财务费用'), (24, None, '销售费用', 'cat', '销售费用'),
             (25, None, '管理费用', 'cat', '管理费用'), (26, None, '营业外支出', 'cat', '营业外支出'), (27, None, '所得税', 'l3', CIT),
             (28, None, '小计', 'sumr', (23, 27)), (29, '现金流出\n-其他', '还款', 'biz', '还款'), (30, None, '保证金', 'biz', '保证金'),
             (31, None, '往来', 'biz', '往来'), (32, '现金流出合计', None, 'outall', None), (33, '期末余额', None, 'bal', None)]
    for r, a_, l, k, a in rows:
        if a_:
            c = plain(ws, r, 'A', a_)
            c.alignment = A_WRAP
            c.font = F_TOTAL
        lab = plain(ws, r, 'B', l)
        if k in ('sumr', 'outall', 'bal'):
            lab.font = F_TOTAL
        for mi, col_ in enumerate(months):
            pr = f'{zd},">="&DATE(查询年,{mi + 1},1),{zd},"<"&DATE(查询年,{mi + 2},1)'
            if k == 'inc':
                f = f'=SUMIFS({zi},{pr},{r_.zj("biz")},{_q(a)})'
            elif k == 'cat':
                f = f'=SUMIFS({zo},{pr},{r_.zj("cat")},{_q(a)})'
            elif k == 'tax':
                f = (f'=SUMIFS({zo},{pr},{r_.zj("cat")},"税金及附加")+SUMIFS({zo},{pr},{r_.zj("cat")},{_q(TAX_CAT)})'
                     f'-SUMIFS({zo},{pr},{r_.zj("l3")},{_q(CIT)})')
            elif k == 'l3':
                f = f'=SUMIFS({zo},{pr},{r_.zj("l3")},{_q(a)})'
            elif k == 'fin':       # 财务费用减利息收入（跟本月账号汇总一样，期末余额才对得上）
                f = f'=SUMIFS({zo},{pr},{r_.zj("cat")},"财务费用")-SUMIFS({zi},{pr},{r_.zj("rep")},{_q(INTEREST)})'
            elif k == 'biz':
                f = f'=SUMIFS({zo},{pr},{r_.zj("biz")},{_q(a)})'
            elif k == 'sumr':
                f = f'=SUM({col_}{a[0]}:{col_}{a[1]})'
            elif k == 'outall':
                f = f'={col_}22+{col_}28+SUM({col_}29:{col_}31)'
            else:
                prev = 'C33' if mi == 0 else f'{months[mi - 1]}33'
                f = f'={prev}+{col_}12-{col_}32'
            num_cell(ws, r, col_, f, bold=k in ('sumr', 'outall', 'bal'))
        if k == 'bal':
            tot_cell(ws, r, 'C', f'=SUMIFS({r_.qc("amt")},{r_.qc("type")},"资金账户",{r_.qc("cut_u")},"<="&DATE(查询年,1,1))')
        else:
            tot_cell(ws, r, 'C', f'=SUM(D{r}:O{r})')
    widths(ws, {'A': 12, 'B': 16, 'C': 16, **{m: 14 for m in months}})
    ws.freeze_panes = 'C5'
    landscape(ws)


# ===================================================================== 项目类报表（跟合同台账一行对一行）
def pv(x):
    """a value passed through from the entry book: blank stays blank (not 0 / 1899-12-30)"""
    return f'IF({x}&""="","",{x})'


def _ht_row(r_, k, r):
    """合同台账 cell of the row matching report row r (both lists start on row 4)"""
    return r_.cell(HT, HTc[k], R0 + (r - D0), absolute=False)


def _list_sheet(ws, title_text, heads_, widths_, freeze, sub_cols, last_row, tab=TAB_BLUE):
    ws.sheet_properties.tabColor = tab
    last = CL(len(heads_))
    title(ws, title_text, last)
    for i, h in enumerate(heads_):
        head(ws, 3, i + 1, h)
    ws.row_dimensions[3].height = 44
    for i, w in enumerate(widths_):
        ws.column_dimensions[CL(i + 1)].width = w
    for c in sub_cols:
        tot_cell(ws, 2, c, f'=SUBTOTAL(9,{c}{D0}:{c}{last_row})')
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f'A3:{last}{last_row}'
    landscape(ws)
    return last


def build_yl(wb, r_):
    ws = wb.create_sheet(YL)
    heads_ = ['序号', '工程名称', '业主名称', '合同主体', '项目结算年份', '合同签订日期', '项目情况', '项目类型', '1 合同总价', '2 结算价',
              '3 已开票金额', '4 甲方扣款', '5=3-4\n甲方应付款', '6 已收工程款', '7 减：管理费', '8 减：税金', '9=6-7-8\n卡恩实收款',
              '10=5-9\n已开票未付款', '11=2-9\n项目总未付款', '合同', '结算书', '挂靠合同', '验收时间', '保修款', '保修期/月', '保修款到期日',
              '负责人']
    last_row = D0 + N_HT - 1
    _list_sheet(ws, '项目一览表　|　自动生成 · 数据来自【合同台账】【销项发票明细】【资金流水】【索赔扣款明细】（累计至首页截止日期）；'
                    '押金已经拿掉，后面的栏号跟着改', heads_,
                [6, 16, 14, 8, 8, 11, 8, 10, 14, 14, 14, 13, 14, 15, 13, 13, 15, 15, 15, 5, 6, 6, 11, 12, 7, 11, 8], 'C4',
                list('IJKLMNOPQRS') + ['X'], last_row)
    plain(ws, 2, 'H', '合计').font = F_TOTAL
    xt, xp, xd = r_.xx('total'), r_.xx('proj'), r_.xx('date_u')
    for r in range(D0, last_row + 1):
        H = lambda k: _ht_row(r_, k, r)
        n = H('name')
        e = f'{n}&""=""'
        B = f'$B{r}'
        f = {'A': f'=IF({e},"",ROW()-{D0 - 1})', 'B': f'=IF({e},"",{n}&"")', 'C': f'=IF({e},"",{H("cus")}&"")',
             'D': f'=IF({e},"",{H("subj")}&"")', 'E': f'=IF({e},"",{pv(H("syear"))})', 'F': f'=IF({e},"",{pv(H("sign"))})',
             'G': f'=IF({e},"",{H("nature")}&"")', 'H': f'=IF({e},"",{H("ptype")}&"")', 'I': f'=IF({e},"",N({H("amt")}))',
             'J': f'=IF({e},"",N({H("final")}))',
             'K': f'=IF({e},"",SUMIFS({xt},{xp},{B},{upto(xd, "截止日")}))',
             'L': f'=IF({e},"",SUMIFS({r_.sp("amt")},{r_.sp("proj")},{B},{upto(r_.sp("date_u"), "截止日")}))',
             'M': f'=IF({e},"",K{r}-L{r})',
             'N': f'=IF({e},"",SUMIFS({r_.zj("inc")},{r_.zj("proj")},{B},{r_.zj("biz")},"工程款",{upto(r_.zj("date_u"), "截止日")}))',
             'O': f'=IF({e},"",ROUND(IF(J{r}>0,J{r},I{r})*N({H("mfee")}),2))',
             'P': f'=IF({e},"",SUMIFS({r_.zj("out")},{r_.zj("proj")},{B},{r_.zj("cat")},"税金及附加",{upto(r_.zj("date_u"), "截止日")}))',
             'Q': f'=IF({e},"",N{r}-O{r}-P{r})', 'R': f'=IF({e},"",M{r}-Q{r})', 'S': f'=IF({e},"",J{r}-Q{r})',
             'T': f'=IF({e},"",{H("c1")}&"")', 'U': f'=IF({e},"",{H("c2")}&"")', 'V': f'=IF({e},"",{H("c3")}&"")',
             'W': f'=IF({e},"",{pv(H("acc"))})', 'X': f'=IF({e},"",ROUND(IF(J{r}>0,J{r},I{r})*N({H("wr")}),2))',
             'Y': f'=IF({e},"",{pv(H("wm"))})', 'Z': f'=IF({e},"",{H("wdue")})', 'AA': f'=IF({e},"",{H("mgr")}&"")'}
        fm = {'A': INT, 'E': INT, 'F': DATE, 'W': DATE, 'Z': DATE, 'Y': INT}
        for c, v in f.items():
            plain(ws, r, c, v, fm.get(c, MONEY if c in 'IJKLMNOPQRSX' else None))


def build_ys(wb, r_):
    ws = wb.create_sheet(YS)
    heads_ = ['序号', '工程名称', '业主名称', '项目结算年份', '合同签订日期', '项目情况', '项目类型', '摘要', '期初余额', '本期金额', '业主罚款',
              '本年累计\n应收款', '期初收款', '本期收款', '本年累计\n已收金额', '未收金额', '备注', '负责人']
    last_row = D0 + N_HT - 1
    _list_sheet(ws, '应收账款　|　自动生成（权责发生制：确认收入 ≠ 收款）· 取自【收入确认】【资金流水】【索赔扣款明细】【期初余额】', heads_,
                [6, 16, 14, 8, 11, 8, 10, 13, 15, 15, 13, 15, 15, 15, 15, 15, 16, 8], 'C4', list('IJKLMNOP'), last_row)
    plain(ws, 2, 'H', '合计').font = F_TOTAL
    sd, sa, sp_ = sr('确认日期'), sr('本期含税收入'), sr('项目名称')
    for r in range(D0, last_row + 1):
        H = lambda k: _ht_row(r_, k, r)
        n = H('name')
        e = f'{n}&""=""'
        B = f'$B{r}'
        f = {'A': f'=IF({e},"",ROW()-{D0 - 1})', 'B': f'=IF({e},"",{n}&"")', 'C': f'=IF({e},"",{H("cus")}&"")',
             'D': f'=IF({e},"",{pv(H("syear"))})', 'E': f'=IF({e},"",{pv(H("sign"))})', 'F': f'=IF({e},"",{H("nature")}&"")',
             'G': f'=IF({e},"",{H("ptype")}&"")', 'H': f'=IF({e},"","收入确认-收款")',
             'I': (f'=IF({e},"",SUMIFS({r_.qc("amt")},{r_.qc("type")},"应收账款",{r_.qc("proj")},{B},{upto(r_.qc("cut_u"), "起始日")})'
                   f'+SUMIFS({sa},{sp_},{B},{before(sd, "起始日")})-SUMIFS({r_.sp("amt")},{r_.sp("proj")},{B},{before(r_.sp("date_u"), "起始日")}))'),
             'J': f'=IF({e},"",SUMIFS({sa},{sp_},{B},{per(sd, "起始日", "截止日")}))',
             'K': f'=IF({e},"",SUMIFS({r_.sp("amt")},{r_.sp("proj")},{B},{per(r_.sp("date_u"), "起始日", "截止日")}))',
             'L': f'=IF({e},"",I{r}+J{r}-K{r})',
             'M': f'=IF({e},"",SUMIFS({r_.zj("inc")},{r_.zj("proj")},{B},{r_.zj("biz")},"工程款",{before(r_.zj("date_u"), "起始日")}))',
             'N': f'=IF({e},"",SUMIFS({r_.zj("inc")},{r_.zj("proj")},{B},{r_.zj("biz")},"工程款",{per(r_.zj("date_u"), "起始日", "截止日")}))',
             'O': f'=IF({e},"",M{r}+N{r})', 'P': f'=IF({e},"",L{r}-O{r})', 'R': f'=IF({e},"",{H("mgr")}&"")'}
        fm = {'A': INT, 'D': INT, 'E': DATE}
        for c, v in f.items():
            plain(ws, r, c, v, fm.get(c, MONEY if c in 'IJKLMNOP' else None))
        plain(ws, r, 'Q', None)


def build_gk(wb, r_):
    ws = wb.create_sheet(GK)
    heads_ = ['序号', '年份', '项目名称', '所属公司', '项目结算年份', '结算\n情况', '合同总价\n（1）', '结算价\n（2）', '已开票金额（3）',
              '甲方已付款（4）', '甲方未付款\n（5）=2-4', '罚款', '贴息', '公司实收款（6）', '付乙方\n（7）', '未付乙方\n（8）=6-7-13',
              '保修款\n比例(9)', '保修款\n(10)=2*9', '保修\n款付款\n（11）', '管理费比例\n（12）', '已收\n管理费\n（13）',
              '已付项\n目支出\n（14）', '付税金\n（15）', '未付\n支出\n（16）', '毛利\n（17）', '毛利率\n（18）=17÷2', '备注']
    last_row = D0 + N_HT - 1
    _list_sheet(ws, '挂靠项目经营情况表　|　自动生成 · 原表 27 个字段与计算口径（只列【合同台账】项目性质＝挂靠的项目）', heads_,
                [6, 6, 16, 10, 8, 8, 14, 14, 14, 14, 13, 11, 11, 14, 13, 13, 7, 12, 12, 8, 13, 13, 11, 13, 13, 8, 26], 'D4',
                list('GHIJKLMNOPRS') + list('UVWXY'), last_row)
    plain(ws, 2, 'A', '编制单位：')
    plain(ws, 2, 'B', f'={r_.setting("name")}&""')
    plain(ws, 2, 'T', '已收管理费合计')
    xt, xp, xd = r_.xx('total'), r_.xx('proj'), r_.xx('date_u')
    zp, zd = r_.zj('proj'), r_.zj('date_u')
    for r in range(D0, last_row + 1):
        H = lambda k: _ht_row(r_, k, r)
        n = H('name')
        e = f'OR({n}&""="",{H("nature")}&""<>"挂靠")'
        C = f'$C{r}'
        z = upto(zd, '截止日')
        f = {'A': f'=IF({e},"",ROW()-{D0 - 1})', 'B': f'=IF({e},"",IFERROR(YEAR({H("sign")}),""))', 'C': f'=IF({e},"",{n}&"")',
             'D': f'=IF({e},"",{H("owner")}&"")', 'E': f'=IF({e},"",{pv(H("syear"))})', 'F': f'=IF({e},"",{H("status")}&"")',
             'G': f'=IF({e},"",N({H("amt")}))', 'H': f'=IF({e},"",N({H("final")}))',
             'I': f'=IF({e},"",SUMIFS({xt},{xp},{C},{upto(xd, "截止日")}))',
             'J': f'=IF({e},"",SUMIFS({r_.zj("inc")},{zp},{C},{r_.zj("biz")},"工程款",{z}))',
             'K': f'=IF({e},"",H{r}-J{r})',
             'L': f'=IF({e},"",SUMIFS({r_.sp("amt")},{r_.sp("proj")},{C},{r_.sp("type")},"索赔/罚款",{upto(r_.sp("date_u"), "截止日")}))',
             'M': f'=IF({e},"",SUMIFS({r_.zj("out")},{zp},{C},{r_.zj("rep")},{_q(INTEREST)},{z}))',
             'N': f'=IF({e},"",J{r}-L{r}-M{r})',
             'O': f'=IF({e},"",SUMIFS({r_.zj("out")},{zp},{C},{r_.zj("link")},"冲应付",{z}))',
             'P': f'=IF({e},"",N{r}-O{r}-U{r})', 'Q': f'=IF({e},"",N({H("wr")}))', 'R': f'=IF({e},"",ROUND(H{r}*Q{r},2))',
             'S': f'=IF({e},"",SUMIFS({r_.zj("out")},{zp},{C},{r_.zj("biz")},"保证金",{z}))',
             'T': f'=IF({e},"",N({H("mfee")}))', 'U': f'=IF({e},"",ROUND(H{r}*T{r},2))',
             'V': f'=IF({e},"",SUMIFS({cb("计入成本含税金额")},{cb("项目名称")},{C},{upto(cb("发生日期"), "截止日")}))',
             'W': f'=IF({e},"",SUMIFS({r_.zj("out")},{zp},{C},{r_.zj("cat")},"税金及附加",{z}))',
             'X': f'=IF({e},"",SUMIFS({cb("形成应付")},{cb("项目名称")},{C},{upto(cb("发生日期"), "截止日")})-O{r})',
             'Y': f'=IF({e},"",U{r}-V{r}-W{r}-X{r})', 'Z': f'=IF({e},"",IFERROR(Y{r}/H{r},""))',
             'AA': f'=IF({e},"",{H("note")}&"")'}
        fm = {'A': INT, 'B': INT, 'E': INT, 'Q': RATE, 'T': PCT2, 'Z': PCT2}
        for c, v in f.items():
            cell = plain(ws, r, c, v, fm.get(c, MONEY if c in 'GHIJKLMNOPRSUVWXY' else None))
            if c == 'AA':
                cell.alignment = A_WRAP


def build_sf(wb, r_):
    ws = wb.create_sheet(SF)
    heads_ = ['序号', '工程名称', '发包人', '合同主体', '合同签订日期', '项目情况', '项目类型', '1 合同总价', '2 结算价', '3 已开票金额',
              '项目税率', '不含税收入', '不含税成本-专', '普票成本', '销项税额', '进项税额', '应交增值税', '应交附加税', '应交印花税',
              '水利基金', '应交所得税', '税费合计', '增值税税负', '所得税税负', '综合税负']
    last_row = D0 + N_HT - 1
    _list_sheet(ws, '项目税负　|　自动生成 · 税率参数在录入本【基础资料】①设置；发票按【销项／进项发票明细】的项目名称算（截至首页截止日期）',
                heads_, [6, 16, 14, 8, 11, 8, 10, 14, 14, 14, 7, 14, 14, 13, 13, 13, 13, 12, 11, 11, 12, 13, 8, 8, 8], 'C4',
                list('HIJKLMNOPQRSTUV'), last_row)
    plain(ws, 2, 'G', '合计').font = F_TOTAL
    add, stamp, water, cit = (nm(k, r_.setting(s)) for k, s in (('参数_附加税率', 'add'), ('参数_印花税率', 'stamp'),
                                                             ('参数_水利基金率', 'water'), ('参数_所得税率', 'cit')))
    xd, jd = upto(r_.xx('date_u'), '截止日'), upto(r_.jx('date_u'), '截止日')
    for r in range(D0, last_row + 1):
        H = lambda k: _ht_row(r_, k, r)
        n = H('name')
        e = f'{n}&""=""'
        B = f'$B{r}'
        f = {'A': f'=IF({e},"",ROW()-{D0 - 1})', 'B': f'=IF({e},"",{n}&"")', 'C': f'=IF({e},"",{H("cus")}&"")',
             'D': f'=IF({e},"",{H("subj")}&"")', 'E': f'=IF({e},"",{pv(H("sign"))})', 'F': f'=IF({e},"",{H("nature")}&"")',
             'G': f'=IF({e},"",{H("ptype")}&"")', 'H': f'=IF({e},"",N({H("amt")}))', 'I': f'=IF({e},"",N({H("final")}))',
             'J': f'=IF({e},"",SUMIFS({r_.xx("total")},{r_.xx("proj")},{B},{xd}))', 'K': f'=IF({e},"",N({H("rate")}))',
             'L': f'=IF({e},"",SUMIFS({r_.xx("amt_u")},{r_.xx("proj")},{B},{xd}))',
             'M': f'=IF({e},"",SUMIFS({r_.jx("amt_u")},{r_.jx("proj")},{B},{r_.jx("kind_u")},"增值税专用发票",{jd}))',
             'N': f'=IF({e},"",SUMIFS({r_.jx("total")},{r_.jx("proj")},{B},{r_.jx("kind_u")},"增值税普通发票",{jd}))',
             'O': f'=IF({e},"",SUMIFS({r_.xx("tax_u")},{r_.xx("proj")},{B},{xd}))',
             'P': f'=IF({e},"",SUMIFS({r_.jx("tax_u")},{r_.jx("proj")},{B},{r_.jx("kind_u")},"增值税专用发票",{r_.jx("ded")},"是",{jd}))',
             'Q': f'=IF({e},"",MAX(O{r}-P{r},0))', 'R': f'=IF({e},"",ROUND(Q{r}*{add},2))',
             'S': f'=IF({e},"",ROUND(IF(I{r}>0,I{r},H{r})*{stamp},2))', 'T': f'=IF({e},"",ROUND(L{r}*{water},2))',
             'U': f'=IF({e},"",MAX(ROUND((L{r}-M{r}-N{r})*{cit},2),0))', 'V': f'=IF({e},"",Q{r}+R{r}+S{r}+T{r}+U{r})',
             'W': f'=IF({e},"",IFERROR(Q{r}/L{r},""))', 'X': f'=IF({e},"",IFERROR(U{r}/L{r},""))', 'Y': f'=IF({e},"",IFERROR(V{r}/L{r},""))'}
        fm = {'A': INT, 'E': DATE, 'K': RATE, 'W': PCT2, 'X': PCT2, 'Y': PCT2}
        for c, v in f.items():
            plain(ws, r, c, v, fm.get(c, MONEY if c in 'HIJLMNOPQRSTUV' else None))


def build_xc(wb, r_):
    ws = wb.create_sheet(XC)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '项目成本统计分析汇总表　|　自动生成 · 左边数据统计、右边项目查询（首页项目筛选）、下面每个项目的十大成本项（累计至首页截止日期）', 'W')
    section(ws, 9, '▍数据统计', 'A')
    section(ws, 9, '▍项目查询', 'J')
    D1, D2 = 23, 23 + N_HT - 1
    rngc = lambda c: f'${c}${D1}:${c}${D2}'
    stats = [('项目总数', f'=SUMPRODUCT(--({rngc("E")}<>""))')]
    stats += [(lab, f'=SUMPRODUCT(--({rngc("E")}<>""),--({rngc("I")}="{st}"))') for lab, st in
              (('已  完  成', '已完成'), ('结  算  中', '结算中'), ('进  行  中', '进行中'), ('未  开  始', '未开始'))]
    stats += [('总  产  值', f'=SUM({rngc("J")})'), ('总  成  本', f'=SUM({rngc("K")})'), ('总  毛  利', '=G16-G17')]
    for i, (lab, f) in enumerate(stats):
        plain(ws, 11 + i, 'E', lab)
        num_cell(ws, 11 + i, 'G', f, INT if i < 5 else MONEY, bold=True)
    look = lambda c, dflt: f'=IFERROR(INDEX({rngc(c)},MATCH($K$11,{rngc("E")},0)),{dflt})'
    q = [('查询项目', '=项目筛选', None), ('负  责   人', look('G', '""'), None), ('项目状态', look('I', '""'), None),
         ('结  算  价', look('J', 0), MONEY), ('实  际 成 本', look('K', 0), MONEY), ('毛   利', '=K14-K15', MONEY),
         ('毛利率', '=IFERROR(K16/K14,"")', PCT2)]
    for i, (lab, f, fmt) in enumerate(q):
        plain(ws, 11 + i, 'J', lab)
        num_cell(ws, 11 + i, 'K', f, fmt, bold=True)
    heads_ = ['项目结算年份', '年份', '项目名称', '项目\n性质', '负责人', '状态', '状态标', '结算价', '实际成本', '利润', '毛利率', '人工费',
              '材料费', '机械费', '其他直接费', '间接费用', '固定资产折旧费', '低值易耗品摊销', '税金', '上级管理成本', '财务费用']
    for i, h in enumerate(heads_):
        head(ws, 22, 3 + i, h)
    ws.row_dimensions[22].height = 32
    plain(ws, 21, 'I', '合计').font = F_TOTAL
    for c in 'JKLNOPQRSTUVW':
        tot_cell(ws, 21, c, f'=SUBTOTAL(9,{c}{D1}:{c}{D2})')
    cats = ['人工费', '材料费', '机械使用费', '其他直接费', '间接费用', '固定资产折旧费', '低值易耗品摊销', '税金及附加', '上级管理成本', '财务费用']
    for r in range(D1, D2 + 1):
        H = lambda k: r_.cell(HT, HTc[k], R0 + (r - D1), absolute=False)
        n = H('name')
        e = f'{n}&""=""'
        f = {'C': f'=IF({e},"",{pv(H("syear"))})', 'D': f'=IF({e},"",IFERROR(YEAR({H("sign")}),""))', 'E': f'=IF({e},"",{n}&"")',
             'F': f'=IF({e},"",{H("nature")}&"")', 'G': f'=IF({e},"",{H("mgr")}&"")', 'H': f'=IF($I{r}<>"","●","")',
             'I': f'=IF({e},"",{H("status")}&"")', 'J': f'=IF({e},"",IF(N({H("final")})>0,N({H("final")}),N({H("amt")})))',
             'K': f'=IF({e},"",SUM($N{r}:$W{r}))', 'L': f'=IF({e},"",J{r}-K{r})', 'M': f'=IF({e},"",IFERROR(L{r}/J{r},""))'}
        for j, cat in enumerate(cats):
            f[CL(14 + j)] = (f'=IF({e},"",SUMIFS({cb("计入成本含税金额")},{cb("项目名称")},$E{r},{cb("成本分类")},{_q(cat)},'
                             f'{upto(cb("发生日期"), "截止日")}))')
        fm = {'C': INT, 'D': INT, 'M': PCT2}
        for c, v in f.items():
            plain(ws, r, c, v, fm.get(c, MONEY if c in 'JKLNOPQRSTUVW' else None))
    widths(ws, {'A': 2, 'B': 2, 'C': 8, 'D': 6, 'E': 16, 'F': 6, 'G': 12, 'H': 6, 'I': 8, 'J': 15, 'K': 15, 'L': 15, 'M': 8,
                **{CL(14 + j): 14 for j in range(10)}})
    ws.freeze_panes = 'F23'
    ws.auto_filter.ref = f'C22:W{D2}'
    landscape(ws)


def build_yf(wb, r_):
    ws = wb.create_sheet(YF)
    heads_ = ['序号', '供应商名称', '用途', '期初余额', '本期金额', '本年累计\n应付款', '期初付款', '本期安排付款', '本年累计\n付款金额', '未付金额',
              '项目', '备注', '费用类型', '累计进项发票', '付款前提', '未取票金额']
    last_row = D0 + N_AP - 1
    _list_sheet(ws, '应付账款　|　自动生成：业务发生形成应付（购销业务明细），付款只冲减应付（资金流水「冲应付」），不重复计成本；'
                    '列【基础资料】往来单位的供应商和其他（客户、员工不列）', heads_,
                [6, 26, 12, 14, 14, 14, 14, 14, 14, 14, 14, 14, 11, 14, 10, 14], 'C4', list('DEFGHIJ'), last_row)
    plain(ws, 2, 'C', '合计').font = F_TOTAL
    cg, cp_, cap, cdt = cb('供应商/人员'), cb('项目名称'), cb('形成应付'), cb('发生日期')
    for r in range(D0, last_row + 1):
        src = r_.cell(JC, DWc['ln'], DW0 + (r - D0), absolute=False)
        e = f'{src}&""=""'
        B = f'$B{r}'
        mt = f'MATCH({esc(B)},{cg},0)'
        f = {'A': f'=IF({e},"",ROW()-{D0 - 1})', 'B': f'=IF({e},"",{src}&"")',
             'C': f'=IF({e},"",IFERROR(INDEX({cb("成本分类")},{mt})&"",""))',
             'D': (f'=IF({e},"",SUMIFS({r_.qc("amt")},{r_.qc("type")},"应付账款",{r_.qc("obj")},{B},{upto(r_.qc("cut_u"), "起始日")})'
                   f'+SUMIFS({cap},{cg},{B},{before(cdt, "起始日")}))'),
             'E': f'=IF({e},"",SUMIFS({cap},{cg},{B},{per(cdt, "起始日", "截止日")}))', 'F': f'=IF({e},"",D{r}+E{r})',
             'G': f'=IF({e},"",SUMIFS({r_.zj("out")},{r_.zj("unit")},{B},{r_.zj("link")},"冲应付",{before(r_.zj("date_u"), "起始日")}))',
             'H': (f'=IF({e},"",SUMIFS({r_.zj("out")},{r_.zj("unit")},{B},{r_.zj("link")},"冲应付",'
                   f'{per(r_.zj("date_u"), "起始日", "截止日")}))'),
             'I': f'=IF({e},"",G{r}+H{r})', 'J': f'=IF({e},"",F{r}-I{r})',
             'K': f'=IF({e},"",IFERROR(INDEX({cp_},{mt})&"",""))', 'M': f'=IF({e},"",IFERROR(INDEX({cb("费用三级")},{mt})&"",""))',
             'N': f'=IF({e},"",SUMIFS({r_.jx("total")},{r_.jx("party")},{B},{upto(r_.jx("date_u"), "截止日")}))',
             'P': f'=IF({e},"",F{r}-N{r})'}
        for c, v in f.items():
            plain(ws, r, c, v, INT if c == 'A' else (MONEY if c in 'DEFGHIJNP' else None))
        plain(ws, r, 'L', None)
        plain(ws, r, 'O', None)
    r = last_row + 2
    for t in ('取数规则：本期金额＝【成本费用归集】「形成应付」（购销业务发生即挂账）；本期安排付款＝【资金流水】中「应收应付关联＝冲应付」的支出'
              '（付给购销有应付的供应商自动带冲应付；付开账时欠的期初应付，要在资金流水把应收应付关联选「冲应付」）。',
              '迁移说明：原系统 2026 年 1-7 月的付款只有整月合计、无供应商明细，因此期初余额已直接采用原表的「未付金额」（截至 2026-07-31）。'
              '从 8 月起按供应商逐笔录入付款即可自动准确。'):
        c = ws.cell(r, 2, t)
        c.font, c.alignment = F_NOTE, A_WRAP
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=16)
        ws.row_dimensions[r].height = 30
        r += 1


def build_bm(wb, r_):
    ws = wb.create_sheet(BM)
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '部门费用　|　自动生成 · 按部门 / 成本分类 / 报表明细（原费用二级）三种汇总（明细在【成本费用归集】）', 'I')
    ws['A3'] = '="查询期间："&TEXT(起始日,"yyyy-mm-dd")&" 至 "&TEXT(截止日,"yyyy-mm-dd")&"    项目范围："&项目筛选'
    ws['A3'].font = F_SECTION
    cc, cd, cdt, cp_, cn = cb('计入成本含税金额'), cb('部门'), cb('发生日期'), cb('项目名称'), cb('计入成本不含税金额')
    pp = f'{per(cdt, "起始日", "截止日")},{cp_},项目条件'
    section(ws, 5, '一、按部门汇总（购销业务明细没有部门，算在「未填部门」）', 'A')
    heads(ws, 6, 'A', ['序号', '部门', '项目成本', '管理费用', '销售费用', '财务费用', '其他', '合计', '占比'])
    cats = {'D': '管理费用', 'E': '销售费用', 'F': '财务费用', 'G': '非成本(往来/资金)'}
    D1, D2, DU, DT = 7, 18, 19, 20
    for r in range(D1, D2 + 1):
        src = r_.cell(JC, LISTc['部门'], LS0 + (r - D1), absolute=False)
        e = f'{src}&""=""'
        B = f'$B{r}'
        plain(ws, r, 'A', f'=IF({e},"",ROW()-{D1 - 1})', INT)
        plain(ws, r, 'B', f'=IF({e},"",{src}&"")')
        for c, cat in cats.items():
            num_cell(ws, r, c, f'=IF({e},"",SUMIFS({cc},{cd},{B},{cb("成本分类")},{_q(cat)},{pp}))')
        num_cell(ws, r, 'H', f'=IF({e},"",SUMIFS({cc},{cd},{B},{pp}))')
        num_cell(ws, r, 'C', f'=IF({e},"",H{r}-D{r}-E{r}-F{r}-G{r})')
        num_cell(ws, r, 'I', f'=IF({e},"",IFERROR(H{r}/$H${DT},""))', PCT2)
    plain(ws, DU, 'B', '（未填部门）')
    for c, cat in cats.items():
        num_cell(ws, DU, c, f'=SUMIFS({cc},{cb("成本分类")},{_q(cat)},{pp})-SUM({c}{D1}:{c}{D2})')
    num_cell(ws, DU, 'H', f'=SUMIFS({cc},{pp})-SUM(H{D1}:H{D2})')
    num_cell(ws, DU, 'C', f'=H{DU}-D{DU}-E{DU}-F{DU}-G{DU}')
    num_cell(ws, DU, 'I', f'=IFERROR(H{DU}/$H${DT},"")', PCT2)
    plain(ws, DT, 'B', '合计').font = F_TOTAL
    for c in 'CDEFGH':
        tot_cell(ws, DT, c, f'=SUM({c}{D1}:{c}{DU})')
    tot_cell(ws, DT, 'I', f'=IFERROR(H{DT}/$H${DT},"")', PCT2)
    section(ws, 23, '二、按成本分类汇总（十大成本项 + 期间费用）', 'A')
    heads(ws, 24, 'A', ['序号', '成本分类', '期间含税金额', '期间不含税金额', '累计至截止日含税', '占比'])
    cats2 = ['人工费', '材料费', '机械使用费', '其他直接费', '间接费用', '固定资产折旧费', '低值易耗品摊销', '税金及附加', '上级管理成本', '财务费用',
             '管理费用', '销售费用']
    S1 = 25
    ST = S1 + len(cats2)
    for i, cat in enumerate(cats2):
        r = S1 + i
        plain(ws, r, 'A', i + 1, INT)
        plain(ws, r, 'B', cat)
        num_cell(ws, r, 'C', f'=SUMIFS({cc},{cb("成本分类")},{_q(cat)},{pp})')
        num_cell(ws, r, 'D', f'=SUMIFS({cn},{cb("成本分类")},{_q(cat)},{pp})')
        num_cell(ws, r, 'E', f'=SUMIFS({cc},{cb("成本分类")},{_q(cat)},{upto(cdt, "截止日")},{cp_},项目条件)')
        num_cell(ws, r, 'F', f'=IFERROR(C{r}/$C${ST},"")', PCT2)
    plain(ws, ST, 'B', '合计').font = F_TOTAL
    for c in 'CDE':
        tot_cell(ws, ST, c, f'=SUM({c}{S1}:{c}{ST - 1})')
    T0 = ST + 3
    section(ws, T0, '三、按报表明细（原费用二级）汇总（管理/销售/财务费用明细）', 'A')
    heads(ws, T0 + 1, 'A', ['序号', '报表明细（原费用二级）', '期间金额', '累计至截止日', '占比'])
    T1 = T0 + 2
    TT = T1 + len(MGMT_LINES)
    for i, t in enumerate(MGMT_LINES):
        r = T1 + i
        plain(ws, r, 'A', i + 1, INT)
        plain(ws, r, 'B', MGMT_LABELS.get(t, t))
        num_cell(ws, r, 'C', f'=SUMIFS({cc},{cb("报表明细（原费用二级）")},{_q(t)},{pp})')
        num_cell(ws, r, 'D', f'=SUMIFS({cc},{cb("报表明细（原费用二级）")},{_q(t)},{upto(cdt, "截止日")},{cp_},项目条件)')
        num_cell(ws, r, 'E', f'=IFERROR(C{r}/$C${TT},"")', PCT2)
    plain(ws, TT, 'B', '合计').font = F_TOTAL
    for c in 'CD':
        tot_cell(ws, TT, c, f'=SUM({c}{T1}:{c}{TT - 1})')
    widths(ws, {'A': 6, 'B': 22, 'C': 16, 'D': 16, 'E': 16, 'F': 14, 'G': 14, 'H': 16, 'I': 9})
    landscape(ws, portrait=True)


def build_report(wb, ext=True):
    NAMES.clear()
    r_ = R(ext)
    mid48.build_home(wb, r_)
    mid48.build_sr(wb, r_)
    mid48.build_cb(wb, r_)
    mid48.build_kc(wb, r_)
    build_yl(wb, r_)
    build_zh(wb, r_)
    build_xl(wb, r_)
    build_ys(wb, r_)
    build_yf(wb, r_)
    build_gk(wb, r_)
    build_xc(wb, r_)
    build_jy(wb, r_)
    build_lr(wb, r_)
    build_sf(wb, r_)
    build_bm(wb, r_)
    mid48.build_list(wb, r_)
    assert [ws.title for ws in wb.worksheets if ws.title in REPORT_SHEETS] == REPORT_SHEETS
    existing = set(wb.defined_names.keys()) if hasattr(wb.defined_names, 'keys') else set()
    for k, v in NAMES.items():
        assert k not in existing, f'报表本的名称跟录入本重复：{k}'
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb
