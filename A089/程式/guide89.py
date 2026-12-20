"""使用说明 of both books (第四版): how to use them, the reserved rows of each 录入 sheet and how far the report book reads, how to
add rows, and what is still to be confirmed (migrate89 adds the lines about her data: CONFIRM_EXTRA)."""
from openpyxl.styles import Font, Alignment
from common import *
from layout89 import *

CONFIRM_EXTRA = []        # migrate89: lines about her data

LIGHT_NAMES = {ZJ: '资金录入', GJ: '采购录入', XS: '销售录入', HB: '直营红包费用', GZ: '后勤工资费用', TZ: '往来调整'}

CONFIRM = [
    '实发高开＝高开返点 扣 3.5点、16.5点和业务员承担的快递费（【商业登记】的标题写“业务员承担的高开扣点、快递”）。需求原文写的是“＋”，'
    '要是应该加上去，在【基础资料】①“实发高开”那一格选“加”。',
    '3.5点、16.5点和快递分担只算【基础资料】①设置的出库商业（现在是沧县医药药材）、人员类型是业务员、高开返点填“发”的；'
    '底价结算（高开返点“不发”：崔志、刘强、周鑫、魏建永、唐学星、赵明磊、于海明）不算。发票情况空着的按不开票（3.5点）算。',
    '退货（数量是负数）的 3.5点、16.5点按负数冲回；单价低于底价的行不算 3.5、16.5 点。',
    '应收、应付按核销状态：标“已付清”的算收（付）清了，“部分清”、空着都算没清（整行的金额）。',
    '厂家直发（芜湖司辰昱霄）：客户欠的按售价（金额）算应收；欠厂家的按进货价×数量算应付（报表本【应付汇总】②），跟这一行的核销状态一起清。',
    '底价结算的业务员（高开返点“不发”）的单子，应收按底价结算金额算（他交底价，高开留在他手上，报表里算返点成本）。',
    '收支类别“收业务员高开税金款”“收业务员快递款”改成“收费用”：利润表项目空着＝算其他收入；要冲减配送成本，在【基础资料】③ I 列选配送成本。',
    '杯子：按销售录入里“玻璃杯”那几行的成本算（商品登记“赠品计入”填了复方营养混悬剂），不按每桶几个推算。',
    '客户不在【客户登记】、业务员不在【人员登记】的销售照算（橙色提示）：客户按录入的名字列；业务员不在的不算底价和高开。',
]


def _put(ws, r, text, font=None, height=None, merge='A:F'):
    a, b = merge.split(':')
    ws.merge_cells(f'{a}{r}:{b}{r}')
    c = ws[f'{a}{r}']
    c.value = text
    c.font = font or Font(name=FONT, size=10)
    c.alignment = Alignment(wrap_text=True, vertical='top')
    n = sum(2 if ord(ch) > 255 else 1 for ch in str(text))
    ws.row_dimensions[r].height = height or max(18, 15 * (-(-n // 150)) + 4)
    return r + 1


def _sec(ws, r, text):
    c = ws[f'A{r}']
    c.value = text
    c.font = F_SECTION
    ws.row_dimensions[r].height = 22
    return r + 1


def _table(ws, r, header, rows_):
    for i, h in enumerate(header):
        head(ws, r, i + 1, h)
    ws.row_dimensions[r].height = 30
    r += 1
    for row in rows_:
        for i, v in enumerate(row):
            c = ws.cell(r, i + 1, v)
            c.font, c.border = Font(name=FONT, size=10), BORDER
            c.alignment = Alignment(wrap_text=True, vertical='top')
        n = max(sum(2 if ord(ch) > 255 else 1 for ch in str(v)) for v in row)
        ws.row_dimensions[r].height = max(18, 15 * (-(-n // 60)) + 4)
        r += 1
    return r


def light_table_rows(phys=None):
    """(sheet, about how many rows a month, reserved rows, rows the report book reads)"""
    out = []
    for sh in LIGHT:
        res = RESERVE[sh]
        line = f'约 {MONTHLY[sh]} 行（{BASIS[sh]}）'
        built = f'现在有公式的行到第 {phys[sh]} 行' if phys else ''
        out.append((LIGHT_NAMES[sh], line, f'{res} 行（约两个月）' + (f'；{built}' if built else ''), f'{CAP[sh]} 行'))
    return out


def entry_guide(ws, phys=None):
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 20, 'B': 40, 'C': 30, 'D': 16, 'E': 16, 'F': 16})
    title(ws, f'{CO} 录入本 · 使用说明', 'F')
    r = 3
    r = _sec(ws, r, '一、两本怎么用')
    r = _put(ws, r, f'录入本（{ENTRY_FILE}）记每天的帐；报表本（{REPORT_FILE}）放在同一个文件夹，打开时更新链接就有数。两个文件名不要改。'
                    '先保存录入本，再打开报表本。黄格要填，淡绿格是自动带的默认（可以直接改），灰格是算出来的。')
    r = _put(ws, r, '每天记：销售录入（一个商品一行）、采购录入、资金录入（所有账户的钱一笔一行）。每月记：直营红包费用、商业费用（商业的费用单）、'
                    '后勤工资费用。不经过账户的调整记往来调整。价格变了记价格调整。')
    r += 1
    r = _sec(ws, r, '二、这次改了什么（2026-12-20）')
    for t in ['收支类别类型：新加“收费用”；“发高开提成”改叫“高开返点”。',
              '采购录入删了发票号码；销售录入删了发票号码、逾期天数，加了 3.5点（不开票）、16.5点（开票）两栏。',
              '销售录入：业务员/代理/直营填直营、代理（不是业务员）的，底价、底价结算空着；只有业务员才有底价。',
              '3.5点、16.5点＝（单价－底价）×数量×【商业登记】的比例：发票情况“是”算在 16.5点，“否”（或空着）算在 3.5点。'
              '只算出库商业是沧县医药药材（【基础资料】①可以改）、人员类型是业务员、高开返点“发”的。',
              '销售看板：总销售额（本年）、本月销售额、今日销售额，都按供货价（金额）算，和底价无关。',
              '【人员登记】F 列“高开返点”：底价结算的人填“不发”（报表本【业务员高开】不显示他们的高开返点）。',
              '【商品登记】M 列“大类”（产品利润分析合在一起看，例如 31 个丸剂＝道材丸剂）、N 列“赠品计入”（玻璃杯填复方营养混悬剂）。',
              '【客户登记】结算方式表 P 列“回款走快递代收”；【期初余额】E 列“核销状态”。',
              '每张录入表只在用到的行和后面约两个月的空行有公式（打开、录入快）；可以插行、删行、复制整行往下贴（见下面四、五）。']:
        r = _put(ws, r, '· ' + t)
    r += 1
    r = _sec(ws, r, '三、核销状态（应收、应付按这个算）')
    r = _put(ws, r, '销售录入、采购录入每一行的核销状态：收（付）清了选“已付清”；“部分清”、空着都算没清（报表本应收汇总、应付汇总列整行的金额）。'
                    '钱进来、付出去记在资金录入（对象可空）；报表本【资产负债表】下面对“货款核对”：资金录入的收货款、付货款跟标了已付清的单子比，'
                    '差额是待查。')
    r += 1
    r = _sec(ws, r, '四、各录入表预留的行数、报表本取数上限')
    r = _table(ws, r, ['录入表', '每月大约', '录入本预留（有公式的空行）', '报表本最多读'], light_table_rows(phys))
    r = _put(ws, r, '其他表（基础资料、商业登记、客户登记 3000 行、人员登记 100 行、商品登记 200 行、价格调整 500 行、期初余额 200 行、'
                    '商业费用 300 行、实时自动库存每块 98 行）是固定的行数，满了要跟我说。报表本按开账月起 60 个月算（5 年）。')
    r += 1
    r = _sec(ws, r, '五、怎么加行、插行、删行')
    for t in ['加行：选中最后一行（带公式的空行）整行复制，往下贴几行就加几行（公式、格式、下拉、隐藏的辅助列都带过去）。最后留一行空白，下次复制它。',
              '漏录要补插：在要插的地方选一整行，插入复制的单元格（或者先插空行，再把一行带公式的空行整行复制贴进去）。第一行资料上面也可以插。',
              '删行：整行删掉就行，下面的余额、报表自动接上。',
              '不要只复制几个格子或者拖动单元格（隐藏的辅助列会对不上）。不要在表头和资料中间留整行空白再往下记（报表照样读，但看不清楚）。',
              '录入本预留的空行用完以前复制几行加上去就行；报表本读到上面“最多读”的行数，快满了按报表本【使用说明】加长。']:
        r = _put(ws, r, '· ' + t)
    r += 1
    r = _sec(ws, r, '六、要确认的')
    for t in CONFIRM + CONFIRM_EXTRA:
        r = _put(ws, r, '· ' + t)
    ws.freeze_panes = 'A3'


def report_guide(ws, sheets):
    """sheets: [(name, what it shows)] of the visible report sheets"""
    ws.sheet_properties.tabColor = TAB_NAVY
    widths(ws, {'A': 20, 'B': 40, 'C': 30, 'D': 16, 'E': 16, 'F': 16})
    title(ws, f'{CO} 报表本 · 使用说明', 'F')
    r = 3
    r = _sec(ws, r, '一、怎么看')
    r = _put(ws, r, f'报表本读同一个文件夹的 {ENTRY_FILE}（文件名不要改）。打开时选“更新链接”就是最新的数；不更新也有上次保存的数。'
                    '首页选年份、月份（空着＝最后一笔记录那个月）；利润分析表、资产负债表、产品利润分析、客户利润分析表、业务员高开跟着首页的月份。'
                    '应收汇总、应付汇总、客户销售、供应商进货自己选年份（空着＝首页的年份），一年 12 个月一起看。')
    r += 1
    r = _sec(ws, r, '二、报表目录')
    r = _table(ws, r, ['报表', '看什么', '', '', '', ''], [(n, t, '', '', '', '') for n, t in sheets])
    r += 1
    r = _sec(ws, r, '三、报表本最多读录入本的多少行、怎么加长')
    r = _table(ws, r, ['录入表', '每月大约', '录入本预留', '报表本最多读'], light_table_rows())
    for t in ['报表本隐藏的“镜像”表一行对录入本一行（按位置读：录入本插行、删行都对得上）；每张镜像最下面有一行“▲ 到这里为止”。'
              '首页的录入检查：用到九成以上提示“快满了”，读不到的提示“超出取数上限”。',
              '加长：取消隐藏那张镜像表，选中“▲ 到这里为止”上面那一整行（带公式的），复制，再选“▲”那一行插入复制的单元格，要加几行就插几行；'
              '名称会跟着变长。改完再隐藏。',
              '只算有内容的行：空行的公式只判断一下就跳过，所以预留的行多也不会卡。']:
        r = _put(ws, r, '· ' + t)
    r += 1
    r = _sec(ws, r, '四、注意')
    for t in ['应收汇总、应付汇总只列没清的（核销状态不是“已付清”的单子），按单子的月份放在 1～12 月；“以前”＝期初余额里没清的和以前年度的。',
              '利润表、产品利润分析、客户利润分析表的毛利是同一个口径：销售－成本－高开返点（实发）－公司配送费－红包－杯子；'
              '分不到单品、客户的费用（资金录入里的配送类、返点类费用等）在两张表最下面同一行，合计一样。'
              '产品利润分析③按事业部：每一笔销售按业务员在【人员登记】的事业部（业务员没登记或没填事业部的另一行），合计也一样。',
              '成本按每个商品每月一次加权平均（所有商业一起）；厂家直发按进货价。']:
        r = _put(ws, r, '· ' + t)
    r += 1
    r = _sec(ws, r, '五、要确认的')
    for t in CONFIRM + CONFIRM_EXTRA:
        r = _put(ws, r, '· ' + t)
    ws.freeze_panes = 'A3'
