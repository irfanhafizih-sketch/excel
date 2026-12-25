"""使用说明 of the five books."""
import copy
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill
from openpyxl.utils import get_column_letter as CL

LIMITS = {}
FLOW = [('h', '一、五本表怎么分工'),
        ('t', [['文件', '用途', '要不要录'],
               ['01_业务录入表', '四张水果单＋四张筐子物料单＋基础资料', '每天录'],
               ['02_业务查询表', '库存、吨位、筐子往来、押金、物料等全部汇总', '不录，只查（日期格和表头蓝格可以改）'],
               ['03_财务账套与报表模板', '凭证、往来、收支汇总、对账单、三张报表', '不录，只查（日期、单位格可以改）'],
               ['04_综合查询对账单模板', '给客户、供应商的对账单', '不录，只选单位和日期'],
               ['05_财务录入表', '资金日记账、费用登记、原料计价、期初、科目表等', '财务录']]),
        ('h', '二、更新顺序（重要）'),
        ('p', '① 在《01》《05》录完，保存后关掉。'),
        ('p', '② 打开《02》，提示更新链接时点「更新」，看完按保存、关掉。《03》《04》取的是《02》保存后的数，所以《02》一定要保存。'),
        ('p', '③ 再打开《03》或《04》，点「更新」。只看业务库存，做到第 ② 步就够。'),
        ('p', '五本要放在同一个文件夹，文件名不要改。整个文件夹搬走、换电脑都可以。万一改了名：在打不开链接的那本里点「数据→编辑链接→更改源」，重新指一次。')]

T01 = FLOW + [
    ('h', '三、日常录入'),
    ('p', '原料进冷库 → 原料入库明细；一张磅单有几个等级就填几行，单号相同即可。'),
    ('p', '原料出冷库 → 原料出库明细；进车间选「出库加工」，客户原筐拉走选「原筐出库」，公司在原料阶段买货选「公司购买」并填 U～X 列。'),
    ('p', '成品发货 → 成品出库明细；一行两段账：左边采购（填了采购单价＝公司买下了，应付给货主），右边销售（填销售单价，应收）。只给客户代加工出库的，两边单价都留空。同一批货不要在原料出库和成品出库两头都填采购单价。'),
    ('p', '寄存的礼品果 → 其他代存明细；用「出入方向」区分进出，不并进冷库库存。'),
    ('p', '公司筐的采购、发出、退回、卖断 → 周转筐出入库明细；包装物料 → 包装物料出入库明细；客户自己的筐 → 客户自备加工筐明细；次果筐、托盘 → 次果筐+原料筐+托盘明细。'),
    ('p', '退回数量、退押金照常填正数。筐子类型要选带「公司…」或「自备…」前缀的，没写前缀按公司筐算。'),
    ('h', '四、插行、删行、往下扩'),
    ('p', '可以在中间插入一行：在行号上右键插入，再把相邻一行整行复制过来，改成新内容（这样公式、下拉、隐藏的辅助列都带齐）。'),
    ('p', '删除：选中整行，右键删除。序号、剩余库存自动重排，不会报错。'),
    ('p', '空白行快用完时：选中最后一行空白行（灰色行的上一行），复制，在灰色行上右键「插入复制的单元格」。要多加就先选多行再复制。灰色行永远留着。'),
    ('p', '★ 插行、删行前先关掉《02》。两本同时开着插行，《02》会漏掉新插的那行（《02》主页会标红提示「漏行」）。'),
    ('h', '五、预留行数和上限'),
    ('cap', None),
    ('p', '「《02》上限」是《02》能取到的行数。快到上限时《01》主页会标红；扩容方法见《02》的使用说明第四段，扩完把《01》主页的上限数字改成一样。'),
    ('h', '六、新增客户、品种、等级、物料'),
    ('p', '在【基础资料】对应列最后一个下面接着写，中间不要空格子。然后正常录单，《02》《03》《04》会自动多出来，不用再去别处补。'),
    ('h', '七、口径'),
    ('p', '货权属性＝客户仓储加工：不进公司存货，只收仓储费、周转费、装卸费。货权属性＝公司自购自销：进公司存货。'),
    ('p', '原料结余＝原料入库−原料出库。成品出库不冲减原料库存，单独看吨位。'),
    ('p', '销售金额＝数量×销售单价，采购金额＝数量×采购单价，都只算货款；运费另填。最右边「应收合计」「应付合计」才是真正要收、要付的钱。'),
    ('p', '物料计价数量＝入库＋出库−退回，合计金额＝计价数量×单价。'),
]


T05 = FLOW + [
    ('h', '三、日常录入'),
    ('p', '收钱、付钱 → 资金日记账。工资、水电等先欠着的 → 成本费用登记表，付的时候再记资金日记账并在 N 列填「是」。'),
    ('p', '抹零、优惠、记账前就欠的款 → 对账补充行。仓储、周转打冷、装卸费的单价 → 原料入库计价。'),
    ('p', '计提税费、盘盈盘亏等 → 手工凭证。每月结转损益、年末结转本年利润都由《03》自动做，不用录。'),
    ('p', '往来单位要跟《01》的客户、供应商写法一样，差一个字就会变成两家。'),
    ('h', '四、插行、删行、往下扩'),
    ('p', '可以在中间插入一行：在行号上右键插入，再把相邻一行整行复制过来，改成新内容（公式、下拉都带齐）。'),
    ('p', '删除：选中整行，右键删除。序号、账户余额自动重排，不会报错。'),
    ('p', '空白行快用完时：选中最后一行空白行（灰色行的上一行），复制，在灰色行上右键「插入复制的单元格」。要多加就先选多行再复制。灰色行永远留着。'),
    ('p', '★ 插行、删行前先关掉《03》。两本同时开着插行，《03》会漏掉新插的那行（《03》主页会标红提示「漏行」）。'),
    ('h', '五、预留行数和上限'),
    ('cap', None),
    ('p', '「《03》上限」是《03》能取到的行数。快到上限时本册主页会标红；扩容方法见《03》的使用说明，扩完把本册主页的上限数字改成一样。'),
    ('h', '六、新增科目、账户、单位、费用项目'),
    ('p', '在【科目表】对应列最后一个下面接着写。新增会计科目要把 A～G 列填全（报表项目必填）；新增费用项目在 U 列选它记哪个科目，不选＝管理费用；新增资金账户在 T 列选它属于哪个资金科目。'),
    ('h', '七、跨年'),
    ('p', '不用每年重新建表，日期接着往下录就行。《03》每个月自动结转损益，到【库存单价与设置】里写的「年度截止月份」自动把本年利润转到未分配利润。'),
]


def help_sheet(wb, key, st, index=1, caps=None, lines=None):
    ws = wb.create_sheet('使用说明', index)
    ws.sheet_view.showGridLines = False
    for i, w in enumerate([3, 28, 46, 34, 16, 16], 1):
        ws.column_dimensions[CL(i)].width = w
    ws['B1'] = {'01': '使 用 说 明（01 业务录入表）', '02': '使 用 说 明（02 业务查询表）', '05': '使 用 说 明（05 财务录入表）', '03': '使 用 说 明（03 财务账套与报表）'}[key]
    for c in range(1, 7):
        ws.cell(1, c)._style = copy.copy(st['title'])
    ws.merge_cells('B1:F1'); ws.row_dimensions[1].height = 32
    base = ws['B1'].font.name
    thin = Side(style='thin', color='FFBFBFBF')
    r = 3
    lines = lines or {'01': T01}[key]
    for kind, v in lines:
        if kind == 'h':
            ws.cell(r, 2, v)
            for c in range(2, 7):
                ws.cell(r, c)._style = copy.copy(st['sec'])
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
            ws.row_dimensions[r].height = 22
            r += 1
        elif kind == 'p':
            c = ws.cell(r, 2, v)
            c.font = Font(name=base, size=10.5)
            c.alignment = Alignment(wrap_text=True, vertical='center')
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
            n = sum(2 if ord(x) > 255 else 1 for x in v)
            ws.row_dimensions[r].height = 18 * (1 + n // 128)
            r += 1
        else:
            rows = v if kind == 't' else (caps or cap01(wb))
            for i, row in enumerate(rows):
                hi = 1
                for j, x in enumerate(row):
                    c = ws.cell(r, 2 + j, x)
                    c.font = Font(name=base, size=10.5, bold=i == 0)
                    c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                    c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center' if (i == 0 or isinstance(x, (int, float)) or str(x).startswith('=')) else 'left')
                    if i == 0:
                        c.fill = PatternFill('solid', fgColor='FFDCE6F1')
                    if isinstance(x, (int, float)) or str(x).startswith('='):
                        c.number_format = '#,##0'
                    w = ws.column_dimensions[CL(2 + j)].width
                    n = sum(2 if ord(k) > 255 else 1 for k in str(x)) if not str(x).startswith('=') else 1
                    hi = max(hi, 1 + int(n // (w * 0.95)))
                ws.row_dimensions[r].height = 18 * hi
                r += 1
        if kind in ('t', 'cap'):
            r += 1
    ws.sheet_properties.tabColor = 'FF7F7F7F'
    return ws


def cap01(wb):
    rows = [['录入表', '扩展方法', '《02》里对应的取数表', '已铺行数', '《02》上限']]
    for i in range(8):
        rows.append([f'=主页!$B${6 + i}', '复制空白行，插入到灰色行上方', '取_…（隐藏，扩容见《02》说明）', f'=主页!$F${6 + i}', f'=主页!$H${6 + i}'])
    return rows
