"""Report book: 首页, hidden 列表, and the three middle sheets that copy the entry rows (收入确认, 成本费用归集, 库存收发) —
same layout as her 2026-08 book, the reports add these up."""
from rbase48 import *

SR_COLS = ['序号', '确认日期', '项目名称', '收入类别', '确认方式', '本期含税收入', '税率', '本期不含税收入', '本期销项税额', '确认依据',
           '履约进度', '累计确认含税收入', '数据来源', '备注']
CB_COLS = ['序号', '发生日期', '项目名称', '成本分类', '报表明细（原费用二级）', '费用三级', '供应商/人员', '摘要', '数量', '含税单价',
           '业务含税金额', '税率', '计入成本含税金额', '计入成本不含税金额', '进项税额', '形成应付', '是否计入成本', '部门', '数据来源',
           '关联单据', '备注']
KC_COLS = ['序号', '日期', '项目名称', '货品/服务名称', '规格型号', '单位', '库存业务类型', '入库数量', '出库数量', '结存数量', '入库金额',
           '出库金额', '结存金额', '往来单位', '来源单据', '备注']
SRc = {h: CL(i + 1) for i, h in enumerate(SR_COLS)}
CBc = {h: CL(i + 1) for i, h in enumerate(CB_COLS)}
KCc = {h: CL(i + 1) for i, h in enumerate(KC_COLS)}
SR1 = D0 + N_CZ + N_GX - 1           # 产值确认 rows, then 购销 rows
CB1 = D0 + N_GX + N_ZJ - 1           # 购销 rows, then 资金流水 rows
KC1 = D0 + N_GX - 1
LB_P0, LB_P1 = 3, 3 + (HP1 - HP0)    # 列表!A3.. project list


def loc(sheet, col_, r0, r1):
    return f"'{sheet}'!${col_}${r0}:${col_}${r1}"


def sr(h):
    return nm('sr_' + {'确认日期': 'date', '项目名称': 'proj', '本期含税收入': 'amt'}[h], loc(SR, SRc[h], D0, SR1))


def cb(h):
    key = {'发生日期': 'date', '项目名称': 'proj', '成本分类': 'cat', '报表明细（原费用二级）': 'rep', '费用三级': 'l3', '供应商/人员': 'unit',
           '计入成本含税金额': 'cost', '计入成本不含税金额': 'net', '形成应付': 'ap', '部门': 'dept'}[h]
    return nm('cb_' + key, loc(CB, CBc[h], D0, CB1))


def _mirror_sheet(ws, cols, title_text, note_text, widths_, freeze, last_row):
    ws.sheet_properties.tabColor = TAB_GRAY
    last = CL(len(cols))
    title(ws, title_text, last)
    note(ws, note_text, last, height=34)
    for i, h in enumerate(cols):
        head(ws, 3, i + 1, h)
    ws.row_dimensions[3].height = 32
    for i, w in enumerate(widths_):
        ws.column_dimensions[CL(i + 1)].width = w
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f'A3:{last}{last_row}'
    landscape(ws)


def build_home(wb, r_):
    ws = wb.create_sheet(HOME)
    ws.sheet_properties.tabColor = TAB_NAVY
    co = r_.setting('name')
    title(ws, '建筑工程 · 财务与项目一体化管理系统（报表本）', 'L')
    ws['A1'] = f'=IF({co}&""="","建筑工程",{co}&"")&" · 财务与项目一体化管理系统（报表本：全部自动算，改首页的查询条件就刷新）"'
    c = ws['A2']
    c.value = '版本：2026-10 两本版　|　数据来源：同一个资料夹的【A048-1_录入本.xlsx】（打开时选「更新链接」）；这一本不用手填，只改下面黄色的查询条件'
    c.font = F_NOTE
    ws.merge_cells('A2:L2')
    section(ws, 3, '▍查询条件（改这里，报表自动刷新）', 'A')
    section(ws, 3, '▍使用原则', 'E')
    rows = [('起始日期', 'C4', DATE), ('截止日期', 'C5', DATE), ('查询年份', 'C6', INT), ('项目筛选', 'C7', None)]
    vals = {'C4': '=DATE(2026,1,1)', 'C5': '=DATE(2026,12,31)', 'C6': 2026, 'C7': '全部'}
    for i, (lab, ref, fmt) in enumerate(rows):
        plain(ws, 4 + i, 'B', lab)
        cell = inp(ws, 4 + i, 'C', vals[ref], fmt)
        cell.font = F_TOTAL
    plain(ws, 8, 'B', '上年年份（自动）')
    auto(ws, 8, 'C', '=C6-1', INT)
    import datetime
    ws['C4'] = datetime.datetime(2026, 1, 1)
    ws['C5'] = datetime.datetime(2026, 12, 31)
    nm('起始日', f"'{HOME}'!$C$4")
    nm('截止日', f"'{HOME}'!$C$5")
    nm('查询年', f"'{HOME}'!$C$6")
    nm('项目筛选', f"'{HOME}'!$C$7")
    nm('上年', f"'{HOME}'!$C$8")
    dv_list(ws, '=项目清单', 'C7')
    widths(ws, {'A': 6, 'B': 30, 'C': 16, 'D': 14, 'E': 100})
    rules = [
        '1. 只在【录入本】记账（淡黄格手填、淡绿格是自动带的预设值）；这一本全部自动算，打开时选「更新链接」读录入本的数。两本放在同一个资料夹，录入本的档名不要改。',
        '2. 权责发生制：确认收入 ≠ 开票 ≠ 收款；成本发生 ≠ 付款。产值确认、购销业务发生即计收入成本，收付款只影响资金和往来余额。',
        '3. 含税管理口径：录入表按含税金额录，不含税金额与税额按税率自动拆分；利润表、项目成本按含税口径列示，另附不含税列。',
        '4. 付款不重复计成本：购销业务发生时形成应付并计成本；资金流水付给购销有应付的供应商，自动带「冲应付」、是否计入成本「否」。',
        '5. 直接付清、没有采购单的费用（工资、房租、差旅、税费等）：资金流水按业务性质自动带是否计入成本「是」，计入成本费用归集。',
        '6. 采购入库先进存货不计成本，项目领用/直送现场/销售出库时才计成本——由【购销业务明细】的「交付/去向」决定（按业务类型自动带）。',
        '7. 税费两种口径：项目上的税点成本 → 费用三级选「税点」（税金及附加）；向税局申报缴纳的税金 → 费用三级选税种（应交税费-申报缴纳），二者不会重复计入利润。',
        '8. 改「起始/截止日期」影响项目类报表与账号汇总；改「查询年份」影响经营报表、本年现金流量表、利润表；改「项目筛选」影响项目类报表（「全部」＝公司整体）。',
        '9. 本月账号汇总最下面的「差异」应为 0；不是 0 就看录入本资金流水问题提示的红字。税率参数在录入本【基础资料】①设置。',
    ]
    for i, t in enumerate(rules):
        c = ws.cell(4 + i, 5, t)
        c.font, c.alignment = F_PLAIN, A_WRAP
        ws.row_dimensions[4 + i].height = 30
    section(ws, 14, '▍检查（不是 0 就看录入本问题提示的红字）', 'A')
    checks = [('本月账号汇总的差异（合计）', f"='{ZH}'!D86", MONEY),
              ('资金流水红字行数', f'=SUM({r_.zj("err")})', INT),
              ('购销业务明细红字行数', f'=SUM({r_.gx("err")})', INT),
              ('合同台账红字行数', f'=SUM({r_.ht("err")})', INT),
              ('产值确认红字行数', f'=SUM({r_.cz("err")})', INT),
              ('销项、进项发票红字行数', f'=SUM({r_.xx("err")})+SUM({r_.jx("err")})', INT),
              ('索赔扣款、期初余额红字行数', f'=SUM({r_.sp("err")})+SUM({r_.qc("err")})', INT)]
    for i, (lab, f, fmt) in enumerate(checks):
        plain(ws, 15 + i, 'B', lab)
        auto(ws, 15 + i, 'C', f, fmt)
    cf_bad(ws, 'C15:C21', 'ROUND(N(C15),2)<>0')
    section(ws, 23, '▍全部工作表一览　——　录入本（A048-1）手填，报表本（A048-2）全部自动', 'A')
    heads(ws, 24, 'A', ['序号', '工作表', '哪一本', '维护频率', '说明'])
    sheets = [
        ('使用说明', '录入本', '—', '颜色、预设怎么带、这次改了什么'),
        ('合同台账', '录入本', '项目签约时录一次', '一个项目一行；项目只在这里建；合同额、税率、管理费比例、保修条款只在这里维护'),
        ('资金流水', '录入本', '每天/每周', '全部银行与现金收付；先记钱，后面的分类大多自动带'),
        ('购销业务明细', '录入本', '业务发生时', '采购/分包/销售/入库/领用/直送只录一次，自动生成进销存、成本、应付'),
        ('销项发票明细', '录入本', '每月', '电子税务局导出原样贴，右边填项目名称'),
        ('进项发票明细', '录入本', '每月', '同上；进项税额、未取票金额'),
        ('产值确认', '录入本', '施工项目每月', '权责发生制确认收入的唯一入口（货物销售在购销业务明细）'),
        ('索赔扣款明细', '录入本', '有扣款时', '甲方扣款、罚款（没有就空着）'),
        ('期初余额', '录入本', '开始用时', '资金账户、应收、应付、其他应收、存货期初'),
        ('基础资料', '录入本', '偶尔维护', '全部预设和下拉：账户、往来单位、成本分类、业务性质、费用三级、业务类型、清单'),
        (SR, '报表本', '自动', '权责发生制收入：产值确认＋销售出库'),
        (CB, '报表本', '自动', '权责发生制成本：购销业务＋资金流水直接计入成本的费用；同时算形成应付'),
        (KC, '报表本', '自动', '进销存：入库/领用/直送/退库/盘点'),
        (YL, '报表本', '自动', '每个项目的合同、开票、扣款、收款、管理费、税金'),
        (ZH, '报表本', '自动', '各资金账户的收支（资金口径），最下面核对差异'),
        (XL, '报表本', '自动', '1-12 月资金收支（收付实现制）'),
        (YS, '报表本', '自动', '确认收入与收款分开'),
        (YF, '报表本', '自动', '形成应付、付款、未付、未取票'),
        (GK, '报表本', '自动', '挂靠项目的管理费、付乙方、毛利'),
        (XC, '报表本', '自动', '项目数、产值、成本十大类、单个项目查询'),
        (JY, '报表本', '自动', '73 行科目 1-12 月（经营收支全景）'),
        (LR, '报表本', '自动', '项目收入、成本、税金、费用、净利润（含税管理口径）'),
        (SF, '报表本', '自动', '每个项目的销项、进项、应交税费估算'),
        (BM, '报表本', '自动', '部门、成本分类、费用明细三种汇总'),
    ]
    for i, row in enumerate(sheets):
        r = 25 + i
        plain(ws, r, 'A', i + 1, INT)
        for j, v in enumerate(row):
            c = plain(ws, r, 2 + j, v)
            if j == 3:
                c.alignment = A_WRAP
        if row[1] == '录入本':
            for col_ in 'ABCDE':
                ws[f'{col_}{r}'].fill = FILL_INPUT
    ws.freeze_panes = 'A4'
    landscape(ws, portrait=False)


def build_list(wb, r_):
    ws = wb.create_sheet(LB)
    ws.sheet_state = 'hidden'
    ws['A1'] = '项目下拉（首页项目筛选）'
    ws['A2'] = '全部'
    for i in range(HP1 - HP0 + 1):
        src = r_.cell(JC, JHc['proj'], HP0 + i)
        ws.cell(LB_P0 + i, 1, f'=IF({src}&""="","",{src}&"")')
    ws['B1'] = '项目条件（SUMIFS 用）'
    ws['B2'] = '=IF(项目筛选="全部","<>@@ALL@@",项目筛选)'
    nm('项目条件', f"'{LB}'!$B$2")
    nm('项目清单', f"OFFSET('{LB}'!$A$2,0,0,1+COUNTIF('{LB}'!$A${LB_P0}:$A${LB_P1},\"?*\"),1)")


def build_sr(wb, r_):
    ws = wb.create_sheet(SR)
    _mirror_sheet(ws, SR_COLS, '收入确认（自动生成）　|　权责发生制收入：上半区＝产值确认，下半区＝购销业务明细的销售。开票与收款不在这里确认收入',
                  f'第 {D0}～{D0 + N_CZ - 1} 行对【录入本·产值确认】，第 {D0 + N_CZ}～{SR1} 行对【录入本·购销业务明细】（只列销售的）。不用维护。',
                  [6, 11, 16, 12, 10, 14, 6, 14, 13, 12, 8, 15, 12, 30], 'D4', SR1)
    for i in range(N_CZ):
        r, e = D0 + i, R0 + i
        X = lambda k: r_.cell(CZ, CZc[k], e, absolute=False)
        ok = X('ok')
        f = {'序号': f'=IF({ok}=0,"",ROW()-{D0 - 1})', '确认日期': f'=IF({ok}=0,"",{X("date_u")})',
             '项目名称': f'=IF({ok}=0,"",{X("proj")}&"")', '收入类别': f'=IF({ok}=0,"","工程施工收入")',
             '确认方式': f'=IF({ok}=0,"",{X("rmode")}&"")', '本期含税收入': f'=IF({ok}=0,"",N({X("amt")}))',
             '税率': f'=IF({ok}=0,"",N({X("rate")}))', '本期不含税收入': f'=IF({ok}=0,"",N({X("net")}))',
             '本期销项税额': f'=IF({ok}=0,"",N({X("tax")}))', '确认依据': f'=IF({ok}=0,"","产值确认")',
             '履约进度': f'=IF({ok}=0,"",{X("prog")})', '数据来源': f'=IF({ok}=0,"","产值确认")',
             '备注': f'=IF({ok}=0,"",{X("note")}&"")'}
        _sr_row(ws, r, f)
    for i in range(N_GX):
        r, e = D0 + N_CZ + i, R0 + i
        X = lambda k: r_.cell(GX, GXc[k], e, absolute=False)
        rv = X('rev')
        ok = f'{rv}&""=""'
        f = {'序号': f'=IF({ok},"",ROW()-{D0 - 1})', '确认日期': f'=IF({ok},"",{X("date_u")})',
             '项目名称': f'=IF({ok},"",{X("proj")}&"")', '收入类别': f'=IF({ok},"",{rv}&"")',
             '确认方式': f'=IF({ok},"","交付验收")', '本期含税收入': f'=IF({ok},"",N({X("amt")}))',
             '税率': f'=IF({ok},"",N({X("rate")}))', '本期不含税收入': f'=IF({ok},"",N({X("net")}))',
             '本期销项税额': f'=IF({ok},"",N({X("tax")}))', '确认依据': f'=IF({ok},"","购销业务明细")', '履约进度': '=""',
             '数据来源': f'=IF({ok},"","购销业务明细")', '备注': f'=IF({ok},"",{X("note")}&"")'}
        _sr_row(ws, r, f)


def _sr_row(ws, r, f):
    C = SRc
    f['累计确认含税收入'] = f'=IF({C["项目名称"]}{r}="","",SUMIFS(${C["本期含税收入"]}${D0}:{C["本期含税收入"]}{r},' \
                          f'${C["项目名称"]}${D0}:{C["项目名称"]}{r},{C["项目名称"]}{r}))'
    fm = {'序号': INT, '确认日期': DATE, '本期含税收入': MONEY, '税率': RATE, '本期不含税收入': MONEY, '本期销项税额': MONEY,
          '履约进度': PCT2, '累计确认含税收入': MONEY}
    for h in SR_COLS:
        plain(ws, r, C[h], f[h], fm.get(h))


def build_kc(wb, r_):
    ws = wb.create_sheet(KC)
    _mirror_sheet(ws, KC_COLS, '库存收发 / 进销存（自动生成）　|　由【购销业务明细】自动结转：采购入库＋、项目领用/销售出库－、直送现场不进仓',
                  '出库金额按「加权平均成本」（这个货品到这一行为止的入库金额÷入库数量；还没入库的按这一行的含税单价）；结存含【期初余额】的存货'
                  '（期初截止日期 ≤ 首页起始日期）。仓库已经拿掉。',
                  [6, 11, 15, 16, 10, 6, 13, 9, 9, 9, 12, 12, 12, 18, 10, 22], 'E4', KC1)
    C = KCc
    qq, qa, qt, qi, qcut = r_.qc('qty'), r_.qc('amt'), r_.qc('type'), r_.qc('item'), r_.qc('cut_u')
    for i in range(N_GX):
        r, e = D0 + i, R0 + i
        X = lambda k: r_.cell(GX, GXc[k], e, absolute=False)
        ok = X('ok')
        cl = lambda h: f'{C[h]}{r}'
        top = lambda h: f'${C[h]}${D0}:{C[h]}{r}'
        g = cl('库存业务类型')
        avg = f'IFERROR(SUMIFS({top("入库金额")},{top("货品/服务名称")},{cl("货品/服务名称")})/SUMIFS({top("入库数量")},{top("货品/服务名称")},{cl("货品/服务名称")}),0)'
        q0 = f'SUMIFS({{x}},{qt},"存货",{qi},{cl("货品/服务名称")},{qcut},"<="&起始日)'
        f = {'序号': f'=IF({ok}=0,"",ROW()-{D0 - 1})', '日期': f'=IF({ok}=0,"",{X("date_u")})',
             '项目名称': f'=IF({ok}=0,"",{X("proj")}&"")', '货品/服务名称': f'=IF({ok}=0,"",TRIM({X("goods")}&""))',
             '规格型号': f'=IF({ok}=0,"",{X("spec")}&"")', '单位': f'=IF({ok}=0,"",{X("uom")}&"")',
             '库存业务类型': f'=IF({ok}=0,"",{X("dest")}&"")',
             '入库数量': f'=IF({ok}=0,"",IF(OR({g}="采购入库",{g}="项目退库",{g}="盘盈"),N({X("qty")}),0))',
             '出库数量': f'=IF({ok}=0,"",IF(OR({g}="项目领用",{g}="销售出库",{g}="不合格退回供应商",{g}="盘亏"),N({X("qty")}),0))',
             '结存数量': (f'=IF({cl("货品/服务名称")}="","",{q0.format(x=qq)}+SUMIFS({top("入库数量")},{top("货品/服务名称")},{cl("货品/服务名称")})'
                      f'-SUMIFS({top("出库数量")},{top("货品/服务名称")},{cl("货品/服务名称")}))'),
             '入库金额': f'=IF({ok}=0,"",IF(N({cl("入库数量")})=0,0,N({X("amt")})))',
             '出库金额': f'=IF({ok}=0,"",IF(N({cl("出库数量")})=0,0,ROUND({cl("出库数量")}*IF({avg}>0,{avg},N({X("price")})),2)))',
             '结存金额': (f'=IF({cl("货品/服务名称")}="","",{q0.format(x=qa)}+SUMIFS({top("入库金额")},{top("货品/服务名称")},{cl("货品/服务名称")})'
                      f'-SUMIFS({top("出库金额")},{top("货品/服务名称")},{cl("货品/服务名称")}))'),
             '往来单位': f'=IF({ok}=0,"",{X("unit")}&"")', '来源单据': f'=IF({ok}=0,"",{X("invno")}&"")',
             '备注': f'=IF({ok}=0,"",IF({g}="直送现场","直送现场：不计仓库存量","由购销业务明细自动生成"))'}
        fm = {'序号': INT, '日期': DATE, '入库数量': QTY, '出库数量': QTY, '结存数量': QTY, '入库金额': MONEY, '出库金额': MONEY,
              '结存金额': MONEY}
        for h in KC_COLS:
            plain(ws, r, C[h], f[h], fm.get(h))


def build_cb(wb, r_):
    ws = wb.create_sheet(CB)
    _mirror_sheet(ws, CB_COLS, '成本费用归集（自动生成）　|　权责发生制成本：上半区＝购销业务，下半区＝资金流水中直接计入成本的费用。付款只冲应付，不重复计成本',
                  f'第 {D0}～{D0 + N_GX - 1} 行对【录入本·购销业务明细】（领用、销售出库按库存收发的加权平均成本），'
                  f'第 {D0 + N_GX}～{CB1} 行对【录入本·资金流水】（是否计入成本＝是的支出）。费用一级、四级已经拿掉；「报表明细」＝原来的费用二级。',
                  [6, 11, 15, 13, 12, 11, 18, 26, 8, 10, 13, 6, 13, 13, 11, 12, 6, 10, 12, 10, 24], 'H4', CB1)
    C = CBc
    for i in range(N_GX):
        r, e = D0 + i, R0 + i
        X = lambda k: r_.cell(GX, GXc[k], e, absolute=False)
        ok = X('ok')
        cl = lambda h: f'{C[h]}{r}'
        f = {'序号': f'=IF({ok}=0,"",ROW()-{D0 - 1})', '发生日期': f'=IF({ok}=0,"",{X("date_u")})',
             '项目名称': f'=IF({ok}=0,"",{X("proj")}&"")', '成本分类': f'=IF({ok}=0,"",{X("cat")}&"")',
             '报表明细（原费用二级）': f'=IF({ok}=0,"",{X("rep")}&"")', '费用三级': f'=IF({ok}=0,"",{X("l3")}&"")',
             '供应商/人员': f'=IF({ok}=0,"",{X("unit")}&"")',
             '摘要': f'=IF({ok}=0,"",{X("goods")}&IF({X("spec")}&""="",""," "&{X("spec")}))',
             '数量': f'=IF({ok}=0,"",{X("qty")})', '含税单价': f'=IF({ok}=0,"",{X("price")})',
             '业务含税金额': f'=IF({ok}=0,"",N({X("amt")}))', '税率': f'=IF({ok}=0,"",N({X("rate")}))',
             '计入成本含税金额': (f'=IF({ok}=0,"",IF({X("cost")}&""<>"是",0,IF(N(\'{KC}\'!{KCc["出库数量"]}{r})>0,'
                            f'N(\'{KC}\'!{KCc["出库金额"]}{r}),N({X("amt")}))))'),
             '计入成本不含税金额': f'=IF({ok}=0,"",ROUND({cl("计入成本含税金额")}/(1+N({cl("税率")})),2))',
             '进项税额': f'=IF({ok}=0,"",ROUND({cl("计入成本含税金额")}-{cl("计入成本不含税金额")},2))',
             '形成应付': f'=IF({ok}=0,"",N({X("ap")}))', '是否计入成本': f'=IF({ok}=0,"",{X("cost")}&"")', '部门': '=""',
             '数据来源': f'=IF({ok}=0,"","购销业务明细")', '关联单据': f'=IF({ok}=0,"",{X("invno")}&"")',
             '备注': f'=IF({ok}=0,"",{X("note")}&"")'}
        _cb_row(ws, r, f)
    for i in range(N_ZJ):
        r, e = D0 + N_GX + i, R0 + i
        X = lambda k: r_.cell(ZJ, ZJc[k], e, absolute=False)
        ok = X('ok')
        cl = lambda h: f'{C[h]}{r}'
        f = {'序号': f'=IF({ok}=0,"",ROW()-{D0 - 1})', '发生日期': f'=IF({ok}=0,"",{X("date_u")})',
             '项目名称': f'=IF({ok}=0,"",{X("proj")}&"")', '成本分类': f'=IF({ok}=0,"",{X("cat")}&"")',
             '报表明细（原费用二级）': f'=IF({ok}=0,"",{X("rep")}&"")', '费用三级': f'=IF({ok}=0,"",{X("l3")}&"")',
             '供应商/人员': f'=IF({ok}=0,"",{X("unit")}&"")', '摘要': f'=IF({ok}=0,"",{X("memo")}&"")', '数量': '=""',
             '含税单价': '=""', '业务含税金额': f'=IF({ok}=0,"",N({X("out")}))', '税率': f'=IF({ok}=0,"",0)',
             '计入成本含税金额': f'=IF({ok}=0,"",IF({X("cost")}&""="是",N({X("out")}),0))',
             '计入成本不含税金额': f'=IF({ok}=0,"",{cl("计入成本含税金额")})', '进项税额': f'=IF({ok}=0,"",0)',
             '形成应付': f'=IF({ok}=0,"",0)', '是否计入成本': f'=IF({ok}=0,"",{X("cost")}&"")', '部门': f'=IF({ok}=0,"",{X("dept")}&"")',
             '数据来源': f'=IF({ok}=0,"","资金流水")', '关联单据': f'=IF({ok}=0,"",{X("vno")}&"")',
             '备注': f'=IF({ok}=0,"",{X("note")}&"")'}
        _cb_row(ws, r, f)


def _cb_row(ws, r, f):
    fm = {'序号': INT, '发生日期': DATE, '数量': QTY, '含税单价': MONEY, '业务含税金额': MONEY, '税率': RATE, '计入成本含税金额': MONEY,
          '计入成本不含税金额': MONEY, '进项税额': MONEY, '形成应付': MONEY}
    for h in CB_COLS:
        plain(ws, r, CBc[h], f[h], fm.get(h))
