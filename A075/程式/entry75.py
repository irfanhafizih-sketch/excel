"""Her entry book without the cash sheet and the account table (they moved to A075-3_资金台帐): the home page,
录入检查 and 使用说明 point at the fund book, and 科目表 gets the subjects of the two new accounts."""
import re

from layout75 import ACCT_FIRST, ACCT_LAST, CASH_SHEET, NEW_SUBJECTS
from xml75 import (SST, cell_text, drop_cells, edit_cells, esc, get_dvs, get_hyperlinks, get_merges, set_dvs,
                   set_hyperlinks, set_merges)

GONE_NAMES = {'流水末行', '流水块前原币', '流水块前美元', '账户名', '账户银行', '账户币种', '账户期初', '账户期初本位',
              '账户科目', '账户列表'}

CASH = '「A075-3_资金台帐」'

HOME_TIP = ('💡 平时录账：资金收付（现金流水）在同一个文件夹里的' + CASH + '记，其他（采购、销售、领用、冶炼、工资、设备、'
            '手工凭证）在这一本记。要看凭证、账簿、报表：先把录的那本存盘，再打开「A075-2_报表本」，点「更新」'
            '（WPS 是「启用内容」或「更新链接」）。报表本别跟这两本同时开着录。')
HOME_CASH = ('资金收付（现金流水总表）和 5 个资金账户（美元现金、人民币、FBC银行、FBC美元银行、FIRST CAPITAL BANK）都搬到'
             '同一个文件夹里的' + CASH + '了：每天记收钱、付钱开那一本，账户余额也在那本的【资金账户】看。\n'
             '这本还管：基础资料、记账规则、月度汇率、科目表（资金台帐的下拉清单和汇率都从这里取，改完存盘），'
             '和采购、销售、领用、冶炼、工资、设备卡片、手工凭证。')
HOME_NOTE = ('录账开这一本或' + CASH + '；看报表打开「A075-2_报表本」。\n'
             '别在表头上面插删行、别插删列；漏记的记在最后一行下面，日期写对就行。')

GUIDE = {
    'B4': '这本是「录入本」：购进（采购入库）、黄金销售（销售结算）、领用、冶炼登记、工资、设备卡片、手工凭证、货柜登记在这本'
          '里录；基础资料、记账规则、月度汇率、科目表也在这本（资金台帐和报表本都从这里取）。资金收付（现金流水总表）和资金账户在'
          '同一个文件夹里的' + CASH + '录。凭证、账簿、报表在「A075-2_报表本」里自动出。',
    'B5': '录的时候别同时开着报表本（会卡）。资金台帐可以跟这本同时开着（这本开着时，资金台帐的清单、汇率马上跟着变）。',
    'B7': '淡黄、白色格子手填；灰格子自动算，别往里写。清单里没有的（类别、物资、买方 / 供应商、科目），先去【基础资料】'
          '【记账规则】【科目表】往下面空行加一行，再回来录；资金账户在资金台帐的【资金账户】加。',
    'B8': '资金台帐在另一本' + CASH + '：一笔一行，填日期、选账户（美元现金 / 人民币 / FBC银行 / FBC美元银行 / '
          'FIRST CAPITAL BANK）、选类别，收入、支出只填一个（详细看那本的【使用说明】）。这本加了类别、往来单位、科目，'
          '存盘后在资金台帐点「更新链接」，下拉就有了。',
    'B9': '人民币、ZiG 的钱自动按这本【月度汇率】折美元：每个月在【月度汇率】填好当月汇率（1 美元＝多少人民币 / ZiG），'
          '资金台帐和报表本都用这里的汇率。',
}

CHECK_ROWS = {   # 录入检查 rows that were about the cash sheet: (检查项目, 结果, 怎么处理)
    5: ('资金台帐【现金流水总表】：有 ✗ / ⚠ 的行', '→ 在' + CASH + '看',
        '资金收付搬到' + CASH + '了：有没有 ✗、⚠，在那本【资金账户】左边的检查看'),
    6: ('资金账户：余额、期初', '→ 在' + CASH + '看', '5 个资金账户的期初、当前余额都在' + CASH + '【资金账户】'),
    14: ('最近一笔流水那个月的外币汇率填了没有', '→ 在' + CASH + '看',
         '汇率还是在这本【月度汇率】填（1 美元＝多少人民币 / ZiG）；资金台帐按最近一笔流水的月份检查填了没有'),
    16: ('资金账户：对应科目都在科目表里', '→ 在' + CASH + '看', '资金台帐【资金账户】「对应科目」；新科目先在这本【科目表】加'),
    20: ('容量：资金台帐剩余空行', '→ 在' + CASH + '看', '资金台帐共 3,960 行，快满了找我加'),
}


def make_entry(pkg):
    """modify her entry book (a Pkg) in place"""
    sst = SST(pkg)
    _drop_sheet(pkg, CASH_SHEET)

    # 首页
    x = pkg.sheet_xml('首页')
    e = {'A2': dict(text=HOME_TIP), 'B4': dict(text='资金账户、现金流水（搬到' + CASH + '了）'),
         'B5': dict(text=HOME_CASH, style='128'), 'G5': dict(delete=True), 'H5': dict(delete=True),
         'G8': dict(text=HOME_NOTE),
         'B16': dict(text='资金台帐（现金流水总表）', style='15'), 'C16': dict(text='在资金台帐', style='134'),
         'D16': dict(clear=True), 'E16': dict(clear=True),
         'G16': dict(text='资金收付、5 个资金账户：在另一本' + CASH + '记（同一个文件夹）')}
    for r in range(5, 13):
        for c in 'BCDE':
            if (c, r) != ('B', 5):
                e[f'{c}{r}'] = dict(delete=True)
    x = edit_cells(x, e, sst)
    x = set_merges(x, [m for m in get_merges(x)] + ['B5:E12'])
    x = re.sub(r'(<row r="(?:5|6|7|8|9|10|11|12)"[^>]*?) ht="[\d.]+"( customHeight="1")?', r'\1 ht="21" customHeight="1"', x)
    x = set_hyperlinks(x, [h for h in get_hyperlinks(x) if 'ref="B16"' not in h])
    pkg.set_sheet_xml('首页', x)

    # 录入检查
    x = pkg.sheet_xml('录入检查')
    e = {}
    for r, (b, c, d) in CHECK_ROWS.items():
        e[f'B{r}'] = dict(text=b)
        e[f'C{r}'] = dict(text=c)
        e[f'D{r}'] = dict(text=d)
    e['E14'] = dict(delete=True)
    x = edit_cells(x, e, sst)
    pkg.set_sheet_xml('录入检查', x)

    # 使用说明
    x = pkg.sheet_xml('使用说明')
    x = edit_cells(x, {k: dict(text=v) for k, v in GUIDE.items()}, sst)
    x = re.sub(r'(<row r="(?:4|7|8)"[^>]*?) ht="[\d.]+"', r'\1 ht="60"', x)
    pkg.set_sheet_xml('使用说明', x)

    # 基础资料: the account table moved
    x = pkg.sheet_xml('基础资料')
    x = drop_cells(x, lambda c, r: 4 <= c <= 13 and 4 <= r <= ACCT_LAST)
    x = edit_cells(x, {'A1': dict(text='基础资料（参数 · 项目 · 往来单位 · 物料档案）'),
                       'D3': dict(text='资金账户 → 搬到' + CASH + '的【资金账户】了（加账户、改期初、看余额都在那本）')}, sst)
    x = set_dvs(x, [d for d in get_dvs(x) if not re.search(rf'sqref="[GJ]{ACCT_FIRST}:[GJ]{ACCT_LAST}"', d)])
    pkg.set_sheet_xml('基础资料', x)

    # _辅助: the cash helpers
    x = pkg.sheet_xml('_辅助')
    x = drop_cells(x, lambda c, r: r == 206 or 219 <= r <= 259)
    pkg.set_sheet_xml('_辅助', x)

    # 科目表: subjects of the new accounts in the first empty rows
    x = pkg.sheet_xml('科目表')
    r = 5
    used = set()
    for m in re.finditer(r'<c r="A(\d+)"[^>]*?>(?:<v>)', x):
        used.add(int(m.group(1)))
    have = {cell_text(x, f'A{k}', sst) for k in used}
    rows = [k for k in range(5, 455) if k not in used]
    e = {}
    for code, name, cur in NEW_SUBJECTS:
        if code in have:
            continue
        r = rows.pop(0)
        for c, v in zip('ABCDFGHI', (code, name, '流动资产', '借', cur, '是', '启用', '否')):
            e[f'{c}{r}'] = dict(text=v)
    x = edit_cells(x, e, sst)
    pkg.set_sheet_xml('科目表', x)
    sst.save()
    return sst


def check_extra(text, col, row):
    """录入检查: take the cash sheet out of the error count and the layout checks (runs with the INDEX rewrite,
    while the cash sheet and its names still exist)"""
    if (col, row) == ('C', 19):
        text = text.replace('SUMPRODUCT(--ISERROR(流水_S))+', '')
        assert '流水' not in text, text
    if (col, row) in (('E', 21), ('E', 22)):
        text = re.sub(r'IF\(IFERROR\(AND\(ROW\(现金流水总表!.*?"【现金流水总表】"\)&', '', text, count=1)
        assert '现金流水总表' not in text, text
    return text


def build_entry(path):
    """her entry book, rewritten and without the cash sheet: (Pkg, optimizer stats)"""
    from xml75 import Pkg
    from opt75 import optimize
    pkg = Pkg(path)
    stats = optimize(pkg, extra={'录入检查': check_extra}, quiet=True)
    make_entry(pkg)
    left = []
    for sh in pkg.sheets:
        for m in re.finditer(r'<f[^>]*>([^<]*)</f>', pkg.sheet_xml(sh)):
            t = m.group(1)
            if CASH_SHEET in t or any(re.search(rf'(?<![\w一-鿿]){n}(?![\w一-鿿])', t) for n in GONE_NAMES | {'流水_A', '流水_B', '流水_L', '流水_M', '流水_S', '流水_V'}):
                left.append((sh, t[:80]))
    assert not left, left[:5]
    return pkg, stats


def _drop_sheet(pkg, name):
    """remove a sheet and everything that names it (defined names, local names' sheet numbers, app.xml)"""
    wb = pkg.text('xl/workbook.xml')
    order = list(pkg.sheets)
    idx = order.index(name)
    part = pkg.sheets[name]
    m = re.search(rf'<sheet name="{re.escape(esc(name))}"[^>]*?r:id="([^"]+)"[^>]*/>', wb)
    rid = m.group(1)
    wb = wb.replace(m.group(0), '')

    def fix_name(mm):
        attrs, text = mm.group(1), mm.group(2)
        nm = re.search(r'name="([^"]+)"', attrs).group(1)
        ls = re.search(r'localSheetId="(\d+)"', attrs)
        if ls:
            k = int(ls.group(1))
            if k == idx:
                return ''
            if k > idx:
                attrs = attrs.replace(f'localSheetId="{k}"', f'localSheetId="{k - 1}"')
        if nm in GONE_NAMES or name in text:
            return ''
        return f'<definedName {attrs}>{text}</definedName>'
    wb = re.sub(r'<definedName ([^>]*)>(.*?)</definedName>', fix_name, wb)
    wb = re.sub(r'activeTab="\d+"', 'activeTab="0"', wb)
    pkg.set_text('xl/workbook.xml', wb)
    rels = pkg.text('xl/_rels/workbook.xml.rels')
    rels = re.sub(rf'<Relationship Id="{rid}"[^>]*/>', '', rels)
    pkg.set_text('xl/_rels/workbook.xml.rels', rels)
    ct = pkg.text('[Content_Types].xml')
    ct = ct.replace(f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', '')
    pkg.set_text('[Content_Types].xml', ct)
    del pkg.parts[part]
    app = pkg.text('docProps/app.xml')
    n = len(order) - 1
    app = re.sub(r'<vt:i4>\d+</vt:i4>', f'<vt:i4>{n}</vt:i4>', app, count=1)
    app = app.replace(f'<vt:lpstr>{esc(name)}</vt:lpstr>', '')
    app = re.sub(r'<vt:vector size="\d+" baseType="lpstr">', f'<vt:vector size="{n}" baseType="lpstr">', app)
    pkg.set_text('docProps/app.xml', app)
    pkg._load_sheet_map()
    # the first sheet is the one shown when the book opens
    first = pkg.sheets[list(pkg.sheets)[0]]
    x = pkg.text(first)
    if 'tabSelected="1"' not in x:
        x = x.replace('<sheetView ', '<sheetView tabSelected="1" ', 1)
        pkg.set_text(first, x)
