"""Build A075-3_资金台帐 (the fund book) out of her entry book.

The cash sheet moves over as it is (her rows, column widths, filters, drop-downs); her account table becomes the
sheet 资金账户 (the five accounts, same cells D4:M24 as before, so the report book keeps reading the same addresses);
the lists, rules, rates and subjects the cash formulas need are read from the entry book through an external link,
on hidden sheets with the same names and addresses as in the entry book, so the cash formulas stay as they were.
"""
import re

from layout75 import (ACCOUNTS, ACCT_FIRST, ACCT_LAST, ACCOUNT_NAMES, ACCT_SHEET, CASH_FIRST, CASH_LAST,
                      CASH_SHEET, ENTRY, MIRRORS)
from xml75 import (CELL_RE, SST, cell_text, col_l, col_n, compact_sst, drop_cells, drop_rows, edit_cells, esc,
                   get_dvs, set_dimension, set_dvs, set_merges, unesc)
import extlink75

RENAME_NOTE = '（原来叫「{old}」）'

TIP_ACCT = ('💡 这一本只记资金收付：每一笔收钱、付钱在【现金流水总表】记一行。这里是资金账户（现金流水「账户名称」的下拉）'
            '和现在的余额：新开的账户往下面空行加一行（账户名称、币种、对应科目、期初余额）。类别、项目、往来单位、科目、汇率在'
            '「A075-1_录入本」里改，改完存盘，回这本点「更新链接」（WPS：启用内容 / 更新链接）。')
TIP_CASH = ('💡 每笔一行：填日期、选账户（美元现金 / 人民币 / FBC银行 / FBC美元银行 / FIRST CAPITAL BANK），收入、支出只填一个。'
            '类别就是你老账的一级科目（原材料、管理费用、生活支出…），「二级/备注」写二级（公关费、PAYE、宽体车…），自动记到明细科目'
            '（对照表在「A075-1_录入本」【记账规则】最右边「二级明细对照」）。人民币、ZiG 按录入本【月度汇率】（1 美元＝多少原币）'
            '自动折美元，有实际成交汇率就填 J 列。漏记的记在最后一行下面，日期写对就行；别插行、删行。')
DV_ERROR = ('请从下拉里选。账户在这本【资金账户】加；类别、项目、往来单位、科目在「A075-1_录入本」加，加完存盘，回这本点「更新链接」')

# the messages of the check column that name a sheet
S_TEXT = [('✗ 这个账户不在【基础资料】的账户档案里', '✗ 这个账户不在【资金账户】里'),
          ('✗ 这个账户在【基础资料】里没设对应科目', '✗ 这个账户在【资金账户】里没设对应科目'),
          ('✗ 这个类别不在【记账规则】里', '✗ 这个类别不在录入本【记账规则】里'),
          ('✗ 这个币种没有汇率（去【月度汇率】填）', '✗ 这个币种没有汇率（去录入本【月度汇率】填）')]

GUIDE = [   # (row, A, B, height) of 使用说明
    (1, '使用说明（资金台帐：每天记收钱、付钱）', None, 33),
    (3, '这本是干什么的', None, 24),
    (4, 1, '这本是「资金台帐」：只记资金收付。美元现金、人民币、FBC银行、FBC美元银行、FIRST CAPITAL BANK 五个账户的每一笔'
            '收钱、付钱，都在【现金流水总表】记一行；【资金账户】看每个账户现在的余额，左边是检查（有没有 ✗）。', 42),
    (5, 2, '三本放在同一个文件夹，别改文件名：「A075-1_录入本」管清单（类别、项目、往来单位、科目）、汇率和采购、销售、工资等'
            '其他业务；这本从录入本取清单和汇率；「A075-2_报表本」从这两本取数，出凭证、账簿、报表。', 42),
    (6, '怎么录', None, 24),
    (7, 3, '一笔一行：填日期、选账户、选类别（就是你老账的一级科目：原材料、管理费用、生活支出……），收入、支出只填一个。'
            '「二级/备注」写二级（公关费、PAYE、宽体车……），会自动记到明细科目。', 42),
    (8, 4, '人民币、ZiG 的钱自动按录入本【月度汇率】折美元：每个月在录入本【月度汇率】填好当月汇率（1 美元＝多少人民币 / ZiG）；'
            '有实际成交汇率就填 J 列。', 42),
    (9, 5, '账户之间调钱、换汇：转出、转入两笔都要记，类别都选「购汇/结汇」（同一种钱转账选「内部转账」）。', 24),
    (10, 6, '下拉里没有的类别、项目、往来单位、科目：先在录入本【基础资料】【记账规则】【科目表】往下面空行加一行，存盘，再回'
             '这本点「更新链接」（WPS：打开时点「启用内容 / 更新」，或 数据 → 编辑链接 → 更新值），下拉就有了。新开的资金账户'
             '在这本【资金账户】加。', 60),
    (11, 7, '录入本可以跟这本同时开着（开着的时候，这本的清单、汇率马上跟着变）；报表本别同时开着，会卡。', 24),
    (12, 8, '新加的「FBC美元银行」「FIRST CAPITAL BANK」两个账户：期初余额（2025 年底的余额）要填在【资金账户】H、I 列，'
             '同时填进录入本【科目表】100211、100212 的期初余额；FIRST CAPITAL BANK 的币种先按美元，不对就改 G 列。', 42),
    (13, '千万别做', None, 24),
    (14, 9, '别插行、删行。漏记的一笔，记在最后一行下面就行，日期写对，报表按日期算，不用排在前面。要删一笔：选中那一行的格子'
             '按 Delete 清空。', 42),
    (15, 10, '别在表头上面插行，别插列、删列，别改表名，别改这本的文件名（报表本靠名字找它）。', 24),
    (16, '录完', None, 24),
    (17, 11, '看一眼【资金账户】左边的检查：✗ 一定要改，⚠ 看一眼就行。', 24),
    (18, 12, '存盘（Ctrl+S）。看账：打开「A075-2_报表本」点「更新」。', 24),
]


def her_accounts(entry, sst):
    """her account table (基础资料 E5:M24) by name"""
    x = entry.sheet_xml('基础资料')
    out = {}
    for r in range(ACCT_FIRST, ACCT_LAST + 1):
        name = cell_text(x, f'E{r}', sst)
        if not name:
            continue
        def num(c):
            v = cell_text(x, f'{c}{r}', sst)
            return float(v) if v not in (None, '') else None
        out[name] = dict(bank=cell_text(x, f'F{r}', sst), currency=cell_text(x, f'G{r}', sst), open=num('H'),
                         open_usd=num('I'), subject=cell_text(x, f'J{r}', sst), note=cell_text(x, f'M{r}', sst))
    return out


def accounts(entry, sst):
    """the five accounts with her values carried over"""
    hers = her_accounts(entry, sst)
    out = []
    for a in ACCOUNTS:
        d = dict(name=a['name'], old=a.get('old'))
        if a.get('old'):
            h = hers[a['old']]
            d.update(h)
        else:
            d.update(bank=a['bank'], currency=a['currency'], open=None, open_usd=None, subject=a['subject'], note=a['note'])
        out.append(d)
    missing = set(hers) - {a.get('old') for a in ACCOUNTS}
    assert not missing, f'accounts in her file not in the list of five: {missing}'
    return out


def cf_checks(col, first, last):
    rules = ''.join(f'<cfRule type="expression" dxfId="{d}" priority="{d + 1}"><formula>{esc(f'LEFT(${col}{first},1)="{ch}"')}</formula></cfRule>'
                    for d, ch in enumerate('✗⚠√'))
    return f'<conditionalFormatting sqref="{col}{first}:{col}{last}">{rules}</conditionalFormatting>'


def insert_before(x, block, tags):
    for t in tags:
        i = x.find(f'<{t}')
        if i >= 0:
            return x[:i] + block + x[i:]
    return x.replace('</worksheet>', block + '</worksheet>')


def mirror_xml(sheet):
    """a hidden sheet whose cells read the same cells of the entry book"""
    cells = {}
    for sh, c1, r1, c2, r2 in MIRRORS:
        if sh != sheet:
            continue
        for r in range(r1, r2 + 1):
            for c in range(col_n(c1), col_n(c2) + 1):
                cells[(r, c)] = f'{col_l(c)}{r}'
    rows = {}
    for (r, c), a in sorted(cells.items()):
        ext = f'[1]{sheet}!{a}'
        rows.setdefault(r, []).append(f'<c r="{a}" t="str"><f>{esc(f"IFERROR(IF({ext}=\"\",\"\",{ext}),\"\")")}</f><v></v></c>')
    last = max(cells)
    body = ''.join(f'<row r="{r}">' + ''.join(cs) + '</row>' for r, cs in sorted(rows.items()))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<dimension ref="A1:{col_l(max(c for _, c in cells))}{last[0]}"/>'
            '<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="13.5"/>'
            f'<sheetData>{body}</sheetData>'
            '<pageMargins left="0.75" right="0.75" top="1" bottom="1" header="0.5" footer="0.5"/></worksheet>')


def account_sheet(entry, sst, accts):
    """资金账户 from her 基础资料: columns A:M, rows 1-24; A:B become the checks, D:M the five accounts"""
    x = entry.sheet_xml('基础资料')
    x = drop_rows(x, lambda r: r > ACCT_LAST)
    x = drop_cells(x, lambda c, r: c > 13 or (c <= 3 and r >= 3))
    x = re.sub(r'<col min="(\d+)" max="(\d+)"[^>]*/>', lambda m: '' if int(m.group(1)) > 13 else m.group(0), x)
    x = re.sub(r'<col min="1" max="1" [^>]*/>', '<col min="1" max="1" width="26" customWidth="1"/>', x)
    x = re.sub(r'<col min="2" max="2" [^>]*/>', '<col min="2" max="2" width="34" customWidth="1"/>', x)
    x = re.sub(r'<col min="3" max="3" [^>]*/>', '<col min="3" max="3" width="2" customWidth="1"/>', x)
    x = re.sub(r'<col min="6" max="6" [^>]*/>', '<col min="6" max="6" width="19" customWidth="1"/>', x)
    x = re.sub(r'(<row r="2"[^>]*?) ht="[\d.]+"', r'\1 ht="36"', x, count=1)
    x = re.sub(r' spans="\d+:\d+"', '', x)
    x = re.sub(r'<sheetPr>.*?</sheetPr>', '<sheetPr><tabColor rgb="FF00B050"/></sheetPr>', x, flags=re.S)
    x = re.sub(r'<sheetViews>.*?</sheetViews>',
               '<sheetViews><sheetView workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" '
               'state="frozen"/><selection pane="bottomLeft" activeCell="E5" sqref="E5"/></sheetView></sheetViews>', x, flags=re.S)
    x = set_dimension(x, f'A1:M{ACCT_LAST}')
    x = set_merges(x, ['A1:M1', 'A2:M2', 'A3:B3', 'D3:M3'])
    # drop-downs: currency and subject of the accounts
    dvs = []
    for dv in get_dvs(x):
        sq = re.search(r'sqref="([^"]+)"', dv).group(1)
        if sq in (f'G{ACCT_FIRST}:G{ACCT_LAST}', f'J{ACCT_FIRST}:J{ACCT_LAST}'):
            dvs.append(re.sub(r'error="[^"]*"', f'error="{esc(DV_ERROR)}"', dv))
    x = set_dvs(x, dvs)
    e = {'A1': dict(formula='公司名称&" · 资金台帐"', fs=True), 'A2': dict(text=TIP_ACCT),
         'A3': dict(text='检查（✗ 要改，⚠ 看一眼）', style='32'), 'B3': dict(clear=True, style='63'),
         'D3': dict(text='资金账户（现金流水「账户名称」的下拉；新开的账户往下面空行加）'),
         'A4': dict(text='检查项目', style='68'), 'B4': dict(text='结果', style='68')}
    checks = [
        ('流水笔数', 'COUNT(流水_M)', False),
        ('最近一笔流水', 'IF(COUNT(流水_A)=0,"还没有",YEAR(MAX(流水_A))&"/"&MONTH(MAX(流水_A))&"/"&DAY(MAX(流水_A)))', True),
        ('现金流水有 ✗ 的行', 'IF(COUNTIF(流水_S,"✗*")=0,"√ 没有","✗ "&COUNTIF(流水_S,"✗*")&" 行（到【现金流水总表】「核对」列筛 ✗）")', True),
        ('现金流水有 ⚠ 的行', 'IF(COUNTIF(流水_S,"⚠*")=0,"√ 没有","⚠ "&COUNTIF(流水_S,"⚠*")&" 行（余额变负数、科目不是末级之类，看一眼）")', True),
        ('最近一笔流水那个月的汇率', RATE_CHECK, True),
        ('资金账户的对应科目在科目表里', 'IF(SUMPRODUCT((账户名<>"")*ISNA(MATCH(账户科目,科目表!$A$5:$A$454,0)))=0,"√ 都在","✗ "&'
         'SUMPRODUCT((账户名<>"")*ISNA(MATCH(账户科目,科目表!$A$5:$A$454,0)))&" 个账户的对应科目不在录入本【科目表】里")', True),
        ('现金流水剩余空行', 'IF(3960-SUMPRODUCT(--(LEN(现金流水总表!$A$6:$A$3965)>0))<200,"⚠ 只剩 "&(3960-SUMPRODUCT(--(LEN('
         '现金流水总表!$A$6:$A$3965)>0)))&" 行，快满了找我加","√ 还剩 "&(3960-SUMPRODUCT(--(LEN(现金流水总表!$A$6:$A$3965)>0)))&" 行")', True),
        ('表头、列还在原位', STRUCT_CHECK, True),
        ('录入本的清单、汇率', 'IF(本位币="","✗ 取不到录入本的清单：三本要放在同一个文件夹、别改文件名，再点「更新链接」",'
         '"√ 取到了（"&公司名称&"，本位币 "&本位币&"）")', True),
        ('资金账户账面美元合计', f'SUM($L${ACCT_FIRST}:$L${ACCT_LAST})', False),
    ]
    for i, (label, f, text) in enumerate(checks):
        r = ACCT_FIRST + i
        e[f'A{r}'] = dict(text=label, style='71')
        e[f'B{r}'] = dict(formula=f, fs=text, style='72' if label.endswith('合计') else '16')
    for i, a in enumerate(accts):
        r = ACCT_FIRST + i
        e[f'E{r}'] = dict(text=a['name'])
        e[f'F{r}'] = dict(text=a['bank']) if a['bank'] else dict(clear=True)
        e[f'G{r}'] = dict(text=a['currency'])
        e[f'H{r}'] = dict(num=a['open']) if a['open'] is not None else dict(clear=True)
        e[f'I{r}'] = dict(num=a['open_usd']) if a['open_usd'] is not None else dict(clear=True)
        e[f'J{r}'] = dict(text=a['subject'])
        note = a['note'] or ''
        if a.get('old') and a['old'] != a['name']:
            note += RENAME_NOTE.format(old=a['old'])
        e[f'M{r}'] = dict(text=note) if note else dict(clear=True)
    for r in range(ACCT_FIRST + len(accts), ACCT_LAST + 1):
        for c in 'EFGHIJM':
            e[f'{c}{r}'] = dict(clear=True)
    x = edit_cells(x, e, sst)
    # ✗ / ⚠ / √ colours on the checks (the same rules as 录入检查)
    x = insert_before(x, cf_checks('B', ACCT_FIRST, ACCT_LAST), ['dataValidations', 'hyperlinks', 'printOptions', 'pageMargins'])
    return x


RATE_CHECK = ('IF(COUNT(流水_A)=0,"√ 还没有流水",IF(_辅助!$B$2=0,"✗ 流水日期早于建账起始月份",IF(('
              + '+'.join(f'IF(COUNTIF(账户币种,"{cur}")>0,IF(N(INDEX(记账汇率区,_辅助!$B$2,{k}))=0,1,0),0)'
                         for k, cur in enumerate(['CNY', 'ZIG', 'EUR', 'RUB', 'KZT', 'JPY', 'GBP'], 2))
              + ')=0,"√ "&YEAR(MAX(流水_A))&"年"&MONTH(MAX(流水_A))&"月的汇率都填了","✗ "&YEAR(MAX(流水_A))&"年"&MONTH(MAX(流水_A))'
              '&"月有外币的汇率还没填（去录入本【月度汇率】填，填完存盘，回这本点「更新链接」）")))')

STRUCT_CHECK = ('IF(AND(IFERROR(AND(ROW(现金流水总表!$W$5)=5,COLUMN(现金流水总表!$W$5)=23),FALSE),'
                f'IFERROR(AND(ROW(现金流水总表!$A${CASH_FIRST})={CASH_FIRST},ROWS(现金流水总表!$A${CASH_FIRST}:$A${CASH_LAST})={CASH_LAST - CASH_FIRST + 1}),FALSE),'
                'IFERROR(AND(ROW(资金账户!$M$4)=4,COLUMN(资金账户!$M$4)=13),FALSE)),"√ 都在原位",'
                '"✗ 表头上面插删了行，或者插删了列：报表本按位置取数，会读错。按 Ctrl+Z 撤销，或把多出来的行、列删掉")')


def cash_sheet(entry, sst):
    """her cash sheet: accounts renamed, tip and drop-down messages for the new place, G3 reads 资金账户"""
    x = entry.sheet_xml(CASH_SHEET)
    renames = {a['old']: a['name'] for a in ACCOUNTS if a.get('old') and a['old'] != a['name']}
    old_idx = {sst.index[o]: o for o in renames if o in sst.index}
    new_idx = {o: sst.add(n) for o, n in renames.items()}
    count = {o: 0 for o in renames}

    def ren(m):
        if m.group(1) != 'B' or not (CASH_FIRST <= int(m.group(2)) <= CASH_LAST) or 't="s"' not in m.group(3):
            return m.group(0)
        v = re.search(r'<v>(\d+)</v>', m.group(4) or '')
        if v and int(v.group(1)) in old_idx:
            o = old_idx[int(v.group(1))]
            count[o] += 1
            return m.group(0).replace(f'<v>{v.group(1)}</v>', f'<v>{new_idx[o]}</v>')
        return m.group(0)
    x = CELL_RE.sub(ren, x)
    x = edit_cells(x, {'A2': dict(text=TIP_CASH)}, sst)
    x = x.replace('error="请从下拉里选；清单里没有的，先到【基础资料】/【记账规则】/【科目表】里登记"', f'error="{esc(DV_ERROR)}"')
    return x, count


def cash_extra(text, col, row):
    """sheet-specific formula edits of the cash sheet (after the INDEX rewrite)"""
    if col == 'G' and row == 3:
        return text.replace('基础资料!$L$5:$L$24', f'资金账户!$L${ACCT_FIRST}:$L${ACCT_LAST}')
    if col == 'S':
        for a, b in S_TEXT:
            text = text.replace(a, b)
    return text


def aux_sheet(entry):
    """her _辅助 with only the per-100-row account totals of the cash sheet (rows 219-259) and the rate-check helper"""
    x = entry.sheet_xml('_辅助')
    x = drop_rows(x, lambda r: not (219 <= r <= 259))
    x = re.sub(r' spans="\d+:\d+"', '', x)
    row2 = ('<row r="1"><c r="A1" t="inlineStr"><is><t>流水最晚日期在月度汇率的第几个月</t></is></c></row>'
            '<row r="2"><c r="B2"><f>IFERROR(MATCH(MAX(流水_A),汇率月份,1),0)</f><v></v></c></row>')
    x = x.replace('<sheetData>', '<sheetData>' + row2, 1)
    return set_dimension(x, 'A1:AQ259')


def guide_sheet(entry, sst):
    x = entry.sheet_xml('使用说明')
    e = {}
    for r, a, b, h in GUIDE:
        if b is None:
            e[f'A{r}'] = dict(text=a)
        else:
            e[f'A{r}'] = dict(num=a)
            e[f'B{r}'] = dict(text=b)
        x = re.sub(rf'(<row r="{r}"[^>]*?) ht="[\d.]+"', rf'\1 ht="{h}"', x, count=1)
    return edit_cells(x, e, sst)


SHEETS = [   # (name, state) of the fund book in order
    (ACCT_SHEET, None), (CASH_SHEET, None), ('使用说明', None),
    ('基础资料', 'hidden'), ('记账规则', 'hidden'), ('月度汇率', 'hidden'), ('科目表', 'hidden'), ('_辅助', 'hidden')]

# names copied from the entry book as they are (the sheets they point at exist in the fund book at the same places)
KEEP_NAMES = {'公司名称', '本位币', '起始月份', '启用日', '类别表', '类别属性', '类别列表', '区_记账规则_D5_D84',
              '区_记账规则_E5_E84', '区_记账规则_F5_F84', '二级_键', '二级_科目', '项目列表', '往来列表', '单位表',
              '区_基础资料_U5_U304', '汇率月份', '汇率币种头', '记账汇率区', '区_月度汇率_B6_I37', '区_科目表_A5_A454',
              '区_科目表_K5_K454', '区_科目表_L5_L454', '科目选择', '流水_A', '流水_B', '流水_L', '流水_M', '流水_S',
              '流水_V', '流水块前原币', '流水块前美元'}


def make_cash(entry_path):
    """the fund book (without computed values) as a Pkg, and how many cash rows were renamed per old account name"""
    from xml75 import Pkg
    from opt75 import optimize
    pkg = Pkg(entry_path)
    sst = SST(pkg)
    accts = accounts(pkg, sst)
    new = {ACCT_SHEET: account_sheet(pkg, sst, accts)}
    new[CASH_SHEET], renamed = cash_sheet(pkg, sst)
    new['使用说明'] = guide_sheet(pkg, sst)
    for sh in ('基础资料', '记账规则', '月度汇率', '科目表'):
        new[sh] = mirror_xml(sh)
    new['_辅助'] = aux_sheet(pkg)

    old_names = pkg.defined_names()
    old_wb = pkg.text('xl/workbook.xml')
    for part in [p for p in pkg.parts if p.startswith('xl/worksheets/')]:
        del pkg.parts[part]
    sheets_xml, rels_xml, ct_xml, titles = [], [], [], []
    for i, (name, state) in enumerate(SHEETS, 1):
        pkg.parts[f'xl/worksheets/sheet{i}.xml'] = new[name].encode('utf-8')
        st = f' state="{state}"' if state else ''
        sheets_xml.append(f'<sheet name="{esc(name)}" sheetId="{i}"{st} r:id="rId{i}"/>')
        rels_xml.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
        ct_xml.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        titles.append(f'<vt:lpstr>{esc(name)}</vt:lpstr>')
    n = len(SHEETS)
    # names
    names = []
    for nm, ls, text in old_names:
        if ls is None and nm in KEEP_NAMES:
            hidden = ' hidden="1"' if nm.startswith('流水_') else ''
            names.append(f'<definedName name="{esc(nm)}"{hidden}>{esc(text)}</definedName>')
    for nm, col in ACCOUNT_NAMES.items():
        names.append(f'<definedName name="{nm}">{ACCT_SHEET}!${col}${ACCT_FIRST}:${col}${ACCT_LAST}</definedName>')
    rng = f'{ACCT_SHEET}!$E${ACCT_FIRST}:$E${ACCT_LAST}'
    names.append(f'<definedName name="账户列表">{esc(f"{ACCT_SHEET}!$E${ACCT_FIRST}:INDEX({rng},MAX(1,IFERROR(LOOKUP(2,1/({rng}<>\"\"),ROW({rng}))-{ACCT_FIRST - 1},1)))")}</definedName>')
    names.append(f'<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">{CASH_SHEET}!$A$5:$W${CASH_LAST}</definedName>')
    names.sort(key=lambda s: re.search(r'name="([^"]+)"', s).group(1))
    wb = old_wb
    wb = re.sub(r'<sheets>.*?</sheets>', lambda m: '<sheets>' + ''.join(sheets_xml) + '</sheets>', wb, flags=re.S)
    wb = re.sub(r'<definedNames>.*?</definedNames>', lambda m: '<definedNames>' + ''.join(names) + '</definedNames>', wb, flags=re.S)
    wb = re.sub(r'activeTab="\d+"', 'activeTab="1"', wb)
    wb = re.sub(r'<mc:AlternateContent.*?</mc:AlternateContent>', '', wb, flags=re.S)     # her disk path
    pkg.set_text('xl/workbook.xml', wb)
    rels = pkg.text('xl/_rels/workbook.xml.rels')
    rels = re.sub(r'<Relationship [^>]*relationships/worksheet"[^>]*/>', '', rels)
    rels = rels.replace('</Relationships>', ''.join(rels_xml) + '</Relationships>')
    pkg.set_text('xl/_rels/workbook.xml.rels', rels)
    ct = pkg.text('[Content_Types].xml')
    ct = re.sub(r'<Override PartName="/xl/worksheets/[^"]*"[^>]*/>', '', ct)
    ct = ct.replace('</Types>', ''.join(ct_xml) + '</Types>')
    pkg.set_text('[Content_Types].xml', ct)
    app = pkg.text('docProps/app.xml')
    app = re.sub(r'<vt:i4>\d+</vt:i4>', f'<vt:i4>{n}</vt:i4>', app, count=1)
    app = re.sub(r'<TitlesOfParts>.*?</TitlesOfParts>',
                 lambda m: f'<TitlesOfParts><vt:vector size="{n}" baseType="lpstr">' + ''.join(titles) + '</vt:vector></TitlesOfParts>', app, flags=re.S)
    pkg.set_text('docProps/app.xml', app)
    pkg._load_sheet_map()
    extlink75.add_link(pkg, ENTRY)
    stats = optimize(pkg, extra={CASH_SHEET: cash_extra}, quiet=True)
    compact_sst(pkg, sst)
    return pkg, accts, renamed, stats
