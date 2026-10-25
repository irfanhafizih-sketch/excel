"""Her report book reading the cash sheet and the accounts from A075-3_资金台帐 (a second external link, [2]),
with the INDEX ranges rewritten and the home page, checks and guide talking about three books."""
import re

from layout75 import ACCT_FIRST, ACCT_LAST, ACCT_SHEET, CASH, CASH_SHEET
from xml75 import CELL_RE, F_RE, SST, cell_text, edit_cells, esc, unesc
import extlink75

CASHB = '「A075-3_资金台帐」'

TEXTS = {
    '首页': {
        'A2': '💡 这本是报表本：只看不录。数从同一个文件夹里的「A075-1_录入本」和' + CASHB + '取（先把那两本存盘，再打开这本点'
              '「启用内容 / 更新」）。黄格子改报表年度、月份，所有账簿、报表、凭证打印都跟着变。期初只补了三个资金账户（美元现金 '
              '100105、人民币 101202、FBC银行 100210），新加的 FBC美元银行（100211）、FIRST CAPITAL BANK（100212）期初还没填；'
              '2025 年底其他科目的余额也还没填，差额先放在 310499「期初差额待核」。',
        'B16': '① 设置层 —— 在「A075-1_录入本」里改（资金账户在' + CASHB + '；这本里是隐藏的取数表）',
        'F17': '参数 · 项目/业务 · 往来单位 · 物料档案（资金账户在' + CASHB + '【资金账户】）',
        'B21': '② 录入层 —— 资金收付在' + CASHB + '录，其他在「A075-1_录入本」录（这本里是隐藏的取数表）',
        'E22': '在资金台帐填',
        'F22': '★ 资金台帐：5 个资金账户的每一笔收付款（在' + CASHB + '），自动出凭证',
        'B56': '① 平时：资金收付在' + CASHB + '录；购进（采购入库）、黄金销售（销售结算）、领用、冶炼登记、工资、设备卡片在'
               '「A075-1_录入本」录。',
        'B57': '② 看账前：先把资金台帐、录入本存盘，再打开这本点「启用内容」或「更新」；看上面那行「数据来自资金台帐：流水 N 笔，'
               '最后一笔 …」对不对。',
        'B61': '⑥ ✗ 要回资金台帐或录入本去改（这本里改了不算，下次更新会被盖掉）；⚠ 只是提醒。',
    },
    '使用说明': {
        'B4': '这本是「报表本」：只看不录。凭证、账簿、三张报表、经营报表……都从同一个文件夹里的「A075-1_录入本」和' + CASHB +
              '自动取数（资金收付和资金账户在资金台帐，其他在录入本）。',
        'B5': '这本里只有「看哪个月、哪个科目、哪个账户」这种黄格子（【首页】的报表年度、月份，【明细账】的科目……）。别的格子别填：'
              '填了也回不到录入本、资金台帐，下次更新就被盖掉。',
        'B7': '① 先把录入本、资金台帐存盘（存完可以关掉）。② 打开这本，上面出现黄条「安全警告 / 已禁用外部链接」就点「启用内容」'
              '（WPS 点「更新」或「启用」）。③ 看【首页】那一行「数据来自资金台帐：流水 N 笔，最后一笔 …」，笔数、日期对得上就是最新的。',
        'B8': '三本放在同一个文件夹里，文件名别改（A075-1_录入本.xlsx、A075-2_报表本.xlsx、A075-3_资金台帐.xlsx）。',
        'B9': '改了录入本或资金台帐的名字、挪了地方、从微信另存多出「(1)」：这本还是旧数。点「数据 → 编辑链接 → 更改源」，选现在那本，'
              '再点「更新」。',
        'B10': '这本别跟录入本、资金台帐同时开着录（同时开着，每录一格都要等这本算一遍，又会卡）。',
        'B12': '【首页】黄格子改报表年度、月份 → 先看【数据校验】：✗ 要回资金台帐或录入本去改，⚠ 看一眼就行 → 再看【凭证汇总】'
               '【科目余额表】【资产负债表】【利润表】。',
        'B16': '1–6 月的流水是从你的资金台帐导进来的。期初只补了三个资金账户（美元现金 100105、人民币 101202、FBC银行 100210），'
               '新加的 FBC美元银行（100211）、FIRST CAPITAL BANK（100212）期初还没填；2025 年底其他科目的余额也还没填，差额先放在'
               '【科目表】310499「期初差额待核」，所以科目余额表、资产负债表是平的；拿到 2025 年底的余额表后在录入本【科目表】M 列'
               '补上（资金账户的期初在资金台帐【资金账户】也要填一样的数），把 310499 清成 0。',
    },
    '数据校验': {
        'D5': '到' + CASHB + '【现金流水总表】最右边「核对」列筛选 ✗，按提示改（✗ 的行不生成凭证）',
        'D37': CASHB + '【资金账户】「对应科目」',
    },
}

FORMULA_TEXTS = {   # (sheet, cell): [(old, new)] inside formulas
    ('首页', 'B12'): [('数据来自录入本：流水 ', '数据来自资金台帐：流水 '),
                     ('（跟录入本对不上：先把录入本存盘，再在这本点「更新」）', '（跟资金台帐对不上：先把资金台帐存盘，再在这本点「更新」）')],
}

CHECK_ROW = 47   # 数据校验: the fund book's own layout check
CHECK = ('IF(' + f'[2]{ACCT_SHEET}!$B$12' + '="","✗ 取不到资金台帐的检查结果：这本还没「更新」，或者资金台帐不在同一个文件夹、改了名字",'
         'IF(LEFT(' + f'[2]{ACCT_SHEET}!$B$12' + ',1)="✗","✗ 资金台帐"&MID(' + f'[2]{ACCT_SHEET}!$B$12' + ',2,300),'
         '"√ 资金台帐表头没挪"))')
CHECK_HOW = ('报表本按位置从资金台帐取数：资金台帐【现金流水总表】【资金账户】表头上面插删了行、或者插删了列，这里的数就错位了——'
             '回资金台帐按【资金账户】左边的检查改回来，存盘，再回这本点「更新」。「取不到」：三本放同一个文件夹、别改文件名，再点「更新」'
             '（WPS：启用内容 / 更新链接；还不行就「数据 → 编辑链接 → 更改源」选资金台帐）')


def relink(pkg):
    """the cash mirror and the account columns read [2] (the fund book); returns the link number"""
    n = extlink75.add_link(pkg, CASH)
    assert n == 2, n
    x = pkg.sheet_xml(CASH_SHEET)
    k = x.count(f'[1]{CASH_SHEET}!')
    pkg.set_sheet_xml(CASH_SHEET, x.replace(f'[1]{CASH_SHEET}!', f'[{n}]{CASH_SHEET}!'))

    moved = [0]

    def acct(m):
        c, r = m.group(1), int(m.group(2))
        if c in 'DEFGHIJKLM' and len(c) == 1 and 4 <= r <= ACCT_LAST and '[1]基础资料!' in (m.group(4) or ''):
            moved[0] += 1
            return m.group(0).replace('[1]基础资料!', f'[{n}]{ACCT_SHEET}!')
        return m.group(0)
    pkg.set_sheet_xml('基础资料', CELL_RE.sub(acct, pkg.sheet_xml('基础资料')))
    return n, k, moved[0]


def texts(pkg):
    sst = SST(pkg)
    for sh, cells in TEXTS.items():
        x = pkg.sheet_xml(sh)
        for ref in cells:
            assert cell_text(x, ref, sst) is not None, (sh, ref)
        pkg.set_sheet_xml(sh, edit_cells(x, {ref: dict(text=t) for ref, t in cells.items()}, sst))
    for (sh, ref), pairs in FORMULA_TEXTS.items():
        x = pkg.sheet_xml(sh)
        m = re.search(rf'<c r="{ref}"[^>]*>.*?</c>', x, re.S)
        cell = m.group(0)
        new = cell
        for a, b in pairs:
            assert esc(a) in new, (sh, ref, a)
            new = new.replace(esc(a), esc(b))
        pkg.set_sheet_xml(sh, x.replace(cell, new))
    # the account picker of 记账底稿 and its old value
    x = pkg.sheet_xml('记账底稿')
    x = x.replace('prompt="选账户（美元 / 人民币 / FBC）；空着＝美元账户"',
                  'prompt="选账户（美元现金 / 人民币 / FBC银行 / FBC美元银行 / FIRST CAPITAL BANK）；空着＝第一个账户（美元现金）"')
    x = x.replace('error="请从下拉里选；清单在【基础资料】" promptTitle="提示" prompt="选账户',
                  'error="请从下拉里选；清单在资金台帐【资金账户】" promptTitle="提示" prompt="选账户')
    if cell_text(x, 'C3', sst) == '美元':
        x = edit_cells(x, {'C3': dict(text='美元现金')}, sst)
    pkg.set_sheet_xml('记账底稿', x)
    # 数据校验: one more row for the fund book, and the totals that count the rows
    x = pkg.sheet_xml('数据校验')
    row = re.search(rf'<row r="{CHECK_ROW - 1}"[^>]*>.*?</row>', x, re.S).group(0)
    styles = {c: re.search(rf'<c r="{c}{CHECK_ROW - 1}" s="(\d+)"', row).group(1) for c in 'ABCD'}
    ht = re.search(r' ht="([\d.]+)"', row)
    x = edit_cells(x, {f'A{CHECK_ROW}': dict(num=CHECK_ROW - 4, style=styles['A']),
                       f'B{CHECK_ROW}': dict(text='资金台帐：表头没挪（取资金台帐【资金账户】的检查）', style=styles['B']),
                       f'C{CHECK_ROW}': dict(formula=CHECK, fs=True, style=styles['C']),
                       f'D{CHECK_ROW}': dict(text=CHECK_HOW, style=styles['D'])}, sst)
    if ht:
        x = re.sub(rf'<row r="{CHECK_ROW}"', f'<row r="{CHECK_ROW}" ht="{ht.group(1)}" customHeight="1"', x, count=1)
    x = x.replace('C5:C46', f'C5:C{CHECK_ROW}')
    x = re.sub(r'<dimension ref="A1:D46"/>', f'<dimension ref="A1:D{CHECK_ROW}"/>', x)
    pkg.set_sheet_xml('数据校验', x)
    x = pkg.sheet_xml('首页')
    x = x.replace('数据校验!$C$5:$C$46', f'数据校验!$C$5:$C${CHECK_ROW}')
    pkg.set_sheet_xml('首页', x)
    sst.save()


def build_report(path):
    """her report book, rewritten and relinked: (Pkg, stats)"""
    from xml75 import Pkg
    from opt75 import optimize
    pkg = Pkg(path)
    stats = optimize(pkg, quiet=True)
    n, k, moved = relink(pkg)
    texts(pkg)
    stats.update(cash_refs=k, account_cells=moved)
    return pkg, stats
