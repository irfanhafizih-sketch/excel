"""File names, the five fund accounts, and what the fund book reads from the entry book."""

ENTRY = 'A075-1_录入本.xlsx'
REPORT = 'A075-2_报表本.xlsx'
CASH = 'A075-3_资金台帐.xlsx'

CASH_SHEET = '现金流水总表'
ACCT_SHEET = '资金账户'
CASH_FIRST, CASH_LAST = 6, 3965          # data rows of the cash sheet (same in the report's mirror)
ACCT_FIRST, ACCT_LAST = 5, 24             # account rows (资金账户 D:M, same addresses as the old 基础资料 D:M)

# the five accounts: her three in her order (old = the name in her file; its opening balances, subject and note are
# kept and its rows in the cash sheet are renamed), then the two new ones (bank / currency / subject / note from here).
# Her order stays because the month-end revaluation and the account report work account by account in this order.
ACCOUNTS = [
    dict(name='人民币', old='人民币'),
    dict(name='美元现金', old='美元'),
    dict(name='FBC银行', old='FBC'),
    dict(name='FBC美元银行', bank='FBC', currency='USD', subject='100211',
         note='FBC 银行美元户（新加的账户：期初余额待填）'),
    dict(name='FIRST CAPITAL BANK', bank='FIRST CAPITAL BANK', currency='USD', subject='100212',
         note='新加的账户：币种先按美元，期初余额待填'),
]

# subjects for the new accounts, appended to 科目表 (code, name, currency)
NEW_SUBJECTS = [('100211', 'FBC（美元）结算账户', 'USD'), ('100212', 'FIRST CAPITAL BANK', 'USD')]

# what the fund book mirrors from the entry book, at the same addresses: (sheet, first col, first row, last col, last row)
MIRRORS = [
    ('基础资料', 'B', 5, 'B', 29),        # parameters (公司名称, 本位币, 起始月份, 启用日 …)
    ('基础资料', 'P', 5, 'P', 44),        # 项目/业务
    ('基础资料', 'S', 5, 'S', 304),       # 往来单位
    ('基础资料', 'U', 5, 'U', 304),       # 实收资本明细
    ('记账规则', 'B', 5, 'F', 84),        # 收支类别: 属性, 收入科目, 支出科目, 启用日前科目
    ('记账规则', 'AO', 5, 'AO', 84),      # 二级明细对照: 科目
    ('记账规则', 'AQ', 5, 'AQ', 84),      #               键
    ('月度汇率', 'B', 5, 'I', 5),         # currency header
    ('月度汇率', 'A', 6, 'I', 37),        # months and the rates she types
    ('月度汇率', 'K', 6, 'R', 37),        # 记账汇率
    ('科目表', 'A', 5, 'A', 454),         # 编码
    ('科目表', 'K', 5, 'L', 454),         # 全称, 末级
    ('科目表', 'O', 5, 'O', 454),         # 下拉用（编码 名称）
]

# names the fund book defines (besides the ones copied from the entry book unchanged)
ACCOUNT_NAMES = {'账户名': 'E', '账户银行': 'F', '账户币种': 'G', '账户期初': 'H', '账户期初本位': 'I', '账户科目': 'J'}
