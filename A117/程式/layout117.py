"""layout117.py：A117 投资公司资金台帐（在她传的「资金台帐报表」上改，一本 Excel）的表名、位置、栏位。

核算口径（2026-12-11 需求）：
  · 公司还没有银行账户，钱在别人那里，现在都记成借款。资金账户（基础资料，预留 30 个）＝钱实际在哪里；
    【数据录入】＝账户的流水（原来那张，汇报表等照旧从它算）；【业务明细】＝这笔钱是什么业务：
    借出／收回（应收）、借入／归还（应付）、利息收入／利息支出、项目利润（被投资方分给我们的，挂在对方的应收上）、
    经营收入／经营支出。利润只从【业务明细】算（流水的收支不算利润）。
  · 收回、归还可以连本带息一行记：金额＝本金，利息另一栏（利息算利润）。
  · 公司可支配余额＝各账户余额合计＋应收（借给别人还没收回）－应付（欠别人还没还）。
    今天的可支配余额＝昨天的可支配余额＋今天的利润；不相等就是流水和业务明细有一边没记对（每日账簿、流水汇总的「差额」）。
  · 被投资方：垫款、每个月给对方发的工资都记「借出」；对方有利润时，我们分到的（默认 80%）记「项目利润」挂在对方的应收上，
    收到钱或者扣垫款时记「收回」。
"""
import datetime

BOOK = 'A117_资金台帐报表.xlsx'

# ---- 原来的表（保留）
SJ = '使用说明'
JC = '基础资料'
LR = '数据录入'
HB = '汇报表'
YD = '月度汇报表'
FL = '收支分类报表'
SZ = '收支报表'
RY = '任意时间段收支报表'
ZM_OLD = '现金'
ZM = '账户明细'            # 原来的「现金」账户子表，B2 选账户

# ---- 新加的表
SY = '首页'
WD = '往来单位'
YW = '业务明细'
RZ = '每日账簿'
LS = '流水汇总'
WL = '往来款台账'
MX = '往来明细'
LB = '利润表'

ORDER = [SY, SJ, JC, WD, LR, YW, RZ, LS, WL, MX, LB, HB, YD, FL, SZ, RY, ZM]

# ---- 数据录入（原来的，第 5～5004 行）＋右边隐藏的辅助栏
LR1, LR2 = 5, 5004
LR_HELP = {'aidx': 'R', 'day': 'S', 'net': 'T'}       # 账户序、日序、净额（Q 空一栏）

# ---- 基础资料（原来的）
ACC1, ACC2 = 5, 34                                     # 账户档案 B～F（30 个）
CAT1, CAT2 = 5, 44                                     # 收支类别 H～I
CUS1, CUS2 = 5, 204                                    # 客户 K、供应商 M
PRJ1, PRJ2 = 5, 54                                     # 项目 O
# 参数 Q～S：原来的 5 管理年度、6 本位币；7 起是这次的
PARAM_ROWS = {'year': 5, 'cur': 6, 'company': 7, 'start': 8, 'share': 9, 'last': 10, 'open': 11}
# 七、利润项目（业务明细的经营收入、经营支出分到哪一项）U～W，隐藏 X、Y
PI1, PI2 = 5, 44
PI_ROWS = 25                                           # 利润表②每个方向最多列几项

# ---- 往来单位
WD1, WD2 = 5, 304
WD_COLS = {'no': 'A', 'name': 'B', 'type': 'C', 'ar0': 'D', 'ap0': 'E', 'agreed': 'F', 'share': 'G', 'note': 'H',
           'hint': 'I', 'first': 'K', 'rate': 'L'}
PARTY_TYPES = ['投资人', '被投资方', '借款人', '其他']

# ---- 业务明细
YW1, YW2 = 5, 5004
YW_COLS = {'no': 'A', 'date': 'B', 'type': 'C', 'party': 'D', 'item': 'E', 'amt': 'F', 'int': 'G', 'their': 'H',
           'memo': 'I', 'note': 'J', 'hint': 'K',
           'tc': 'M', 'pidx': 'N', 'iidx': 'O', 'amtu': 'P', 'intu': 'Q', 'day': 'R', 'dar': 'S', 'dap': 'T',
           'inc': 'U', 'exp': 'V', 'intin': 'X', 'intout': 'Y', 'ym': 'Z', 'key': 'AA'}
TYPES = ['借出', '收回', '借入', '归还', '利息收入', '利息支出', '项目利润', '经营收入', '经营支出']
T_LEND, T_BACK, T_BORROW, T_REPAY, T_INTIN, T_INTOUT, T_PROFIT, T_OPIN, T_OPOUT = range(1, 10)
NEED_PARTY = (T_LEND, T_BACK, T_BORROW, T_REPAY, T_PROFIT)

# ---- 每日账簿（选一个月，一天一行）
RZ_H, RZ1, RZ_T = 5, 6, 37                             # 表头、第 1 天、本月合计
RZ_COLS = ['date', 'acc_in', 'acc_out', 'acc_bal', 'lend', 'profit', 'back', 'ar', 'borrow', 'repay', 'ap',
           'avail', 'prev', 'inc', 'exp', 'pl', 'diff', 'cum', 'check']

# ---- 流水汇总（选一个月：账户一行，每天三栏 收／支／余额）
LS_H, LS1, LS2, LS_T = 5, 7, 36, 37                    # 表头两行（5、6）、账户 30 行、合计
LS_C0 = 3                                              # 第 1 天从 C 栏起，每天 3 栏
LS_X = ['ar', 'ap', 'avail', 'prev', 'pl', 'diff', 'cum']   # 合计下面的往来、利润、核对
LS_X1 = 39

# ---- 往来款台账（每个往来对象一行，跟往来单位同一个顺序）
WL_H, WL_T, WL1 = 5, 6, 7

# ---- 往来明细（选一个对象）
MX_H, MX_T, MX_B, MX1, MX_N = 5, 6, 7, 8, 300

# ---- 利润表
LB_H, LB1 = 5, 6                                       # ① 按月：第 6～17 行，18 全年
LB2_0 = 21                                             # ② 按项目


def ym_of(d):
    return d.year * 100 + d.month


EPOCH = datetime.date(1899, 12, 30)


def serial(d):
    return (d - EPOCH).days
