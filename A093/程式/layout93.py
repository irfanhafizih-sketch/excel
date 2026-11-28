"""A093 惠州弛得开服饰 — 供应商来货对账：录入本的表名、容量、栏位。每张清单：第 1 列标题、第 2 列说明、第 3 列表头、资料从第 4 列（R0）。
栏位是 (key, 表头) 清单，字母按顺序给，隐藏的辅助栏在看得见的栏后面（空一栏）。

口径（照她的《供应商汇总表》：一家供应商一张对账单，月底汇总；不跟付款、不跟发票）：
- 【进货明细】一笔来货一行（退货、扣款写负数）：日期、供应商、单号、款号、品名/规格、颜色、条数/件数、数量、结算数量（淡绿＝数量，
  空差、扣损了才改）、单位、单价、金额（淡绿＝结算数量×单价，四舍五入到分；对方的单子金额不一样就直接改）、备注。
- 这一行算不算（ok）：日期对、供应商在【供应商】表里、金额是数字，三样都有才算；红字的行不算，改好就算。
- 报表本按「供应商＋日期」找：键＝供应商序×1E10＋日期×1E5＋第几行（同一家按日期、再按录的先后排），起止日期＝键的范围。
- 税额＝对账金额×税点（【供应商】填的税点，四舍五入到分），含税金额＝对账金额＋税额（照她汇总表的「税点、税额、当月应付货款」）。
A093_SMALL=1：开发用的小容量（跑得快，不能交付）。"""
import os

SMALL = os.environ.get('A093_SMALL') == '1'

CO = 'A093'
ENTRY_FILE = f'{CO}-1_录入本.xlsx'
REPORT_FILE = f'{CO}-2_报表本.xlsx'
COMPANY = '惠州弛得开服饰有限公司'

GD = '填写说明'
JC = '基础资料'
GY = '供应商'
JH = '进货明细'
MSG = '提示文字'
ENTRY_SHEETS = [GD, JC, GY, JH, MSG]

R0 = 4
N_GY = 30 if SMALL else 500           # 供应商
N_JH = 300 if SMALL else 30000        # 进货明细（一年大约 2 万行：她 10 月 1,677 行）
GY1 = R0 + N_GY - 1
JH1 = R0 + N_JH - 1
N_XM, N_WAY, N_UNIT = 60, 20, 60      # 基础资料：项目、结算方式、单位
assert N_JH < 100000                  # 键里第几行占 5 位
KEY_S, KEY_D = 10 ** 10, 10 ** 5      # 键＝供应商序×1E10＋日期×1E5＋第几行
D_MIN, D_MAX = 36526, 73415           # 2000-01-01 ～ 2100-12-31（这之外的日期算填错）
AMT_TOL = 1                           # 金额跟 结算数量×单价 差这么多以上就提醒（对方按单抹到元的差不到 1 元）


def _letters(n, start=1):
    out = []
    for i in range(start, start + n):
        s_, k = '', i
        while k:
            k, rem = divmod(k - 1, 26)
            s_ = chr(65 + rem) + s_
        out.append(s_)
    return out


def col_no(letter):
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def cols_of(spec, start=1, gap_before=None):
    """(key, header) list -> {key: column letter}; gap_before = the first hidden key (one empty column is left before it)"""
    out, c = {}, start
    for k, _ in spec:
        if k == gap_before:
            c += 1
        out[k] = _letters(1, c)[0]
        c += 1
    return out


def hidden_after(spec, first):
    keys = [k for k, _ in spec]
    return keys[keys.index(first):]


# ---------------------------------------------------------------- 基础资料（① 设置在 A:B，② 项目 D:E，③ 结算方式 G，④ 单位 I）
SET = dict(name=5, maker=6, foot=7)
SET_LABELS = {'name': '公司名称（报表、对账单抬头）', 'maker': '制单人（对账单下面的签名）',
              'foot': '对账单下面的说明（空着就不印）'}
XM0, WAY0, UNIT0 = 5, 5, 5            # 清单从第 5 列（第 4 列表头）
XM1, WAY1, UNIT1 = XM0 + N_XM - 1, WAY0 + N_WAY - 1, UNIT0 + N_UNIT - 1
HC_LABEL, HC = 'K', 'L'               # 隐藏的辅助格：标签、值（第 5 列起）
HC_ITEMS = ['最后记录日', '最早记录日', '进货笔数', '进货红字', '进货注意', '供应商红字', '供应商家数', '项目个数']

# ---------------------------------------------------------------- 供应商
GY_SPEC = [('seq', '序号'), ('name', '供应商名称★\n（进货明细选这个，\n名称不能重复）'), ('item', '项目\n（她汇总表的分类）'),
           ('tax', '税点\n（7% 或 0.07；\n不加税空着）'), ('way', '结算方式'), ('payee', '收款单位（户名）'), ('acct', '账号'),
           ('bank', '开户行'), ('contact', '联系人'), ('phone', '电话'), ('note', '备注'), ('tip', '这一行的问题'),
           ('key', '名称(用)'), ('first', '第一个'), ('ok', '有效'), ('taxv', '税点(用)')]
GYc = cols_of(GY_SPEC, gap_before='key')
GY_HIDDEN = hidden_after(GY_SPEC, 'key')
GY_INPUT = ['name', 'item', 'tax', 'way', 'payee', 'acct', 'bank', 'contact', 'phone', 'note']

# ---------------------------------------------------------------- 进货明细
JH_SPEC = [('date', '日期★'), ('sup', '供应商★\n（跟【供应商】的\n名称一样）'), ('doc', '单号\n（送货单、\n销售单号）'), ('style', '款号'),
           ('name', '品名 / 规格'), ('color', '颜色 / 色号'), ('pcs', '条数 / 件数\n（匹、卷、包…）'), ('qty', '数量\n（送货、开单）'),
           ('sqty', '结算数量\n（淡绿＝数量；\n空差、扣损了改）'), ('unit', '单位'), ('price', '单价'),
           ('amt', '金额★\n（淡绿＝结算数量×单价；\n退货、扣款写负数）'), ('note', '备注'), ('tip', '这一行的问题'),
           ('du', '日期(用)'), ('s', '供应商序'), ('ok', '算不算'), ('key', '键'), ('mk', '月键'), ('err', '红字')]
JHc = cols_of(JH_SPEC, gap_before='du')
JH_HIDDEN = hidden_after(JH_SPEC, 'du')
JH_INPUT = ['date', 'sup', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'unit', 'price', 'note']
JH_CALC = ['sqty', 'amt']             # 淡绿：默认公式，可以直接改
