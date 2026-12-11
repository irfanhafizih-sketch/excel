"""f117.py：几张新表共用的名称和公式片段（账户余额、应收、应付、可支配余额、累计利润）。"""
from openpyxl.workbook.defined_name import DefinedName

from layout117 import (JC, LR, YW, WD, LR1, LR2, LR_HELP, YW1, YW2, YW_COLS as Y, WD1, WD2, WD_COLS as W,
                       ACC1, ACC2, PARAM_ROWS as P, PI1, PI2, CAT1, CAT2)


def rng(sheet, col, r1, r2):
    return f"{sheet}!${col}${r1}:${col}${r2}"


NAMES = {
    # 数据录入右边的辅助栏
    '流水账户序': rng(LR, LR_HELP['aidx'], LR1, LR2),
    '流水日序': rng(LR, LR_HELP['day'], LR1, LR2),
    '流水净额': rng(LR, LR_HELP['net'], LR1, LR2),
    # 基础资料：参数
    '公司名称': f"{JC}!$R${P['company']}",
    '账簿启用日': f"{JC}!$R${P['start']}",
    '默认分成比例': f"{JC}!$R${P['share']}",
    '最后记录日': f"{JC}!$R${P['last']}",
    '期初可支配': f"{JC}!$R${P['open']}",
    # 基础资料：七、利润项目
    '利润项目表': rng(JC, 'U', PI1, PI2),
    '利润项目方向': rng(JC, 'V', PI1, PI2),
    '收入项目累计': rng(JC, 'X', PI1, PI2),
    '支出项目累计': rng(JC, 'Y', PI1, PI2),
    # 往来单位
    '往来名称': rng(WD, W['name'], WD1, WD2),
    '往来类型': rng(WD, W['type'], WD1, WD2),
    '往来期初应收': rng(WD, W['ar0'], WD1, WD2),
    '往来期初应付': rng(WD, W['ap0'], WD1, WD2),
    '往来约定': rng(WD, W['agreed'], WD1, WD2),
    '往来首个': rng(WD, W['first'], WD1, WD2),
    '往来比例': rng(WD, W['rate'], WD1, WD2),
    '期初应收合计': f"{WD}!$B$3",
    '期初应付合计': f"{WD}!$D$3",
    # 业务明细的辅助栏
    '业务类型码': rng(YW, Y['tc'], YW1, YW2),
    '业务对象序': rng(YW, Y['pidx'], YW1, YW2),
    '业务项目序': rng(YW, Y['iidx'], YW1, YW2),
    '业务金额': rng(YW, Y['amtu'], YW1, YW2),
    '业务日序': rng(YW, Y['day'], YW1, YW2),
    '业务应收': rng(YW, Y['dar'], YW1, YW2),
    '业务应付': rng(YW, Y['dap'], YW1, YW2),
    '业务收入': rng(YW, Y['inc'], YW1, YW2),
    '业务支出': rng(YW, Y['exp'], YW1, YW2),
    '业务利息收入': rng(YW, Y['intin'], YW1, YW2),
    '业务利息支出': rng(YW, Y['intout'], YW1, YW2),
    '业务月键': rng(YW, Y['ym'], YW1, YW2),
    '业务键': rng(YW, Y['key'], YW1, YW2),
    '业务核对': rng(YW, Y['hint'], YW1, YW2),
}


def check_name(n):
    """名称不能像储存格（WPS 会改名，用到的公式全部坏掉）。"""
    import re
    assert not re.fullmatch(r'[A-Za-z]{1,3}\d+', n), n
    assert not re.fullmatch(r'[RrCc]\d*', n), n


def add_names(wb):
    for n, ref in NAMES.items():
        check_name(n)
        assert n not in wb.defined_names, n
        wb.defined_names[n] = DefinedName(n, attr_text=ref)


# ---------------------------------------------------------------- 公式片段（x 是一个日期的式子）
def acc_bal(x):
    """所有账户 x 那天结束时的余额合计：有名称的账户的期初（启用日期空着或不晚于 MAX(x,账簿启用日)）＋到 x 为止的流水净额。"""
    return (f'SUMIFS(账户期初,账户表,"<>",账户启用,"<="&MAX({x},账簿启用日),账户启用,"<>")'
            f'+SUMIFS(账户期初,账户表,"<>",账户启用,"")+SUMIFS(流水净额,流水日序,"<="&{x},流水日序,">0")')


def acc_bal_k(k, x):
    """第 k 个账户 x 那天结束时的余额。"""
    return (f'IF(OR(INDEX(账户启用,{k})="",INDEX(账户启用,{k})<=MAX({x},账簿启用日)),N(INDEX(账户期初,{k})),0)'
            f'+SUMIFS(流水净额,流水账户序,{k},流水日序,"<="&{x},流水日序,">0")')


def ar(x):
    return f'期初应收合计+SUMIFS(业务应收,业务日序,"<="&{x},业务日序,">0")'


def ap(x):
    return f'期初应付合计+SUMIFS(业务应付,业务日序,"<="&{x},业务日序,">0")'


def avail(x):
    return f'ROUND({acc_bal(x)}+{ar(x)}-({ap(x)}),2)'


def cum(x):
    return f'ROUND(SUMIFS(业务收入,业务日序,"<="&{x},业务日序,">0")-SUMIFS(业务支出,业务日序,"<="&{x},业务日序,">0"),2)'


def day_type(t, x):
    """x 那天这个类型的金额（本金）。"""
    return f'SUMIFS(业务金额,业务类型码,{t},业务日序,{x})'


def day_pl(x):
    return f'ROUND(SUMIFS(业务收入,业务日序,{x})-SUMIFS(业务支出,业务日序,{x}),2)'


def sel_day(cell):
    """看哪一天：空着＝最后一笔记录那天（还没有记录＝账簿启用日）。"""
    return f'IF({cell}="",IF(最后记录日>0,最后记录日,账簿启用日),INT({cell}))'
