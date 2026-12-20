"""The lines of the 营业利润表 (her format), shared by the entry book (历史数据 ②) and the report book."""
from layout89 import PL_EXP_ITEMS

# (key, label, kind): kind 'sum' lines add up the leaves listed after them until the next 'sum' line of the same level
PL_LINES = ([('rev', '营业收入', 'sum'), ('sales', '销售收入', 'leaf'), ('rebate', '营业返利', 'leaf'), ('oinc', '其他收入', 'leaf'),
             ('cost', '营业成本', 'sum'), ('mat', '物料成本', 'leaf'), ('dist', '配送成本', 'leaf'), ('rpt', '返点成本', 'leaf'),
             ('exp', '营业费用', 'sum')]
            + [(f'e{i + 1}', n, 'leaf') for i, n in enumerate(PL_EXP_ITEMS)]
            + [('profit', '利润总额（亏损以“-”号填列）', 'total')])
PL_KEYS = [k for k, _l, _t in PL_LINES]
PL_HIST = [(k, l) for k, l, t in PL_LINES if t == 'leaf']
GROUPS = {'rev': ['sales', 'rebate', 'oinc'], 'cost': ['mat', 'dist', 'rpt'],
          'exp': [f'e{i + 1}' for i in range(len(PL_EXP_ITEMS))]}
EXP_KEY = {n: f'e{i + 1}' for i, n in enumerate(PL_EXP_ITEMS)}
