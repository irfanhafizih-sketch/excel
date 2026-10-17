import sys, datetime as dt
sys.path.insert(0, sys.argv[1])
from entry import extract, migrate, build_entry
from report import build_report
d = migrate(extract(sys.argv[2]))
wb = build_entry(d)
D = dt.datetime
dp, jc, zw, zj, bz, xs, db = (wb[n] for n in ['店铺仓库', '基础资料', '粘贴_账务明细', '资金台帐', '保证金台账', '销售出库', '仓库调拨'])
for c, v in zip('ABCD', ['店铺02', '拼多多', '仓库2', '营业中']): dp[f'{c}7'] = v
for c, v in zip('ABC', ['店铺02', '平台余额', 5000]): jc[f'{c}9'] = v
rows = {
    479: dict(H='店铺02', A='999901-000000000000001', B=D(2026, 9, 18, 10), C=1000, D=0, E='交易收入', F='-', G='0010002|交易收入-订单收入'),
    480: dict(A='999901-000000000000001', B=D(2026, 9, 18, 10), C=0, D=-6, E='技术服务费', F='-', G='0030002|技术服务费-基础技术服务费'),
    481: dict(B=D(2026, 9, 20, 9), C=0, D=-500, E='提现', F='提现申请', G='0080001|提现-提现'),
    483: dict(A='#支出合计：2笔-506元'), 484: dict(A='#收入合计：1笔1000元'), 485: dict(A='#总计：494元'),
    486: dict(A='#导出时间：2026-10-14 10:36:33'),
    487: dict(A='999902-000000000000002', B=D(2026, 9, 19), C=200, D=0, E='交易收入', F='-', G='0010002|交易收入-订单收入'),
}
for r, vals in rows.items():
    for c, v in vals.items(): zw[f'{c}{r}'] = v
zrows = [
    (5, dict(A=D(2026, 9, 20), B='店铺02', C='内部转账', I=500, J='招商银行')),
    (6, dict(A=D(2026, 9, 10), B='招商银行', C='店铺保证金', F='店铺02', I=2000)),
    (7, dict(A=D(2026, 9, 12), B='招商银行', C='费用支出', E='房租', I=3000)),
    (8, dict(A=D(2026, 9, 12), B='招商银行', C='费用支出', E='多多推广/广告', F='店铺02', I=800)),
]
for r, vals in zrows:
    for c, v in vals.items(): zj[f'{c}{r}'] = v
for r, vals in [(4, dict(A=D(2026, 9, 1), B='店铺01', C='店铺保证金', D='期初', E=1000)),
                (5, dict(A=D(2026, 9, 25), B='店铺02', C='店铺保证金', D='扣款', E=200, F='违规罚款'))]:
    for c, v in vals.items(): bz[f'{c}{r}'] = v
P = '华硕无双M3452UA8845 16+512银色（原封）'
for c, v in dict(A=105, B='店铺02客户（拼多多）', C='2026-09-21 10:00:00', D='销售-销售出库单', E='PXX-TEST', G='仓库2', H=P, J=1, M=1000, N='店铺02').items():
    xs[f'{c}108'] = v
for c, v in dict(A=D(2026, 9, 5), B='DB-TEST', C=P, D=2, E='数码港1210', F='仓库2').items():
    db[f'{c}4'] = v
build_report(wb, ext=False)
wb.save(sys.argv[3])
print('saved')
