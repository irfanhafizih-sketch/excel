"""presets117.py：预填的流水收支类别、利润项目（投资公司）。"""
import datetime

FLOW_CATS = [
    ('收到借款/投资款', '收入'), ('收回借款', '收入'), ('利息收入', '收入'), ('利润分成', '收入'), ('业务收入', '收入'),
    ('其他收入', '收入'),
    ('借出款/垫款', '支出'), ('发工资（垫款）', '支出'), ('归还借款', '支出'), ('利息支出', '支出'), ('手续费', '支出'),
    ('办公费', '支出'), ('其他支出', '支出'),
    ('内部转账', '内部转账'),
]

PROFIT_ITEMS = [
    ('业务收入', '收入'), ('服务费收入', '收入'), ('其他收入', '收入'),
    ('手续费', '支出'), ('办公费', '支出'), ('代办费', '支出'), ('工资社保', '支出'), ('差旅交通', '支出'),
    ('业务招待', '支出'), ('税费', '支出'), ('其他支出', '支出'),
]

ACCOUNT_TYPES = ['银行', '现金', '微信', '支付宝', '个人卡', '其他']


def blank(start=datetime.date(2026, 12, 1)):
    d = datetime.datetime(start.year, start.month, start.day)
    me = datetime.datetime(start.year, start.month, 28)
    return dict(company='', start=d, share=0.8, accounts=[], flow_cats=FLOW_CATS, profit_items=PROFIT_ITEMS,
                parties=[], flows=[], biz=[], views={}, report_dates=(d, me, d, start.year))
