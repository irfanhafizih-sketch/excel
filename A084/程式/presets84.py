"""A084: what the template comes with (the customer and supplier from her screenshots; accounts and 费用项目 to start from)."""

COMPANY = ''                                     # 公司名称：她没给，空着

ACCOUNTS = [  # name, type, 期初余额, 账号, 备注
    ('公户', '公户', None, None, '对公账户'),
    ('老板私户', '私户', None, None, '老板个人银行卡（替公司收付的）'),
    ('现金', '现金', None, None, None),
    ('微信', '微信', None, None, None),
]

ITEMS = [  # 费用项目（资金台帐「费用项目」下拉；不做利润表，只是分类、筛选、资金汇总用）
    ('房租', None), ('水电费', None), ('工资', None), ('运费', '送货、快递、物流'), ('外协加工费', None), ('辅料杂费', '胶水、包边料、刀片等'),
    ('设备维修', None), ('办公费', None), ('业务招待', None), ('差旅交通', '油费、过路费'), ('税费', None), ('手续费', '银行手续费'),
    ('借款', '借进来的钱'), ('还借款', None), ('老板投入', None), ('老板取用', None), ('其他收入', '卖废料等'), ('其他支出', None),
]

CUSTOMERS = [  # 客户名称, 开票名称, 结算方式, 默认要发票
    ('山东千为', None, None, None),
]

SUPPLIERS = [  # 供应商名称, 开票名称, 结算方式, 默认要发票
    ('欧通', None, None, None),
]
