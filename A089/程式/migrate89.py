"""Move her 2026 data (A089/原版/2026-11-20/) into the A089 entry book — only for that upload (extract89 asserts the files).

开账 2026-11-01. The opening is her 资金状况汇总表（截至2026年10月31日）: every line goes into 基础资料（账户期初）、期初应收、
期初库存 or 期初余额, so 资金合计 1,040,612.03 － 负债合计 1,115,281.11 ＝ −74,669.08 like hers.
- 期初应收: her 未回款-发 (公司、业务、非药; the two 以上暂时忽略 rows and 调拨未平账 kept out, like her 资金状况) one row per item;
  what her 资金状况 has more by 商业 goes in one row on that 商业 (沧县: 11 月初已经回款、没在未回款表里的), 承德 by 业务员 (their
  11 月交的 10 月底价货款), 天津安泰、张恒春直发返利 one row each. Items with an 业务员 work out their 高开 (暂扣 at 开账).
- 期初库存: the 11/1 期初数量 of her 11月商业销售流向 (沧县药材、承德润华、冀德) × 进货价; her 资金状况 is 37,845.75 (沧县) and
  524.11 (承德) more: 23,364 of it is the 今增 goods paid 10/30 that came in 11/1 (预付货款), the rest is one 库存商品（无数量） row.
- 期初余额: 保证金、借款、应付利息、计划款 (张恒春 沧县 8/12–10/12 six rows unpaid ＝ 80,137.5)、配送费、后勤工资、高开返点 by team
  (minus the 暂扣 the 期初应收 rows work out themselves)、晒单红包.
- 2026 before 开账 (statistics only): every 2026 row of 采购往来明细 → 购进 (张恒春 to customers → 张恒春直发), every row of the
  现金日记账 → 资金台帐, KA monthly sales → 历史数据 ③, her 年计划 and 营业利润表 (screenshots) → 历史数据 ① ②.
- 11 月: the 流向 rows → 销售 (customer and price from the remark and her KA prices where known; else 待补客户 and 供货价) and
  购进 (公司入库 at the prices of the matching 采购往来 row), the 张恒春 直发 rows → 销售 (商业 张恒春直发), the diary → 资金台帐.
Every row says where it came from in 备注. apply() writes them; verify() checks the result against her own tables."""
import datetime as dt
import re
from collections import defaultdict, OrderedDict

import extract89 as X
import presets89 as P
from layout89 import *

D = dt.datetime
OPEN = D(2026, 11, 1)


def r2(x):
    return round(x + 0.0, 2)


# ===================================================================================== names
PROD = {p['name']: p for p in P.PRODUCTS}
ALIAS = {}
for _p in P.PRODUCTS:
    for _n in [_p['name']] + _p['aliases']:
        ALIAS.setdefault(X.clean(_n), _p['name'])


def prod_of(name, spec=''):
    """her item name (+规格) → our 商品简称, or None (not one of our items)"""
    n = X.clean(name).replace('(', '（').replace(')', '）')
    n = re.sub(r'（代）$', '', n)
    s = X.clean(spec)
    if n in ALIAS and not (n in ('肝精补血素口服液', '牡蛎碳酸钙泡腾片') and s):
        return ALIAS[n]
    if n.startswith('复方营养混悬剂'):
        m = re.search(r'(\d+)\s*[gG克]', n + ' ' + s)
        if m and f'复方营养混悬剂{m.group(1)}克' in PROD:
            return f'复方营养混悬剂{m.group(1)}克'
        return None
    if n.startswith('肝精补血素口服液') or n.startswith('肝精补血口服液'):
        if '无蔗糖' in n + s or '无糖' in n + s:
            return '肝精补血素口服液（无糖）'
        if '18支' in s:
            return '肝精补血口服液18支'
        if '30支' in s:
            return '肝精补血口服液30支'
        return '肝精补血素口服液'
    if n.startswith('金砂消食口服液'):
        return '金砂消食口服液（10支）' if '10支' in s else '金砂消食口服液（6支）'
    if n.startswith('二甲双胍格列本脲'):
        return '二甲双胍格列本脲胶囊'
    if n.startswith('牡蛎碳酸钙泡腾片') or n.startswith('牡蝎碳酸钙泡腾'):
        return '牡蛎碳酸钙泡腾片40片' if '40片' in s else '牡蛎碳酸钙泡腾片30片3瓶'
    if n.startswith('达格列净'):
        return '达格列净片5mg' if '5mg' in s else '达格列净片10mg'
    if n.startswith('龙胆泻肝丸'):
        return '龙胆泻肝丸'
    if n.startswith('复方大蒜油胶囊'):
        return '复方大蒜油胶囊14粒' if '14粒' in s else '复方大蒜油胶囊60粒'
    if '木糖醇' in n or '胶原蛋白' in n:
        return '兰沙燕木糖醇燕窝'
    if '即食燕窝' in n:
        return '兰沙燕即食燕窝'
    if '鲜炖燕窝' in n:
        return '兰沙燕鲜炖燕窝'
    if n.startswith('力醣能'):
        return '力醣能'
    for k in ('双草结节散', '贝猫', '体虚感冒合剂', '化痰消咳片', '复方氨酚烷胺分散片', '张恒春丸剂'):
        if n.startswith(k):
            return ALIAS.get(k, k if k in PROD else None)
    return None


BIZ_OF = {  # her 商业 names → our 商业简称
    '沧县': '沧县药材', '沧县药材': '沧县药材', '沧县医药药材股份合作公司': '沧县药材', '冀德': '冀德', '冀德沧州医药物流有限公司': '冀德',
    '冀德沧州物流有限公司': '冀德', '承德润华医药有限公司': '承德润华', '承德润华': '承德润华', '盛航': '盛航',
    '河北盛航医洲医药销售有限公司': '盛航', '康宏': '康宏', '河北石家庄康宏医药有限公司': '康宏', '石家庄康宏医药有限公司': '康宏',
    '天津市安泰嘉美医药有限公司': '天津安泰', '天津安泰': '天津安泰', '唐山医药采购第三分公司': '唐山三批', '唐山医药采购供应有限公司': '唐山三批',
    '唐山三批': '唐山三批', '河北慧笠医药有限公司': '惠笠', '惠笠': '惠笠', '江明生物': '江明生物'}
EXTRA_BIZ = [  # her other 过票商业 (未回款、采购往来、日记账 里有)
    dict(name='唐山三批', full='唐山医药采购第三分公司', type='过票商业', region='唐山', **P._CX,
         note='她叫“唐山三批”（唐山医药采购第三分公司、唐山医药采购供应有限公司）；收费规则待确认（先按沧县药材）'),
    dict(name='惠笠', full='河北慧笠医药有限公司', type='过票商业', region='唐山', **P._CX,
         note='她叫“惠笠”“唐山惠笠”；收费规则待确认（先按沧县药材）'),
]

CUS_CANON = {  # one customer written several ways → the name in her 客户表格 (or the longest)
    '沧州广泽腾大药房锁有限公司': '沧州广泽腾大药房连锁有限公司', '保定涿州市一康药房连锁经营有限公司': '涿州市一康药房连锁经营有限公司',
    '秦皇岛卢龙县兰天医药连锁有限公司': '卢龙县兰天医药连锁有限公司', '秦皇岛天医堂医药连锁有限公司': '秦皇岛青龙满族自治县天医堂医药连锁有限公司',
    '天津市康寿福连锁有限公司': '天津市康寿福医药连锁有限公司', '唐山景天医药连锁有限公司': '唐山景天医药连锁有限公司',
    '唐山市永安堂医药连锁有限公司': '唐山市永安堂医药连锁有限公司', '唐山久久医药连锁': '唐山久久医药连锁',
    '唐山市圣德尔康医药连锁有限公司': '唐山市圣德尔康医药连锁有限公司'}


def cus_of(name):
    n = X.clean(name)
    return CUS_CANON.get(n, n)


PERSON_CODE = {'101': '林存江', '105': '马存喜', '106': '刘红香', '107': '崔光杰', '110': '王宝亮', '111': '崔光颜', '112': '边桃元',
               '113': '赵嫄', '114': '正小李'}
# 人员: name, code, 事业部, 类型, 结算方式, 岗位, 基本工资, 工龄, 养老, 医疗, 失业, 大额, note
INS = dict(base=4500, sen=200, ins1=414.4, ins2=103.6, ins3=25.9, ins4=21)
PERSONS = [
    dict(name='林存江', code='101', dept='公司', rtype='后勤', post='经理', **INS,
         note='10月工资表：经理（效益业绩、出差补贴另填）；也是“林总”（预支工资记他的备用金借支）。流向里他名下的出库按公司开货（没有高开），待确认'),
    dict(name='刘沐', dept='公司', rtype='后勤', post='采购', **INS, note='10月工资表'),
    dict(name='田蕊', dept='公司', rtype='后勤', post='会计', **INS, note='10月工资表'),
    dict(name='明明姐', dept='公司', rtype='后勤', post='', note='日记账“明明姐12月份工资（私户部分）”；10/31 应付工资 37,705.3 里 10 月工资表以外的 5,000 先当她的（待确认）；姓名、岗位待确认'),
    dict(name='马存喜', code='105', dept='天津', rtype='业务员', note='天津团队；KA 表写“廊坊马存喜”'),
    dict(name='刘红香', code='106', dept='天津', rtype='业务员', note='天津团队（2025年9月高开表）'),
    dict(name='崔光杰', code='107', dept='天津', rtype='业务员', note='天津团队'),
    dict(name='王宝亮', code='110', dept='天津', rtype='业务员', note='天津团队'),
    dict(name='崔光颜', code='111', dept='天津', rtype='业务员', note='天津团队'),
    dict(name='边桃元', code='112', dept='天津', rtype='业务员', note='天津团队；KA 表写“保定边桃元”'),
    dict(name='赵嫄', code='113', dept='天津', rtype='业务员', note='天津团队'),
    dict(name='正小李', code='114', dept='天津', rtype='业务员', note='天津团队'),
    dict(name='刘美丽', dept='天津', rtype='业务员', note='流向里有，事业部待确认（先放天津）'),
    dict(name='小鱼儿', dept='天津', rtype='业务员', note='流向里有，姓名、事业部待确认（先放天津）'),
    dict(name='侯丹丹', dept='石家庄', rtype='业务员', note='石家庄团队（流向有时写“候丹丹”）'),
    dict(name='郭玉瑞', dept='石家庄', rtype='业务员', note='石家庄团队'),
    dict(name='崔志', dept='石家庄', rtype='业务员', note='KA 表“石家庄崔志”'),
    dict(name='王爱华', dept='唐山', rtype='业务员', note='唐山团队'),
    dict(name='马骏', dept='唐山', rtype='业务员', note='唐山团队'),
    dict(name='刘强', dept='承德', rtype='业务员', mode='底价结算', note='承德：底价＋3% 结算（承德润华没有代收货款）'),
    dict(name='周鑫', dept='承德', rtype='业务员', mode='底价结算', note='承德（日记账写“周新”）'),
    dict(name='魏建永', dept='承德', rtype='业务员', mode='底价结算', note='承德'),
    dict(name='唐学星', dept='承德', rtype='业务员', mode='底价结算', note='承德'),
    dict(name='赵明磊', dept='承德', rtype='业务员', mode='底价结算', note='承德'),
    dict(name='于海明', dept='承德', rtype='业务员', mode='底价结算', note='承德'),
]
PERSON_ALIAS = {'候丹丹': '侯丹丹', '周新': '周鑫', '林总': '林存江'}
EXTRA_DEPTS = [('沧县', None, '她日记账的事业部“沧县”（沧县药材的进货、回款）'), ('冀德', None, '她日记账的事业部“冀德”')]
EXTRA_REGIONS = ['河北']

PARTIES = [  # 往来单位 she owes / is owed by (besides the 厂家 presets)
    ('银行贷款', '借款方', '', '长期贷款 50 万 3 年（2029.1 到期）；应付利息也记这里'),
    ('车贷', '借款方', '', '车贷，按月供 5,450.46 核算'),
    ('投资款', '借款方', '', '长借款“投资款”，剩余 20 个月（借给谁的、怎么还待确认）'),
    ('崔相鹏', '个人', '', '“崔相鹏走 1052 库货款”（沧县库的货，按月结给他）'),
    ('邯郸终端周林东', '代理', '', '下游代理保证金（邯郸终端）'),
]


# ===================================================================================== KA prices (her 合作产品供货价 text)
KA_WORDS = [  # (keyword in her text, our 商品 or list of 商品) — longer keywords first
    ('复方800克', '复方营养混悬剂800克'), ('复方520克', '复方营养混悬剂520克'), ('复方400克', '复方营养混悬剂400克'),
    ('复400克', '复方营养混悬剂400克'), ('复方320克', '复方营养混悬剂320克'), ('复方240克', '复方营养混悬剂240克'),
    ('20克', '复方营养混悬剂20克'), ('肝精补血', '肝精补血素口服液（无糖）'), ('肝精', '肝精补血素口服液（无糖）'),
    ('肝', '肝精补血素口服液（无糖）'), ('金砂', '金砂消食口服液（6支）'), ('体虚', '体虚感冒合剂'), ('钙片', '牡蛎碳酸钙泡腾片30片3瓶'),
    ('双草', '双草结节散'), ('二甲', '二甲双胍格列本脲胶囊'), ('化痰', '化痰消咳片'), ('验孕棒卡', '早早孕卡型'), ('笔', '早早孕笔型'),
    ('胶原蛋白即食燕窝', '兰沙燕木糖醇燕窝'), ('木糖醇即食燕窝', '兰沙燕木糖醇燕窝'), ('即食燕窝', '兰沙燕即食燕窝'), ('力醣能', '力醣能'),
    ('丸剂底价', 'WAN'), ('丸剂', 'WAN'), ('丸子', 'WAN'), ('金匮', '金匮肾气丸')]
WAN = [p['name'] for p in P.PRODUCTS if p.get('sup') == '张恒春' and p['unit'] == '盒' and p['pack'] == 90 and '丸' in p['name']]


def ka_prices(text):
    """'复方400克180元、肝精23.4元' → {商品: 价}; ranges (10.9-14.5元) and words we do not know are skipped"""
    out = {}
    for part in re.split(r'[、，,。.；;（）()]+(?=[^\d])', text or ''):
        m = re.search(r'(\d+(?:\.\d+)?)元', part)
        if not m or re.search(r'\d\s*[-－~]\s*\d+(?:\.\d+)?元', part):
            continue
        price = float(m.group(1))
        head = part[:m.start()]
        for kw, prod in KA_WORDS:
            if kw in head:
                for p in (WAN if prod == 'WAN' else [prod]):
                    out.setdefault(p, price)
                break
    return out


# ===================================================================================== 11月流向 remarks
# remark → (客户, 业务员, 类型, 开票); None 客户 = 待补客户 of that 业务员
REMARK = {
    '公司入库': None,
    '唐山药材代理': ('唐山药材采购供应有限公司', '公司', '销售', ''), '林存江内购': ('内购', '林存江', '内购', ''),
    '祝君康直营': ('河北祝君康大药房连锁有限公司', '公司', '销售', ''), '三河连锁直营': ('三河市泉济药品零售连锁有限公司', '公司', '销售', ''),
    '香河辅源连锁直营': ('香河辅源连锁', '公司', '销售', ''), '同笑堂连锁马存喜': ('天津同笑堂医药连锁有限公司', '马存喜', '销售', ''),
    '达仁连锁马骏': ('唐山达仁医药连锁有限公司', '马骏', '销售', ''), '达一连锁马骏': ('达一连锁', '马骏', '销售', ''),
    '诚仁堂老板赠送': ('诚仁堂', '公司', '赠送', ''), '沧县内部赠送': ('沧县药材（内部）', '公司', '赠送', ''),
    '沧州广泽堂直营': ('沧州广泽腾大药房连锁有限公司', '公司', '销售', ''), '济南一诺直营': ('济南一诺', '公司', '销售', ''),
    '王爱华内购': ('内购', '王爱华', '内购', ''), '马骏内购': ('内购', '马骏', '内购', ''), '靳姐内购': ('内购', '公司', '内购', ''),
    '边总退货无票开货': (None, '边桃元', '销售', '否'), '热河连锁直营': ('河北暾通热河大药房连锁经营有限公司', '公司', '销售', ''),
    '仁德济世堂连锁直营': ('廊坊仁德济世堂连锁', '公司', '销售', ''), '利生大药房直营': ('涞水县利生大药房', '公司', '销售', ''),
    '邢台代理': ('河北隆祥医药有限公司', '公司', '销售', ''), '圣医堂连锁马存喜': ('圣医堂连锁', '马存喜', '销售', ''),
    '一康连锁直营': ('涿州市一康药房连锁经营有限公司', '公司', '销售', ''), '邯郸代理': ('邯郸代理', '公司', '销售', ''),
    '本元连锁马骏': ('唐山市本元医药连锁有限公司', '马骏', '销售', ''), '一笑堂药店': ('一笑堂药店', '公司', '销售', ''),
    '邯郸张玉超': ('邯郸张玉超', '公司', '销售', ''), '刘佳佳': ('江苏刘佳佳', '公司', '销售', ''),
    '济南一诺': ('济南一诺', '公司', '销售', ''), '永安堂': ('唐山市永安堂医药连锁有限公司', '马骏', '销售', ''),
    '保和堂退货回库': ('保和堂', '公司', '销售', ''), '广福堂边桃元退货': ('保定市广福堂医药销售有限公司', '边桃元', '销售', ''),
}
# prices she wrote in the 日记账 for these 11 月 orders (收款 = 数量×价)
REMARK_PRICE = {('济南一诺直营', '早早孕笔型'): 1.37, ('济南一诺直营', '早早孕卡型'): 0.99, ('济南一诺', '早早孕笔型'): 1.37,
                ('济南一诺', '早早孕卡型'): 0.99, ('唐山药材代理', '复方营养混悬剂400克'): 125,
                ('刘佳佳', '肝精补血素口服液（无糖）'): 16, ('广福堂边桃元退货', '复方营养混悬剂400克退货'): 188}


# ===================================================================================== her 10/31 资金状况汇总表 (screenshot) and history
ZK = dict(acc={'农行公户': 1558.95, '招商银行卡': 21344.28, '微信': 35591.71},
          ar={'天津安泰': 6438.68, '沧县药材': 399271.58, '盛航': 18510.2, '康宏': 1305, '冀德': 63980, '承德润华': 11800.43,
              '江明生物': 45253.97, '张恒春直发': 46591.64},
          inv={'冀德': 4275, '沧县药材': 178775.6, '承德润华': 42577.11, '江明生物': 21337.88},
          gk={'天津': 17847.77, '石家庄': 7226.43, '唐山': 44203.64, '承德': 117.59, '直营': 5293.17},
          total_asset=1040612.03, total_liab=1115281.11)
HIST_MONTHS = {  # 年计划目标情况汇总表: 销售额, 毛利, 费用, 利润
    1: (689899.35, 98494.63, 60889.01, 37605.62), 2: (217022.43, 15970.33, 56423.61, -40453.28),
    3: (466209.47, 77208.05, 63081.78, 14126.27), 4: (641920.46, 135969.63, 62733.16, 73236.47),
    5: (242452.7, 28650.39, 72488.02, -43837.63), 6: (424387.82, 67178.79, 62279.52, 4899.27),
    7: (719913.18, 121784.19, 83513.84, 38270.35), 8: (488464.38, 99763.32, 63400.38, 36520.94),
    9: (629215.15, 127417.25, 74759.35, 52673.9), 10: (412052.74, 76534.13, 64517.47, 12016.66)}
HIST_PL = {  # 营业利润表 2026-10 本年累计金额 (her leaves)
    'sales': 4931537.68, 'rebate': 0, 'oinc': 174, 'mat': 3189266.17, 'dist': 207112.76, 'rpt': 686188.04,
    'e1': 390840, 'e2': 41903.28, 'e3': 63252.1, 'e4': 46664.96, 'e5': 1736.14, 'e6': 16581.1, 'e7': 36262.22, 'e8': 13750.32,
    'e9': 20546.85, 'e10': 4070, 'e11': 27028.24, 'e12': 1431.84, 'e13': 19.09}
YEAR_PLAN = dict(sales=10000000, gp=2000000, exp=750000, profit=1250000)
# 10 月工资表 实付 (后勤) — her 应付工资 37,705.3 at 10/31
WAGE_OCT = {'林存江': 19435.1, '刘沐': 9135.1, '田蕊': 4135.1, '明明姐': 5000}

SUP_OF_SHEET = {'张恒春': '张恒春', '力健能': '力健能', '今增药业': '今增药业', '涿州康泰': '涿州康泰', '山东联合众生＋达康': '联合众生',
                '力健能 (钙)': '力健能', '浙江康盛': '浙江康盛', '北京兰沙燕': '北京兰沙燕', '济南益生菌': '济南益生菌'}
REGION_OF = {'天津': '天津', '沧县': '沧县', '沧州': '沧州', '石家庄': '石家庄', '秦皇岛': '秦皇岛', '承德': '承德', '唐山': '唐山',
             '河北': '河北', '保定': '保定', '衡水': '衡水', '廊坊': '廊坊', '邯郸': '邯郸', '邢台': '邢台', '张家口': '张家口', '江苏': '江苏'}


def region_prefix(s):
    for reg in list(REGION_OF) + ['济南']:
        if s.startswith(reg):
            return reg
    return ''


def ktype_of(name):
    if name == '内购':
        return '内购'
    if '连锁' in name:
        return '连锁'
    if any(k in name for k in ('卫生室', '卫生所', '诊所', '门诊')):
        return '诊所卫生室'
    if any(k in name for k in ('医药有限公司', '医药公司', '药材', '采购供应', '物流', '科技有限公司', '销售有限公司')):
        return '医药公司'
    if any(k in name for k in ('药房', '药店', '大药房', '堂')):
        return '单体药店'
    return ''


# ===================================================================================== the 高开 of an opening row (same rule as the 报表本)
BIZ_RULE = {b['name']: b for b in P.BIZ + EXTRA_BIZ}
PERS = {p['name']: p for p in PERSONS}


def held_net(row):
    """高开净额 the 报表本 works out for a 期初应收 row with an 业务员 (= what is 暂扣 at 开账)"""
    sp = row.get('sp')
    p = PERS.get(sp)
    if not p or p['rtype'] != '业务员' or p.get('mode') == '底价结算' or not row.get('prod') or not row.get('qty'):
        return 0.0
    q = row['qty']
    dj = row.get('dj') or PROD[row['prod']]['dj']
    djamt = r2(q * dj)
    amt = row['amt'] if row.get('amt') is not None else r2(q * row['price'])
    gk = amt - djamt
    b = BIZ_RULE.get(row.get('biz')) or {}
    inv = row.get('inv') != '否'
    burden = r2(djamt * (b.get('s_dj') or 0) + max(0, gk) * ((b.get('s_inv') if inv else b.get('s_noinv')) or 0))
    return gk - burden


# ===================================================================================== everything she sent → our rows
def load(folder):
    raw = dict(flow=X.read_flow(folder), buys=X.read_purchases(folder), cash=X.read_cash(folder), unpaid=X.read_unpaid(folder),
               dep=X.read_deposits(folder), prog=X.read_progress(folder), kh=X.read_customers(folder), inv=X.read_invoices(folder))
    d = dict(raw=raw, notes=defaultdict(list))
    note = lambda sec, text: d['notes'][sec].append(text)
    customers = OrderedDict()

    def add_cus(name, **kw):
        if not name:
            return None
        n = cus_of(name)
        c = customers.setdefault(n, dict(name=n, ktype=ktype_of(n)))
        for k, v in kw.items():
            if v and not c.get(k):
                c[k] = v
        return n
    for n, sp in raw['kh']:
        add_cus(n, sp=PERSON_ALIAS.get(sp, sp) if sp else None, note='客户表格')
    # KA list: 直营 (r3–31), 业务员的连锁 (r34–55), 代理 (r58–64)
    for k in raw['prog']['ka']:
        r = k['row']
        if r <= 31:
            add_cus(k['cus'], region=k['region'], sp='公司', terms=k['terms'], note='KA 直营：' + k['prices'])
        elif r <= 55:
            reg = region_prefix(k['region'])
            sp = PERSON_ALIAS.get(k['region'][len(reg):], k['region'][len(reg):])
            add_cus(k['cus'], region=reg, sp=sp if sp in PERS else None, terms=k['terms'], note=f'KA {k["region"]}：' + k['prices'])
        else:
            reg = region_prefix(k['region'])
            add_cus(k['cus'] if k['cus'] != '无户头' else '江苏刘佳佳', region=reg, sp='公司', terms=k['terms'], ktype='代理',
                    note=f'代理 {k["region"]}：' + k['prices'])
    # ---------------------------------------------------------------- 期初应收 (her 未回款-发)
    items, sums = raw['unpaid']
    qa = []
    ign = [it for it in items if it['ignored']]
    tra = [it for it in items if it['transfer']]
    for it in items:
        if it['ignored'] or it['transfer']:
            continue
        biz = BIZ_OF.get(it['biz'], '江明生物' if it['sheet'] == '非药' else it['biz'])
        assert biz in BIZ_RULE, (biz, it)
        sp = '公司'
        if it['sheet'] == '业务':
            sp = PERSON_CODE.get(it['sp'], PERSON_ALIAS.get(it['sp'], it['sp']))
            assert sp in PERS, it
        cus = add_cus(it['cus'], sp=sp if sp != '公司' else None)
        prod = prod_of(it['prod'], it['spec'])
        row = dict(date=it['date'], biz=biz, obj=cus, sp=sp, amt=it['amt'],
                   note=f'未回款-发【{it["sheet"]}】第{it["row"]}行' + (f'；{it["note"]}' if it['note'] else ''))
        if prod:
            row.update(prod=prod, qty=it['qty'], price=it['price'])
            if sp != '公司' and it['qty']:
                # 开账以前的高开不再自动暂扣、补发: 底价＝单价 (her 10/31 团队高开 already holds the 暂扣)
                row['dj'] = it['amt'] / it['qty']
        else:
            row['note'] += f'；{it["prod"]} {it["spec"]} {it["qty"]:g}×{it["price"]:g}'
        if it['sheet'] == '公司' and it['row'] == 67:          # 兰天 14,038.2: 对私已收 5 千 (her 资金状况 盛航 18,510.2)
            assert abs(it['amt'] - 14038.2) < 0.005
            row['amt'] = 9038.2
            row['note'] += '（她资金状况按剩下的 9,038.2 算）'
        qa.append(row)
    got = defaultdict(float)
    for row in qa:
        got[row['biz']] += row['amt']
    # what her 资金状况 has more by 商业
    cd_paid = [('刘强', 3678.5, '11/3 收承德刘强10月销售底价货款'), ('于海明', 1172.47, '11/2 收 10 月底价货款 1,010、退货配送费 4.05，11/7 收开发票税金和友谊诊所丸子底价款 158.42'),
               ('魏建永', 2334, '11/2 收承德魏建永10月销售底价货款'), ('赵明磊', 1320.7, '11/2 收 10 月底价货款 1,073，11/7 收开发票税金 247.7'),
               ('周鑫', 1865, '11/3 收承德周新10月销售底价货款')]
    for name, amt, why in cd_paid:
        qa.append(dict(date=D(2026, 10, 31), biz='承德润华', obj=name, amt=amt, note=f'她 10/31 资金状况承德润华应收里 {name} 的（{why}）'))
        got['承德润华'] += amt
    for biz, her in ZK['ar'].items():
        rest = r2(her - got[biz])
        if abs(rest) < 0.005:
            continue
        why = {'沧县药材': '她 10/31 资金状况沧县商业应收 399,271.58 减未回款表的单子：11 月初已经回款、没在未回款表里的（圣德尔康、鸿泽堂、康寿福 9 月货款，京东代收 10 月货款，业务员交的 10 月销售款…）',
               '承德润华': '她 10/31 资金状况承德润华应收 11,800.43 减 11 月已交的：剩下的还没交（谁的待确认）',
               '天津安泰': '她 10/31 资金状况的天津安泰商业应收（明细待补）',
               '张恒春直发': '她 10/31 资金状况的张恒春直发返利（厂家还没打回来的高开，明细待补）'}.get(biz, '她 10/31 资金状况')
        qa.append(dict(date=D(2026, 10, 31), biz=biz, obj=biz, amt=rest, note=why))
        got[biz] += rest
    for biz, her in ZK['ar'].items():
        assert abs(got[biz] - her) < 0.005, (biz, got[biz], her)
    d['qa'] = qa
    d['ignored'] = ign
    d['transfer'] = tra
    # 暂扣 at 开账 by 事业部
    held = defaultdict(float)
    for row in qa:
        n = held_net(row)
        if n:
            held[PERS[row['sp']]['dept']] += n
    d['held'] = dict(held)
    # ---------------------------------------------------------------- 期初库存 (流向 11/1 期初数量)
    qk = []
    stock_val = defaultdict(float)
    for biz, f in raw['flow'].items():
        for code, (name, q, safe) in f['codes'].items():
            if not q:
                continue
            p = prod_of(name)
            assert p, name
            qk.append(dict(biz=biz, prod=p, qty=q, note=f'11月商业销售流向【{biz}】编码 {code}“{name}”期初数量'))
            stock_val[biz] += q * PROD[p]['cost']
    d['qk'] = qk
    d['stock_val'] = dict(stock_val)
    # ---------------------------------------------------------------- 期初余额
    qy = []
    add = lambda item, obj, amt, nt: qy.append(dict(item=item, obj=obj, amt=r2(amt), note=nt))
    jz_prepaid = 8100 + 15264
    add('预付货款', '今增药业', jz_prepaid, '10/30 打的双草 8,100、肝精金砂 15,264（日记账），货 11/1 到沧县（流向“公司入库”），开账后记在购进')
    lump_cx = r2(ZK['inv']['沧县药材'] - jz_prepaid - stock_val['沧县药材'])
    add('库存商品（无数量）', '沧县药材', lump_cx,
        f'她 10/31 沧县库存 178,775.6 减今增在途 23,364、减流向期初数量×进货价 {stock_val["沧县药材"]:,.2f}：差在哪里待确认（盘点）')
    add('库存商品（无数量）', '承德润华', ZK['inv']['承德润华'] - stock_val['承德润华'],
        f'她 10/31 承德润华库存 42,577.11 减流向期初数量×进货价 {stock_val["承德润华"]:,.2f}（差在哪里待确认）')
    assert abs(ZK['inv']['冀德'] - stock_val['冀德']) < 0.005
    add('库存商品（无数量）', '江明生物', ZK['inv']['江明生物'], '她 10/31 资金状况江明生物库存（燕窝、益生菌等，没有数量明细）')
    up, down = raw['dep']
    upmap = {'安徽张恒春药业股份有限公司': '张恒春', '力健能（珠海）医药有限公司': '力健能', '河南今增药业有限公司': '今增药业'}
    for x in up:
        if '已退' not in x['note']:
            add('应收保证金', upmap[x['name']], x['amt'], f'上下游保证金【厂家保证金】{x["name"]}（收据{x["receipt"]}）')
    downmap = {'沧州（沧县医药药材股份合作公司）': '沧县药材', '邯郸（终端）': '邯郸终端周林东', '康宏（商业）': '康宏'}
    for x in down:
        if '已退' not in x['note'] and '已退' not in x['receipt']:
            add('应付保证金', downmap[x['name']], x['amt'], f'上下游保证金【代理保证金】{x["name"]}（{x["prod"]}；收据{x["receipt"]}）')
    add('其他应收', '', 2000, '她 10/31 资金状况“应收备用金 后勤备用金”（谁拿的待确认）')
    add('借款', '银行贷款', 385175.22, '她 10/31 资金状况：长借款 贷款（50万3年，2029.1）')
    add('其他应付', '银行贷款', 34126.23, '她 10/31 资金状况：应付利息 贷款利息')
    add('借款', '车贷', 119910.12, '她 10/31 资金状况：车贷（按月供 5,450.46 核算，22 个月未还）')
    add('借款', '投资款', 250000, '她 10/31 资金状况：长借款 投资款（剩余 20 个月）')
    add('应付货款', '张恒春', 80137.5, '她 10/31 资金状况“计划款 沧县”＝张恒春到沧县的 8/12、8/27、9/7、9/30×2、10/12 六笔还没付（采购往来明细【张恒春】）')
    add('应付货款', '济南益生菌', 32928, '她 10/31 资金状况“计划款 江明生物”里的益生菌')
    add('应付货款', '北京兰沙燕', 16455, '她 10/31 资金状况“计划款 江明生物”里的燕窝（兰沙燕“余付” 2,205＋6,750＋7,500）')
    for biz, amt, nt in (('天津安泰', 3870.36, ''), ('承德润华', 683.8, ''), ('沧县药材', 37563.83, '（她备注：库存部分都是高开）'),
                         ('冀德', 2701.05, '（11/9 付了 10 月过票费和高开费用 2,637.85、顺丰快递费 63.2）')):
        add('应付商业费用', biz, amt, f'她 10/31 资金状况：应付账款（配送费）{biz}{nt}')
    for name, amt in WAGE_OCT.items():
        add('应付工资', name, amt, '10 月工资表的实付工资' if name != '明明姐' else '她 10/31 应付后勤工资 37,705.3 减 10 月工资表三个人 32,705.3（先当明明姐 10 月工资私户部分，待确认）')
    for team, her in ZK['gk'].items():
        nt = (f'她 10/31 资金状况“{team}团队”（10 月实发＋没回款单子的暂扣）' if team != '直营'
              else '她 10/31 资金状况“张恒春直发高开返点”（给谁的待确认）')
        add('应付高开提成', team, her, nt)
    add('其他应付', '崔相鹏', 1221.1, '她 10/31 资金状况：崔相鹏走 1052 库货款（11/5 付了）')
    add('应返红包', '', 23115, '她 10/31 资金状况：直营应返晒单红包（按连锁的明细待补；11/2 发了 10 月的 1,308）')
    d['qy'] = qy
    load_moves(d, raw, add_cus, note)
    d['customers'] = customers
    return d


def inv_flag(v):
    v = X.clean(v)
    return '已开' if ('已开' in v or v == '发票已开') else ('未开' if v else '')


def load_moves(d, raw, add_cus, note):
    """购进 (2026 statistics + 11 月入库), 销售 (11 月流向、直发、兰沙燕), and what they need"""
    buys = raw['buys']
    flow = raw['flow']
    # ---------------------------------------------------------------- 11 月入库 (流向“公司入库”) ↔ 采购往来 rows
    cand = []                                   # purchase rows that may be the same goods (10/30 on)
    for sh, rows in buys.items():
        for b in rows:
            if b['date'] >= D(2026, 10, 30):
                cand.append(b)

    def bqty(b):
        q = X.num(b.get('qty'))
        if b['sheet'] == '力健能 (钙)' and q is not None and q < 1:
            return X.num(b.get('pieces'))          # 24 盒 × 0.01 (效期): 件数 holds the boxes, 数量 the price
        pr, amt = X.num(b.get('price')), X.num(b.get('amt'))
        if pr and amt and b['sheet'] not in ('张恒春', '北京兰沙燕'):
            return r2(amt / pr)
        if q is None:
            q = (X.num(b.get('pieces')) or 0) * (X.num(b.get('pack')) or 0)
        return q

    def bprod(b):
        if b['sheet'] == '张恒春':
            return '张恒春丸剂'
        if b['sheet'] == '力健能 (钙)' and (X.num(b.get('qty')) or 1) < 1:
            return '牡蛎碳酸钙泡腾片效期'
        return prod_of(b.get('name'), b.get('spec'))
    used = set()
    gj = []
    for biz, f in flow.items():
        for m in f['moves']:
            if m['io'] != '入库' or m['remark'] != '公司入库':
                continue
            p = prod_of(m['name'])
            ok = lambda b: (id(b) not in used and BIZ_OF.get(X.clean(b.get('down'))) == biz and bprod(b) == p
                            and 0 <= (m['date'] - b['date']).days <= 10)
            hit = next(([b] for b in cand if ok(b) and abs(bqty(b) - m['qty']) < 0.5), None)
            if not hit:
                for day in sorted({b['date'] for b in cand if ok(b)}):
                    grp = [b for b in cand if ok(b) and b['date'] == day]
                    if len(grp) > 1 and abs(sum(bqty(b) for b in grp) - m['qty']) < 0.5:
                        hit = grp
                        break
            row = dict(date=m['date'], prod=p, qty=m['qty'], biz=biz)
            if hit:
                for b in hit:
                    used.add(id(b))
                amt = r2(sum(X.num(b.get('amt')) or 0 for b in hit))
                h0 = hit[0]
                row.update(sup=SUP_OF_SHEET[h0['sheet']], amt=amt, terms=X.clean(h0.get('terms')), inv=inv_flag(h0.get('inv')),
                           note=f'11月流向【{biz}】第{m["row"]}行 公司入库；采购往来明细【{h0["sheet"]}】第'
                                + '、'.join(str(b['row']) for b in hit) + f'行 {h0["date"]:%m/%d}')
            else:
                assert PROD[p]['sup'] == '张恒春', m
                row.update(sup=PROD[p]['sup'], note=f'11月流向【{biz}】第{m["row"]}行 公司入库（张恒春的整批，采购往来不分品种：金额按进货价）')
            gj.append(row)
    # 张恒春 整批 (40 件、100 件) = the flow rows of 11/5 and 11/16 at 进货价 (her amounts 44,100、105,750 = 数量×进货价)
    zh_rows = [b for b in cand if b['sheet'] == '张恒春' and BIZ_OF.get(X.clean(b.get('down'))) == '沧县药材']
    for b in zh_rows:
        used.add(id(b))
    for day, her in ((D(2026, 11, 5), 44100), (D(2026, 11, 16), 105750)):
        got = sum(r['qty'] * PROD[r['prod']]['cost'] for r in gj if r['date'] == day and r['sup'] == '张恒春')
        assert abs(got - her) < 0.005, (day, got, her)
    d['nov_unmatched'] = [b for b in cand if id(b) not in used]
    # 调货 (流向 11/6、11/17: 一个商品出、另一个进) → 购进 ± at 进货价 (库存跟着换，金额不变)
    for biz, f in flow.items():
        for m in f['moves']:
            if m['remark'] == '调货':
                p = prod_of(m['name'])
                q = m['qty'] if m['io'] == '入库' else -m['qty']
                gj.append(dict(date=m['date'], prod=p, qty=q, biz=biz, sup=PROD[p]['sup'],
                               note=f'11月流向【{biz}】第{m["row"]}行 调货（{"进" if q > 0 else "出"}；效期换正常、换牌子，按进货价）'))
    # ---------------------------------------------------------------- 2026 before 开账 → 购进 (statistics only)
    pre = []
    for sh, rows in buys.items():
        sup = SUP_OF_SHEET.get(sh)
        for b in rows:
            if b['date'] >= OPEN or id(b) in used:
                continue
            if b['sheet'] == '今增药业' and b['date'] == D(2026, 10, 30):
                continue                         # came in 11/1 (流向 公司入库): in 11 月 above
            down = X.clean(b.get('down'))
            p = bprod(b)
            q = bqty(b)
            amt = X.num(b.get('amt'))
            if amt is None and sh == '北京兰沙燕':
                amt = (X.num(b.get('amt_in')) or 0) * q
            biz = BIZ_OF.get(down)
            extra = ''
            if not biz:
                if sh == '张恒春':
                    biz = '张恒春直发'
                    cus = add_cus(down, region=REGION_OF.get(X.clean(b.get('region')), ''))
                    extra = f'；直发 {cus}'
                elif sh == '北京兰沙燕':
                    biz = '江明生物'
                    extra = f'；{down}'
                else:
                    raise AssertionError((sh, b['row'], down))
            if p is None:
                p = '张恒春丸剂' if sh == '张恒春' else None
            assert p, (sh, b['row'], b.get('name'), b.get('spec'))
            nt = X.clean(b.get('note'))
            if amt is None:
                amt = 0
                extra += f'；她没填金额（{nt}）' if nt else '；她没填金额'
            elif nt:
                extra += f'；{nt}'
            pre.append(dict(date=b['date'], sup=sup, prod=p, qty=q, amt=amt, biz=biz, region=REGION_OF.get(X.clean(b.get('region')), ''),
                            terms=X.clean(b.get('terms')), inv=inv_flag(b.get('inv')),
                            note=f'采购往来明细【{sh}】第{b["row"]}行' + extra))
    d['gj'] = sorted(pre, key=lambda r: r['date']) + sorted(gj, key=lambda r: r['date'])
    # ---------------------------------------------------------------- 11 月销售 (流向出库), returns, 直发, 兰沙燕
    xs = []
    ka_price = {}
    for k in raw['prog']['ka']:
        ka_price[cus_of(k['cus'] if k['cus'] != '无户头' else '江苏刘佳佳')] = ka_prices(k['prices'])
    placeholder = {}
    for biz, f in flow.items():
        for m in f['moves']:
            rk = m['remark']
            if rk in ('公司入库', '调货'):
                continue
            p = prod_of(m['name'])
            assert p, m
            q = m['qty'] if m['io'] == '出库' else -m['qty']
            if rk in REMARK:
                cus, sp, xt, inv = REMARK[rk]
            else:
                sp = PERSON_ALIAS.get(rk, rk)
                assert sp in PERS, (biz, m)
                cus, xt, inv = None, '销售', ''
            if cus is None:
                cus = placeholder.setdefault(sp, f'待补客户（{sp}）')
                reg = PERS[sp]['dept'] if PERS[sp]['dept'] in P.REGIONS + EXTRA_REGIONS else None   # 部门“公司” is not a 区域
                add_cus(cus, sp=sp, region=reg, ktype='其他', note='11 月流向只写了业务员，客户请按随货同行单改')
            else:
                add_cus(cus, sp=sp if sp in PERS and sp != '公司' else None)
            row = dict(date=m['date'], biz=biz, cus=cus, prod=p, qty=q, note=f'11月流向【{biz}】第{m["row"]}行：{rk}')
            if sp and sp != PERS.get(sp, {}).get('x'):
                row['sp'] = sp
            if xt != '销售':
                row['xtype'] = xt
            if inv:
                row['inv'] = inv
            price = REMARK_PRICE.get((rk, p))
            if price is None and xt == '内购':
                price = PROD[p]['dj']
            if price is None and cus in ka_price:
                price = ka_price[cus].get(p)
                if price is not None:
                    row['note'] += '；单价照她 KA 表的供货价'
            if price is not None and xt not in ('赠送', '样品'):
                row['price'] = price
            xs.append(row)
    # 广泽腾 11/7 (8 lines): she got 18,639 on 11/9 for that order → 金额 by 数量 share
    gz = [r for r in xs if r['cus'] == '沧州广泽腾大药房连锁有限公司' and r['date'] == D(2026, 11, 7)]
    tq = sum(r['qty'] for r in gz)
    left = 18639.0
    for i, r in enumerate(gz):
        a = r2(18639 * r['qty'] / tq) if i < len(gz) - 1 else r2(left)
        left -= a
        r['amt'] = a
        r.pop('price', None)
        r['note'] += '；金额按她 11/9 收的 18,639 按数量分'
    # 直发 (张恒春 → 客户, 11 月)
    zf_sp = {'秦皇岛青龙满族自治县天医堂医药连锁有限公司': '公司', '天津市康寿福医药连锁有限公司': '公司'}
    for b in buys['张恒春']:
        if b['date'] < OPEN or BIZ_OF.get(X.clean(b.get('down'))):
            continue
        cus = add_cus(X.clean(b.get('down')), region=REGION_OF.get(X.clean(b.get('region')), ''))
        q = (X.num(b.get('pieces')) or 0) * 90
        amt = X.num(b.get('amt'))
        sp = zf_sp.get(cus, '侯丹丹')
        xs.append(dict(date=b['date'], biz='张恒春直发', cus=cus, sp=sp, prod='张恒春丸剂', qty=q, amt=amt,
                       dj=amt / q if sp != '公司' else None,
                       note=f'采购往来明细【张恒春】第{b["row"]}行 直发 {b["pieces"]} 件'
                            + ('；底价填成直发价（直发的高开怎么算待确认）' if sp != '公司' else '')))
    # 兰沙燕 11/2: 江明生物 进 90 盒木糖醇燕窝 (75)，直发祝君康 50、景天 30，天津公司 10 留库存
    for b in buys['北京兰沙燕']:
        if b['date'] < OPEN:
            continue
        q = X.num(b.get('qty')) if X.num(b.get('qty')) else X.num(b.get('pieces'))
        down = X.clean(b.get('down'))
        d['gj'].append(dict(date=b['date'], sup='北京兰沙燕', prod='兰沙燕木糖醇燕窝', qty=q, price=X.num(b.get('amt_in')), biz='江明生物',
                            terms=X.clean(b.get('terms')), inv='已开', note=f'采购往来明细【北京兰沙燕】第{b["row"]}行 {down}（{X.clean(b.get("paid"))}）'))
        cus = {'直发祝君康连锁': '河北祝君康大药房连锁有限公司', '直发景天连锁': '唐山景天医药连锁有限公司'}.get(down)
        if cus:
            add_cus(cus)
            xs.append(dict(date=b['date'], biz='江明生物', cus=cus, sp='公司', prod='兰沙燕木糖醇燕窝', qty=q,
                           note=f'采购往来明细【北京兰沙燕】第{b["row"]}行 {down}（兰沙燕直接发客户；售价按供货价）'))
    d['xs'] = sorted(xs, key=lambda r: r['date'])
    d['placeholder'] = placeholder


# ===================================================================================== 现金日记账 → 资金台帐
ACCT_OF = {'银行卡': '招商银行卡', '微信': '微信', '银行卡、微信': '招商银行卡', '微信、银行卡': '微信', '公司': '农行公户'}
SUP_WORDS = [('力建能', '力健能'), ('力健能', '力健能'), ('混悬剂', '力健能'), ('钙', '力健能'), ('张恒春', '张恒春'), ('丸', '张恒春'),
             ('肝精', '今增药业'), ('金砂', '今增药业'), ('双草', '今增药业'), ('体虚', '今增药业'), ('贝猫', '今增药业'), ('大蒜', '今增药业'),
             ('二甲', '涿州康泰'), ('达格列净', '联合众生'), ('氨酚', '浙江康盛'), ('化痰', '浙江康盛'), ('燕窝', '北京兰沙燕'),
             ('益生菌', '济南益生菌')]
BIZ_WORDS = [('承德', '承德润华'), ('润华', '承德润华'), ('冀德', '冀德'), ('安泰', '天津安泰'), ('盛航', '盛航'), ('惠笠', '惠笠'),
             ('三批', '唐山三批'), ('康宏', '康宏'), ('沧县', '沧县药材')]


def first_word(text, words):
    for k, v in words:
        if k in text:
            return v
    return ''


def person_in(text):
    for n in list(PERS) + list(PERSON_ALIAS):
        if n in text:
            return PERSON_ALIAS.get(n, n)
    return ''


def cash_cat(memo, inc, out):
    """her 事项 → (收支类别, 对象) for the statistics rows (before 开账) — the 11 月 rows are set one by one (NOV)"""
    m = memo
    if '转对公' in m:
        return '内部转账', ''
    if '计划' in m and '手续费' not in m:
        return '付计划款', first_word(m, SUP_WORDS)
    if '手续费' in m or '电汇费' in m:
        return '手续费', ''
    if ('配送费' in m or '过票费' in m or '高开费用' in m and '收' not in m) and out:
        return '付商业费用', first_word(m, BIZ_WORDS)
    if '高开返点' in m and out:
        return '发高开返点', person_in(m)
    if '提成' in m and out:
        return '发提成', ''
    if '预支' in m or '借支' in m or '借款' in m and ('扣' in m or '姐' in m):
        return '备用金借支', person_in(m)
    if '工资' in m:
        return ('发工资', person_in(m)) if out else ('备用金借支', person_in(m))
    if '红包' in m:
        return '发返利红包', ''
    if '返利' in m or '返点' in m or '代金' in m or '满二送一' in m:
        return ('返点支出', '') if out else ('营业返利', '')
    if '保证金' in m:
        return ('上游保证金', first_word(m, SUP_WORDS)) if any(k in m for k in ('厂家', '张恒春', '力健能', '今增', '大海', '国源')) \
            else ('下游保证金', '')
    if '车贷' in m:
        return '借款还款', '车贷'
    if '零钱通' in m or '结息' in m or '利息收入' in m or ('利息' in m and inc):
        return '利息收入', ''
    if '利息' in m:
        return '贷款利息', '银行贷款'
    if '贷款' in m:
        return '借款还款', '银行贷款'
    if '赠送' in m or '培训' in m or 'PK' in m:
        return ('返点支出', '') if out else ('营业返利', '')
    if any(k in m for k in ('机票', '车费', '高铁', '火车', '打车', '路费')):
        return '交通运输费', ''
    if '垫付' in m:
        return '其他往来', ''
    if '房租' in m:
        return '房租', ''
    if '社保' in m:
        return '社保', ''
    if any(k in m for k in ('快递', '物流', '德邦', '顺丰', '邮寄', '运费')):
        return '快递物流费', ''
    if any(k in m for k in ('油费', '加油', '停车', '过路', '保养', '车险', '洗车', '修车')):
        return '车辆费用', ''
    if any(k in m for k in ('招待', '餐', '礼金', '年会', '升学宴')):
        return '招待费', ''
    if any(k in m for k in ('话费', '通讯', '网费', '宽带')):
        return '通讯费', ''
    if '记账' in m or '服务费' in m:
        return '服务费', ''
    if '资质' in m:
        return '资质资料费', ''
    if '奖金' in m or '奖励' in m:
        return '销售奖励金', ''
    if '税' in m and out:
        return '税金', ''
    if any(k in m for k in ('彩页', '杯', '马甲', '办公', '保护壳', 'WIFI', '印章', '打印', '文具', '样盒')):
        return '办公用品', ''
    if '明明姐' in m and ('提款' in m or '转' in m):
        return '股东投入提款', ''
    if inc:
        if '底价' in m or '税点' in m or '税金' in m:
            return '业务员交底价款', person_in(m)
        if '对公' in m or '代收' in m or '提现' in m:
            return '商业回款', first_word(m, BIZ_WORDS)
        if any(k in m for k in ('回款', '货款', '销售款', '内购', '差价')):
            return '客户回款', ''
        return '其他收入', ''
    if any(k in m for k in ('调拨', '补差价', '平账', '退回', '货款')):
        return '其他往来', ''
    return '其他费用', ''


L = '沧县药材'                  # the 期初应收 row on 沧县 (11 月初回款、没在未回款表里的)
NOV = {  # 11月 sheet row → (收支类别, 对象); 对象 '' = none
    4: ('商业回款', L), 5: ('客户回款', L), 6: ('服务费', ''), 7: ('发返利红包', ''), 8: ('业务员交底价款', '于海明'),
    9: ('业务员交底价款', '于海明'), 10: ('业务员交底价款', '魏建永'), 11: ('业务员交底价款', '赵明磊'), 12: ('业务员交底价款', '刘强'),
    13: ('客户回款', L), 14: ('客户回款', L), 15: ('商业回款', L), 16: ('商业回款', L), 17: ('备用金借支', '林存江'),
    18: ('业务员交底价款', '周鑫'), 19: ('客户回款', L), 20: ('商业回款', L), 21: ('商业回款', L), 22: ('商业回款', L),
    23: ('客户回款', '唐山药材采购供应有限公司'), 24: ('付计划款', '力健能'), 25: ('手续费', ''), 26: ('付计划款', '浙江康盛'),
    27: ('手续费', ''), 28: ('商业回款', L), 29: ('客户回款', L), 30: ('客户回款', L), 31: ('其他费用', ''), 32: ('客户回款', L),
    33: ('客户回款', L), 34: ('商业回款', L), 35: ('其他往来', '崔相鹏'), 36: ('借款还款', '车贷'), 37: ('客户回款', L),
    38: ('客户回款', '江苏刘佳佳'), 39: ('客户回款', L), 40: ('商业回款', L), 41: ('客户回款', '天津市蓟州区志超药店'),
    42: ('商业回款', L), 43: ('客户回款', L), 44: ('客户回款', '沧州广泽腾大药房连锁有限公司'), 45: ('业务员交底价款', '赵明磊'),
    46: ('业务员交底价款', '于海明'), 47: ('客户回款', L), 48: ('客户回款', L), 49: ('客户回款', '天津同笑堂医药连锁有限公司'),
    50: ('快递物流费', ''), 51: ('客户回款', '保定市佰诺医药销售有限公司徐水第四分店'),
    52: ('客户回款', '石家庄好药师辅仁大药房连锁有限公司'), 53: ('客户回款', '石家庄维安康大药房连锁有限公司'), 54: ('客户回款', '济南一诺'),
    55: ('客户回款', '沧州广泽腾大药房连锁有限公司'), 56: ('付计划款', '力健能'), 57: ('手续费', ''), 58: ('付计划款', '联合众生'),
    59: ('手续费', ''), 60: ('付商业费用', '冀德'), 61: ('付商业费用', '冀德'), 62: ('快递物流费', '')}
NOV_NOTE = {
    4: '京东代收的是哪些客户待确认（先冲沧县那笔期初应收）', 13: '达仁 8、9 月的（未回款表没有：冲沧县那笔期初应收）',
    14: '退景天多开的 0.4×20 桶', 20: '圣德尔康 9 月的（未回款表没有：冲沧县那笔期初应收）', 23: '11/2 唐山药材代理 80 桶 400 克 ×125',
    33: '侯丹丹哪几家客户的待确认（先冲沧县那笔期初应收）', 37: '永福康、多益福、佰康、福芝堂的（先冲沧县那笔期初应收；拆到客户待确认）',
    38: '11 月流向“刘佳佳”两件无糖肝精 ×16', 43: '王爱华哪几家客户的待确认（先冲沧县那笔期初应收）', 44: '广泽腾 11/7 订单 2 个点配送费',
    47: '侯丹丹哪几家客户的待确认（先冲沧县那笔期初应收）', 48: '马存喜哪几家客户的待确认（先冲沧县那笔期初应收）',
    49: '同笑堂 10/16 32 桶 6,656：业务员收了钱交来底价 4,416＋高开费用 369.6，剩下的 1,870.4 是他的高开（待确认怎么记）',
    51: '佰诺 30 桶：边桃元交来底价 30×138（剩下的是他的高开，待确认怎么记）', 54: '11/9 济南一诺早早孕 笔型 480×1.37＋卡型 500×0.99',
    55: '11/7 广泽腾直营那一单', 60: '冲期初应付商业费用（冀德 2,701.05）', 61: '冲期初应付商业费用（冀德 2,701.05）'}


def load_cash(d):
    cash = d['raw']['cash']
    zj = []
    for c in cash['rows']:
        acct = ACCT_OF[c['acct']]
        if c['month'] == 11:
            cat, obj = NOV[c['row']]
        else:
            cat, obj = cash_cat(c['memo'], c['inc'], c['out'])
        row = dict(date=c['date'], acct=acct, memo=c['memo'], inc=c['inc'], out=c['out'], cat=cat, obj=obj or None,
                   dept=c['dept'].strip() or None, note=f'现金日记账【{c["month"]}月】第{c["row"]}行')
        if cat == '内部转账':
            row['peer'] = '农行公户'
        if c['acct'] in ('银行卡、微信', '微信、银行卡'):
            row['note'] += f'（她写“{c["acct"]}”，两个账户各一部分：先记{acct}）'
        if c['month'] == 11 and c['row'] in NOV_NOTE:
            row['note'] += '；' + NOV_NOTE[c['row']]
        zj.append(row)
    # her 11/20 check: 微信 has 9.69 of 零钱通 income she has not written down
    zj.append(dict(date=D(2026, 11, 20), acct='微信', memo='零钱通收益（日记账月底核对写的“未登记零钱通收益”）', inc=9.69,
                   cat='利息收入', note='现金日记账【11月】第66行（搬资料时补的，微信余额才对得上 76,688.43）'))
    d['zj'] = zj


# ===================================================================================== 发票、任务目标、历史数据
def load_rest(d):
    raw = d['raw']
    jx, xx = [], []
    for v in raw['inv']:
        row = dict(biz=v['biz'], date=v['date'], party=v['party'], no=v['no'], amt=v['amt'],
                   note=f'{"沧县" if v["biz"] == "沧县药材" else "冀德"}进销项发票明细表【{v["sheet"]}】第{v["row"]}行'
                        + ('' if v['dated'] else '（日期照上一行）'))
        (jx if v['side'] == 'in' else xx).append(row)
    d['jx'], d['xx'] = jx, xx
    pg = raw['prog']
    rw = [dict(year=2026, otype='公司', metric=m, target=YEAR_PLAN[k], pre=sum(v[i] for v in HIST_MONTHS.values()),
               policy='年计划目标情况汇总表', note='开账前已达成＝她 1–10 月的合计')
          for i, (k, m) in enumerate((('sales', '销售额'), ('gp', '毛利'), ('exp', '费用'), ('profit', '利润')))]
    zt = {z[0]: z for z in pg['zhc']}
    rw.append(dict(year=2026, otype='厂家', obj='张恒春', metric='进货额', target=sum(z[1] for z in pg['zhc']),
                   note=f'她的达成 {sum(z[2] for z in pg["zhc"]):,.1f}（直发按客户金额）；这里开账前的按她的采购往来，开账后直发按进货价'))
    for reg in ('承德', '石家庄', '秦皇岛'):
        rw.append(dict(year=2026, otype='厂家', obj='张恒春', region=reg, metric='进货额', target=zt[reg][1], note=f'她的达成 {zt[reg][2]:,.1f}'))
    rw.append(dict(year=2026, otype='厂家', obj='张恒春', region='天津', metric='进货额', target=0,
                   note=f'她的“天津沧州”任务 {zt["天津沧州"][1]:,.0f}、达成 {zt["天津沧州"][2]:,.1f}：这里分天津、沧县两行看（任务填在下面沧县那行）'))
    rw.append(dict(year=2026, otype='厂家', obj='张恒春', region='沧县', metric='进货额', target=zt['天津沧州'][1], note='天津沧州的任务（达成要加上面天津那行）'))
    rw.append(dict(year=2026, otype='厂家', obj='力健能', prod='复方营养混悬剂400克', metric='进货数量', target=pg['ljn'][0],
                   note=f'她的任务 30,000 桶、达成 {pg["ljn"][1]:,.0f} 桶是所有规格（不含 20 克）；这里先只算 400 克'))
    rw.append(dict(year=2026, otype='厂家', obj='今增药业', metric='进货额', target=pg['jz'][0], note=f'她的达成 {pg["jz"][1]:,.0f}'))
    for t in pg['ts']:
        rw.append(dict(year=2026, otype='业务员', obj=t['who'], prod='复方营养混悬剂400克', metric='销售数量', target=t['target'],
                       pre=t['done'], policy=t['policy'], note='开账前已达成＝她唐山完成率表 1–10 月（含 800 克、320 克）'))
    zjk = '河北祝君康大药房连锁有限公司'
    for z, p_ in zip(pg['zjk'], ('复方营养混悬剂400克', '肝精补血素口服液（无糖）')):
        rw.append(dict(year=2026, otype='客户', obj=zjk, prod=p_, metric='销售数量', target=z['base'], pre=z['done'], policy=z['policy'],
                       note='目标＝2025 基数；开账前已达成＝她祝君康完成率表 1–10 月'))
    d['rw'] = rw
    lsm = [dict(ym=f'2026-{m:02d}', sales=v[0], gp=v[1], exp=v[2], profit=v[3], note='年计划目标情况汇总表') for m, v in HIST_MONTHS.items()]
    lsk = []
    for k in pg['ka']:
        cus = cus_of(k['cus'] if k['cus'] != '无户头' else '江苏刘佳佳')
        for m, v in sorted(k['months'].items()):
            if m <= 10:
                lsk.append(dict(cus=cus, ym=f'2026-{m:02d}', amt=v, note=f'26年年度进度情况【KA代理销售情况】第{k["row"]}行'))
    d['lsm'], d['lsk'] = lsm, lsk
    d['checks'] = py_checks(d)


def py_checks(d):
    """what the rows add up to against her own tables (before any recalc; verify() checks the books)"""
    raw = d['raw']
    out = []
    A = {'预付货款', '库存商品（无数量）', '应收保证金', '其他应收'}
    asset = (sum(ZK['acc'].values()) + sum(r['amt'] for r in d['qa']) + sum(r['qty'] * PROD[r['prod']]['cost'] for r in d['qk'])
             + sum(r['amt'] for r in d['qy'] if r['item'] in A))
    liab = sum(r['amt'] for r in d['qy'] if r['item'] not in A)
    assert abs(asset - ZK['total_asset']) < 0.005 and abs(liab - ZK['total_liab']) < 0.005, (asset, liab)
    out.append(f'开账：资金合计 {asset:,.2f}、负债合计 {liab:,.2f}、资产金额 {asset - liab:,.2f}，跟她 10/31 资金状况一样。')
    # 采购往来 2026 by 厂家: ours (statistics + 11 月入库) vs her sheets
    her = defaultdict(float)
    for sh, rows in raw['buys'].items():
        for b in rows:
            her[SUP_OF_SHEET[sh]] += X.num(b.get('amt')) or (X.num(b.get('amt_in')) or 0) * (X.num(b.get('qty')) or 0)
    ours = defaultdict(float)
    for r in d['gj']:
        ours[r['sup']] += r['amt'] if r.get('amt') is not None else r['qty'] * (r.get('price') or PROD[r['prod']]['cost'])
    zf = sum(r['amt'] for r in d['xs'] if r['biz'] == '张恒春直发')
    for sup in her:
        diff = r2(her[sup] - ours[sup])
        why = ''
        if sup == '张恒春':
            why = f'（11 月直发 {zf:,.2f} 记在销售）'
            diff = r2(diff - zf)
        if sup == '涿州康泰':
            why = '（11/17 发货中的 7,800 还没到）'
            diff = r2(diff - 7800)
        if sup == '北京兰沙燕':
            why = ''
        assert abs(diff) < 0.01, (sup, her[sup], ours[sup], diff)
        out.append(f'采购往来 2026【{sup}】{her[sup]:,.2f}：购进 {ours[sup]:,.2f}{why}。')
    # 资金: 11 月 balances = her 11/20 split
    bal = dict(ZK['acc'])
    for r in d['zj']:
        if r['date'] >= OPEN:
            bal[r['acct']] = bal.get(r['acct'], 0) + (r.get('inc') or 0) - (r.get('out') or 0)
    ends = raw['cash']['ends'][11]
    assert abs(bal['招商银行卡'] - ends['银行卡']) < 0.005 and abs(bal['微信'] - ends['微信']) < 0.005, (bal, ends)
    out.append(f'现金日记账：11/20 招商银行卡 {bal["招商银行卡"]:,.2f}、微信 {bal["微信"]:,.2f}（含补的零钱通收益 9.69），跟她月底核对一样。')
    # 11 月流向: 11/20 库存 = 期初＋入库－出库 of our rows
    stock = defaultdict(float)
    for r in d['qk']:
        stock[(r['biz'], r['prod'])] += r['qty']
    for r in d['gj']:
        if r['date'] >= OPEN and r['biz'] in raw['flow']:
            stock[(r['biz'], r['prod'])] += r['qty']
    for r in d['xs']:
        if r['biz'] in raw['flow'] and r.get('xtype') != '调拨':
            stock[(r['biz'], r['prod'])] -= r['qty']
    want = defaultdict(float)
    for biz, f in raw['flow'].items():
        for code, (name, q, safe) in f['codes'].items():
            want[(biz, prod_of(name))] += q
        for m in f['moves']:
            want[(biz, prod_of(m['name']))] += m['qty'] if m['io'] == '入库' else -m['qty']
    bad = [(k, stock[k], v) for k, v in want.items() if abs(stock[k] - v) > 0.001]
    assert not bad, bad[:10]
    n_out = sum(len(f['moves']) for f in raw['flow'].values())
    out.append(f'11月商业销售流向：{n_out} 行出入库都搬了，11/20 三个商业 {len(want)} 个商品的库存数量跟她的表一样。')
    out.append(f'未回款-发：单子 {sum(1 for r in d["qa"] if r["note"].startswith("未回款"))} 行；冀德 63,980、盛航 18,510.2、康宏 1,305、'
               f'江明生物 45,253.97 跟她资金状况一样（沧县、承德见二）。')
    return out


# ===================================================================================== write into the entry book
def _first_free(ws, col, r0=R0):
    r = r0
    while ws[f'{col}{r}'].value not in (None, ''):
        r += 1
    return r


def _put(ws, cmap, rows, r0=R0):
    for i, row in enumerate(rows):
        for k, v in row.items():
            if k in cmap and v is not None and v != '':
                ws[f'{cmap[k]}{r0 + i}'] = v


def apply(wb, d):
    if 'zj' not in d:
        load_cash(d)
        load_rest(d)
    jc = wb[JC]
    jc[f'B{SET["open"]}'] = OPEN
    for r in range(JR0, ACC1 + 1):
        n = jc[f'{ACCc["name"]}{r}'].value
        if n in ZK['acc']:
            jc[f'{ACCc["open"]}{r}'] = ZK['acc'][n]
            jc[f'{ACCc["note"]}{r}'] = (jc[f'{ACCc["note"]}{r}'].value or '') + '；期初＝她 10/31 资金状况'
    r = _first_free(jc, DEPTc['name'], JR0)
    for i, (n, tc, nt) in enumerate(EXTRA_DEPTS):
        jc[f'{DEPTc["name"]}{r + i}'] = n
        jc[f'{DEPTc["note"]}{r + i}'] = nt
    r = _first_free(jc, REGc['name'], JR0)
    for i, n in enumerate(EXTRA_REGIONS):
        jc[f'{REGc["name"]}{r + i}'] = n
    _put(wb[SY], SYc, EXTRA_BIZ, _first_free(wb[SY], SYc['name']))
    _put(wb[RY], RYc, PERSONS, _first_free(wb[RY], RYc['name']))
    _put(wb[WL], WLc, [dict(name=n, wtype=t, full=f, note=nt) for n, t, f, nt in PARTIES], _first_free(wb[WL], WLc['name']))
    _put(wb[KH], KHc, list(d['customers'].values()))
    _put(wb[QA], QAc, d['qa'])
    _put(wb[QK], QKc, d['qk'])
    _put(wb[QY], QYc, d['qy'])
    _put(wb[GJ], GJc, d['gj'])
    _put(wb[XS], XSc, d['xs'])
    _put(wb[ZJ], ZJc, d['zj'])
    _put(wb[JX], JXc, d['jx'])
    _put(wb[XX], XXc, d['xx'])
    _put(wb[RW], RWc, d['rw'])
    ls = wb[LS]
    for i, row in enumerate(d['lsm']):
        for k, v in row.items():
            ls[f'{LSMc[k]}{LS_M0 + i}'] = v
    import plitems89 as PI
    for i, (key, _label) in enumerate(PI.PL_HIST):
        if key in HIST_PL:
            ls[f'{LSPc["amt"]}{LS_P0 + i}'] = HIST_PL[key]
    for i, row in enumerate(d['lsk']):
        for k, v in row.items():
            ls[f'{LSKc[k]}{LS_K0 + i}'] = v
    note_sheet(wb, d)


def fill_report(wb):
    pass                                         # 首页 空着＝最后一笔记录的月份 (2026-11)


# ===================================================================================== 搬资料说明
def note_sheet(wb, d):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.create_sheet('搬资料说明', 1)
    ws.sheet_properties.tabColor = 'C00000'
    ws.column_dimensions['A'].width = 120
    rows = []
    sec = lambda t: rows.append(('h', t))
    li = lambda t: rows.append(('p', t))
    sec('搬资料说明（2026-11-20 她传的 12 个表 → 这本录入本）')
    li('开账日期 2026-11-01：开账那天的余额照她的《资金状况汇总表（截至2026年10月31日）》，资金合计 1,040,612.03、负债合计 1,115,281.11、'
       '资产金额 −74,669.08，报表本【资金状况】最下面“开账那天的净资产”就是这个数。2026 年 1–10 月的进货、收支照她的表搬进来当统计'
       '（不影响余额、利润表），1–10 月的销售额、毛利、费用、利润照她的年计划表和营业利润表放在【历史数据】。11 月以后照新的方式录。')
    li('每一行从哪里来的写在那一行的“备注”。')
    sec('一、搬了什么')
    n_pre_gj = sum(1 for r in d['gj'] if r['date'] < OPEN)
    n_pre_zj = sum(1 for r in d['zj'] if r['date'] < OPEN)
    cnt = [
        ('客户', f'{len(d["customers"])} 个：客户表格 453 个，加上 KA 表、未回款、张恒春直发、11 月流向里出现的；“待补客户（业务员）”'
                 f' {len(d["placeholder"])} 个是 11 月流向只写了业务员的'),
        ('人员', f'{len(PERSONS) + 1} 个：业务员按她的高开表、流向（天津 101–114 的编号、石家庄、唐山、承德底价结算），后勤按 10 月工资表'),
        ('商业', '原来的 8 个（沧县药材、冀德、承德润华、天津安泰、盛航、康宏、江明生物、张恒春直发）加唐山三批、惠笠（她的表里有）'),
        ('期初应收', f'{len(d["qa"])} 行：未回款-发 的单子一笔一行，加上她资金状况比未回款表多的（见二）'),
        ('期初库存', f'{len(d["qk"])} 行：11月商业销售流向 三个商业的“期初数量”（11/1）'),
        ('期初余额', f'{len(d["qy"])} 行：保证金、借款、应付利息、计划款、配送费、后勤工资、高开返点、晒单红包等（见二）'),
        ('购进', f'{len(d["gj"])} 行：2026 年 1–10 月采购往来明细 {n_pre_gj} 行（开账以前，只算供应商进货统计；张恒春直发客户的记在'
                 f'“张恒春直发”），11 月流向的“公司入库”和调货 {len(d["gj"]) - n_pre_gj} 行（单价照对应的采购往来）'),
        ('销售', f'{len(d["xs"])} 行：11 月流向的出库（和退货回库）、张恒春 11 月直发 6 行、兰沙燕 11/2 直发 2 行'),
        ('资金台帐', f'{len(d["zj"])} 行：现金日记账 1–11 月每一行（1–10 月 {n_pre_zj} 行只算收支统计），加 11/20 微信零钱通收益 9.69'),
        ('进项、销项发票', f'{len(d["jx"])}、{len(d["xx"])} 行：沧县 4–9 月、冀德 8–9 月的进销项发票明细表'),
        ('任务目标', f'{len(d["rw"])} 行：年计划、张恒春（按区域）、力健能、今增、唐山王爱华和马骏、祝君康'),
        ('历史数据', f'① 2026-01～10 月度汇总（年计划表）② 营业利润表 1–10 月本年累计 ③ KA 客户每月销售 {len(d["lsk"])} 行'),
    ]
    for k, v in cnt:
        li(f'【{k}】{v}')
    sec('二、开账（2026-11-01）的期初怎么来的')
    li('账户：农行公户 1,558.95、招商银行卡 21,344.28（她日记账的“银行卡”）、微信 35,591.71（基础资料 ② 期初余额）。')
    li('应收账款按商业跟她资金状况一样：沧县 399,271.58、冀德 63,980、盛航 18,510.2、康宏 1,305、江明生物 45,253.97、承德润华 11,800.43、'
       '天津安泰 6,438.68、张恒春直发返利 46,591.64。未回款表的单子一笔一行（兰天 14,038.2 那笔对私已收 5 千，记剩下的 9,038.2）；'
       '沧县多出来的 89,115.82 记一行在沧县药材（11 月初回款、未回款表没列的：圣德尔康、鸿泽堂、康寿福 9 月货款，京东代收 10 月货款，'
       '业务员交的 10 月销售款），11 月的这些回款先冲这一行；承德的按业务员（11 月交的 10 月底价货款），剩下 1,429.76 记在承德润华。'
       '“以上暂时忽略”的 2 行、康宏和盛航“调拨未平账”的 34＋4 行（39,684、39,272.7）没搬（她资金状况也没算）。')
    li('未回款表里业务员的单子，底价填成跟单价一样：开账以前的高开不再自动暂扣、补发；她 10/31 欠各团队的高开返点（10 月实发＋暂扣，'
       '例如唐山 44,203.64＝10 月实发 22,735.79＋暂扣 21,467.85）照资金状况放在期初余额，按事业部。11 月以后的销售自动算暂扣、补发。')
    li(f'库存：流向期初数量×进货价 沧县 {d["stock_val"]["沧县药材"]:,.2f}、承德润华 {d["stock_val"]["承德润华"]:,.2f}、冀德 4,275（冀德跟她一样）。'
       '她的沧县 178,775.6：其中 23,364 是 10/30 付款、11/1 才到沧县的今增（双草、肝精、金砂），记成期初预付货款、11/1 购进；'
       '还差 14,481.75、承德差 524.11 不知道是哪些货，各记一行“库存商品（无数量）”，请盘点后改。江明生物 21,337.88 没有数量明细，也是一行。')
    li('负债：贷款 385,175.22（借款，往来单位“银行贷款”）、应付利息 34,126.23（其他应付）、车贷 119,910.12、投资款 250,000（借款）、'
       '应付保证金 15,000（沧县、邯郸终端周林东、康宏各 5,000）、计划款 张恒春 80,137.5（张恒春到沧县的 8/12、8/27、9/7、9/30 两笔、10/12 '
       '六笔还没付，跟她的数一样）、益生菌 32,928、燕窝 16,455、配送费四个商业、后勤工资 37,705.3（10 月工资表三个人 32,705.3，'
       '另 5,000 先当明明姐的）、高开返点五行、崔相鹏 1,221.1（其他应付）、晒单红包 23,115（没分连锁）。上游保证金 140,000、后勤备用金 2,000。')
    sec('三、跟她的表对过的数')
    for t in d.get('checks', []):
        li(t)
    sec('四、没搬的')
    li('未回款-发：“以上暂时忽略”2 行、调拨未平账 38 行（康宏 34 行 39,684、盛航 4 行 39,272.7）；“盛航未开发票”是提醒（世纪九天那笔在应收里）。')
    li('采购往来明细：2026 年以前的；11/17 涿州康泰 5 件“发货中”（流向还没入库）；济南益生菌等 2026 年没有进货的厂家。')
    li('直营连锁返利红包：1–10 月的明细是开账以前的（录入本的返利红包从 11 月起记）；10/31 欠的 23,115 一行在期初余额。')
    li('11月商业销售流向右边的产品库存表（期初、入库、出库、库存）是公式，用来核对：报表本【进销存】11 月底的数量跟她的库存数量一样（见三）。')
    li('需求工作簿里的截图：营业利润表、年计划、资金状况、工资表只拿来定期初和历史数据，产品利润分析表没有搬。')
    sec('五、要她确认的')
    for t in QUESTIONS:
        li(t)
    for i, (kind, text) in enumerate(rows, 1):
        c = ws.cell(i, 1, text)
        c.alignment = Alignment(wrap_text=True, vertical='top')
        if kind == 'h':
            c.font = Font(bold=True, size=12 if i > 1 else 14, color='FFFFFF' if i == 1 else '1F3864')
            if i == 1:
                c.fill = PatternFill('solid', fgColor='1F3864')
            ws.row_dimensions[i].height = 24
        else:
            ws.row_dimensions[i].height = max(18, 16 * (len(text) // 70 + 1))


QUESTIONS = [
    '1. 11 月流向只写了业务员的 387 行，客户先记“待补客户（业务员）”，单价空着按价格表的供货价（报表本这些行有“注意”）：请按随货同行单改成真的客户和单价，'
    '应收、高开、客户销售才对。',
    '2. 11 月初的回款：京东代收、业务员交的“10 月销售款”、圣德尔康和鸿泽堂 9 月货款，先冲沧县那一行期初应收（89,115.82）；哪几家的，'
    '请在资金台帐把对象改成客户（未回款表里还开着的单子才会结掉）。',
    '3. 同笑堂 4,786、百诺 4,140 是业务员收了货款交来底价（和高开费用），剩下的是他的高开：这种要不要按“业务员结算”记（结算填业务员结算）。',
    '4. 期初库存差额：沧县 14,481.75、承德 524.11 记成“库存商品（无数量）”，请盘点后改成数量（或删掉）。',
    '5. 林存江（林总）：10 月工资表是经理，流向里也有他名下的出库：先当后勤，他的出库按公司开货（没有高开）。',
    '6. 刘美丽、小鱼儿、崔志的事业部（先放天津、天津、石家庄）；侯丹丹（流向有时写候丹丹）、周鑫（日记账写周新）是不是同一个人。',
    '7. 后勤工资 37,705.3 里多出来的 5,000 先当明明姐 10 月工资（私户部分）；明明姐的姓名、岗位。后勤备用金 2,000 是谁拿的。',
    '8. 张恒春直发：业务员的高开怎么算（价格表底价 14.5 比直发价 14.4 还高，11 月直发给侯丹丹客户的先不算高开）；“张恒春直发高开返点”'
    ' 5,293.17 是谁的。',
    '9. 天津安泰、盛航、康宏、唐山三批、惠笠的过票收费规则（先按沧县药材）。',
    '10. 投资款 250,000 是谁的、怎么还；车贷每月 5,450.46 都记还本金（没有拆利息）对不对。',
    '11. 张恒春“天津沧州”的任务：新帐套的区域天津、沧县是分开的，任务分两行看；力健能的任务先只算 400 克。',
    '12. 兰沙燕直接发客户的（祝君康 50、景天 30）记成江明生物的购进和销售，售价按供货价 149（实际多少）。',
]


# ===================================================================================== checks after the merged recalc
def _sheet_find(ws, text, col='B', vcol='D'):
    for r in range(1, ws.max_row + 1):
        if ws[f'{col}{r}'].value == text:
            return ws[f'{vcol}{r}'].value
    return None


def verify(src, d):
    out = []
    ok = lambda name, got, want, tol=0.005: out.append((name, got, want, got is not None and abs((got or 0) - want) <= tol))
    zk = src['资金状况']
    ok('开账那天的净资产', _sheet_find(zk, '开账那天的净资产'), -74669.08)
    ok('资金状况核对', _sheet_find(zk, '差额（资产金额－应有的）'), 0)
    # account balances at the end (her 11/20 split: 银行卡 64,953.87, 微信 76,688.43 incl. the 9.69)
    ac = {}
    for r in range(5, zk.max_row + 1):
        c, v = zk[f'C{r}'].value, zk[f'D{r}'].value
        if c in ('农行公户', '招商银行卡', '微信', '现金'):
            ac[c] = v
    ok('招商银行卡 11 月底', ac.get('招商银行卡'), 64953.87)
    ok('微信 11 月底', ac.get('微信'), 76688.43)
    ok('农行公户 11 月底', ac.get('农行公户'), 1558.95)
    # stock: 11 月底 every 商业 × 商品 = her 流向 库存数量
    kd = src['库存底稿']
    hdr = {}
    for c in range(1, kd.max_column + 1):
        v = kd.cell(7, c).value
        if v:
            hdr.setdefault(v, []).append(c)
    sp_names = [src['商品'][f'{SPc["name"]}{r}'].value for r in range(R0, SP1 + 1)]
    sy_names = [src['商业'][f'{SYc["name"]}{r}'].value for r in range(R0, SY1 + 1)]
    want = defaultdict(float)
    for biz, f in d['raw']['flow'].items():
        for code, (name, q, safe) in f['codes'].items():
            want[(biz, prod_of(name))] += q
        for m in f['moves']:
            want[(biz, prod_of(m['name']))] += m['qty'] if m['io'] == '入库' else -m['qty']
    bad = []
    pcol = hdr['p'][-1]
    for (biz, prod), q in want.items():
        b = sy_names.index(biz) + 1
        i = sp_names.index(prod)
        got = kd.cell(8 + i, hdr[f'q{b}'][-1]).value
        assert kd.cell(8 + i, pcol).value == i + 1
        if abs((got or 0) - q) > 0.001:
            bad.append((biz, prod, got, q))
    out.append(('11 月底库存（商业×商品）跟流向一样', len(want) - len(bad), len(want), not bad))
    # 首页 problem counts
    hp = src['首页']
    reds = {}
    for r in range(16, 45):
        n, red, warn = hp[f'A{r}'].value, hp[f'B{r}'].value, hp[f'C{r}'].value
        if n and isinstance(red, (int, float)):
            reds[n] = (red, warn)
    for name, got, want_, good in out:
        print(('ok  ' if good else 'BAD ') + f'{name}: {got} ({want_})')
    if bad:
        print('  stock diffs:', bad[:20])
    print('首页 红字/注意:', {k: v for k, v in reds.items() if v != (0, 0)})
    d['checks'] = [f'{name}：{got:,.2f}（她的 {want_:,.2f}）' if isinstance(got, float) else f'{name}：{got}／{want_}'
                   for name, got, want_, good in out]
    return out, reds
