"""A093 读 2026-11-28 上传的《弛得开供应商汇总表2026.10(1).xlsx》，整理成 供应商 + 进货明细（一笔一行）。

只适用那次上传：表名、行号、她的合计都有 assert。
  支出汇总表（第 3～103 行）每一家 → 供应商（项目、税点、收款方式、收款单位、账号、开户行）；
  缴税、社保（第 7～10 行）、工资（第 99～101 行）、李总明细（第 102 行）不是供应商，没搬；
  每家的对账单 → 进货明细（对账单上每一笔有金额的行；只有件数、尺码没有金额的行没搬）；
  支出汇总表直接填数字、没有对账单的（别致纺织、鹏展…）一家一行（=a+b 的拆成几行），没有日期的记 2026-10-31。
每家搬过来的金额加起来跟她「10月对账金额」(D 列) 比：一样的打 ok，不一样的写原因（EXPLAIN）。

python3 -I extract93.py <xlsx> [--show 供应商 …] [--json out.json]
"""
import sys, re, json, datetime as dt, warnings
from collections import OrderedDict, defaultdict
warnings.filterwarnings('ignore')

SUMMARY = '2026年10月支出汇总表'
YEAR = 2026
EOM = dt.date(2026, 10, 31)          # 没有日期的记这天（她这张表是 10 月的）
NOT_SUPPLIER = {7: '缴税（增值税）', 8: '缴税（残疾人保障金）', 9: '缴税（个人所得税）', 10: '社保',
                99: '对公发放工资', 100: '私账发放工资', 101: '微信发放工资', 102: '李总明细（李总私账的零星支出）'}
NOT_SHEETS = ['2026年10月对公工资表', '2026年10月私账工资表', '2026年10月微信工资表', 'Sheet2', 'Sheet1', 'Sheet4',
              '李总明细（10月)', '026年10月对公发放工资', '2026年10月私账发放工资', '2026年10月微信发放工资', '弛得开-建行明细(10)']
# 支出汇总表 C 列的名称 → 新的供应商名称（其他照抄，去掉换行和前后空格）
RENAME = {3: '厂房租金', 4: '厂房电费', 5: '厂房水费', 17: '阴志华订餐', 29: '倾情布行', 60: '盈佳印花厂', 76: '货拉拉',
          91: '洪海加工厂', 92: '许振彬.上犹加工厂', 93: '凯利.南康加工厂', 94: '衣皇.安远加工厂', 95: '熠伟.安远加工厂',
          96: '中胜加工厂', 97: '隆盛加工厂', 98: '豪东加工厂'}
RENAME_NOTE = {29: '原表名称：倾情布行（11月退布-数）', 60: '原表名称：盈佳印花厂（4428D)', 76: '原表名称：货拉拉/'}


def CI(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def blank(v):
    return v is None or (isinstance(v, str) and v.strip() in ('', 'null', '/', '-', '—'))


def txt(v):
    if blank(v):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).replace('\t', ' ').replace('\r', ' ').replace('\n', ' ').strip()
    s = re.sub(r'\s{2,}', ' ', s)
    return s or None


def num(v):
    if isinstance(v, bool) or blank(v):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(',', '').replace('¥', '').replace('￥', '')
    try:
        return float(s)
    except ValueError:
        return None


def serial(d):
    return (d - dt.date(1899, 12, 30)).days


def from_serial(n):
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(n))


def eom(y, m):
    return (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


def pdate(v, mode='auto'):
    """→ (date, how) ; how 记下原表的写法，不是正常日期时写进备注"""
    if blank(v):
        return None, None
    if isinstance(v, dt.datetime):
        return v.date(), None
    if isinstance(v, dt.date):
        return v, None
    if isinstance(v, (int, float)):
        if 40000 < v < 60000:
            return from_serial(v), None
        if mode == 'dec' and 1 <= v < 13:          # 东晟：10.02＝10月2日、10.1＝10月10日
            m = int(v)
            d = int(round((v - m) * 100))
            return dt.date(YEAR, m, d), f'原表日期写 {v:g}'
        raise ValueError(f'认不出的日期 {v!r}')
    s = str(v).strip()
    m = re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', s)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3])), None
    m = re.match(r'^(\d{1,2})月(\d{1,2})[号日]?$', s)
    if m:
        return dt.date(YEAR, int(m[1]), int(m[2])), f'原表日期写「{s}」'
    m = re.match(r'^(\d{1,2})[-.](\d{1,2})$', s)
    if m:
        return dt.date(YEAR, int(m[1]), int(m[2])), f'原表日期写「{s}」'
    m = re.match(r'^(\d{4})/(\d{1,2})/$', s)
    if m:
        return eom(int(m[1]), int(m[2])), f'原表日期只写了「{s}」，记月底'
    raise ValueError(f'认不出的日期 {v!r}')


STYLE = re.compile(r'^\s*((?:[A-Z]{2,4}\d{3,5}[A-Z]?)|(?:\d{3,5}[A-Z]{1,3}(?:-[A-Z0-9]{1,2})?))(?![0-9])')


def split_style(s):
    """'WTC3031 黑白灰千鸟格' → ('WTC3031', '黑白灰千鸟格')；'10263D-1款' → ('10263D-1', '')"""
    s = txt(s)
    if not s:
        return None, None
    m = STYLE.match(s)
    if not m:
        return None, s
    rest = s[m.end():].lstrip('款# ').strip(' -，,/')
    return m.group(1), rest or None


def clean_style(v):
    t = txt(v)
    if not t:
        return None
    t = re.sub(r'[款#\s]+$', '', t)
    return t or None


class Row:
    def __init__(self, data, r):
        self.data, self.r = data, r

    def __call__(self, c):
        row = self.data[self.r - 1] if self.r - 1 < len(self.data) else ()
        i = CI(c) - 1
        return row[i] if i < len(row) else None


def join(*vals, sep=' '):
    out = [t for t in (txt(v) for v in vals) if t]
    return sep.join(out) or None


def getf(R, spec):
    if spec is None:
        return None
    if callable(spec):
        return spec(R)
    if isinstance(spec, tuple) and spec and spec[0] == '=':
        return spec[1]
    if isinstance(spec, (tuple, list)):
        return join(*[R(c) for c in spec])
    return R(spec)


def K(v):
    return ('=', v)


FIELDS = ('date', 'doc', 'style', 'name', 'color', 'pcs', 'qty', 'sqty', 'unit', 'price', 'amt', 'note')

# ───────────────────────── 每家对账单怎么读 ─────────────────────────
# rows：数据的行（她合计公式的范围）；fill：空着＝跟上一行一样（她的表、对方的系统都是这样写的）
# 字段：列字母、几个列（用空格接起来）、函数 (R)->值、K(常数)
STD = dict(date='A', doc='B', style='C', name='D', color='E', pcs='F', unit='G', qty='H', price='I', amt='J', note='L')  # 她自己的格式
CFG = OrderedDict()


def cfg(sup, sheet, rows, **kw):
    CFG[sup] = dict(sheet=sheet, rows=rows, **kw)


def pcs_paren(c):
    """时新 '743(9匹)' → 9"""
    def f(R):
        m = re.search(r'\((\d+(?:\.\d+)?)\s*[匹条卷]\)', str(R(c) or ''))
        return float(m.group(1)) if m else None
    return f


def pcs_full(c):
    """东晟 '180G仿棉拉架（14条）' → 14"""
    def f(R):
        m = re.search(r'[（(](\d+)条[）)]', str(R(c) or ''))
        return float(m.group(1)) if m else None
    return f


def style_of(c):
    return lambda R: split_style(R(c))[0]


def rest_of(c):
    return lambda R: split_style(R(c))[1]


def doc2(c):
    """良弘 '销售单\\nBD-20261025-0039' → 'BD-20261025-0039'"""
    def f(R):
        s = R(c)
        if blank(s):
            return None
        parts = [p.strip() for p in str(s).split('\n') if p.strip()]
        return parts[-1]
    return f


def note_with(base, **extra):
    """备注＝几列，前面加说明（'缸号 '…）"""
    def f(R):
        out = []
        for c in base:
            t = txt(R(c))
            if t:
                out.append(t)
        for label, c in extra.items():
            t = txt(R(c))
            if t:
                out.append(f'{label}{t}')
        return '；'.join(out) or None
    return f


# ① 面料、辅料（对方系统导出的对账单）
cfg('恒泰颗粒', '恒泰颗粒', [(18, 20)], date='C', name='D', unit='E', qty='F', price='G', amt='H',
    fill=('date',), undated_note='没有日期，记 10/31')
cfg('佛山丰泰团亿纺织', '佛山丰泰团亿纺织', [(3, 6)], date='B', name='D', doc=K(None), amt='E',
    note=lambda R: f'账户：{txt(R("C"))}', fill=())
cfg('兴利来文具', '兴利来文具', [(4, 16)], date='C', doc='B', name='D', unit='E', qty='F', price='G', amt='H', fill=())
cfg('黄欢炒粉', '黄欢炒粉', [(3, 26)], date='A', doc='B', name=K('订餐（炒粉）'), amt='C', fill=())
cfg('阴志华订餐', '订餐', [(4, 33)], date='A', name=K('订餐'), qty='D', unit=K('份'), price='E', amt='F',
    note=lambda R: join('上午', txt(R('B')), '人、下午', txt(R('C')), '人', sep='') if not blank(R('B')) else None, fill=())
cfg('东晟纺织', '东晟纺织（10月）', [(7, 135)], dmode='dec', date='A', doc='B', style=style_of('C'), color=rest_of('C'),
    name='D', pcs=pcs_full('D'), unit='E', qty='F', price='G', amt='H', fill=('date', 'doc'))
cfg('东粤投资', '东粤投资(10月）', [(7, 78)], date='B', doc='C', style=style_of('G'), name=('D', 'E'), color=('H', 'I'),
    pcs='J', qty='K', unit=lambda R: '公斤' if num(R('K')) else None, price='M', amt='N',
    note=note_with(('P', 'G'), 缸号='F', 提货='O'), fill=(), extra_names={73: '运费（客户多退，扣客户运费）'})
cfg('时新数码', '时新数码(10月）', [(5, 52)], date='A', doc='K', style='C', name=('B', 'D'), pcs=pcs_paren('F'), qty='E',
    unit='G', price='H', amt='I', note='J', fill=('date', 'doc'))
cfg('杰之盛纺织', '杰之盛（10月）', [(3, 17)], date='E', doc='D', name=('F', 'G'), color=('H', 'I'), unit='J', pcs='K', qty='L',
    sqty='N', price='O', amt='P', note=note_with(('C',), 空差='M'), fill=())
cfg('中铭纺织', '中铭纺织（10月）', [(3, 119)], date='A', doc='C', style=lambda R: split_style(R('P'))[0], name='D', color='E',
    pcs='F', qty='G', sqty='H', unit='I', price='J', amt='K',
    note=lambda R: join(txt(R('B')) if txt(R('B')) not in ('销售出库结算',) else None, txt(R('P'))),
    fill=('date', 'doc', 'style'), name_if_blank='B')
cfg('恒立纺织', '恒立纺织（10月）', [(3, 66)], date='B', doc='D', name=('E', 'F'), color='G', pcs='I', qty='J', sqty='L',
    unit='M', price='N', amt='O', note=note_with((), 缸号='H', 空差='K', 类型='A'), fill=('date', 'doc'))
cfg('裙紫纺织', '裙紫纺织(10月）', [(8, 26)], date='A', doc='C', style=lambda R: split_style(R('Y'))[0], name='J', color='K',
    pcs='L', qty='M', unit='N', price='O', amt='P', note=note_with(('Y',), 类型='G'), fill=('date', 'doc'))
cfg('满州纺织', '满州纺织(10月）', [(9, 12)], date='A', doc='C', style=lambda R: split_style(R('Y'))[0], name='J', color='K',
    pcs='L', qty='M', unit='N', price='O', amt='P', note='Y', fill=())
cfg('祥瑞服装', '祥瑞服装10月', [(3, 58)], date='A', doc='B', style=lambda R: split_style(R('K'))[0], name=('C',), color='D',
    qty='E', pcs='F', unit='G', price='H', amt='I', note='K', fill=('date', 'doc', 'style'))
cfg('宏雅纺织', '宏雅纺织（10月）', [(4, 4)], date='A', doc='B', style=lambda R: split_style(R('P'))[0], name='E', color='F',
    pcs='G', qty='H', unit='I', price='J', amt='K', note='P', fill=())
cfg('倾情布行', '倾情布行', [(8, 26)], date='A', doc='B', style=lambda R: split_style(R('R'))[0], name='F', color='G',
    pcs='I', qty='J', unit='K', price='L', amt='M', note=note_with(('R',), 批号='H', 类型='D'), fill=('date', 'doc', 'style'))
cfg('良弘纺织', '良弘纺织（10月）', [(28, 52)], date='A', doc=doc2('G'), style=lambda R: split_style(R('AZ'))[0], name='AD',
    color='AG', pcs='AL', qty='AN', sqty='AU', unit='AV', price='AW', amt='AX', note='AZ', fill=('date', 'doc', 'style'))
cfg('娟子花边', '娟子花边', [(3, 8)], **dict(STD, qty='F', pcs=None, unit='G', note=('K', 'L')), fill=('date', 'doc', 'style', 'name'))
cfg('桥头纽扣', '桥头纽扣', [(3, 18)], date='A', doc='B', style='C', name='D', color='E', unit='F', qty='G', price='H', amt='I',
    note=('J', 'K'), fill=('date', 'doc', 'style', 'name'))
cfg('永利染色厂', '永利染色', [(4, 15)], date='B', doc='A', style='D', name='E', unit='F', qty='G', price='H', amt='I', color='J',
    fill=())
cfg('星盛纽扣', '星盛纽扣', [(3, 8)], date='A', doc='B', style='C', name='D', color='E', unit='F', qty='G', price='H', amt='I',
    note=('J', 'K'), fill=('date', 'doc', 'style', 'name'))
cfg('品渡服装辅料', '品渡服装辅料', [(5, 26)], date='A', doc='B', name='C', unit='D', qty='E', price='F', amt='G',
    fill=('date', 'doc'))
cfg('新耀辅料', '新耀服饰', [(4, 5)], date='B', doc='E', name=K('辅料'), amt='C', note='F', fill=())
cfg('炜晟拉链', '炜晟拉链', [(3, 69)], date='A', style='B',
    name=lambda R: join(re.sub(r'^\d+、|;$', '', txt(R('F')) or '') or None, ('（' + txt(R('G')) + '码）') if txt(R('G')) else None, sep=''),
    color=('D', 'E'), qty='J', sqty='K', unit=K('条'), price='L', amt='M',
    note=lambda R: join(('面料：' + txt(R('C'))) if txt(R('C')) else None, ('采购 ' + txt(R('H'))) if num(R('H')) else None,
                        ('交期 ' + str(pdate(R('I'))[0])) if not blank(R('I')) else None, txt(R('N')), sep='；'),
    fill=('date',))
cfg('博跃包装材料有限公司', '博跃包装', [(4, 21)], date='A', doc='B', name=('C', 'D'), unit='E', qty='F', price='G', amt='H',
    fill=('date', 'doc'))
cfg('惠州市华琴货运有限公司', '惠州市华琴货运有限公司', [(4, 33)], date='A',
    name=lambda R: join('运费', txt(R('E')), join(txt(R('C')), '→', txt(R('D')), sep='')), unit=K('趟'), pcs='G', qty=K(1), price='H',
    amt='H', note=lambda R: join(f'车牌 {txt(R("B"))}' if txt(R('B')) else None, f'{num(R("G")):g} {txt(R("F")) or ""}' if num(R('G')) else None,
                                 txt(R('I')), sep='；'), fill=())
cfg('骏雄包装', '骏雄包装', [(8, 10)], date='A', doc='B', style='C', name='D', qty='E', price='F', amt='G', fill=())
cfg('龙盛达辅料', '龙辉达', [(7, 12)], date='B', doc='C', name='D', qty='E', price='F', amt='G', fill=('date', 'doc'))
cfg('科宇纽扣', '科宇纽扣', [(3, 9)], date='A', doc='I', style='B', name='C', color='D', qty='E', unit='F', price='G', amt='H', note='J',
    fill=('date',))
cfg('八方辅料', '八方辅料', [(7, 18)], date='B', name=('C', 'D'), unit='E', qty='F', price='G', amt='H', note='I', fill=())
cfg('广州艺彩纺织', '广州艺彩纺织', [(3, 13), (15, 23), (25, 27)], **STD, fill=('date', 'doc', 'style', 'name'),
    tax_rows={15: '8%税点（10/19 那批）', 25: '8%税点（10/24 那批）'})
cfg('精诚至尚', '精诚至尚', [(3, 29)], date='A', name=lambda R: join('运费', join(txt(R('B')), '→', txt(R('C')), sep=''), txt(R('D'))),
    qty='E', unit=K('条'), price='F', amt='G', note='H', fill=())
cfg('合诚压花厂', '合诚压花', [(11, 12)], date='B', doc='C', style='D', name=lambda R: join('压花', txt(R('E'))), color='F', unit='G',
    qty='H', sqty='I', price='J', amt='K', fill=('date', 'doc'))
cfg('李龙贴合', '李龙贴合', [(3, 7)], date='A', doc='B', name='C', unit='D', qty='E', price='F', amt='G', note=('H', 'I'), fill=())
cfg('达熙布行', '达熙纺织', [(3, 10)], **dict(STD, note=('K', 'L')), fill=('date', 'doc', 'style'),
    tax_rows={10: '8%税费'})
cfg('金丰辅料', '金丰辅料', [(3, 20)], date='A', doc='B', style=style_of('C'), name='D',
    note=lambda R: join(rest_of('C')(R), txt(R('H')), sep='；'), qty='E', price='F', amt='G', fill=('date', 'doc'))
cfg('中泰中越', '中越（中泰）', [(3, 12)], **dict(STD, note=('K', 'L')), fill=('date', 'doc', 'style', 'name'))
cfg('朋诚罗纹', '朋诚罗纹', [(3, 21)], date='A', doc='B', style=style_of('C'),
    note=lambda R: join(rest_of('C')(R), (f'米数 {num(R("F")):g}' if num(R('F')) and num(R('H')) else None), txt(R('K')), sep='；'),
    name='D', color='E', unit=lambda R: R('G') if num(R('H')) else '米', qty=lambda R: R('H') if num(R('H')) else R('F'),
    price='I', amt='J', fill=('date', 'doc', 'style', 'name'))
cfg('绘杰绣花厂', '绘杰绣花厂', [(3, 3)], date='D', style='B', name=K('绣花'), qty='C', sqty='E', price='F', amt='G',
    note=lambda R: join('开单', str(pdate(R('A'))[0]), sep=' '), fill=())
cfg('三彩印花厂', '三彩印花厂', [(5, 10)], date='A', doc='B', style='D', name=K('印花'), color='C', qty='E', sqty='F', price='G', amt='H',
    note='I', fill=('date',), zero_ok=True)
cfg('恒美泰纺织', '恒美泰纺织', [(3, 7)], date='A', style='B', name='C', color='D', unit='F', qty='G', price='H', amt='I',
    note=lambda R: join(f'米数 {num(R("E")):g}' if num(R('E')) else None, txt(R('J')), sep='；'), fill=('date', 'style', 'name'))
cfg('创达印花厂', '创达印花', [(3, 4)], date='B', style=style_of('C'), name=lambda R: join('印花', rest_of('C')(R)), qty='D', price='E',
    sqty='F', amt='G', note=lambda R: join(txt(R('A')), txt(R('H')), sep='；'), fill=())
cfg('恒达-撗间纺', '恒达.横间纺', [(3, 6)], **dict(STD, note=('K', 'L')), fill=('date', 'doc', 'style', 'name'))
cfg('顺裕印花', '顺裕印花', [(3, 3)], date='B', style=style_of('C'), name=lambda R: join('印花', rest_of('C')(R)), qty='D', price='E',
    sqty='F', amt='G', note=lambda R: join(txt(R('A')), txt(R('H')), sep='；'), fill=(), undated_note='没有日期，记 10/31')
cfg('亨和纺织', '亨和纺织', [(3, 6)], **dict(STD, note=('K', 'L')), fill=('date', 'doc', 'style', 'name'))
cfg('1+1纺织', '1+1纺织', [(3, 9)], **dict(STD, note=('K', 'L')), fill=('date', 'doc', 'style', 'name'))
cfg('秀泰纺织', '秀泰纺织', [(3, 6), (8, 17), (19, 19)], date='A', doc='B', style='C', name='D', color='E', pcs='G', unit='H',
    qty='I', price='J', amt='K', note=lambda R: join(f'米数 {num(R("F")):g}' if num(R('F')) else None, txt(R('L')), sep='；'),
    fill=('date', 'doc', 'style', 'name'), tax_rows={8: '6%税点（10/6 那批，弛得开对公）', 19: '6%税点（10/27 那批，广联对公）'})
cfg('永恒线业', '永恒线业', [(7, 307)], date='A', doc='B', color='C', name=lambda R: join('线', txt(R('D'))), qty='E', unit=K('个'),
    price='F', amt='G', fill=('date', 'doc'))
cfg('锦宏辅料', '锦宏辅料', [(4, 19)], date='A', doc='B', style='C', name='D', color='E', unit='F', qty='G', price='H', amt='I', note='J',
    fill=('date', 'doc', 'style'), extra_names={19: '抹零'})
cfg('信源辅料', '信源辅料', [(3, 14)], date='B', doc='C', name=('D', 'E'), unit='F', qty='G', price='H', amt='I', note='J', fill=())
cfg('鸿兴纸业', '鸿兴纸业', [(3, 7)], date='B', doc='C', name=('D', 'E'), unit='F', qty='G', price='H', amt='I', note='J',
    fill=('date', 'doc'), undated_note='没有日期，记 10/31')
cfg('君众物流', '君众物流', [(3, 83)], date='A', doc='I', name=lambda R: join('运费', txt(R('J'))),
    pcs=lambda R: (num(R('C')) or 0) + (num(R('E')) or 0) or None, amt='G',
    note=lambda R: join(f'布 {num(R("C")):g} 条 {num(R("D")):g} 元' if num(R('C')) else None,
                        f'散件 {num(R("E")):g} 包 {num(R("F")):g} 元' if num(R('E')) and num(R('F')) else (f'散件 {num(R("E")):g} 包' if num(R('E')) else None),
                        ('经手 ' + txt(R('H'))) if txt(R('H')) else None, txt(R('K')), txt(R('L')), sep='；'), fill=())
cfg('顺丰速运', '顺丰速运费用', [(17, 17)], date=K(EOM), doc=K('月结卡号 7524058210'), name='B', qty=K(1), price='D', amt='D',
    note=K('账单周期 2026-10-01～10-31'), fill=(), after=[dict(name='折扣/促销', amt_col='G', neg=True)])
cfg('联昊通物流', '联昊通', [(4, 18)], date='A', doc='B', name=lambda R: join(txt(R('E')), join(txt(R('C')), '→', txt(R('D')), sep='')),
    unit='F', qty='G', price=K(None), amt='H', note='I', fill=())
cfg('安远物流', '安远物流 (2)', [(4, 26)], date='A', name=lambda R: join(txt(R('D')), join(txt(R('B')), '→', txt(R('C')), sep='')),
    unit='E', qty='F', price='G', amt='H', note='I', fill=())
cfg('纸小二', '纸小二', [(8, 8)], date='B', name=('C', 'D'), qty='E', price='F', amt='G', note='H', fill=())
cfg('德龙针车行', '德龙针车行', [(4, 44)], date='B', doc='E', name=K('针车配件/维修'), amt='C', note='F', fill=())
cfg('针车行', '针车行', [(4, 13)], date='C', doc='F', name=lambda R: join('针车配件/维修', txt(R('B'))), amt='D', note='G', fill=())
cfg('家茂捆条厂', '家茂捆条厂', [(3, 61)], date='A', doc='B', style='C', name='D', qty='E', unit=K('卷'), price='F', amt='G', note='H',
    fill=('date', 'doc'))
cfg('华新纽扣', '华新纽扣', [(89, 108)], date='A', style=style_of('B'), name=rest_of('B'), qty='D', sqty='E', unit=K('件'),
    price='F', amt='G', note='H', fill=('date',))
cfg('鼎盖裁床', '鼎盖裁床', [(14, 23)], date=K(EOM), style=style_of('A'), name=lambda R: join('裁床', rest_of('A')(R)), qty='B',
    price='C', amt='D', note=lambda R: join(txt(R('E')), '原表没有日期（10月份对账表），记 10/31', sep='；'), fill=('style', 'name'))
# ② 加工厂（她自己的格式：外发日期、款号、床号、数量、出货时间、单价、结算数、结算金额、外发工序）
PROC = dict(date='F', style='B', name=lambda R: join(txt(R('J')) or '加工', txt(R('D'))), qty='E', price='G', sqty='H', amt='I',
            note=lambda R: join(('外发 ' + str(pdate(R('A'))[0])) if not blank(R('A')) and num(R('A')) else None, txt(R('K')), sep='；'),
            fill=(), zero_ok=True)
cfg('杨文龙裁床', '杨文龙裁床', [(3, 6)], date='A', style='B', name=lambda R: join(txt(R('I')) or '裁床', txt(R('C'))), qty='E',
    sqty='F', price='G', amt='H', note='J', fill=())
cfg('洪海加工厂', '洪海 加 工厂', [(3, 4), (7, 7)], **PROC)
cfg('许振彬.上犹加工厂', '振彬.上犹 加工厂', [(3, 6), (8, 8)], **PROC)
cfg('凯利.南康加工厂', '凯利加工厂', [(3, 3)], **PROC)
cfg('衣皇.安远加工厂', '衣皇.安远  加工厂', [(3, 13), (15, 18)], **dict(PROC, neg={15, 16, 17, 18}))
cfg('熠伟.安远加工厂', '熠伟.安远  工厂', [(3, 4)], date='F', style='B', name=lambda R: join(txt(R('I')) or '加工', txt(R('D'))),
    qty='E', price='G', amt='H', note=lambda R: join(('外发 ' + str(pdate(R('A'))[0])) if num(R('A')) else None, sep='；'), fill=())
cfg('中胜加工厂', '中胜 加 工厂', [(3, 16), (18, 18)], date='F', style='B', name=lambda R: join(txt(R('K')) or '加工', txt(R('D'))),
    qty='E', sqty='G', price='H', amt='I',
    note=lambda R: join(('外发 ' + str(pdate(R('A'))[0])) if num(R('A')) else None, txt(R('L')), sep='；'), fill=(), zero_ok=True,
    extra_names={18: '扣损（计时返工）'})
cfg('隆盛加工厂', '隆盛 加 工厂', [(3, 3)], date='F', style='B', name=lambda R: join(txt(R('J')) or '加工', txt(R('C'))), qty='E',
    price='G', sqty='H', amt='I', note=lambda R: join('外发 ' + str(pdate(R('A'))[0]), txt(R('K')), sep='；'), fill=())
cfg('豪东加工厂', '豪东 加工', [(3, 4), (7, 13), (15, 15)], date='F', style='B',
    name=lambda R: join(txt(R('J')) or ('扣款' if (num(R('I')) or 0) < 0 else '加工'), txt(R('C'))),
    qty='E', sqty='G', price='H', amt='I',
    note=lambda R: join(('外发 ' + str(pdate(R('A'))[0])) if num(R('A')) else None, txt(R('K')), sep='；'), fill=(),
    extra_names={15: '扣款（原表只有金额）'}, no_price={11, 12})

# 支出汇总表直接填的数字（没有对账单）：(行, [(品名, 金额), …])
DIRECT = {12: [('文具', 1020)], 13: [('生活用品', 602)], 14: [('饮用水', 805)], 28: [('布料', 14597)], 30: [('布料', 606)],
          31: [('修色', 456), ('修色', 198)], 45: [('高弹丝线', 263.3)], 47: [('里布', 561)], 49: [('辅料', 4749.2)],
          60: [('印花', 1558)], 63: [('花边', 403), ('花边', 874)], 67: [('商标', 102), ('商标', 300)], 68: [('纸类', 113), ('纸类', 750)],
          69: [('辅料', 175), ('辅料', 475)], 70: [('绳带', 451)], 72: [('染色', 60)], 83: [('纸类', 2098)], 103: [('机械（2×1600）', 3200)]}

# 她的 10 月对账金额用的是对方「货款明细」（每单四舍五入到元），各行加起来差几毛：补一行抹零，合计才跟她的一样
ROUND_FIX = {'祥瑞服装': '祥瑞服装10月!J60', '宏雅纺织': '宏雅纺织（10月）!M4'}
# 金丰：她的 10 月对账金额 6,120.6＝10 月 5,120.6＋8 月份 1,000（原表 A21「5120.6+8月份1000元=6120.6元」）
EXTRA = {'金丰辅料': [dict(date=dt.date(2026, 8, 31), name='8月份货款（原表只写了金额）', amt=1000.0,
                         note='原表只写了「8月份1000元」，没有明细，记 8/31（她的 10 月对账金额有算这 1,000）', src='金丰辅料!22')]}
# 搬过来的跟她的 10 月对账金额不一样的（供应商 → 原因）
EXPLAIN = {'杰之盛纺织': '支出汇总表 D21 空着（I21 写 -11646.5）：10 月退货比进货多，对账单合计 -11,646.50，新账照对账单搬',
           '广州艺彩纺织': '她的合计公式 J28＝J3+J4+J14+J15+J24+J25+J26+J27，少加了 J5（10/3 26皮粉 9.8KG×39＝382.2），新账有算这一行，请她确认'}


def load(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    need = {SUMMARY, '2026年10月厂房租金明细'} | {c['sheet'] for c in CFG.values()}
    data = {}
    for name in wb.sheetnames:
        if name in need:
            data[name] = [list(r) for r in wb[name].iter_rows(values_only=True, max_col=60)]
    assert need <= set(data), need - set(data)
    wf = load_workbook(path, read_only=True, data_only=False)
    fs = [list(r) for r in wf[SUMMARY].iter_rows(values_only=True, max_col=15)]
    return wb.sheetnames, data, fs


def suppliers(data, fs):
    S = data[SUMMARY]
    assert S[1][:7] == ['序号', '项目', '供应商名称', '10月对账金额', '税点', '税额', '当月应付货款'], S[1][:7]
    assert abs(S[103][3] - 4114618.86554) < 0.01, S[103][3]
    out = []
    for r in range(3, 104):
        row = S[r - 1]
        if r in NOT_SUPPLIER:
            continue
        name = RENAME.get(r) or txt(row[2])
        assert name, r
        payee = row[8] if isinstance(row[8], str) else None
        acct = txt(row[9]) if isinstance(row[9], (str, int)) and not str(row[9]).startswith('=') else None
        if acct and 'DISPIMG' in acct:
            acct = None
        mon = row[11]
        if isinstance(mon, (int, float)) and mon > 40000:
            mon = str(from_serial(mon))
        elif isinstance(mon, (int, float)):
            mon = f'{int(mon)}月'
        note = [RENAME_NOTE[r]] if r in RENAME_NOTE else []
        if mon and str(mon) != '10月':
            note.append(f'原表月份：{mon}')
        out.append(dict(r=r, name=name, item=txt(row[1]), tax=num(row[4]) or 0, way=txt(row[7]), payee=txt(payee),
                        acct=acct, bank=txt(row[10]), d=num(row[3]) or 0.0, dform=fs[r - 1][3] if isinstance(fs[r - 1][3], str) else None,
                        mon=txt(mon), note='；'.join(note) or None))
    names = [s['name'] for s in out]
    assert len(names) == len(set(names)), [n for n in names if names.count(n) > 1]
    return out


def lines_of(sup, data, warn):
    c = CFG[sup]
    D = data[c['sheet']]
    fill = c.get('fill', ('date', 'doc'))
    dmode = c.get('dmode', 'auto')
    prev = {}
    out = []
    skipped = []
    for (a, b) in c['rows']:
        for r in range(a, b + 1):
            R = Row(D, r)
            v = {f: getf(R, c.get(f)) for f in FIELDS}
            amt = num(v['amt'])
            has = any(not blank(v[f]) for f in ('style', 'name', 'qty', 'sqty', 'pcs', 'doc'))
            if amt is None or (amt == 0 and not (c.get('zero_ok') and has and (num(v['qty']) or 0) != 0)):
                if has or amt is not None:
                    skipped.append(r)
                continue
            for f in fill:
                if blank(v[f]):
                    v[f] = prev.get(f)
                else:
                    prev[f] = v[f]
                if f == 'doc' and blank(v['date']) is False and not blank(v[f]):
                    pass
            if r in c.get('tax_rows', {}):
                v.update(name=c['tax_rows'][r], color=None, pcs=None, qty=None, sqty=None, unit=None, price=None, style=None)
            if r in c.get('extra_names', {}):
                v['name'] = c['extra_names'][r]
            if blank(v['name']) and c.get('name_if_blank'):
                v['name'] = txt(R(c['name_if_blank']))
            how = []
            d, h = (v['date'], None) if isinstance(v['date'], dt.date) and not isinstance(v['date'], dt.datetime) else pdate(v['date'], dmode)
            if h:
                how.append(h)
            if d is None:
                d = EOM
                how.append(c.get('undated_note', '原表没有日期，记 10/31'))
            if r in c.get('neg', ()):
                amt = -amt
                for f in ('qty', 'sqty'):
                    if num(v[f]) is not None:
                        v[f] = -num(v[f])
                how.append('原表的计时返修是正数、合计时减掉，这里记负数')
            if r in c.get('no_price', ()):
                v['price'] = None
            if c.get('zero_ok') and amt == 0 and num(v['sqty']) is None:
                v['sqty'] = 0
                how.append('原表结算数空着、金额 0（还没对数）')
            line = dict(sup=sup, date=d, doc=txt(v['doc']), style=clean_style(v['style']), name=txt(v['name']), color=txt(v['color']),
                        pcs=num(v['pcs']), qty=num(v['qty']), sqty=num(v['sqty']), unit=txt(v['unit']), price=num(v['price']),
                        amt=amt, note=join(txt(v['note']), *how, sep='；'), src=f"{c['sheet']}!{r}")
            if line['sqty'] is not None and line['qty'] is not None and line['sqty'] == line['qty']:
                line['sqty'] = None
            out.append(line)
            for x in c.get('after', ()):
                a2 = num(R(x['amt_col']))
                if a2:
                    out.append(dict(line, name=x['name'], qty=1, price=-a2 if x.get('neg') else a2, amt=-a2 if x.get('neg') else a2,
                                    note=None, pcs=None))
    return out, skipped


def rent_lines(data):
    """厂房租金明细：租金 24,800；电费＝4 个电表＋电损＋基本电费；水费 1,404"""
    D = data['2026年10月厂房租金明细']
    R = lambda r: Row(D, r)
    assert R(14)('M') == '2026年10月租金' and R(14)('O') == 24800, R(14)('M')
    assert R(18)('N') == '水费(不含税金额)' and R(18)('O') == 1404
    out = [dict(sup='厂房租金', date=EOM, doc=None, style=None, name='2026年10月厂房租金', color=None, pcs=None, qty=1, sqty=None,
                unit='月', price=24800.0, amt=24800.0, note='含税 26,288（税点 6%）', src='2026年10月厂房租金明细!14')]
    tot = 0
    for r in (6, 7, 8, 9):
        q, p, a = num(R(r)('R')), num(R(r)('Q')), num(R(r)('S'))
        out.append(dict(sup='厂房电费', date=EOM, doc=None, style=None, name=f'电费（第 {r - 5} 个电表）', color=None, pcs=None,
                        qty=q, sqty=None, unit='度', price=p, amt=a,
                        note=('原表这一行是 单价×度数+1' if r == 8 else None), src=f'2026年10月厂房租金明细!{r}'))
        tot += a
    out.append(dict(sup='厂房电费', date=EOM, doc=None, style=None, name='电损', color=None, pcs=None, qty=None, sqty=None, unit=None,
                    price=None, amt=num(R(11)('S')), note='电损 0.1', src='2026年10月厂房租金明细!11'))
    out.append(dict(sup='厂房电费', date=EOM, doc=None, style=None, name='基本电费', color=None, pcs=None, qty=80, sqty=None,
                    unit='KV', price=23.0, amt=num(R(12)('S')), note='80KV*23', src='2026年10月厂房租金明细!12'))
    out.append(dict(sup='厂房水费', date=EOM, doc=None, style=None, name='2026年10月水费', color=None, pcs=None, qty=None, sqty=None,
                    unit=None, price=None, amt=1404.0, note='不含税金额', src='2026年10月厂房租金明细!18'))
    return out


def direct_lines(s):
    out = []
    if s['r'] == 76:      # 货拉拉：支出汇总表 D76＝33 笔加起来
        parts = [float(x) for x in s['dform'].lstrip('=').split('+')]
        assert len(parts) == 33 and abs(sum(parts) - s['d']) < 0.005, (len(parts), sum(parts))
        for i, a in enumerate(parts, 1):
            out.append(dict(sup=s['name'], date=EOM, doc=None, style=None, name='货拉拉运费', color=None, pcs=None, qty=None, sqty=None,
                            unit=None, price=None, amt=a, note=f'第 {i} 笔（原表只有金额，没有日期，记 10/31）', src=f'{SUMMARY}!D76'))
        return out
    items = DIRECT[s['r']]
    assert abs(sum(a for _, a in items) - s['d']) < 0.005, (s['name'], items, s['d'])
    for nm_, a in items:
        note = '原表只有金额（支出汇总表直接填的），没有日期，记 10/31'
        if s['mon'] and s['mon'] != '10月':
            note += f'；原表月份 {s["mon"]}'
        qty, price = (2, 1600.0) if s['r'] == 103 else (None, None)
        out.append(dict(sup=s['name'], date=EOM, doc=None, style=None, name=nm_, color=None, pcs=None, qty=qty, sqty=None, unit=None,
                        price=price, amt=float(a), note=note, src=f'{SUMMARY}!D{s["r"]}'))
    return out


def extract(path):
    sheets, data, fs = load(path)
    sups = suppliers(data, fs)
    warn = []
    lines, report, skipped = [], [], {}
    for s in sups:
        if s['name'] in CFG:
            ls, sk = lines_of(s['name'], data, warn)
            if sk:
                skipped[s['name']] = sk
        elif s['r'] in (3, 4, 5):
            ls = [l for l in rent_lines(data) if l['sup'] == s['name']]
        elif s['r'] in DIRECT or s['r'] == 76:
            ls = direct_lines(s)
        elif s['d'] == 0:
            ls = []
        else:
            raise AssertionError(f'没有搬法：{s}')
        for x in EXTRA.get(s['name'], ()):
            ls.append(dict(dict(sup=s['name'], doc=None, style=None, color=None, pcs=None, qty=None, sqty=None, unit=None, price=None),
                           **x))
        if s['name'] in ROUND_FIX:
            diff = round(s['d'] - sum(l['amt'] for l in ls), 2)
            assert 0 < abs(diff) < 1, (s['name'], diff)
            ls.append(dict(sup=s['name'], date=EOM, doc=None, style=None, name='抹零（对方按单四舍五入到元）', color=None, pcs=None,
                           qty=None, sqty=None, unit=None, price=None, amt=diff,
                           note=f'她的 10 月对账金额是对方的「货款明细」（每单四舍五入到元，{ROUND_FIX[s["name"]]}），比各行金额加起来多 {diff:g}',
                           src=ROUND_FIX[s['name']]))
        lines += ls
        got = round(sum(l['amt'] for l in ls), 6)
        report.append(dict(name=s['name'], r=s['r'], d=s['d'], got=got, n=len(ls),
                           oct=round(sum(l['amt'] for l in ls if l['date'].year == 2026 and l['date'].month == 10), 6)))
    used = {c['sheet'] for c in CFG.values()} | {SUMMARY, '2026年10月厂房租金明细'}
    others = [n for n in sheets if n not in used and n not in NOT_SHEETS]
    return dict(suppliers=sups, lines=lines, report=report, skipped=skipped, others=others)


def main():
    args = sys.argv[1:]
    path = args[0]
    show = []
    out_json = None
    if '--show' in args:
        i = args.index('--show')
        show = [a for a in args[i + 1:] if not a.startswith('--')]
    if '--json' in args:
        out_json = args[args.index('--json') + 1]
    X = extract(path)
    bad = 0
    for rp in X['report']:
        diff = round(rp['got'] - rp['d'], 4)
        flag = 'ok' if abs(diff) < 0.005 else ('说明' if rp['name'] in EXPLAIN else '!!')
        bad += flag == '!!'
        print(f"{flag:4s} r{rp['r']:3d} {rp['name'][:12]:12s} 她 {rp['d']:12,.2f} 搬 {rp['got']:12,.2f} 差 {diff:10,.2f}  "
              f"{rp['n']:4d} 行  10月 {rp['oct']:12,.2f}  没搬 {X['skipped'].get(rp['name'], [])}")
    print('供应商', len(X['suppliers']), '行', len(X['lines']), '合计', round(sum(l['amt'] for l in X['lines']), 2),
          '她', round(sum(s['d'] for s in X['suppliers']), 2), '对不上', bad)
    print('没有用到的表', X['others'])
    for nm_ in show:
        for l in X['lines']:
            if l['sup'] == nm_:
                print(' ', l['date'], l['doc'], l['style'], l['name'], l['color'], l['pcs'], l['qty'], l['sqty'], l['unit'],
                      l['price'], l['amt'], l['note'], l['src'])
    if out_json:
        with open(out_json, 'w', encoding='utf-8') as f:
            json.dump(X, f, ensure_ascii=False, indent=1, default=str)


if __name__ == '__main__':
    main()
