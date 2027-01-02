"""把 2026-12 的三张表（平台充电订单、建行明细账整理、邮储对账单整理）填进她最新的三本 A115。只适用 2027-01-02 这次上传。
usage: fill_2026_12.py <她的三本的资料夹> <订单表> <建行表> <邮储表> <输出资料夹>"""
import datetime as dt
import os
import sys
import warnings

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from xmlbook import Book

warnings.simplefilter('ignore')
OB, EB, RB = 'A115-1_平台充电订单.xlsx', 'A115-2_录入本.xlsx', 'A115-3_报表本.xlsx'
GS, YC, WX, WXQ = '建行公户', '邮储私户', '微信小程序（财付通）', '王小青'
SD = '建行收单（扫码、刷卡）'
GW = '国网陕西省电力公司西安供电公司'
ALIAS = {'咸阳盛臻源运输有限公司': '咸阳盛瑧源运输有限公司', '经营者_王卫群': '王卫群'}


def day(v):
    return v.date() if isinstance(v, dt.datetime) else v if isinstance(v, dt.date) else dt.date.fromisoformat(str(v)[:10])


# ---------- 建行 ----------
def bank(path):
    """每一行 dict(i 序号, d, p 户名, m 摘要, x 金额, b 余额, note)。原表第 34～62 行户名、日期、摘要比金额低一行（第 34 行多了一行朱晋毅，
    12-13 少了一行付款人）：挪回来以后财付通的金额跟平台每天的微信应到账一样；12-13 那笔 5,000 按盛瑧源的预付余额推。"""
    ws = openpyxl.load_workbook(path, data_only=True).active
    t = {r[0]: dict(i=r[0], d=day(r[1]), p=r[2] or '', m=r[4] or '', x=round((r[6] or 0) - (r[5] or 0), 2), b=r[7], note='')
         for r in ws.iter_rows(min_row=4, values_only=True) if isinstance(r[0], (int, float))}
    assert len(t) == 118 and t[34]['p'] == '朱晋毅' and t[35]['p'] == '武轩梅' and t[36]['p'] == '段玉军' and t[37]['p'] == '冯博' \
        and '清算' in t[38]['p'] and '财付通' in t[60]['p'] and '鸿德恒通' in t[61]['p'] and t[60]['x'] == 5000
    out = {}
    for i, a in t.items():
        n = dict(a)
        if 34 <= i <= 59:
            s = t[i + 1]
            n.update(d=s['d'], p=s['p'], m=s['m'] or '工资')
        if i in (34, 35, 36):
            n['note'] = '户名待核对'
        if i == 60:
            n.update(p='咸阳盛瑧源运输有限公司', m='盛臻源车队充电预存款', note='户名待核对')
        out[i] = n
    # 第 1 行 11-30 已经在资金台帐；30～33 是当天转出又冲回的一组（手续费 4.5、朱晋毅 2,000），照以前的做法不记
    assert sum(out[i]['x'] for i in (30, 31, 32, 33)) == 0
    return [out[i] for i in sorted(out) if i not in (1, 30, 31, 32, 33)]


BANK_CUST = ('嘉武祥恒', '予希盛途', '晨宇顺畅', '中江凯盛', '泰汇运输', '文琛蓉', '韩城利隆', '鸿茂晟德', '盛瑧源', '中港智慧', '鸿福畅安', '景恒筑邦',
             '博芮祥宇', '友皇运输', '鸿德恒通', '军朋建材', '骏驰鼎运', '泰鑫速达')


def bank_row(n):
    """(摘要, 往来单位, 收支类别, 备注)"""
    p, m, x = ALIAS.get(n['p'], n['p']), n['m'].strip(), n['x']
    io = '电子汇入' if x > 0 else '电子转账'
    if '财付通' in p:
        return f'财付通转入（{m}）', WX, '收微信到账', ''
    if '待清算商户' in p:
        return '收单清算款', SD, '收充电款', ''
    if p == GW:
        return '电费（11月）', GW, '付电费', ''
    if '鑫能运达' in p:
        return f'{io}：{m}', p, '单位往来', ''
    if p == WXQ and '刘涛' in m:
        return f'{io}：{m}', '刘涛', '个人往来', ''
    if p == WXQ:
        return f'{io}：{m}', WXQ, '股东往来', ''
    if p in ('武轩梅', '段玉军', '冯博', '王娟'):
        return f'{io}：{m}', p, '工资', n['note']
    if '凯泽恩' in p:
        return f'{io}：{m}', p, '付工程款', ''
    if '润诚达' in p:
        return f'{io}：{m.rstrip("（")}', p, '付设备款', ''
    if '保险费' in m:
        return m, '', '社保公积金', ''
    if m == '结息':
        return m, '', '利息收入', ''
    if any(k in p for k in BANK_CUST):
        assert x > 0
        return f'{io}：{m}', p, '收充电款', n['note']
    raise ValueError(n)


# ---------- 邮储 ----------
SHOPS = {'福利费': ('福多多配送', '张润生鲜肉', '文锐粮油', '梦飞一次性餐具', '博丰厨具', '仁合气站', '周大头烧烤'),
         '办公费': ('旺客隆购物', '觅子红良商店', '金福门超市'), '业务招待费': ('毛玲茶叶',), '站点运维': ('五金电动工具', '绿意达鑫重卡充电站'),
         '车辆费用': ('中国石油',), '差旅费': ('滴滴出行',), '水电费': ('供水有限公司',)}
YC_CUST = ('王卫群', '刘刚宁', '韩婷', '姚明明', '宋文强', '武建飞')
LIU = {(dt.date(2026, 10, 9), -30000), (dt.date(2026, 11, 3), -40000)}


def post(path):
    ws = openpyxl.load_workbook(path, data_only=True).active
    t = [dict(i=r[0], d=day(r[1]), k=r[2], x=round(float(r[4]), 2), b=r[5], p=r[6] or '') for r in ws.iter_rows(min_row=4, values_only=True)
         if isinstance(r[0], (int, float))]
    assert len(t) == 437 and round(t[0]['b'] - t[0]['x'], 2) == 4.80
    return [dict(i=0, d=t[0]['d'], k='上期余额', x=4.80, b=4.80, p='')] + t


def post_row(n):
    k, x = n['k'], n['x']
    p = ALIAS.get(n['p'], n['p'])
    if k == '上期余额':
        return k, WXQ, '股东往来', ''
    if k == '利息':
        return '利息', '', '利息收入', ''
    if '微信' in k or p == '微信转账':
        if (n['d'], x) in LIU:
            return '微信转账', '刘涛', '个人往来', '借给刘涛，待确认'
        return ('微信转账退回' if x > 0 else k), WXQ, '股东往来', ''
    memo = f'{k}：{p}' if p else k
    for cat, keys in SHOPS.items():
        if any(s in p for s in keys):
            return memo, '', cat, ''
    if p in YC_CUST:
        assert x > 0
        return memo, p, '收充电款', ''
    if p == '刘涛':
        return memo, '刘涛', '个人往来', '还款'
    if x > 0:                                   # 公司转来的、王小青自己别的卡转来的
        assert p in (WXQ, '陕西绿意达鑫新能源有限公司'), n
        return memo, WXQ, '股东往来', ''
    return memo, WXQ, '股东往来', '用途待确认'


NEW_UNITS = [('陕西予希盛途运输有限公司', '车队客户', '收充电款'), ('铜川市王益区黄堡镇军朋建材经营部（个体工商户）', '车队客户', '收充电款'),
             ('铜川市新区泰鑫速达运输部（个体工商户）', '车队客户', '收充电款'), (SD, '车队客户', '收单清算款，是哪家付的待确认'),
             ('宋文强', '车队客户', '收充电款（邮储私户）'), ('王卫群', '车队客户', '收充电款（邮储私户）'), ('武建飞', '车队客户', '收充电款（邮储私户）'),
             ('刘刚宁', '车队客户', '收充电款（邮储私户）'), ('姚明明', '车队客户', '收充电款（邮储私户）'), ('刘涛', '其他', '借款、还款')]
ASSETS = [('CD0006', '充电桩尾款（润诚达）', '充电设备', 1, '深圳市润诚达电力科技有限公司', 144000, dt.date(2026, 12, 30),
           '12-29 付 100,000（充电桩欠款）、12-30 付 44,000（充电桩款）'),
          ('CQ0009', '场地工费（凯泽恩）', '长期待摊费用', 1, '富平县凯泽恩建筑劳务工程有限公司', 20000, dt.date(2026, 12, 11), '12-11 付「工费」20,000')]
BINDS = [('陕西予希盛途运输有限公司', '陕西予希盛途运输有限公司', '名称一样'), ('宋文强', '宋文强', '名称一样（付到邮储私户）'),
         ('上海淞旭有限公司', '铜川市新区友皇运输经营部（个体工商户）', '请确认：按付款时间推的（11-14 第一笔付款、11-15 第一笔订单，累计付 11,000、消费 10,569）'),
         ('上海广续包装材料有限公司', '铜川市新区泰汇运输经营部（个体工商户）', '请确认：按付款时间推的（11-20 第一笔付款＝第一笔订单，累计付 14,000、消费 7,198）')]


def main(src, orders, bankp, postp, out):
    os.makedirs(out, exist_ok=True)
    # 订单本
    b = Book(os.path.join(src, OB))
    ws = openpyxl.load_workbook(orders, read_only=True, data_only=True).active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    while rows and all(v is None for v in rows[-1]):
        rows.pop()
    assert rows[0][0] == '订单号' or '订单号' in [str(x) for x in rows[0]]
    from openpyxl.utils import get_column_letter as CL
    sh = b.sheet('2026-12')
    assert set(sh[1]) == {1}
    w = max(len(r) for r in rows)
    for r, row in enumerate(rows, 2):
        sh[1][r] = [f' spans="1:{w}"', ''.join(b.cellxml(f'{CL(c)}{r}', None, v) for c, v in enumerate(row, 1))]
    sh[0] = sh[0].replace('<dimension ref="A1"/>', f'<dimension ref="A1:{CL(w)}{len(rows) + 1}"/>')
    for k, (g, u, note) in enumerate(BINDS, 28):
        for c, v in zip('DEF', (g, u, note)):
            b.put('平台基础资料', f'{c}{k}', v)
    b.save(os.path.join(out, OB))
    # 录入本
    e = Book(os.path.join(src, EB))
    for c, v in (('D7', YC), ('E7', '个人卡'), ('G7', '邮储银行，户名王小青，尾号 9346')):
        e.put('基础资料', c, v)
    for k, (n, t, note) in enumerate(NEW_UNITS, 61):
        for c, v in zip('ABK', (n, t, note)):
            e.put('往来单位', f'{c}{k}', v)
    for k, (code, n, t, q, u, amt, d, note) in enumerate(ASSETS, 17):
        for c, v in zip('ABCDEFGHP', (code, n, t, q, u, amt, d, d, note)):
            e.put('资产登记', f'{c}{k}', v)
        if t == '长期待摊费用':
            e.put('资产登记', f'J{k}', 120, over=True)           # 场地工程都按 10 年摊（CQ0001 同一家、同样性质）；预设是 24 个月
    r, log = 690, []
    for acc, items, fn in ((GS, bank(bankp), bank_row), (YC, post(postp), post_row)):
        for n in items:
            memo, unit, cat, note = fn(n)
            vals = dict(A=n['d'], B=acc, C=memo, D=n['x'] if n['x'] > 0 else None, E=-n['x'] if n['x'] < 0 else None, G=unit or None, H=cat, O=note or None)
            for c, v in vals.items():
                if v is not None:
                    e.put('资金台帐', f'{c}{r}', v)
            log.append((r, acc, n['i'], n['d'], n['x'], n['b'], memo, unit, cat, note))
            r += 1
    sh = e.sheet('资金台帐')
    e.save(os.path.join(out, EB))
    # 报表本
    p = Book(os.path.join(src, RB))
    p.put('首页', 'B4', 2026, over=True)
    p.put('首页', 'D4', 12, over=True)
    p.save(os.path.join(out, RB))
    return len(rows) - 1, log


if __name__ == '__main__':
    n, log = main(*sys.argv[1:6])
    print('订单', n, '资金台帐', len(log), '行', log[0][0], '～', log[-1][0])
    import collections as C
    for acc in (GS, YC):
        c = C.defaultdict(lambda: [0, 0])
        for x in log:
            if x[1] == acc:
                c[x[8]][0] += 1
                c[x[8]][1] += x[4]
        print(acc, {k: (v[0], round(v[1], 2)) for k, v in sorted(c.items(), key=lambda z: -abs(z[1][1]))})
    bal = {}
    for x in log:
        bal.setdefault(x[1], 180705.68 if x[1] == GS else 0)
        bal[x[1]] = round(bal[x[1]] + x[4], 2)
        assert abs(bal[x[1]] - x[5]) < .005, x
    print('每一行余额跟流水一样', bal)
