"""示例资料：配合她录入本里原有的 31 行流水、15 行票据（都是 2026-01-01 的演示数），让第 4 本打开就看得到每张表怎么走。
都写在黄格里，正式用之前跟原来的演示行一起清掉就行。"""
import datetime as D
from lay4 import *


def day(y, m, d):
    return D.datetime(y, m, d)


def write(ws, sheet, rows):
    """rows: [{key: 值}]，从第 5 行往下写"""
    C = COL[sheet]
    for i, row in enumerate(rows):
        for k, v in row.items():
            if v is not None:
                x = ws[f'{C[k]}{R0 + i}']; fmt = x.number_format
                x.value = v
                x.number_format = fmt                          # openpyxl 写日期会把格式换成「带时分秒」，改回来


def company_of(wb):
    """账户 → 公司（数据录入的公司栏是公式，读不到公司名）"""
    ws = wb[JC]
    return {ws[f'B{r}'].value: ws[f'C{r}'].value for r in range(5, 105) if ws[f'B{r}'].value}


def pairs(wb):
    """她的演示流水、票据里出现过的 主体×单位"""
    zj, pj, acc = wb[ZJ], wb[PJ], company_of(wb)
    out = []
    def add(t, co, nm):
        if co and nm and (t, co, nm) not in out:
            out.append((t, co, nm))
    lb = {wb[JC][f'T{r}'].value: wb[JC][f'V{r}'].value for r in range(5, 105) if wb[JC][f'T{r}'].value}
    code = {x[0]: x[2] for x in XM}
    for r in range(5, 200):
        co, e = acc.get(zj[f'D{r}'].value), zj[f'E{r}'].value
        w = code.get(lb.get(e))
        if w == '应收':
            add('应收', co, zj[f'J{r}'].value)
        elif w == '应付':
            add('应付', co, zj[f'K{r}'].value)
    for r in range(5, 60):
        co = pj[f'B{r}'].value
        if not co:
            continue
        if pj[f'C{r}'].value == '收到':
            add('应收', co, pj[f'L{r}'].value)
        else:
            add('应付', co, pj[f'L{r}'].value)
        if pj[f'M{r}'].value == '背书转让':
            add('应付', co, pj[f'O{r}'].value)
    return out


def fill(wb):
    sz = wb[SZ]
    sz['K5'].value = day(2026, 1, 1)
    sz['K7'].value = 1000000
    P = pairs(wb)
    comp = {wb[JC][f'J{r}'].value for r in range(5, 25)}
    P = [p for p in P if p[1] in comp]                    # 戊公司不在她的公司清单里，留给首页提示
    extra = [('应收', '甲公司', '客户1'), ('应收', '乙公司', '客户2'), ('应付', '甲公司', '供应商1'), ('应付', '丙公司', '供应商2'), ('应收', '丁公司', '客户3')]
    P += [p for p in extra if p not in P]
    P.sort(key=lambda p: (p[0] != '应收', '前手' in p[2], '甲乙丙丁'.find(p[1][0]), len(p[2]), p[2]))
    bu = ['消费类', '新能源', 'LED']
    rows = []
    for i, (t, co, nm) in enumerate(P):
        rows.append(dict(xz=t, co=co, nm=nm, bu=bu[i % 3], ywy=('业务员' if t == '应收' else '采购') + '甲乙丙'[i % 3], zq=('次月结30天', '次月结60天')[i % 2], days=(30, 60)[i % 2], fs='电票' if i % 4 == 3 else '银行转账'))
    write(wb[DA], DA, rows)
    # 期初和 1 月的应收、应付
    zj, acc = wb[ZJ], company_of(wb)
    got = {}
    for r in range(5, 200):
        for L, t, amt in (('J', '应收', 'G'), ('K', '应付', 'H')):
            k = (t, acc.get(zj[f'D{r}'].value), zj[f'{L}{r}'].value)
            if k in P and zj[f'{amt}{r}'].value:
                got[k] = got.get(k, 0) + zj[f'{amt}{r}'].value
    ar, ap = [], []
    n = 0
    for (t, co, nm), row in zip(P, rows):
        n += 1
        g = got.get((t, co, nm), 0)
        base = dict(tb=202601, bu=row['bu'], co=co, nm=nm, ywy=row['ywy'])
        whole = g > 0 and n % 4 == 0                      # 有几家刚好收齐、付清
        a1 = round(g * 0.4, 2) if whole else round(g * 0.6 + 8000 + 137 * n, 2)
        L = ar if t == '应收' else ap
        L.append(dict(base, lx=t, hm=202511, amt=a1, due=day(2025, 12, 30) if t == '应收' else 202512, dh=f'DZ2511{n:02d}'))
        L.append(dict(base, lx=t, hm=202512, amt=round(g - a1, 2) if whole else round(g * 0.8 + 15000 + 211 * n, 2), due=None if t == '应收' else 202601 + (n % 3 == 0), exp=day(2026, 1, 5 + n % 23) if n % 2 else None, dh=f'DZ2512{n:02d}'))
        if n % 3 == 0:
            for j, m in enumerate((202602, 202603, 202604, 202605)):
                L.append(dict(base, lx='预估', hm=202601 + j, amt=12000 + 1500 * j + 100 * n, due=m))
    ar[2]['exp'] = '不计'; ar[2]['bz'] = '有争议，预算先不算'
    ap[4]['exp'] = '暂缓'; ap[4]['bz'] = '质量扣款没谈好，先不排'
    ap.append(dict(tb=202601, lx='应付', bu=ap[0]['bu'], co=ap[0]['co'], nm=ap[0]['nm'], hm=202512, amt=-600, due=202601, bz='退货扣款', dh='TH251201'))
    for x in ap:
        x['lb'], x['cp'] = '材料', '主材'
    write(wb[AR], AR, ar)
    write(wb[AP], AP, ap)
    # 费用预算：1 月提报 1～5 月
    f = []
    for co, k in (('甲公司', 1.0), ('乙公司', .5), ('丙公司', .7), ('丁公司', .2)):
        for m in range(202601, 202606):
            for xm, v, c_ in (('工资', 32000, '财务中心'), ('社会保险', 5200, '财务中心'), ('公积金', 1800, '财务中心'), ('税金支出', 4100, '财务中心'), ('房租', 9000, '行政中心'),
                              ('水电费', 4200, '行政中心'), ('日常费用报销', 3500, '消费类'), ('业务费', 2600, '新能源')):
                f.append(dict(tb=202601, qj=m, bu=c_, co=co, xm=xm, amt=round(v * k, 2), fs='电汇', tr='示例'))
    f += [dict(tb=202601, qj=202601, bu='研发中心', co='甲公司', xm='设备', sk='示例设备厂', zy='测试仪', amt=18000, fs='电汇', pay=day(2026, 1, 20), tr='示例'),
          dict(tb=202601, qj=202602, bu='集团', co='甲公司', xm='基建支出', sk='示例工程队', zy='二期厂房进度款', amt=60000, fs='电汇', tr='示例'),
          dict(tb=202601, qj=202601, bu='集团', co='甲公司', xm='其他收入', zy='房租收入', amt=6000, tr='示例'),
          dict(tb=202601, qj=202601, bu='集团', co='丙公司', xm='供应商货款', zy='跟供应商谈好下月再付', amt=-5000, tr='示例')]
    write(wb[FY], FY, f)
    write(wb[LN], LN, [
        dict(bh='DK001', co='甲公司', jg='示例工行', dl='银行贷款', pz='流动资金贷款', d0=day(2025, 3, 15), d1=day(2026, 3, 15), rate=.028, amt=1000000, bal=1000000, fx='按月', fxr=21, hb='到期一次', zt='在贷'),
        dict(bh='DK002', co='甲公司', jg='示例农商行', dl='固定资产贷款', pz='设备贷款', d0=day(2024, 6, 20), d1=day(2029, 6, 20), rate=.035, amt=2000000, bal=1700000, fx='按季', fxr=20, hb='按计划', zt='在贷'),
        dict(bh='ZL001', co='乙公司', jg='示例融资租赁', dl='融资租赁', pz='设备回租', d0=day(2025, 7, 10), d1=day(2027, 7, 10), rate=.05, amt=480000, bal=360000, fx='按计划', hb='按计划', zt='在贷', bz='利息看还款计划'),
        dict(bh='DK003', co='甲公司', jg='示例建行', dl='银行贷款', pz='流动资金贷款', d0=day(2026, 3, 10), d1=day(2027, 3, 10), rate=.03, amt=1200000, fx='按月', fxr=21, hb='到期一次', zt='预计', bz='还 DK001 以后续贷')])
    jh = [dict(bh='DK002', rq=q, bj=150000) for q in (day(2026, 6, 20), day(2026, 12, 20), day(2027, 6, 20), day(2027, 12, 20))]
    jh += [dict(bh='ZL001', rq=day(2026 + (m - 1) // 12, (m - 1) % 12 + 1, 10), bj=20000, lx=round(360000 * .05 / 12 * (1 - (m - 1) / 18), 2)) for m in range(1, 19)]
    write(wb[JH], JH, jh)


def pick(wb):
    wb['首页']['C5'].value = 202601
    ws = wb['往来对账单']
    ws['B3'].value, ws['D3'].value, ws['B4'].value = '应收', '甲公司', '客户14'
