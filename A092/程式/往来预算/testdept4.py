"""部门提报模板的测试：每一种提示各填一行、对金额汇总；再把模板 B 栏起整块贴进录入本登记表，看两边算的有效金额一样。
usage: testdept4.py <用户的 A092-1> <暂存资料夹>"""
import datetime as dt
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from build4 import recalc, unhide
from dept4 import SHUOMING, T, cols, fields, make
from ext1 import extend
from lay4 import *

D = dt.datetime
CO = ['甲公司', '乙公司', '丙公司']
A = lambda **k: k
AR_ = [
    (A(bu='消费类', co='甲公司', nm='客户01', hm=202612, amt=1000, due=D(2027, 1, 15)), '✓', 202701, 1000),
    (A(lx='预估', bu='消费类', co='甲公司', nm='客户01', amt=2000, due=202702), '✓', 202702, 2000),
    (A(lx='应收款', bu='消费类', co='甲公司', nm='客户01', hm=202612, amt=1, due=202701), '※数据类型', None, 0),
    (A(bu='不存在', co='甲公司', nm='客户01', hm=202612, amt=1, due=202701), '※事业部', None, 0),
    (A(bu='LED', co='别家', nm='客户01', hm=202612, amt=1, due=202701), '※单位主体', None, 0),
    (A(bu='LED', co='甲公司', hm=202612, amt=1, due=202701), '※没填客户', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202612, amt='一百', due=202701), '※金额', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202613, amt=1, due=202701), '※货款月份', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', amt=1, due=202701), '※货款月份', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202612, amt=1), '※到期日', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202612, amt=1, due=202701, exp='下个月'), '※预计日期', None, 0),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202612, amt=500, due=202701, exp='不计'), '✓', -1, 500),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202611, amt=-30, due=202612, bz='扣款'), '△负数', 202612, -30),
    (A(bu='LED', co='甲公司', nm='客户02', hm=202610, amt=70, due=202611), '✓', 202612, 70),                      # 逾期的算在第一个月
    (A(bu='消费类', co='甲公司', nm='客户01', hm=202612, amt=1000, due=D(2027, 1, 15)), '△跟上面', 202701, 1000),
]
AP_ = [
    (A(bu='新能源', co='乙公司', nm='供应商01', hm=202611, amt=100, due=202612, dh='25442000000712345678', lb='材料', cp='电芯', fk='FK001'), '✓', 202612, 100),
    (A(bu='新能源', co='乙公司', nm='供应商01', hm=202611, amt=100, due=202612, dh='25442000000712345679'), '✓', 202612, 100),   # 发票号只差最后一位：不是重复
    (A(bu='新能源', co='乙公司', nm='供应商01', hm=202611, amt=100, due=202612, dh='25442000000712345679'), '△跟上面', 202612, 100),
    (A(lx='应收', bu='新能源', co='乙公司', nm='供应商01', hm=202611, amt=100, due=202612), '※数据类型', None, 0),
    (A(bu='新能源', co='乙公司', nm='供应商02', hm=202611, amt=250.555, due=202612, exp='暂缓'), '✓', -1, 250.56),
    (A(lx='预估', bu='新能源', co='乙公司', nm='供应商02', amt=300, due=202704), '✓', 202704, 300),
    (A(lx='预估', bu='新能源', co='乙公司', nm='供应商02', amt=400, due=202706), '✓', 202706, 400),
]
FY_ = [
    (A(qj=202612, bu='财务中心', co='丙公司', xm='工资', sk='员工', zy='11月工资', amt=5000, pay=D(2026, 12, 30)), '✓', 202612, 5000),
    (A(qj=202701, bu='财务中心', co='丙公司', xm='税金支出', amt=600), '✓', 202701, 600),
    (A(qj=202611, bu='财务中心', co='丙公司', xm='工资', amt=1), '※预算期间比', None, 0),
    (A(qj='12月', bu='财务中心', co='丙公司', xm='工资', amt=1), '※预算期间要', None, 0),
    (A(qj=202612, bu='财务', co='丙公司', xm='工资', amt=1), '※事业部', None, 0),
    (A(qj=202612, bu='财务中心', xm='工资', amt=1), '※付款主体', None, 0),
    (A(qj=202612, bu='财务中心', co='丙公司', xm='贷款利息', amt=1), '※费用项目', None, 0),
    (A(qj=202612, bu='财务中心', co='丙公司', xm='房租'), '※金额', None, 0),
    (A(qj=202612, bu='财务中心', co='丙公司', xm='房租', amt=1, pay='月底'), '※预计付款日', None, 0),
    (A(qj=202612, bu='财务中心', co='丙公司', xm='房租', sk='房东', zy='房租', dz=202611, amt=800, pay=D(2027, 1, 5)), '△付款日', 202612, 800),
    (A(qj=202612, bu='财务中心', co='丙公司', xm='房租', sk='房东', zy='房租', dz=202612, amt=800), '✓', 202612, 800),          # 对账月份不同：不是重复
    (A(qj=202612, bu='财务中心', co='丙公司', xm='供应商货款', amt=-9000, bz='暂缓'), '△负数', 202612, -9000),
]
DATA = {AR: AR_, AP: AP_, FY: FY_}


def main(src, tmp):
    os.makedirs(tmp, exist_ok=True)
    wb = make(CO)
    ws = wb[SHUOMING]; ws['B4'].value, ws['B5'].value, ws['B6'].value = 202612, '测试部', '小测'
    L = wb['清单']
    for i, n in enumerate(('客户01', '客户02')):
        L[f'F{5 + i}'].value = n
    for s, rows in DATA.items():
        C = cols(s)
        for i, (v, *_x) in enumerate(rows):
            for k, x in v.items():
                q = wb[T[s]][f'{C[k]}{5 + i}']; fmt = q.number_format; q.value = x; q.number_format = fmt
    unhide(wb); f = os.path.join(tmp, 'dept_t.xlsx'); wb.save(f)
    print('模板', recalc(f))
    v = load_workbook(f, data_only=True)
    n = bad = 0
    def eq(what, a, b):
        nonlocal n, bad
        n += 1
        if a != b and not (isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) < 0.005):
            bad += 1; print('  ✗', what, repr(a), '应该', repr(b))
    y = lambda q: q // 100 * 12 + q % 100
    tot = {}
    for s, rows in DATA.items():
        C, w = cols(s), v[T[s]]
        for i, (_v, chk, mon, ok) in enumerate(rows):
            r = 5 + i
            g = str(w[f'{C["chk"]}{r}'].value or '')
            eq(f'{T[s]} 第 {r} 行核对 {g}', g.startswith(chk), True)
            eq(f'{T[s]} 第 {r} 行金额', w[f'{C["ok"]}{r}'].value, ok)
            eq(f'{T[s]} 第 {r} 行月份', w[f'{C["mi"]}{r}'].value, 0 if mon is None else (-1 if mon == -1 else y(mon)))
            if mon and mon > 0:
                tot[s, mon] = tot.get((s, mon), 0) + ok
        eq(f'{T[s]} 空行', (w[f'{C["chk"]}{r + 1}'].value or '', w[f'A{r + 1}'].value or '', w[f'B{r + 1}'].value or ''), ('', '', ''))
    c0 = v[SHUOMING]
    for i, s in enumerate((AR, AP, FY)):
        eq(f'汇总 {T[s]} 合计', c0[f'B{10 + i}'].value, sum(x[3] for x in DATA[s]))
        for j, m in enumerate((202612, 202701, 202702, 202703, 202704)):
            eq(f'汇总 {T[s]} {m}', c0.cell(10 + i, 3 + j).value, tot.get((s, m), 0))
    eq('能不能交', c0['B13'].value, '※ 还有 %d 行红字，改好再交' % sum(1 for q in DATA.values() for x in q if x[1][0] == '※'))
    # 整块复制、贴成数值到录入本：两边的有效金额一样（红字的行本来就不该交，不贴）
    e = extend(src, {k: 40 for k in FIELDS})
    for i, n_ in enumerate(CO):
        e[JC][f'J{5 + i}'].value = n_
    e[SZ]['K5'].value = D(2026, 12, 1)
    k = 5
    for xz, names in (('应收', ('客户01', '客户02')), ('应付', ('供应商01', '供应商02'))):
        for co in CO:
            for nm in names:
                for a, x in (('xz', xz), ('co', co), ('nm', nm)):
                    e[DA][f'{COL[DA][a]}{k}'].value = x
                k += 1
    want = {}
    for s, rows in DATA.items():
        last = cols(s)['bz' if s != AP else 'fk']
        r2 = 5
        for i, (_v, chk, mon, ok) in enumerate(rows):
            if chk[0] == '※':
                continue
            for q in range(2, 40):
                e[s].cell(r2, q).value = v[T[s]].cell(5 + i, q).value or None
                if CL(q) == last:
                    break
            want[s, r2] = (ok, chk); r2 += 1
    unhide(e); g = os.path.join(tmp, 'dept_e.xlsx'); e.save(g)
    print('录入本', recalc(g))
    v2 = load_workbook(g, data_only=True)
    for (s, r), (ok, chk) in want.items():
        t = str(v2[s][f'{COL[s]["chk"]}{r}'].value or '')
        dup = t.startswith('※重复')
        if s == AP and chk.startswith('△跟上面'):
            eq(f'{s} 第 {r} 行（发票号一样）', dup, True)
        else:
            eq(f'{s} 第 {r} 行 {t}', (t[:1] == '※', v2[s][f'{COL[s]["ok"]}{r}'].value), (False, ok))
    print('共', n, '项，不对', bad)
    return bad


if __name__ == '__main__':
    sys.exit(1 if main(*sys.argv[1:3]) else 0)
