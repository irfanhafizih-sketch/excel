"""go <套> show.py：列出每张录入表的键、基础资料的键、科目码、报表本可以用的名称（写公式前先看这个）"""
import build
from lay import *
one = lambda t: str(t).replace('\n', '')
print('== 科目码'); print('  '.join(f'{k} {v}' for k, v in CODES.items()))
print('\n== 往来'); print('  '.join(f'{i} {x["t"]}（科目 {x["k"]}，{"欠我们" if x["s"] > 0 else "我们欠"}）' for i, x in SIDES.items()))
print('\n== 基础资料（键＝栏）'); [print(' ', s['t'], '｜', '  '.join(f'{x[0]}={CL(s["a"] + i)}{"" if x[3] == "i" else "(自动)"}' for i, x in enumerate(s['cols']))) for s in SECTIONS]; print('  参数：', '  '.join(f'{k}=B{v[0]}' for k, v in P_.items()))
print('\n== 录入表（i 要填、a 公式、h 隐藏）'); [print(f' {sh}（{PRE[sh]}，铺 {LAID[sh]}，上限 {CAP[sh]}）｜', '  '.join(f'{x[0]}={C[sh][x[0]]}{x[3]}' + (f'[{one(x[1])}]' if x[1] and one(x[1]) != x[0] and x[3] != 'h' and x[0][0] != 'p' else '') for x in LED[sh] if x[0] != '-')) for sh in LEDGERS]
wb = build.report(False, {k: 1 for k in LEDGERS}); bk = build.report.bk; pre = {}
for n in wb.defined_names:
    a, _, b = n.partition('_'); pre.setdefault(a if b and a in PRE.values() else '', []).append(n)
print('\n== 报表本的名称'); [print(' ', {v: k for k, v in PRE.items()}.get(a, '共用'), '｜', ' '.join(v)) for a, v in pre.items()]
print('\n== 总账来源 bk.gl（前缀, 科目码栏, 金额栏, 方向, 会用到的科目）'); [print(' ', *x) for x in bk.gl]
