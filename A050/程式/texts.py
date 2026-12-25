import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from xl import *
for k,skip in (('01',('使用说明','主页','_自动清单')),('02',('使用说明','主页','_自动清单'))):
    wb=load_old(k)
    for ws in wb:
        if ws.title in skip or '明细' in ws.title and ws.title[:3] not in ('果然鲜','对账明') or ws.title in ('基础资料','计费规则'): continue
        for (r,c),x in sorted(ws._cells.items()):
            v=getattr(x,'value',None)
            if isinstance(v,str) and not v.startswith('=') and re.search(r'《|册|xlsx|扩容|插行|主页|录入|_自动|链接',v) and r<=60:
                print(k,ws.title,x.coordinate,v[:420].replace('\n','⏎'))
