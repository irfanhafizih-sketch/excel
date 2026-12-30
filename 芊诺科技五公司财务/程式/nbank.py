import sys,os,datetime as dt,json,re; sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from bank import rows
D=sys.argv[1]
def f(x):
    try: return round(float(str(x).replace(',','').strip() or 0),2)
    except: return 0.0
def day(x):
    if isinstance(x,dt.datetime): return x.strftime('%Y-%m-%d')
    x=str(x).strip()
    if re.fullmatch(r'\d{8}(\.0)?',x): return f'{x[:4]}-{x[4:6]}-{x[6:8]}'
    m=re.match(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})',x); return f'{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}' if m else None
SPEC=[('之壹','之壹流水26.11.30.xls','ECheque',dict(zhai=2,out=4,inn=5,bal=6,who=8)),
('千依文化','千依文化流水2026.11.30.xls','ECheque',dict(zhai=2,out=4,inn=5,bal=6,who=8)),
('芊诺','深圳芊诺2026年11月流水.xlsx','活期账户明细',dict(zhai=6,out=2,inn=3,bal=4,who=8)),
('知依','知依流水2026.11.30.xlsx',None,dict(zhai=6,out=7,inn=8,bal=9,who=4)),
('芊壹','芊壹流水明细2026.11.30.xlsx',None,dict(zhai=6,out=7,inn=8,bal=9,who=4))]
out=[]
for co,p,sh,c in SPEC:
    for t,R in rows(f'{D}/{p}'):
        if sh and t!=sh or not sh and t=='Sheet1': continue
        L=[]
        for i,r in enumerate(R,1):
            d=day(r[0]) if r and r[0] not in (None,'') else None
            if not d or len(r)<=c['bal'] or r[c['bal']] in (None,''): continue
            g=lambda k: str(r[c[k]] or '').strip() if len(r)>c[k] else ''
            L.append(dict(co=co,row=i,d=d,zhai=g('zhai'),who=g('who'),out=f(r[c['out']]),inn=f(r[c['inn']]),bal=f(r[c['bal']])))
        L0=L; L=[x for x in L]
        asc=L[0]['d']<=L[-1]['d']
        bad=[(b['row'],b['d'],round(a['bal']+b['inn']-b['out']-b['bal'],2)) for a,b in zip(L,L[1:]) if abs(a['bal']+b['inn']-b['out']-b['bal'])>.005]
        op=round(L[0]['bal']-L[0]['inn']+L[0]['out'],2)
        print(co,t,len(L),'行',L[0]['d'],L[-1]['d'],'期初',op,'收',round(sum(x['inn'] for x in L),2),'付',round(sum(x['out'] for x in L),2),'末',L[-1]['bal'],'断点',len(bad),bad[:6])
        out+=L
json.dump(out,open(sys.argv[2],'w'),ensure_ascii=False)
