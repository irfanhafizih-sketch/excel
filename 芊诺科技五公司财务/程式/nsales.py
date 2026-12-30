"""订单表 → 干净的订单行：日期、公司（按字体颜色）、同一单的续行、收款拆成 (日期,金额)"""
import openpyxl,sys,json,re,datetime as dt,collections as C
P,OUT=sys.argv[1:3]
CO={'FFFF0000':'芊诺','theme4':'千依文化','theme5':'知依','FF00B050':'芊壹','FF7030A0':'紫','theme1':'之壹','FF000000':'之壹','-':'之壹'}
def col(c):
    f=c.font.color if c.font else None
    if f is None: return '-'
    if f.type=='theme': return f'theme{f.theme}'
    if f.type=='rgb': return f.rgb
    return '-'
ws=openpyxl.load_workbook(P,data_only=True).worksheets[0]
def num(v): return round(float(v),2) if isinstance(v,(int,float)) and not isinstance(v,bool) else None
def day(v,m):
    if isinstance(v,dt.datetime): return v
    if v==42372: return dt.datetime(2026,1,3)          # 陈慧娴 南京：原表年份打错
    if v=='2026年库存账单': return dt.datetime(2026,8,8)
    if isinstance(v,(int,float)) and 45000<v<47000: return dt.datetime(1899,12,30)+dt.timedelta(int(v))
    q=re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})',str(v or ''))
    if q: return dt.datetime(int(q[1]),int(q[2]),int(q[3]))
    q=re.search(r'(\d{4})年(\d{1,2})\.(\d{1,2})',str(v or '')); return dt.datetime(int(q[1]),int(q[2]),int(q[3])) if q else None
AMT=r'(\d[\d,]*(?:\.\d+)?)\s*([万Ww])?'
def pays(t,base):
    t=str(t or '').replace('，',',').replace('⏎','\n'); out=[]
    # 日期: 5.22 / 5月22 / 7月24 / 8月20日 / 12.4
    for q in re.finditer(r'(\d{1,2})\s*[\.月]\s*(\d{1,2})日?\s*[^\d\n]{0,8}?(?:付|收|款|清|扣|开户)[^\d\n]{0,3}'+AMT+r'(?:\+'+AMT+')?',t):
        mo,d=int(q[1]),int(q[2])
        if not(1<=mo<=12 and 1<=d<=31): continue
        y=base.year if mo-base.month<=6 else base.year-1      # 去年 12 月收的定金
        for a,w in ((q[3],q[4]),(q[5],q[6])):
            if a: v=float(a.replace(',',''))*(10000 if w else 1); out.append((f'{y}-{mo:02d}-{d:02d}',round(v,2)))
    return out
rows=[]; cur=None; secs=[]
for r in range(2,ws.max_row+1):
    v=[ws.cell(r,c).value for c in range(1,17)]
    if not any(x not in (None,'') for x in v): continue
    a=str(v[0] or '')
    if '合计' in a: secs.append((r,a,num(v[9]),num(v[11]))); cur=None; continue
    if a=='活动时间': continue
    cs=C.Counter(col(ws.cell(r,c)) for c in range(1,17) if v[c-1] not in (None,''))
    main=col(ws.cell(r,2)) if v[1] else cs.most_common(1)[0][0]
    d=day(v[0],0)
    if v[0] is not None and d is None: print('日期认不出',r,v[0])
    new=v[0] is not None or cur is None
    if new: cur=dict(d=d,name=str(v[1] or '').strip(),co=CO.get(main),r=r)
    x=dict(r=r,head=cur['r'],d=cur['d'].strftime('%Y-%m-%d') if cur['d'] else None,name=str(v[1] or '').strip() or cur['name'],co=CO.get(main) or cur['co'],cols=dict(cs),
      sales=v[2],follow=v[3],qty=v[4],model=v[5],sent=v[6],way=v[7],price=v[8],amt=num(v[9]),amt_raw=v[9],paytxt=v[10],tail=v[11],inv=v[12],profit=num(v[13]),vol=v[14],cash=v[15],pays=pays(v[10],cur['d']) if cur['d'] else [])
    rows.append(x)
json.dump(rows,open(OUT,'w'),ensure_ascii=False,default=str)
tot=C.defaultdict(float); prev=0
for x in rows: tot[x['co']]+=x['amt'] or 0
for r,a,j,l in secs:
    s=sum(x['amt'] or 0 for x in rows if prev<x['r']<r); print(a,j,'我加的',round(s,2),'差',round((j or 0)-s,2)); prev=r
print({k:round(v,2) for k,v in tot.items()},'合计',round(sum(tot.values()),2),len(rows))
print('颜色混的:',[(x['r'],x['name'][:12],x['co'],x['cols']) for x in rows if len({CO.get(k) for k in x['cols']})>1 and min(x['cols'].values())>1])
