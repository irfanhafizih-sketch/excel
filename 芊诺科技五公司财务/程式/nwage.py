import sys,os,glob,re,json,datetime as dt,collections as C; sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from bank import rows
base,out=sys.argv[1:3]
CO=[('之壹','之壹'),('千依','千依文化'),('芊诺','芊诺'),('知依','知依'),('芊壹','芊壹')]
def f(x):
    try: return round(float(str(x).replace(',','') or 0),2)
    except: return 0.0
A=[]
for m in range(1,12):
    for p in sorted(glob.glob(f'{base}/{m}月/*.xls*')):
        co=next(v for k,v in CO if k in os.path.basename(p))
        for t,R in rows(p):
            hd=next((i for i,r in enumerate(R) if any(str(x).strip()=='姓名' for x in r)),None)
            if hd is None: continue
            H=[str(x).strip().replace('\n','') for x in R[hd]]; ix={h:i for i,h in enumerate(H) if h}
            for r in R[hd+1:]:
                n=str(r[ix['姓名']] or '').strip()
                if not n or '合计' in n or '合计' in str(r[0]): 
                    if any(isinstance(x,float) and x for x in r[1:]): print('跳过',m,co,[x for x in r if x not in ('',None)][:8])
                    continue
                g=lambda k: f(r[ix[k]]) if k in ix else 0
                rec=dict(m=m,co=co,n=n,gross=g('应发工资'),ss=g('个人社保扣款'),gjj=g('个人公积金扣款'),leave=g('请假扣款'),tax=g('代扣个税'),net=g('实发工资'),join=str(r[ix['入职时间']])[:10] if '入职时间' in ix else '',left=str(r[ix['离职时间']])[:10] if '离职时间' in ix else '')
                d=round(rec['gross']-rec['ss']-rec['gjj']-rec['leave']-rec['tax']-rec['net'],2)
                if abs(d)>.011: print('不平',m,co,n,{k:rec[k] for k in('gross','ss','gjj','leave','tax','net')},d)
                A.append(rec)
            ex=[h for h in H if h and h not in('序号','姓名','入职时间','离职时间','应发工资','个人社保扣款','个人公积金扣款','请假扣款','代扣个税','实发工资')]
            if ex: print('多的栏',m,co,ex)
json.dump(A,open(out,'w'),ensure_ascii=False)
print(len(A),'行',len({a['n'] for a in A}),'人')
P=C.defaultdict(dict)
for a in A: P[a['n']][(a['m'],a['co'][:2])]=(a['gross'],a['net'])
for n,v in sorted(P.items(),key=lambda t:-len(t[1])): print(n,' '.join(f'{m}{c}:{g:g}/{q:g}' for (m,c),(g,q) in sorted(v.items())))
