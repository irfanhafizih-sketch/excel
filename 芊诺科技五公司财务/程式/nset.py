"""结算表：按每段表头的栏名取 自付/提成/预支/社保；输出每行"""
import openpyxl,re,json,sys,collections as C
wb=openpyxl.load_workbook(sys.argv[1],data_only=True); A=[]
num=lambda v: float(v) if isinstance(v,(int,float)) else 0.0
KEY={'差旅合计':'trip','自付金额':'self','项目提成':'comm','预支费用':'adv','预支/报销':'adv','预支':'adv','社保扣除':'ss','志愿者':'vol'}
for ws in wb.worksheets:
    if not re.search('月',ws.title) or '货' in ws.title: continue
    m=int(re.search(r'(\d+)月',ws.title)[1]); H=None; who=''; extra=C.Counter()
    for r in ws.iter_rows():
        v={c.column_letter:c.value for c in r if c.value not in (None,'')}
        if not v: continue
        t={k:str(x).strip().replace('\n','') for k,x in v.items()}
        if any(x=='姓名' for x in t.values()):
            H={}; 
            for k,x in t.items():
                for kk,n in KEY.items():
                    if x.startswith(kk): H.setdefault(n,k)
                if x=='姓名': H['name']=k
                if '项目地' in x or x.startswith('项目'): H.setdefault('proj',k)
                extra[x]+=1
            who=''; continue
        if not H: print('无表头',ws.title,r[0].row,list(t.values())[:6]); continue
        if t.get(H['name']): who=t[H['name']]
        p=t.get(H.get('proj','B'),'')
        rec=dict(m=m,r=r[0].row,who=who,proj=p,**{k:round(num(v.get(H[k])),2) if k in H else 0 for k in ('trip','self','comm','adv','ss','vol')})
        rec['raw']=' | '.join(f'{k}:{x[:22]}' for k,x in t.items())
        A.append(rec)
    print(ws.title,dict(extra))
json.dump(A,open(sys.argv[2],'w'),ensure_ascii=False); print(len(A))
