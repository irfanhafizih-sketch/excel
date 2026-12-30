"""应付汇总表 → n/ap.json；和银行付款对照"""
import openpyxl,json,re,sys,collections as C
def norm(s):
    s=re.sub(r'\s','',str(s or '')).replace('(','（').replace(')','）')
    s=re.sub(r'（个体工商户.*$','',s); s=re.sub(r'（个体户.*$','',s)
    return {'东莞市厚街博达五金加工店':'东莞市厚街博达五金店','东莞市桥头圣大包装制品长':'东莞市桥头圣大包装制品厂','义务市芊萌五金制品有限公司':'义乌市芊萌五金制品有限公司','东莞市横沥越丰塑胶加工厂':'东莞市横沥越丰塑胶加工店','东莞市万江红升塑料制品广':'东莞市万江红升塑料制品厂','金华市鑫正反光制品有限公司':'金华市鑫正反光制品有限公司','鑫正发光制品有限公司':'金华市鑫正反光制品有限公司','鑫正反光制品有限公司':'金华市鑫正反光制品有限公司'}.get(s,s)
if __name__=='__main__':
    ws=openpyxl.load_workbook(sys.argv[1],data_only=True).worksheets[0]; B=json.load(open('n/bank.json')); A=[]
    n=lambda v: round(float(v),2) if isinstance(v,(int,float)) else 0
    for r in ws.iter_rows(min_row=3,values_only=True):
        if not r[3] or '合计' in str(r[0])+str(r[3]): print('跳过',[x for x in r if x is not None][:14]); continue
        A.append(dict(biz=r[1],payer=r[2],name=r[3],k=norm(r[3]),m={5+i:n(r[4+i]) for i in range(8) if n(r[4+i])},due=n(r[12]),paid=n(r[13]),open=n(r[14]),note=str(r[15] or '')))
    P=C.defaultdict(lambda:[0,0])
    for b in B:
        k=norm(b['who']); P[k][0 if b['d']<'2026-05' else 1]+=(b['out'] or 0)-(b['inn'] or 0)
    json.dump(A,open('n/ap.json','w'),ensure_ascii=False); T=[0]*6
    for a in A:
        x=P.get(a['k'],[0,0]); s=sum(a['m'].values()); print(a['name'][:16],a['biz'],'账单',round(s,2),'表已付',a['paid'],'未付',a['open'],'|银行1-4',round(x[0]),'5-11',round(x[1],2),'差',round(x[1]-a['paid'],2),' '.join(f'{m}:{v:g}' for m,v in a['m'].items()),a['note'][:20],a['payer'] or '')
        for i,v in enumerate((s,a['paid'],a['open'],x[0],x[1])): T[i]+=v
    print([round(t,2) for t in T])
