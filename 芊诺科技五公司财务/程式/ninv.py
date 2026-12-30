import openpyxl,glob,json,re,collections as C
CO=[('之壹','之壹'),('千依','千依文化'),('芊诺','芊诺'),('知依','知依'),('芊壹','芊壹')]; A=[]
for f in sorted(glob.glob('in/各项数据明细/*发票*.xlsx')):
    k=f.split('/')[-1]; co=next(v for a,v in CO if a in k); io='出' if '开出' in k else '进'
    ws=openpyxl.load_workbook(f,read_only=True)['发票基础信息']; n=0
    for i,r in enumerate(ws.iter_rows(values_only=True)):
        if i==0: H=r; continue
        if not r[14]: continue
        A.append(dict(co=co,io=io,v=list(r[:19]))); n+=1
    print(co,io,n)
json.dump(A,open('n/inv.json','w'),ensure_ascii=False,default=str)
