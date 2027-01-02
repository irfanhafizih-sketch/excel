"""不看公式，直接从三张原始表＋她原来的资金台帐算 12 月该有的数"""
import sys,collections as Co,datetime as dt,warnings,json,os
warnings.simplefilter('ignore'); sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from fill_2026_12 import bank,post,bank_row,post_row,ALIAS,BINDS
import sys; U,I=sys.argv[1].rstrip('/')+'/',sys.argv[2].rstrip('/')+'/'      # indep.py <原表资料夹> <她传来的三本资料夹>
R=[list(r) for r in openpyxl.load_workbook(U+'5847a7b8-_______-_2026_12__.xlsx',read_only=True).active.iter_rows(values_only=True)]
H={h:i for i,h in enumerate(R[0]) if h}
ok=[r for r in R[1:] if r[H['订单状态']]=='完成']
g=lambda r,k: float(r[H[k]] or 0)
o={'订单数':len(ok)}
for k in ('尖期电量','峰期电量','平期电量','谷期电量','深谷期电量'): o[k]=round(sum(g(r,k) for r in ok),4)
keys=[h for h in H]; o['列']=keys
pay=H['支付方式']; 
sx=[r for r in ok if '授信' in str(r[pay])]; wx=[r for r in ok if '微信' in str(r[pay])]
o['订单金额']=round(sum(g(r,'订单金额')-g(r,'优惠金额') for r in ok),2); o['授信']=round(sum(g(r,'订单金额')-g(r,'优惠金额') for r in sx),2); o['微信']=round(sum(g(r,'订单金额')-g(r,'优惠金额') for r in wx),2)
d=Co.defaultdict(float)
for r in wx: d[str(r[H['结算时间']])[:10]]+=g(r,'充电账单实收')
from decimal import Decimal as D,ROUND_HALF_UP
fee=sum(D(repr(round(v,2))).__mul__(D('0.0054')).quantize(D('0.01'),ROUND_HALF_UP) for v in d.values()); o['微信手续费']=float(fee)
B=bank(U+'38df499e-___________________.xlsx'); P=post(U+'6a8eada9-___________.xlsx')
o['12月财付通']=round(sum(n['x'] for n in B if '财付通' in n['p'] and n['d'].month==12),2)
grp=Co.defaultdict(float)
for r in sx: grp[str(r[H['集团名称']] or '')]+=g(r,'订单金额')-g(r,'优惠金额')
o['授信按集团']={k:round(v,2) for k,v in grp.items()}
o['列']=''
json.dump(o,open('indep.json','w'),ensure_ascii=False,indent=0)
print({k:v for k,v in o.items() if k!='授信按集团'})
