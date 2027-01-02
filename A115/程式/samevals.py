"""samevals.py <资料夹>：LibreOffice 把录入本、订单本整本硬算一次，每一个公式格跟档案里存的数比（改写公式以后应该一个都不差）"""
import sys,time,os; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from linktest import Office
import openpyxl,warnings,datetime as dt; warnings.simplefilter('ignore')
from openpyxl.utils import get_column_letter as L
folder=sys.argv[1]; which=sys.argv[2:] or ['A115-2_录入本.xlsx','A115-1_平台充电订单.xlsx']; o=Office(trusted=(folder,)); tot=0
try:
    for f in which:
        p=os.path.join(folder,f); w=openpyxl.load_workbook(p,data_only=True); d=o.open(p,update=False); t0=time.time(); d.calculateAll(); print(f,'整本重算',round(time.time()-t0,2),'秒')
        n=bad=0
        for s in w.worksheets:
            if f.startswith('A115-1') and s.title[:2]=='20': continue
            a=d.Sheets.getByName(s.title).getCellRangeByPosition(0,0,s.max_column-1,s.max_row-1).getDataArray()
            for row,ra in zip(s.iter_rows(),a):
                for c,v in zip(row,ra):
                    x=c.value
                    if isinstance(x,(dt.datetime,dt.date)): x=(x-dt.datetime(1899,12,30)).total_seconds()/86400 if isinstance(x,dt.datetime) else (x-dt.date(1899,12,30)).days
                    if isinstance(x,dt.time): x=(x.hour*3600+x.minute*60+x.second)/86400
                    if isinstance(x,bool): x=int(x)
                    if x is None: x=''
                    n+=1
                    ok=abs(x-v)<1e-6*max(1,abs(x)) if isinstance(x,(int,float)) and isinstance(v,(int,float)) else str(x)==str(v)
                    if not ok:
                        bad+=1
                        if bad<=12: print('  不一样',s.title,c.coordinate,repr(x)[:60],repr(v)[:60])
        print(f,'比了',n,'格，不一样',bad); tot+=bad; d.close(True)
finally: o.close()
sys.exit(1 if tot else 0)
