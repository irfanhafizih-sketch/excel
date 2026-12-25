"""uval.py <book> <pickle> : open, recalculate, and read every sheet's values straight from LibreOffice's memory (its xlsx export leaves some cells out)"""
import os, sys,pickle,time; sys.path.insert(0,os.path.join(os.path.dirname(os.path.abspath(__file__)), '../../门业出纳往来财务模板/程式'))
from linktest import Office
o=Office()
try:
    d=o.open(sys.argv[1],update=False); t=time.time(); d.calculateAll(); print('重算',round(time.time()-t,1)); out={}
    for s in d.Sheets:
        e=s.createCursor(); e.gotoEndOfUsedArea(False); a=e.RangeAddress
        dat=s.getCellRangeByPosition(0,0,a.EndColumn,a.EndRow).getDataArray()
        out[s.Name]={(r+1,c+1):x for r,row in enumerate(dat) for c,x in enumerate(row) if x!='' and x is not None}
    pickle.dump(out,open(sys.argv[2],'wb')); d.close(True)
finally: o.close()
