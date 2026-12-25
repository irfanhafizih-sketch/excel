import sys; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from xl import *
for k in (sys.argv[1:] or ('01','02')):
    wb=load_old(k)
    for ws in wb:
        nf=sum(1 for c in ws._cells.values() if isinstance(getattr(c,'value',None),str) and c.value.startswith('='))
        print(k,ws.title,ws.dimensions,ws.sheet_state,'公式',nf,'冻结',ws.freeze_panes,'筛选',ws.auto_filter.ref,'下拉',[(str(d.sqref)[:30],(d.formula1 or '')[:40]) for d in ws.data_validations.dataValidation][:6] )
