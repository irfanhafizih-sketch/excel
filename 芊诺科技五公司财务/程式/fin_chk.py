import sys,openpyxl; from inject import inject
p,c=sys.argv[1:3]; ns=openpyxl.load_workbook(p,read_only=True).sheetnames
print(inject(p, openpyxl.load_workbook(c, data_only=True), ns))
