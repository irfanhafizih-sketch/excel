"""maskbook.py <三本的资料夹> <遮好的资料夹>：仓库是公开的，放进仓库的那份把手机号、银行账号、身份证号中间几位改成 0
（只改共用文字、连结快取里的文字；数字、公式、样式都不动）。订单号、流水号不是账号，不遮。"""
import os,re,sys,zipfile,collections as Co
PH=re.compile(r'(?<![\d.])(1[3-9]\d)\d{4}(\d{4})(?![\d.])')
def acct(t):
    # 20 位的对公账号、62 开头的银行卡、身份证
    t=re.sub(r'(?<![\d.])(6105\d{2})\d{10}(\d{4})(?!\d)',lambda m:m[1]+'0'*10+m[2],t)
    t=re.sub(r'(?<![\d.])(62\d{4})(\d{6,9})(\d{4})(?!\d)',lambda m:m[1]+'0'*len(m[2])+m[3],t)
    t=re.sub(r'(?<![\d.])([1-6]\d{5})(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:[0-2]\d|3[01])(\d{3}[\dXx])(?![\dA-Za-z])',lambda m:m[1]+'00000000'+m[2],t)
    return t
def text_nodes(x,fn):
    return re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)',lambda m:m[1]+fn(m[2])+m[3],x)
def cache_nodes(x,fn):        # 连结快取：文字格
    return re.sub(r'(<cell [^>]*t="str"[^>]*><v>)([^<]*)(</v>)',lambda m:m[1]+fn(m[2])+m[3],x)
def str_cells(x,fn):          # 公式算出来的文字
    return re.sub(r'(<c [^>]*t="str"[^>]*>(?:<f.*?</f>|<f[^>]*/>)?<v>)([^<]*)(</v>)',lambda m:m[1]+fn(m[2])+m[3],x,flags=re.S)
def run(a,b):
    os.makedirs(b,exist_ok=True)
    for f in sorted(os.listdir(a)):
        if not f.endswith('.xlsx'): continue
        zi=zipfile.ZipFile(os.path.join(a,f)); zo=zipfile.ZipFile(os.path.join(b,f),'w',zipfile.ZIP_DEFLATED,compresslevel=6); c=Co.Counter()
        def fn(t):
            u=PH.sub(lambda m:m[1]+'0000'+m[2],t) if not re.fullmatch(r'\d{12,}',t) else t
            c['手机']+=u!=t; v=acct(u) if not f.startswith('A115-1') else u; c['账号']+=v!=u; return v
        for i in zi.infolist():
            d=zi.read(i.filename)
            if i.filename.endswith('.xml') and ('sharedStrings' in i.filename or 'worksheets/' in i.filename or 'externalLinks/' in i.filename or 'comments' in i.filename):
                t=d.decode('utf8')
                if 'externalLinks/' in i.filename: t=cache_nodes(t,fn)
                else:
                    t=text_nodes(t,fn)
                    if 'worksheets/' in i.filename and not f.startswith('A115-1'): t=str_cells(t,fn)
                d=t.encode('utf8')
            zo.writestr(i,d)
        zo.close(); print(f,dict(c),round(os.path.getsize(os.path.join(b,f))/1e6,2),'MB')
if __name__=='__main__': run(*sys.argv[1:3])
