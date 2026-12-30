"""订单（首行号）→ 客户全称。先用银行收款配到的付款人，再用开票、同艺人的客户补。"""
import json,re,collections as C,os
X='深圳昊元羽瑞科技有限公司'; XH='杭州昊元羽瑞科技有限公司'; TD='踢抖文化经纪（上海）有限公司'; KS='上海肯索廷贸易有限公司'; TS='江苏他石文化传媒有限公司'; ZS='杭州在思考文化传播有限公司'; XD='西东娱乐传媒（杭州）有限公司'
FIX={4:TD,14:TD,122:TD,131:TD,6:KS,11:KS,18:KS,33:KS,43:KS,49:KS,53:KS,62:KS,71:KS,7:'深圳青春万岁音乐科技有限公司',9:'深圳青春万岁音乐科技有限公司',10:'西安玉正文化传媒有限公司',27:TS,50:TS,
 16:'无锡卷草娱乐有限公司',24:'长沙遛九文化有限公司',39:'长沙遛九文化有限公司',36:'宿迁霞辉商贸有限公司',231:'宿迁霞辉商贸有限公司',238:'宿迁霞辉商贸有限公司',45:'朝日慕羽（杭州）企业管理咨询有限公司',57:'北京城乡行文化艺术有限公司',59:'宿迁霞辉商贸有限公司',
 60:'北京谊起娱乐文化有限公司',61:X,63:X,81:'润星（南京）文化娱乐传媒有限公司',106:'魔音天际文化传媒（北京）有限公司',138:'李昆（李昊香港定制款代收）',149:X,158:'曜蓝文化（杭州）有限公司',166:'潘潘（沄舍民谣集市）',172:ZS,204:ZS,205:ZS,
 174:X,186:X,217:X,232:X,177:'上海好乐无荒音乐有限公司',264:'上海好乐无荒音乐有限公司',193:'山东福瑞德国际会展集团有限公司',219:'联合娱乐（广东）有限公司',262:'联合娱乐（广东）有限公司',222:XD,237:XD,246:XD,223:'广州宝辉文化发展有限公司',
 239:'四川六狐文化传媒有限公司',256:'四川六狐文化传媒有限公司',249:'四川创娱悦界文化发展有限公司',250:'南京常禾传媒有限公司',255:'杭州奥亦文化创意有限公司',263:'成都穿堂风文化发展有限公司',
 8:'待补客户（无限极年会 北京）',70:'待补客户（文韬见面会）',181:'待补客户（JASON DERULO 澳大利亚）',190:'待补客户（果酸嘉年华 台州）',251:'待补客户（动力火车 宁波）',252:'待补客户（酒满财满）',265:'待补客户（庞龙 襄阳）',266:'待补客户（染色体家族 香港）'}
def load():
    S=json.load(open('n/sales.json')); M=json.load(open('n/cust.json')); H={}
    for x in S:
        for k,v in M.get(str(x['r']),{}).items(): H.setdefault(x['head'],C.Counter())[k]+=v
    out={}
    for x in S:
        h=x['head']; out[x['r']]=FIX.get(h) or (H[h].most_common(1)[0][0] if h in H else None)
    return S,out
if __name__=='__main__':
    S,m=load(); B=json.load(open('n/bank.json'))
    print('没有客户:',[(x['r'],x['name']) for x in S if not m[x['r']]])
    O=C.defaultdict(float); L=C.defaultdict(list)
    for x in S:
        a=x['amt'] or 0
        if x['r'] in(39,177): a=0
        O[m[x['r']]]+=a; L[m[x['r']]].append((x['d'][5:],x['name'][:12],a))
    own=('芊诺科技','知依科技','千依文化传媒','芊壹科技','之壹科技')
    R=C.defaultdict(float); LR=C.defaultdict(list)
    for b in B:
        if b['inn'] and b['who'] and not any(k in b['who'] for k in own): R[b['who']]+=b['inn']; LR[b['who']].append((b['d'][5:],b['inn'],b['zhai'][:14]))
        if b['out'] and b['who'] in O: R[b['who']]-=b['out']; LR[b['who']].append((b['d'][5:],-b['out'],b['zhai'][:14]))
    for k in sorted(set(O)|set(R),key=lambda k:-abs(O.get(k,0)-R.get(k,0))):
        d=O.get(k,0)-R.get(k,0)
        if abs(d)>1 and (k in O or R[k]>0): print(k,'订单',round(O.get(k,0),2),'收',round(R.get(k,0),2),'差',round(d,2), '' if k in O else '（无订单）'+str(LR[k][:3])[:110])
