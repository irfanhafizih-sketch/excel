"""Build A077-1_录入本.xlsx (entry book) for 邦远."""
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout77 import *


def q(sheet):
    return f"'{sheet}'!"


# ----------------------------------------------------------------------------- presets taken from the old books
ACCOUNTS = [('台州行', '银行', '公帐（台州银行）'), ('农行', '银行', '公帐（农业银行）'), ('泰隆8796', '银行', '泰隆银行卡 8796'),
            ('现金8424卡', '现金', '私人银行卡 8424（现金日记账）'), ('微信', '微信', ''),
            ('贺斌代付', '个人代付', '个人先垫付、还没报销的费用：余额为负＝公司欠他；报销时记内部转账'),
            ('邮政', '银行', '公帐（邮政银行）'), ('农商行', '银行', '农商行（公帐、私帐各一个的话再加一行）')]
SUBJECTS = [
    ('营业外收入', '外卖废料', '收入', '卖废料等'),
    ('营业外收入', '其它收入', '收入', '其他所有收入、补贴'),
    ('生产成本', '原材料', '成本', '纱线、金银丝等；每月成本在「成本明细」录，利润表取那里的数'),
    ('生产成本', '外发加工', '成本', '外发加工费'),
    ('生产成本', '辅助材料', '成本', '包装袋、蛇皮袋、纸箱、边纱、版费等'),
    ('生产成本', '备品配件', '成本', '生产用小配件'),
    ('生产成本', '其他生产成本', '成本', '其他当月已付的生产成本'),
    ('应付工资', '员工工资', '制造费用', '只是员工工资（薪资明细另表管理）；属性＝制造费用：利润表算进成本'),
    ('应付工资', '员工福利/餐费', '费用', '临时工工资、餐费、员工福利、节日礼品'),
    ('应付工资', '员工租房', '费用', '员工租房'),
    ('应交社保', '社保个税', '费用', '代扣代缴的公司社保、个税'),
    ('应交税金', '增值税等附加', '税费', '增值税、附加税、个税、印花税、工会经费'),
    ('应交税金', '其他税费', '税费', '发票税费等'),
    ('管理费用', '办公用品', '费用', '办公用品、卫生用品'),
    ('管理费用', '行政/外围费用', '费用', '律师费等'),
    ('管理费用', '网络通讯费', '费用', '电话、网络'),
    ('财务费用', '借款利息', '费用', '仲利借款等利息'),
    ('财务费用', '银行各类收费/利息', '费用', '银行手续费；收到的利息、补助记收入方'),
    ('财务费用', '发票税额', '费用', '已扣客户发票税额'),
    ('交通费用', '快递费用/外叫车', '费用', '快递、滴滴、打的、跑腿'),
    ('交通费用', '车辆维修/罚款/保险', '费用', ''),
    ('交通费用', '汽油费', '费用', ''),
    ('车间费用', '机器维修/配件等', '费用', '车间维修配件、借调人员工资住宿等'),
    ('车间费用', '包装辅助材料', '费用', '车间用的包装辅料'),
    ('水电费用', '水电费', '制造费用', '厂里的水电费（原来叫国大房水电费）；利润表算进成本'),
    ('应付房租', '厂房房租', '制造费用', '厂房房租；利润表算进成本'),
    ('业务费用', '礼品应酬差旅招待费', '费用', '客户节日送礼等'),
    ('业务费用', '客户佣金/赞助', '费用', ''),
    ('固定资产', '买新设备', '资产', '新设备；利润表在本月利润下面单独扣'),
    ('应收账款', '客户货款', '往来', '收客户货款、退客户款（往来单位选客户）'),
    ('应付账款', '供应商货款', '往来', '付供应商货款（往来单位选供应商）'),
    ('其他应付', '发票往来', '往来', '已扣客户发票税额后应退的往来转账（往来单位选客户）'),
    ('借款', '借款/还款', '借款', '长短期借款本金的借入、归还'),
    ('内部转账', '账户互转', '内部转账', '自己账户之间互转（对方账户要填），含给个人代付账户报销'),
    ('股东往来', '投资款/分红', '不计损益', '股东投资、分红'),
    ('错误往来', '转账错误', '不计损益', '转错、退回'),
]
SUPPLIERS = [('YF002', '旭鹏（原双龙）', '原材料'), ('YF003', '国光', '原材料'), ('YF004', '变色龙', '原材料'),
             ('YF005', '丰纬经纱', '原材料'), ('YF006', '兴利来经纱', '原材料'), ('YF007', '富登经纱', '原材料'),
             ('YF008', '瑞锋中普', '原材料'), ('YF009', '创翔', '原材料'), ('YF010', '锦涤/良方', '原材料'),
             ('YF011', '环球金银丝', '原材料'), ('YF012', '宏发纬纱', '原材料'), ('YF013', '盛鑫', '外发加工'),
             ('YF014', '旭辉', '外发加工'), ('YF015', '邦泰', '外发加工'), ('YF016', '众兴', '外发加工'),
             ('YF017', '开喜', '外发加工'), ('YF018', '得昌', '外发加工'), ('YF019', '李老板木机', '外发加工'),
             ('YF020', '丽织=梦雪', '外发加工'), ('YF021', '康和光', '外发加工'), ('YF022', '彭文福', '外发加工'),
             ('YF023', '东杰/小曾', '外发加工'), ('YF024', '美尔雅镭射', '外发加工'), ('YF025', '彭嘭憉（彭思雪）', '外发加工'),
             ('YF026', '启涵', '外发加工'), ('YF027', '清晨', '外发加工'), ('YF028', '王丽', '外发加工'),
             ('YF029', '予希上浆', '外发加工'), ('YF030', '其他/手工', '外发加工'), ('YF031', '国大管业', '水电房租'),
             ('YF032', '大食堂', '餐费'), ('YF033', '鸿森', '备品配件'), ('YF032', '华凯机械', '设备'),
             ('YF033', '张立军设备', '设备'), ('YF034', '现金其他', '其他')]
# customers: 2024 台帐 first, then the names used in the 2022 产值登记表 (the production system's names);
# (name, 开票, 税点, 编号 from the 2021 应收表, 备注)
CUSTOMERS = [('新晨', '是', None, None, '2024 科目表：要开票的客户；税点请填'),
             ('罗老板', '是', 0.08, 'HA0023', '2024 科目表：要开票的客户；2021 代开票表按 8%，请确认'),
             ('刘总', None, None, None, '2024 台帐'), ('时光术', None, None, None, '2024 台帐'),
             ('嘉兴全正(利兴)', None, None, 'HA0009', '2024 台帐叫「利兴」'), ('上海至和', None, None, 'HA0019', '2024 台帐叫「至和」')]
for _n, _c in [('创赢', 'HA0030'), ('张建强', None), ('多姿多彩', None), ('多姿多彩(钩针)', None), ('乐尔', 'HA0029'),
               ('葫芦娃', None), ('国光(钩边)', None), ('江河', 'HA0020'), ('罗其春', None), ('朱正军', None), ('吴总', 'HA0008'),
               ('绿中绿', 'HA0012'), ('万豪', 'HA0027'), ('衣伴', 'HA0017'), ('吕小靓', None), ('应总', None), ('杨琴', None),
               ('28150', 'HA0010'), ('康敏辉', None), ('何苏英', None), ('徐小云', None), ('蒋老板', None), ('张文生', None),
               ('星润', 'HA0007'), ('嘉顺印刷', None), ('启诚辅料', 'HA0018'), ('张飞', 'HA0011'), ('董兴书', None),
               ('何爱芳', None), ('洪文河', None), ('傅总', None), ('来尤峰', None), ('杨兰英', None)]:
    CUSTOMERS.append((_n, None, None, _c, '2022 产值表'))
# suppliers that also appear as customers in the 2022 产值表 → 客户+供应商 (supplier name: customer code)
BOTH = {'开喜': 'HA0002', '王丽': 'HA0026', '启涵': 'HA0031', '邦泰': None, '清晨': None}


def build_entry():
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _zj(s[ZJ]); _xs(s[XS]); _cg(s[CG]); _cb(s[CB])
    _fp(s[FX], '销项'); _fp(s[JX], '进项')
    jc = q(JC)
    names = {
        'L_账户': f"OFFSET({jc}$A${ACC0},0,0,MAX(1,COUNTA({jc}$A${ACC0}:$A${ACC1})),1)",
        'L_科目': f"OFFSET({jc}$M${SUB0},0,0,MAX(1,COUNTIF({jc}$M${SUB0}:$M${SUB1},\"?*\")),1)",
        'L_明细': f"OFFSET({jc}$H${SUB0},0,0,MAX(1,COUNTA({jc}$H${SUB0}:$H${SUB1})),1)",
        'L_成本类别': f"OFFSET({jc}$P${SUB0},0,0,MAX(1,COUNTIF({jc}$P${SUB0}:$P${SUB1},\"?*\")),1)",
        'L_往来': f"OFFSET({jc}$S${PTY0},0,0,MAX(1,COUNTA({jc}$S${PTY0}:$S${PTY1})),1)",
    }
    # short names for the lookup ranges (keeps the per-row formulas short and readable)
    for k, (c, r0, r1) in {'账户': ('A', ACC0, ACC1), '账户类型': ('B', ACC0, ACC1), '账户期初': ('C', ACC0, ACC1),
                           '总帐科目': ('G', SUB0, SUB1), '明细科目': ('H', SUB0, SUB1), '科目属性': ('I', SUB0, SUB1),
                           '成本类别表': ('P', SUB0, SUB1), '往来单位': ('S', PTY0, PTY1), '单位类型': ('T', PTY0, PTY1),
                           '供应类别': ('U', PTY0, PTY1), '开票全称': ('V', PTY0, PTY1), '单位开票': ('X', PTY0, PTY1),
                           '单位税点': ('Y', PTY0, PTY1)}.items():
        names[k] = f"{jc}${c}${r0}:${c}${r1}"
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ---------------------------------------------------------------- 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 商标辅料 · 基础资料（录入本）', 'AF')
    note(ws, '淡黄格手填、灰格自动。左边资金账户：银行、现金、微信都在这里，期初填开始记账那天的余额；有人先垫付费用的，给他开一个「个人代付」账户（余额为负＝公司欠他）。'
             '中间科目表：总帐科目＋明细科目＋属性，利润表、费用汇总都按这里归类（成本＝成本明细的类别；制造费用＝资金台帐付的、利润表算进成本，例如工资水电房租；费用、税费＝利润表的费用；往来、借款、不计损益只记录）。'
             '名称别随便改、明细科目名字不能重复；新科目往下面空行加，同一个总帐科目的明细放在一起。'
             '右边往来单位：客户、供应商都在这一张表（简称要跟生产系统导出的名字一样）；「开票全称」填发票上的公司全名（电子税务局导出的发票按这个名字对到单位）；客户要开票的「开票」选是，税点填比例（例如 8% 填 0.08）。', 'AF', height=84)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 14, 'B': 9, 'C': 13, 'D': 14, 'E': 30, 'F': 2, 'G': 12, 'H': 18, 'I': 9, 'J': 34, 'K': 9, 'L': 6,
                'M': 11, 'N': 6, 'O': 6, 'P': 11, 'Q': 2, 'R': 8, 'S': 16, 'T': 11, 'U': 9, 'V': 28, 'W': 20, 'X': 6,
                'Y': 7, 'Z': 12, 'AA': 12, 'AB': 12, 'AC': 12, 'AD': 20, 'AE': 6, 'AF': 6})
    zj = q(ZJ)
    heads(ws, 4, 'A', ['账户名称', '类型', '期初余额', '当前余额', '备注'])
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None, None, None)
        inp(ws, r, 'A', a[0]); inp(ws, r, 'B', a[1]); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'E', a[2])
        auto(ws, r, 'D', f'=IF(A{r}="","",N(C{r})+SUMIFS({zj}$H$4:$H${ZJ1},{zj}$C$4:$C${ZJ1},A{r})-SUMIFS({zj}$I$4:$I${ZJ1},{zj}$C$4:$C${ZJ1},A{r})'
                         f'+SUMIFS({zj}$I$4:$I${ZJ1},{zj}$J$4:$J${ZJ1},A{r})-SUMIFS({zj}$H$4:$H${ZJ1},{zj}$J$4:$J${ZJ1},A{r}))', MONEY)
    total(ws, ACC_TOTAL, 'A', '合计'); total(ws, ACC_TOTAL, 'B')
    total(ws, ACC_TOTAL, 'C', f'=SUM(C{ACC0}:C{ACC1})', MONEY)
    total(ws, ACC_TOTAL, 'D', f'=SUM(D{ACC0}:D{ACC1})', MONEY)
    total(ws, ACC_TOTAL, 'E')
    dv_list(ws, ','.join(ACC_TYPES), f'B{ACC0}:B{ACC1}')
    section(ws, INV_TITLE, '库存盘点（每年一次；利润表在盘点那个月加「期初－期末」）')
    heads(ws, INV_HEAD, 'A', ['年度', '盘点月份', '期初库存', '期末库存\n（盘点）', '备注'])
    for r in range(INV0, INV1 + 1):
        inp(ws, r, 'A', None, INT); inp(ws, r, 'B', None, INT); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', f'B{INV0}:B{INV1}')
    # -- 科目表
    heads(ws, 4, 'G', ['总帐科目', '明细科目', '属性', '说明'])
    for c, t in zip('KLMNOP', ['属性键', '总帐序', '总帐列表', '开支总帐序', '只记录总帐序', '成本类别']):
        head(ws, 4, c, t, helper=True)

    def first_gl_seq(c, r, attrs):
        """running number on the first row of each 总帐 that has a detail with one of `attrs`."""
        p = r - 1
        not_attr = ','.join(f'I{r}<>"{a}"' for a in attrs)
        seen = '+'.join(f'COUNTIFS($G$5:G{r},G{r},$I$5:I{r},"{a}")' for a in attrs)
        return f'=IF(OR(G{r}="",AND({not_attr}),{seen}>1),"",MAX(${c}$4:{c}{p})+1)'

    for i, r in enumerate(range(SUB0, SUB1 + 1)):
        srow = SUBJECTS[i] if i < len(SUBJECTS) else (None,) * 4
        for c, v in zip('GHIJ', srow):
            inp(ws, r, c, v)
        p = r - 1
        helper(ws, r, 'K', f'=IF(H{r}="","",I{r}&"#"&COUNTIFS($I$5:I{r},I{r},$H$5:H{r},"?*"))')
        helper(ws, r, 'L', f'=IF(OR(G{r}="",COUNTIF($G$5:G{r},G{r})>1),"",MAX($L$4:L{p})+1)')
        helper(ws, r, 'M', f'=IFERROR(INDEX($G${SUB0}:$G${SUB1},MATCH(ROW()-4,$L${SUB0}:$L${SUB1},0)),"")')
        helper(ws, r, 'N', first_gl_seq('N', r, ['制造费用', '费用', '税费']))
        helper(ws, r, 'O', first_gl_seq('O', r, ['往来', '借款', '不计损益']))
        helper(ws, r, 'P', f'=IFERROR(INDEX($H${SUB0}:$H${SUB1},MATCH("成本#"&(ROW()-4),$K${SUB0}:$K${SUB1},0)),"")')
    dv_list(ws, ','.join(ATTRS), f'I{SUB0}:I{SUB1}')
    # -- 往来单位
    heads(ws, 4, 'R', ['编号', '简称', '类型', '供应类别', '开票全称（发票上的公司名）', '税号', '开票', '税点',
                       '期初应收', '期初应付', '期初未开票\n（销项）', '期初未收票\n（进项）', '备注'])
    head(ws, 4, 'AE', '客户序', helper=True); head(ws, 4, 'AF', '供应商序', helper=True)
    rows, seen = [], set()
    for c, n, cat in SUPPLIERS:
        both = n in BOTH
        nt = '2024 应付表' + ('；编号跟上面重复（原表就这样），请确认' if c in seen else '')
        if both:
            nt += '；2022 产值表里也是客户' + (f'（客户编号 {BOTH[n]}）' if BOTH[n] else '')
        seen.add(c)
        rows.append((c, n, '客户+供应商' if both else '供应商', cat, None, None, nt))
    for n, inv, rate, c, nt in CUSTOMERS:
        rows.append((c, n, '客户', None, inv, rate, nt))
    for i, r in enumerate(range(PTY0, PTY1 + 1)):
        code, name, typ, cat, inv, rate, nt = rows[i] if i < len(rows) else (None,) * 7
        inp(ws, r, 'R', code); inp(ws, r, 'S', name, '@'); inp(ws, r, 'T', typ); inp(ws, r, 'U', cat)
        inp(ws, r, 'V'); inp(ws, r, 'W'); inp(ws, r, 'X', inv); inp(ws, r, 'Y', rate, '0%')
        for c in ('Z', 'AA', 'AB', 'AC'):
            inp(ws, r, c, None, MONEY)
        inp(ws, r, 'AD', nt)
        p = r - 1
        helper(ws, r, 'AE', f'=IF(OR(S{r}="",AND(T{r}<>"客户",T{r}<>"客户+供应商")),"",MAX($AE$4:AE{p})+1)')
        helper(ws, r, 'AF', f'=IF(OR(S{r}="",AND(T{r}<>"供应商",T{r}<>"客户+供应商")),"",MAX($AF$4:AF{p})+1)')
    dv_list(ws, ','.join(PARTY_TYPES), f'T{PTY0}:T{PTY1}')
    dv_list(ws, ','.join(SUP_CATS), f'U{PTY0}:U{PTY1}')
    dv_list(ws, '是,否', f'X{PTY0}:X{PTY1}')


# ---------------------------------------------------------------- 资金台帐
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金台帐（各银行／现金／微信／个人代付 混合录入）', 'R')
    note(ws, '一行一笔，按日期先后往下记，收入、支出只填一边；每行自动算这个账户记完这笔后的余额。科目选总帐科目；收付客户、供应商的款，往来单位一定要选；'
             '费用、成本、收入类的，明细科目要选（利润表、费用汇总按明细科目归类）。自己账户之间转账：科目选「内部转账」，账户填转出方、支出填金额、对方账户填转入方，一行就够。'
             '有人先垫付的费用：账户选他的「个人代付」账户记支出；公司报销给他时记内部转账（银行→他的代付账户）。灰色列自动；可以用表头筛选按客户、供应商、科目查。'
             '例：2025-01-05｜台州行｜应收账款｜新晨｜客户货款｜新晨货款｜收入 20000。', 'R', height=72)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 11, 'B': 9, 'C': 12, 'D': 11, 'E': 14, 'F': 14, 'G': 30, 'H': 12, 'I': 12, 'J': 12, 'K': 8, 'L': 16,
                'M': 13, 'N': 26, 'O': 8, 'P': 8, 'Q': 9, 'R': 9})
    heads(ws, 3, 'A', ['日期', '凭证号', '账户', '科目', '往来单位', '明细科目', '摘要', '收入', '支出', '对方账户\n(内部转账填)',
                       '经办人', '备注', '本账户余额', '问题提示', '属性', '年月', '账户类型', '对方账户类型'], height=36)
    jc = q(JC)
    acc, acct_t, gl, det, attr, pty = '账户', '账户类型', '总帐科目', '明细科目', '科目属性', '往来单位'
    for r in range(R0, ZJ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEFG':
            inp(ws, r, c)
        inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I', None, MONEY)
        for c in 'JKL':
            inp(ws, r, c)
        bal = (f'INDEX(账户期初,MATCH($C{r},{acc},0))'
               f'+SUMIFS($H$4:$H{r},$C$4:$C{r},$C{r})-SUMIFS($I$4:$I{r},$C$4:$C{r},$C{r})'
               f'+SUMIFS($I$4:$I{r},$J$4:$J{r},$C{r})-SUMIFS($H$4:$H{r},$J$4:$J{r},$C{r})')
        auto(ws, r, 'M', f'=IF($C{r}="","",IFERROR({bal},""))', MONEY)
        tip = (f'=IF(AND($A{r}="",$C{r}="",N($H{r})=0,N($I{r})=0),"",IF(NOT(ISNUMBER($A{r})),"日期没填或不是日期",'
               f'IF($C{r}="","缺账户",IF(ISNA(MATCH($C{r},{acc},0)),"账户不在基础资料",IF($D{r}="","缺科目",'
               f'IF(ISNA(MATCH($D{r},{gl},0)),"科目不在基础资料",'
               f'IF(AND($F{r}<>"",ISNA(MATCH($F{r},{det},0))),"明细科目不在基础资料",'
               f'IF(AND($F{r}<>"",IFERROR(INDEX({gl},MATCH($F{r},{det},0)),$D{r})<>$D{r}),"明细科目不属于这个科目",'
               f'IF(AND(N($H{r})<>0,N($I{r})<>0),"收入、支出只填一边",IF(N($H{r})+N($I{r})=0,"缺金额",'
               f'IF(AND($O{r}="内部转账",$J{r}=""),"内部转账要填对方账户",IF(AND($J{r}<>"",$J{r}=$C{r}),"对方账户不能是本账户",'
               f'IF(AND($J{r}<>"",ISNA(MATCH($J{r},{acc},0))),"对方账户不在基础资料",'
               f'IF(AND($O{r}="往来",$E{r}=""),"往来款要选往来单位",IF(AND($E{r}<>"",ISNA(MATCH($E{r}&"",{pty},0))),"往来单位不在基础资料",'
               f'IF(AND($F{r}="",OR($O{r}="费用",$O{r}="税费",$O{r}="制造费用",$O{r}="成本",$O{r}="收入",$O{r}="资产")),"最好选明细科目",'
               f'IF(AND(N($M{r})<0,$Q{r}<>"个人代付"),"余额为负：期初没填或漏记收入","")))))))))))))))))')
        auto(ws, r, 'N', tip)
        by_gl = f'IFERROR(INDEX({attr},MATCH($D{r},{gl},0)),"?")'
        auto(ws, r, 'O', f'=IF(AND($D{r}="",$F{r}=""),"",IF($F{r}="",{by_gl},IFERROR(INDEX({attr},MATCH($F{r},{det},0)),{by_gl})))')
        auto(ws, r, 'P', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'Q', f'=IF($C{r}="","",IFERROR(INDEX({acct_t},MATCH($C{r},{acc},0)),""))')
        auto(ws, r, 'R', f'=IF($J{r}="","",IFERROR(INDEX({acct_t},MATCH($J{r},{acc},0)),""))')
    ws.auto_filter.ref = f'A3:R{ZJ1}'
    dv_list(ws, '=L_账户', f'C{R0}:C{ZJ1}'); dv_list(ws, '=L_账户', f'J{R0}:J{ZJ1}')
    dv_list(ws, '=L_科目', f'D{R0}:D{ZJ1}'); dv_list(ws, '=L_往来', f'E{R0}:E{ZJ1}')
    dv_list(ws, '=L_明细', f'F{R0}:F{ZJ1}')
    cf_bad(ws, f'N{R0}:N{ZJ1}', f'AND($N{R0}<>"",LEFT($N{R0},2)<>"最好")')


# ---------------------------------------------------------------- 销售对账
def _xs(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 销售对账（应收：产值／送货明细）', 'W')
    note(ws, 'A～L 列跟产值登记表一样（可以直接粘生产系统导出的产值明细），一行一笔送货。日期填 M 列；没填的话按送货单号自动算（S220310008 或钩针机的 220329002 都行，前 6 位数字是年月日）。'
             '「是否含税」填是＝这笔要开发票；税点不填就按往来单位设的税点（只对要开票的算）。金额跟数量×单价对不上的（例如最低收费），P 列备注写原因。退货、对账调整（让价、少收）在 N 列选「退货」或「调整」，金额填正数，会自动从应收里减掉。'
             '收款在资金台帐记（科目选应收账款、往来单位选客户）。灰色列自动。', 'W', height=60)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 14, 'B': 13, 'C': 13, 'D': 8, 'E': 8, 'F': 18, 'G': 6, 'H': 6, 'I': 10, 'J': 8, 'K': 8, 'L': 12,
                'M': 11, 'N': 7, 'O': 7, 'P': 14, 'Q': 11, 'R': 8, 'S': 12, 'T': 6, 'U': 6, 'V': 10, 'W': 26})
    heads(ws, 3, 'A', ['往来单位（客户）', '送货单号', '生产单号', '版号', '规格', '商标名称', '梭数', '条数', '数量', '单价',
                       '是否含税\n(开票)', '金额', '日期', '类型\n(空＝销售)', '税点\n(空＝默认)', '备注',
                       '日期(用)', '年月', '金额(用)', '开票', '税点', '应收税点', '问题提示'], height=42)
    pty = '往来单位'
    for r in range(R0, XS1 + 1):
        for c in 'ABCDEFGH':
            inp(ws, r, c)
        inp(ws, r, 'I', None, QTY); inp(ws, r, 'J', None, 'General'); inp(ws, r, 'K'); inp(ws, r, 'L', None, MONEY)
        inp(ws, r, 'M', None, DATE); inp(ws, r, 'N'); inp(ws, r, 'O', None, '0%'); inp(ws, r, 'P')
        has = f'OR($A{r}<>"",N($L{r})<>0,N($I{r})<>0)'
        d6 = f'MID($B{r}&"",2-ISNUMBER(-LEFT($B{r}&"",1)),6)'     # the 6 date digits after an optional letter
        from_dn = (f'IF(AND(LEN($B{r}&"")>=9,ISNUMBER(-{d6})),IFERROR(IF(ABS(MID({d6},3,2)-6.5)<6,'
                   f'DATE(2000+LEFT({d6},2),MID({d6},3,2),MID({d6},5,2)),""),""),"")')
        auto(ws, r, 'Q', f'=IF(NOT({has}),"",IF(ISNUMBER($M{r}),INT($M{r}),IF($M{r}&""<>"",IFERROR(INT(--$M{r}),""),{from_dn})))', DATE)
        auto(ws, r, 'R', f'=IF(ISNUMBER($Q{r}),YEAR($Q{r})*100+MONTH($Q{r}),"")', INT)
        auto(ws, r, 'S', f'=IF(NOT({has}),0,IF(OR($N{r}="退货",$N{r}="调整"),-1,1)*IF(ISNUMBER($L{r}),$L{r},IF($L{r}&""="",N($I{r})*N($J{r}),IFERROR(--$L{r},0))))', MONEY)
        auto(ws, r, 'T', f'=IF(NOT({has}),"",IF($K{r}<>"",IF(OR($K{r}="是",$K{r}="含税",$K{r}="开票"),"是","否"),IF(IFERROR(INDEX(单位开票,MATCH($A{r}&"",{pty},0)),"")="是","是","否")))')
        auto(ws, r, 'U', f'=IF($T{r}<>"是",0,IF($O{r}<>"",N($O{r}),N(IFERROR(INDEX(单位税点,MATCH($A{r}&"",{pty},0)),0))))', '0%')
        auto(ws, r, 'V', f'=IF($T{r}="是",ROUND($S{r}*N($U{r}),2),0)', MONEY)
        auto(ws, r, 'W', f'=IF(NOT({has}),"",IF($A{r}="","缺客户",IF(ISNA(MATCH($A{r}&"",{pty},0)),"客户不在基础资料",'
                         f'IF(AND(INDEX(单位类型,MATCH($A{r}&"",{pty},0))<>"客户",INDEX(单位类型,MATCH($A{r}&"",{pty},0))<>"客户+供应商"),"这个单位类型不是客户",'
                         f'IF($Q{r}="","缺日期（M 列填）",IF($S{r}=0,"缺金额",'
                         f'IF(AND(N($I{r})<>0,N($J{r})<>0,ISNUMBER($L{r}),ABS(N($I{r})*N($J{r})-N($L{r}))>1,$P{r}=""),"数量×单价≠金额（备注写原因就不提示）","")))))))')
    ws.auto_filter.ref = f'A3:W{XS1}'
    dv_list(ws, '=L_往来', f'A{R0}:A{XS1}')
    dv_list(ws, '是,否', f'K{R0}:K{XS1}')
    dv_list(ws, '销售,退货,调整', f'N{R0}:N{XS1}')
    cf_bad(ws, f'W{R0}:W{XS1}', f'$W{R0}<>""')


# ---------------------------------------------------------------- 采购入账
def _cg(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 采购入账（应付：供应商对账单／送货）', 'O')
    note(ws, '供应商的货、外发加工、配件等每笔（或每月对账单）记一行：日期、供应商、金额（或数量×单价）。退货、少付、让价在类型选「退货」或「调整」，金额填正数，会自动从应付里减掉。'
             '「要开票」不填就按往来单位的「开票」设定；收到的进项发票从电子税务局导出粘到「粘贴_进项发票」，按供应商对上。'
             '付款在资金台帐记（科目选应付账款、往来单位选供应商）。注意：利润表的生产成本取「成本明细」，这里是管应付和发票的。', 'O', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 16, 'C': 7, 'D': 14, 'E': 26, 'F': 10, 'G': 9, 'H': 12, 'I': 7, 'J': 18,
                'K': 12, 'L': 9, 'M': 8, 'N': 7, 'O': 26})
    heads(ws, 3, 'A', ['日期', '供应商', '类型\n(空＝采购)', '对账单号', '品名／摘要', '数量', '单价', '金额', '要开票', '备注',
                       '金额(用)', '供应类别', '年月', '要开票(用)', '问题提示'])
    pty = '往来单位'
    for r in range(R0, CG1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDE':
            inp(ws, r, c)
        inp(ws, r, 'F', None, QTY); inp(ws, r, 'G', None, 'General'); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I'); inp(ws, r, 'J')
        has = f'OR($A{r}<>"",$B{r}<>"",N($H{r})<>0)'
        auto(ws, r, 'K', f'=IF(NOT({has}),0,IF(OR($C{r}="退货",$C{r}="调整"),-1,1)*IF(ISNUMBER($H{r}),$H{r},IF($H{r}&""="",N($F{r})*N($G{r}),IFERROR(--$H{r},0))))', MONEY)
        auto(ws, r, 'L', f'=IF($B{r}="","",IFERROR(INDEX(供应类别,MATCH($B{r}&"",{pty},0))&"",""))')
        auto(ws, r, 'M', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'N', f'=IF(NOT({has}),"",IF($I{r}<>"",$I{r},IF(IFERROR(INDEX(单位开票,MATCH($B{r}&"",{pty},0)),"")="是","是","否")))')
        auto(ws, r, 'O', f'=IF(NOT({has}),"",IF(NOT(ISNUMBER($A{r})),"日期没填或不是日期",IF($B{r}="","缺供应商",IF(ISNA(MATCH($B{r}&"",{pty},0)),"供应商不在基础资料",'
                         f'IF(AND(INDEX(单位类型,MATCH($B{r}&"",{pty},0))<>"供应商",INDEX(单位类型,MATCH($B{r}&"",{pty},0))<>"客户+供应商"),"这个单位类型不是供应商",'
                         f'IF($K{r}=0,"缺金额",""))))))')
    ws.auto_filter.ref = f'A3:O{CG1}'
    dv_list(ws, '=L_往来', f'B{R0}:B{CG1}')
    dv_list(ws, '采购,退货,调整', f'C{R0}:C{CG1}')
    dv_list(ws, '是,否', f'I{R0}:I{CG1}')
    cf_bad(ws, f'O{R0}:O{CG1}', f'$O{R0}<>""')


# ---------------------------------------------------------------- 成本明细
def _cb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 成本明细（每月导出／整理的成本，利润表生产成本取这里）', 'H')
    note(ws, '每个月把生产系统导出或整理好的成本按类别记进来：月份（填那个月任意一天，例如 2025-01-01）、成本类别（原材料、外发加工、辅助材料等，来自基础资料科目表里属性＝成本的明细）、金额。'
             '工资、水电、房租这些在资金台帐按费用记，这里不要再记，免得重复。库存一年盘点一次，在基础资料「库存盘点」填，利润表自动在盘点月调整。', 'H', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 14, 'C': 24, 'D': 13, 'E': 14, 'F': 20, 'G': 8, 'H': 26})
    heads(ws, 3, 'A', ['月份', '成本类别', '明细／供应商', '金额', '来源', '备注', '年月', '问题提示'])
    jc = q(JC)
    for r in range(R0, CB1 + 1):
        inp(ws, r, 'A', None, 'yyyy-mm'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E'); inp(ws, r, 'F')
        has = f'OR($A{r}<>"",$B{r}<>"",N($D{r})<>0)'
        d = f'IF(ISNUMBER($A{r}),$A{r},--$A{r})'
        auto(ws, r, 'G', f'=IF(OR(NOT({has}),$A{r}&""=""),"",IFERROR(YEAR({d})*100+MONTH({d}),""))', INT)
        auto(ws, r, 'H', f'=IF(NOT({has}),"",IF(OR($G{r}="",N($G{r})<200001,N($G{r})>210012),"月份没填或不是日期",IF($B{r}="","缺成本类别",'
                         f'IF(ISNA(MATCH($B{r},成本类别表,0)),"类别不是科目表里的成本明细",IF(N($D{r})=0,"缺金额","")))))')
    ws.auto_filter.ref = f'A3:H{CB1}'
    dv_list(ws, '=L_成本类别', f'B{R0}:B{CB1}')
    cf_bad(ws, f'H{R0}:H{CB1}', f'$H{R0}<>""')


# ---------------------------------------------------------------- 发票粘贴区
# the column of each field is looked up once by header name (row 3, helper cells AL..AS), so exports with
# a different column order or slightly different header names still work
POS = [('AL', '号码列', ['发票号码']), ('AM', '数电号码列', ['数电发票号码', '数电票号码']), ('AN', '日期列', ['开票日期', '开票时间']),
       ('AO', '对方列', None), ('AP', '金额列', ['金额', '合计金额', '不含税金额']), ('AQ', '税额列', ['税额', '合计税额']),
       ('AR', '价税合计列', ['价税合计', '价税合计（元）', '价税合计(元)']), ('AS', '状态列', ['发票状态', '状态'])]


def _num(expr):
    return f'IFERROR(--SUBSTITUTE(SUBSTITUTE({expr}&"",",",""),"¥",""),0)'


def _fp(ws, kind):
    ws.sheet_properties.tabColor = TAB_ORANGE
    other = '购买方' if kind == '销项' else '销售方'
    title(ws, f'{CO} {kind}发票（电子税务局导出直接粘）', 'AK')
    note(ws, f'电子税务局「发票查询统计」导出{"开具" if kind == "销项" else "取得"}的发票后，连表头一起复制，粘到 A3（下次的接着粘在下面，表头不用再粘）。'
             f'A～Z 是导出原样，AA 列起灰色自动：按表头名字找发票号码、开票日期、{other}名称、金额、税额、价税合计、发票状态（作废的不算）。'
             f'{other}名称按基础资料往来单位的「开票全称」对到单位简称；对不上的问题提示会提醒，去基础资料把全称填上。', 'AK', height=48)
    ws.freeze_panes = 'A4'
    for i in range(26):
        ws.column_dimensions[get_column_letter(i + 1)].width = 12
    widths(ws, {'AA': 22, 'AB': 11, 'AC': 26, 'AD': 12, 'AE': 11, 'AF': 12, 'AG': 9, 'AH': 6, 'AI': 14, 'AJ': 8, 'AK': 30})
    for i, h in enumerate(INV_HEADERS):
        inp(ws, 3, i + 1, h)
    for i in range(len(INV_HEADERS), 26):
        inp(ws, 3, i + 1)
    ws.row_dimensions[3].height = 30
    heads(ws, 3, 'AA', ['发票号码', '开票日期', f'{other}名称', '金额', '税额', '价税合计', '发票状态', '计入', '对方简称', '年月', '问题提示'])
    names_other = ['购买方名称', '购方名称', '购买方'] if kind == '销项' else ['销方名称', '销售方名称', '销售方']
    for c, lab, names in POS:
        names = names or names_other
        expr = '0'
        for nm in reversed(names):
            expr = f'IFERROR(MATCH("{nm}",$A$3:$Z$3,0),{expr})'
        head(ws, 2, c, lab, helper=True)
        helper(ws, 3, c, f'={expr}', INT)
        ws.column_dimensions[c].width = 6
    jc = q(JC)
    for r in range(R0, FP1 + 1):
        for c in range(1, 27):
            inp(ws, r, c)
        has = f'COUNTA($A{r}:$Z{r})>0'
        v = lambda c: f'IF(${c}$3=0,"",INDEX($A{r}:$Z{r},${c}$3))'
        auto(ws, r, 'AA', f'=IF(NOT({has}),"",IF({v("AM")}&""<>"",{v("AM")}&"",{v("AL")}&""))')
        auto(ws, r, 'AB', f'=IF(NOT({has}),"",IFERROR(IF(ISNUMBER({v("AN")}),INT({v("AN")}),INT(--LEFT({v("AN")},10))),""))', DATE)
        auto(ws, r, 'AC', f'=IF(NOT({has}),"",TRIM({v("AO")}&""))')
        auto(ws, r, 'AD', f'=IF(NOT({has}),0,{_num(v("AP"))})', MONEY)
        auto(ws, r, 'AE', f'=IF(NOT({has}),0,{_num(v("AQ"))})', MONEY)
        auto(ws, r, 'AF', f'=IF(NOT({has}),0,IF({_num(v("AR"))}<>0,{_num(v("AR"))},AD{r}+AE{r}))', MONEY)
        auto(ws, r, 'AG', f'=IF(NOT({has}),"",{v("AS")}&"")')
        auto(ws, r, 'AH', f'=IF(NOT({has}),"",IF(ISNUMBER(FIND("作废",AG{r})),"否","是"))')
        auto(ws, r, 'AI', f'=IF(AC{r}="","",IFERROR(INDEX(往来单位,MATCH(AC{r},开票全称,0)),IF(ISNUMBER(MATCH(AC{r},往来单位,0)),AC{r},"")))')
        auto(ws, r, 'AJ', f'=IF(ISNUMBER(AB{r}),YEAR(AB{r})*100+MONTH(AB{r}),"")', INT)
        auto(ws, r, 'AK', f'=IF(NOT({has}),"",IF(AC{r}="","缺{other}名称（表头要粘上）",IF(AI{r}="","对方没对上：去基础资料往来单位「开票全称」填上这个名字",IF(AB{r}="","缺开票日期",""))))')
    ws.auto_filter.ref = f'A3:AK{FP1}'
    cf_bad(ws, f'AK{R0}:AK{FP1}', f'$AK{R0}<>""')
