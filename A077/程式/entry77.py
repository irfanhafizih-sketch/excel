"""Build A077-1_录入本.xlsx (entry book, 第二版) for 邦远."""
import datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from common import *
from layout77 import *
from presets77 import *


def q(sheet):
    return f"'{sheet}'!"


def arr(items):
    """inline array constant {"a","b"} for MATCH."""
    return '{' + ','.join(f'"{x}"' for x in items) + '}'


MSGS = ['']          # code 0 = no message; filled while building, written to the hidden 提示文字 sheet


def code(msg):
    if msg not in MSGS:
        MSGS.append(msg)
    return MSGS.index(msg)


def codechain(pairs, empty_if=None):
    """nested IF that returns a message number; the text is looked up in 提示 (keeps the big sheets small)."""
    f = '0'
    for cond, msg in reversed(pairs):
        f = f'IF({cond},{code(msg)},{f})'
    look = f'INDEX(提示,1+{f})&""'
    return f'=IF({empty_if},"",{look})' if empty_if else '=' + look


def tip_rules(ws, colref, r0, r1):
    """red = something to fix; orange = 注意 (look at it); gray text = information (starts with （ or 重复)."""
    a = f'${colref}{r0}'
    cf_bad(ws, f'{colref}{r0}:{colref}{r1}', f'AND({a}<>"",LEFT({a},2)<>"注意",LEFT({a},1)<>"（",LEFT({a},2)<>"重复")')
    cf_remind(ws, f'{colref}{r0}:{colref}{r1}', f'LEFT({a},2)="注意"')


WILD = 'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'
WILD_MSG = '名称里不能有 * ? ~（Excel 当通配符，会算错）'


def wild(x):
    return WILD.format(x=x)


def NUM(ref):
    return f'IF(ISNUMBER({ref}),{ref},IFERROR(--({ref}&""),0))'


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC]); _qc(s[QC]); _zj(s[ZJ]); _xs(s[XS]); _cg(s[CG]); _cb(s[CB]); _yg(s[YG]); _gz(s[GZ]); _gd(s[GD]); _jk(s[JK])
    _fp(s[FX], '销项'); _fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 80
    jc = q(JC)
    rng = lambda sh, c, r0, r1: f'{q(sh)}${c}${r0}:${c}${r1}'
    names = {}
    for k, c in (('账户', 'name'), ('账户类型', 'type'), ('账户公私', 'pub'), ('账户期初', 'open'), ('账户科目', 'gl')):
        names[k] = rng(JC, ACCc[c], ACC0, ACC1)
    for k, c in (('科目代码', 'code'), ('总帐科目', 'gl'), ('明细科目', 'det'), ('科目属性', 'attr'), ('科目自动', 'auto'),
                 ('科目键', 'key'), ('科目项目', 'item_u'), ('科目现金流', 'cf_u'), ('成本类别表', 'costlist')):
        names[k] = rng(JC, SUBc[c], SUB0, SUB1)
    for k, c in (('往来单位', 'name'), ('单位类型', 'type'), ('供应类别', 'cat'), ('开票全称', 'full'), ('单位开票', 'inv'),
                 ('单位税点', 'rate')):
        names[k] = rng(JC, PTYc[c], PTY0, PTY1)
    names['采购类别表'] = rng(JC, 'A', MAP0, MAP1)
    names['采购记账总帐'] = rng(JC, 'B', MAP0, MAP1)
    names['采购记账明细'] = rng(JC, 'C', MAP0, MAP1)
    names['开账日期'] = f'{jc}$B${SET_OPEN}'
    names['开账序'] = f'{jc}$C${SET_OPEN}'
    names['员工'] = rng(YG, YGc['name'], R0, YG1)
    names['员工计入'] = rng(YG, YGc['grp'], R0, YG1)
    names['借款编号'] = rng(JK, JKc['no'], R0, JK1)
    names['借款类型'] = rng(JK, JKc['kind'], R0, JK1)
    names['借款月利率'] = rng(JK, JKc['mrate'], R0, JK1)
    names['借款计提'] = rng(JK, JKc['accrue'], R0, JK1)
    names['明细首格'] = f'{jc}${SUBc["det"]}${SUB0}'
    names['提示'] = f"{q(MSG)}$A$2:$A$400"

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({
        'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1),
        'L_科目': dyn(JC, SUBc['gllist'], SUB0, SUB1),
        'L_成本类别': dyn(JC, SUBc['costlist'], SUB0, SUB1),
        'L_往来': dyn(JC, PTYc['name'], PTY0, PTY1),
        'L_员工': dyn(YG, YGc['name'], R0, YG1),
        'L_借款': dyn(JK, JKc['no'], R0, JK1),
        'L_供应类别': dyn(JC, 'A', MAP0, MAP1),
    })
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 商标辅料 · 基础资料（录入本）', 'AR')
    note(ws, '淡黄格手填、灰格自动。左边：资金账户（公/私：公帐＝公司账户，私帐＝私人卡；个人代付＝有人先垫付，余额为负＝公司欠他）、公司设置（开账日期：所有期初都按这一天填）、'
             '库存盘点、采购入账记到哪个科目。中间科目表：代码＋总帐＋明细＋属性＋报表项目＋现金流量，凭证、科目余额表、资产负债表、现金流量表、利润表都按这里归类；'
             '「自动」＝是的科目由工资表、折旧、成本结转、销售采购自动记账，资金台帐不能选。新科目往下面空行加，同一个总帐的明细放在一起。'
             '右边往来单位：客户、供应商都在这一张表（简称要跟生产系统导出的名字一样）；开票全称填发票上的公司全名；要开票的客户「开票」选是、税点填比例（8% 填 0.08）。', 'AR', height=84)
    ws.freeze_panes = 'A5'
    widths(ws, {'A': 14, 'B': 11, 'C': 9, 'D': 13, 'E': 14, 'F': 26, 'G': 11, 'H': 2,
                'I': 6, 'J': 12, 'K': 15, 'L': 8, 'M': 11, 'N': 8, 'O': 5, 'P': 34,
                'Q': 10, 'R': 6, 'S': 5, 'T': 10, 'U': 5, 'V': 5, 'W': 10, 'X': 6, 'Y': 8, 'Z': 7, 'AA': 26, 'AB': 2,
                'AC': 8, 'AD': 16, 'AE': 11, 'AF': 9, 'AG': 28, 'AH': 20, 'AI': 6, 'AJ': 7, 'AK': 12, 'AL': 12,
                'AM': 12, 'AN': 12, 'AO': 26, 'AP': 5, 'AQ': 5, 'AR': 26})
    for c, t in (('A', '资金账户'), ('I', '科目表'), ('AC', '往来单位（客户、供应商）')):
        section(ws, 3, t, c)
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    heads(ws, 4, 'A', ['账户名称', '类型', '公/私', '期初余额', '当前余额', '备注', '对应科目'])
    for i, r in enumerate(range(ACC0, ACC1 + 1)):
        a = ACCOUNTS[i] if i < len(ACCOUNTS) else (None,) * 4
        inp(ws, r, 'A', a[0]); inp(ws, r, 'B', a[1]); inp(ws, r, 'C', a[2]); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'F', a[3])
        tr = f'{Z("attr")},"内部转账"'
        auto(ws, r, 'E', f'=IF(A{r}="","",N(D{r})+SUMIFS({Z("inc")},{Z("acct")},A{r})-SUMIFS({Z("out")},{Z("acct")},A{r})'
                         f'+SUMIFS({Z("out")},{Z("peer")},A{r},{tr})-SUMIFS({Z("inc")},{Z("peer")},A{r},{tr}))', MONEY)
        auto(ws, r, 'G', f'=IF(A{r}="","",IF(B{r}="银行","银行存款",IF(B{r}="现金","库存现金",IF(B{r}="个人代付","其他应付款","其他货币资金"))))')
    total(ws, ACC_TOTAL, 'A', '合计'); total(ws, ACC_TOTAL, 'B'); total(ws, ACC_TOTAL, 'C')
    total(ws, ACC_TOTAL, 'D', f'=SUM(D{ACC0}:D{ACC1})', MONEY)
    total(ws, ACC_TOTAL, 'E', f'=SUM(E{ACC0}:E{ACC1})', MONEY)
    total(ws, ACC_TOTAL, 'F'); total(ws, ACC_TOTAL, 'G')
    dv_list(ws, ','.join(ACC_TYPES), f'B{ACC0}:B{ACC1}')
    dv_list(ws, ','.join(PUB), f'C{ACC0}:C{ACC1}')
    # -- 公司设置
    section(ws, SET_TITLE, '公司设置')
    for r, lab, val, fmt in ((SET_NAME, '公司全称', COMPANY, None), (SET_OPEN, '开账日期', datetime.date(*OPEN_DATE), DATE),
                             (SET_MAKER, '制单人', None, None), (SET_CHECK, '审核人', None, None)):
        plain(ws, r, 'A', lab)
        inp(ws, r, 'B', val, fmt)
    ws.merge_cells(f'B{SET_NAME}:F{SET_NAME}')
    helper(ws, SET_OPEN, 'C', f'=IF(ISNUMBER(B{SET_OPEN}),YEAR(B{SET_OPEN})*12+MONTH(B{SET_OPEN})-1,0)', INT)
    c = ws.cell(SET_OPEN, 4, '←开账日期：资金账户、往来单位、员工、固定资产、借款、期初余额表的期初都按这一天填（月初）')
    c.font = F_NOTE
    # -- 库存盘点
    section(ws, INV_TITLE, '库存盘点（填盘点出来的库存金额；报表本自动跟账面库存比，差额记盘点调整）')
    heads(ws, INV_HEAD, 'A', ['年度', '盘点月份', '盘点库存（元）', '备注'])
    for r in range(INV0, INV1 + 1):
        inp(ws, r, 'A', None, INT); inp(ws, r, 'B', None, INT); inp(ws, r, 'C', None, MONEY); inp(ws, r, 'D')
    ws.merge_cells(f'D{INV_HEAD}:G{INV_HEAD}')
    for r in range(INV0, INV1 + 1):
        ws.merge_cells(f'D{r}:G{r}')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', f'B{INV0}:B{INV1}')
    # -- 采购入账记账科目
    section(ws, MAP_TITLE, '采购入账记到哪个科目（按往来单位的供应类别；没设的按「其他」）')
    heads(ws, MAP_HEAD, 'A', ['供应类别', '记账总帐', '记账明细', '说明', '问题提示'])
    for i, r in enumerate(range(MAP0, MAP1 + 1)):
        m = PURCHASE_MAP[i] if i < len(PURCHASE_MAP) else (None,) * 4
        inp(ws, r, 'A', m[0]); inp(ws, r, 'B', m[1]); inp(ws, r, 'C', m[2]); inp(ws, r, 'D', m[3])
        auto(ws, r, 'E', f'=IF(A{r}="","",IF(B{r}="","缺记账总帐",IF(ISNA(MATCH(B{r}&"|"&C{r},科目键,0)),"科目表里没有这个科目",'
                         f'IF(COUNTIF($A${MAP0}:$A${MAP1},A{r})>1,"供应类别重复了",""))))')
    cf_bad(ws, f'E{MAP0}:E{MAP1}', f'$E{MAP0}<>""')
    # -- 科目表
    heads(ws, 4, 'I', ['代码', '总帐科目', '明细科目', '属性', '报表项目', '现金流量', '自动', '说明'])
    for c, t in zip('QRSTUVWXYZ', ['科目键', '属性键', '总帐序', '总帐列表', '开支总帐序', '成本序', '成本类别', '总帐排序', '报表项目(用)', '现金流量(用)']):
        head(ws, 4, c, t, helper=True)
    head(ws, 4, 'AA', '问题提示')
    S0, S1 = SUB0, SUB1
    for i, r in enumerate(range(S0, S1 + 1)):
        srow = SUBJECTS[i] if i < len(SUBJECTS) else (None,) * 8
        for c, v in zip('IJKLMNOP', srow):
            inp(ws, r, c, v or None)
        p = r - 1
        helper(ws, r, 'Q', f'=IF(J{r}="","",J{r}&"|"&K{r})')
        helper(ws, r, 'R', f'=IF(J{r}="","",L{r}&"#"&COUNTIFS($L${S0}:L{r},L{r},$J${S0}:J{r},"?*"))')
        helper(ws, r, 'S', f'=IF(OR(J{r}="",COUNTIF($J${S0}:J{r},J{r})>1),"",MAX($S$4:S{p})+1)')
        helper(ws, r, 'T', f'=IFERROR(INDEX($J${S0}:$J${S1},MATCH(ROW()-{S0 - 1},$S${S0}:$S${S1},0)),"")')
        exp = ['制造费用', '费用', '税费']
        not_attr = ','.join(f'L{r}<>"{a}"' for a in exp)
        seen = '+'.join(f'COUNTIFS($J${S0}:J{r},J{r},$L${S0}:L{r},"{a}")' for a in exp)
        helper(ws, r, 'U', f'=IF(OR(J{r}="",AND({not_attr}),{seen}>1),"",MAX($U$4:U{p})+1)')
        helper(ws, r, 'V', f'=IF(AND(L{r}="成本",O{r}<>"是",K{r}<>""),COUNTIFS($L${S0}:L{r},"成本",$O${S0}:O{r},"<>是",$K${S0}:K{r},"?*"),"")')
        helper(ws, r, 'W', f'=IFERROR(INDEX($K${S0}:$K${S1},MATCH(ROW()-{S0 - 1},$V${S0}:$V${S1},0)),"")')
        helper(ws, r, 'X', f'=IF(S{r}="","",IF(ISNUMBER(--I{r}),--I{r},9000)+ROW()/1000)')
        helper(ws, r, 'Y', f'=IF(J{r}="","",IF(ISNUMBER(MATCH(L{r},{arr(PL_ATTRS)},0)),"损益",IF(L{r}="内部转账","",M{r}&"")))')
        helper(ws, r, 'Z', f'=IF(J{r}="","",IF(N{r}<>"",N{r},IF(L{r}="内部转账","","其他经营")))')
        tip = codechain([
            (f'AND(J{r}="",OR(K{r}<>"",L{r}<>""))', '缺总帐科目'),
            (f'L{r}=""', '缺属性'),
            (f'ISNA(MATCH(L{r},{arr(ATTRS)},0))', '属性不对（从下拉选）'),
            (f'COUNTIF($Q${S0}:$Q${S1},Q{r})>1', '总帐＋明细重复了'),
            (f'AND(J{r}<>J{r - 1},COUNTIF($J${S0}:J{r - 1},J{r})>0)' if r > S0 else 'FALSE', '同一个总帐的明细要放在一起（下拉、汇总才对）'),
            (f'AND(Y{r}<>"损益",L{r}<>"内部转账",M{r}="")', '要选报表项目（资产负债表放哪一行）'),
            (f'AND(Y{r}<>"损益",L{r}<>"内部转账",ISNA(MATCH(M{r},{arr(ITEMS)},0)))', '报表项目不对（从下拉选）'),
            (f'AND(N{r}<>"",ISNA(MATCH(N{r},{arr(CF_CATS)},0)))', '现金流量不对（从下拉选）'),
            (f'AND(L{r}="成本",O{r}<>"是",COUNTIFS($J${S0}:$J${S1},"{COGS}",$K${S0}:$K${S1},K{r})=0)', '主营业务成本也要加同名明细（结转成本用）'),
            (f'OR({wild(f"J{r}")},{wild(f"K{r}")})', WILD_MSG),
        ], empty_if=f'AND(J{r}="",K{r}="",L{r}="")')
        auto(ws, r, 'AA', tip)
    tip_rules(ws, 'AA', S0, S1)
    dv_list(ws, ','.join(ATTRS), f'L{S0}:L{S1}')
    dv_list(ws, ','.join(ITEMS), f'M{S0}:M{S1}')
    dv_list(ws, ','.join(CF_CATS), f'N{S0}:N{S1}')
    dv_list(ws, '是', f'O{S0}:O{S1}')
    # -- 往来单位
    heads(ws, 4, 'AC', ['编号', '简称', '类型', '供应类别', '开票全称（发票上的公司名）', '税号', '开票', '税点',
                        '期初应收', '期初应付', '期初未开票\n（销项）', '期初未收票\n（进项）', '备注'])
    head(ws, 4, 'AP', '客户序', helper=True); head(ws, 4, 'AQ', '供应商序', helper=True); head(ws, 4, 'AR', '问题提示')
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
    P = PTYc
    for i, r in enumerate(range(PTY0, PTY1 + 1)):
        cd, name, typ, cat, inv, rate, nt = rows[i] if i < len(rows) else (None,) * 7
        inp(ws, r, P['code'], cd); inp(ws, r, P['name'], name, '@'); inp(ws, r, P['type'], typ); inp(ws, r, P['cat'], cat)
        inp(ws, r, P['full']); inp(ws, r, P['taxid']); inp(ws, r, P['inv'], inv); inp(ws, r, P['rate'], rate, '0%')
        for k in ('ar0', 'ap0', 'uninv_s0', 'uninv_p0'):
            inp(ws, r, P[k], None, MONEY)
        inp(ws, r, P['note'], nt)
        p = r - 1
        nmc, tpc = P['name'], P['type']
        helper(ws, r, P['cseq'], f'=IF(OR({nmc}{r}="",AND({tpc}{r}<>"客户",{tpc}{r}<>"客户+供应商")),"",MAX(${P["cseq"]}$4:{P["cseq"]}{p})+1)')
        helper(ws, r, P['sseq'], f'=IF(OR({nmc}{r}="",AND({tpc}{r}<>"供应商",{tpc}{r}<>"客户+供应商")),"",MAX(${P["sseq"]}$4:{P["sseq"]}{p})+1)')
        auto(ws, r, P['tip'], codechain([
            (f'{nmc}{r}=""', '缺简称'),
            (f'COUNTIF(${nmc}${PTY0}:${nmc}${PTY1},{nmc}{r})>1', '简称重复了'),
            (wild(f'{nmc}{r}'), WILD_MSG),
            (f'{tpc}{r}=""', '缺类型'),
            (f'AND({P["inv"]}{r}="是",N({P["rate"]}{r})=0,{tpc}{r}<>"供应商")', '注意：要开票的客户，税点没填（按 0 算）'),
        ], empty_if=f'AND({nmc}{r}="",{tpc}{r}="",N({P["ar0"]}{r})=0,N({P["ap0"]}{r})=0)'))
    tip_rules(ws, P['tip'], PTY0, PTY1)
    dv_list(ws, ','.join(PARTY_TYPES), f'{P["type"]}{PTY0}:{P["type"]}{PTY1}')
    dv_list(ws, '=L_供应类别', f'{P["cat"]}{PTY0}:{P["cat"]}{PTY1}')
    dv_list(ws, '是,否', f'{P["inv"]}{PTY0}:{P["inv"]}{PTY1}')


# ===================================================================== 期初余额
def _qc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} 期初余额（开账那天其他科目的余额；未分配利润自动倒算）', 'L')
    note(ws, '开账日期在基础资料「公司设置」。资金账户、往来单位（期初应收应付）、员工（期初未付工资）、固定资产（开账前已提折旧）、借款（开账时余额）都在各自的表填，这里不要重复；'
             '这里填其他科目：例如期初库存（生产成本）、员工借支、其他应付款、应交税费、实收资本。借方余额、贷方余额填一边。右边是开账余额汇总，未分配利润＝资产－负债－实收资本，自动倒算。', 'L', height=48)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 13, 'B': 15, 'C': 18, 'D': 13, 'E': 13, 'F': 22, 'G': 16, 'H': 11, 'I': 30, 'J': 2, 'K': 30, 'L': 15})
    heads(ws, 3, 'A', ['总帐科目', '明细科目', '往来单位／说明', '借方余额', '贷方余额', '备注', '科目键', '报表项目', '问题提示'])
    for r in range(R0, QC1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E', None, MONEY); inp(ws, r, 'F')
        auto(ws, r, 'G', f'=IF(A{r}="","",A{r}&"|"&B{r})')
        auto(ws, r, 'H', f'=IF(A{r}="","",IFERROR(INDEX(科目项目,MATCH(G{r},科目键,0)),""))')
        auto(ws, r, 'I', codechain([
            (f'A{r}=""', '缺总帐科目'),
            (f'ISNA(MATCH(G{r},科目键,0))', '科目表里没有这个科目（明细也要一样）'),
            (f'A{r}="应收账款"', '应收的期初在基础资料往来单位「期初应收」填'),
            (f'A{r}="应付账款"', '应付的期初在基础资料往来单位「期初应付」填'),
            (f'ISNUMBER(MATCH(A{r},{arr(FA_CATS + ["累计折旧", "累计摊销"])},0))', '在「固定资产」表填（原值、开账前已提折旧）'),
            (f'ISNUMBER(MATCH(A{r},{arr(LOAN_KINDS)},0))', '在「借款」表填开账时余额'),
            (f'A{r}="应付职工薪酬"', '在「员工名册」填期初未付工资'),
            (f'G{r}="利润分配|未分配利润"', '未分配利润自动倒算，不用填'),
            (f'H{r}="损益"', '损益类科目没有期初（开账前的利润都在未分配利润里）'),
            (f'AND(N(D{r})<>0,N(E{r})<>0)', '借方、贷方只填一边'),
            (f'N(D{r})+N(E{r})=0', '缺金额'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(D{r})=0,N(E{r})=0)'))
    tip_rules(ws, 'I', R0, QC1)
    dv_list(ws, '=L_科目', f'A{R0}:A{QC1}')
    total(ws, QC1 + 1, 'A', '合计'); total(ws, QC1 + 1, 'B'); total(ws, QC1 + 1, 'C')
    total(ws, QC1 + 1, 'D', f'=SUM(D{R0}:D{QC1})', MONEY); total(ws, QC1 + 1, 'E', f'=SUM(E{R0}:E{QC1})', MONEY)
    # -- 开账余额汇总 (right side)
    section(ws, 3, '开账余额汇总（借方为正）', 'K')
    jc, gd, jk, yg = q(JC), q(GD), q(JK), q(YG)
    G = lambda c: f'{gd}${GDc[c]}${R0}:${GDc[c]}${GD1}'
    lines = [
        ('资金账户期初（个人代付为负）', f'=SUM({jc}$D${ACC0}:$D${ACC1})'),
        ('往来单位期初应收', f'=SUM({jc}${PTYc["ar0"]}${PTY0}:${PTYc["ar0"]}${PTY1})'),
        ('往来单位期初应付（减）', f'=-SUM({jc}${PTYc["ap0"]}${PTY0}:${PTYc["ap0"]}${PTY1})'),
        ('固定资产等开账净值', f'=SUMPRODUCT({G("open")},{G("cost")}-{G("base")})'),
        ('借款开账余额（减）', f'=-SUM({jk}${JKc["open"]}${R0}:${JKc["open"]}${JK1})'),
        ('员工期初未付工资（减）', f'=-SUM({yg}${YGc["open_pub"]}${R0}:${YGc["open_pri"]}${YG1})'),
        ('本表借方－贷方（不含未分配利润）', f'=SUMIFS(D{R0}:D{QC1},G{R0}:G{QC1},"<>利润分配|未分配利润")-SUMIFS(E{R0}:E{QC1},G{R0}:G{QC1},"<>利润分配|未分配利润")'),
    ]
    for i, (lab, f) in enumerate(lines):
        plain(ws, 4 + i, 'K', lab); auto(ws, 4 + i, 'L', f, MONEY)
    last = 4 + len(lines)
    total(ws, last, 'K', '＝未分配利润（倒算，贷方）'); total(ws, last, 'L', f'=SUM(L4:L{last - 1})', MONEY)


# ===================================================================== 资金台帐
def _zj(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, f'{CO} 资金台帐（各银行／现金／微信／个人代付 混合录入；每行自动生成一张记账凭证）', 'AE')
    note(ws, '一行一笔，按日期往下记，收入、支出只填一边；每行自动算这个账户记完这笔后的余额，也自动生成记账凭证（凭证号不填就按月自动编 记-001…；几行要合成一张凭证就填一样的凭证号）。'
             '科目选总帐科目，明细科目按科目下拉选（只有一个明细的不用选）；收付客户、供应商的款往来单位一定要选；发工资：科目选 应付职工薪酬/工资（工资在「工资明细」登记，自动计提）。'
             '借款：科目选 短期借款／长期借款，借款编号要填（先在「借款」表登记）；买设备：科目选 其他应付款/设备款（设备在「固定资产」表登记）。'
             '自己账户之间转账：科目选「内部转账」，账户填转出方、支出填金额、对方账户填转入方，一行就够。灰色列自动。', 'AE', height=72)
    ws.freeze_panes = 'D4'
    widths(ws, {'A': 11, 'B': 8, 'C': 12, 'D': 12, 'E': 14, 'F': 14, 'G': 28, 'H': 12, 'I': 12, 'J': 12, 'K': 8, 'L': 14,
                'M': 9, 'N': 13, 'O': 30, 'P': 8, 'Q': 8, 'R': 8, 'S': 8, 'T': 6, 'U': 8, 'V': 10, 'W': 10, 'X': 12,
                'Y': 16, 'Z': 16, 'AA': 8, 'AB': 11, 'AC': 8, 'AD': 10, 'AE': 14})
    heads(ws, 3, 'A', ['日期', '凭证号\n(可不填)', '账户', '科目', '往来单位', '明细科目', '摘要', '收入', '支出', '对方账户\n(内部转账填)',
                       '经办人', '备注', '借款编号', '本账户余额', '问题提示', '属性', '年月', '账户类型', '对方账户类型', '公/私',
                       '凭证字号', '账户科目', '对方科目', '对方明细', '对方科目键', '账户科目键', '现金流量', '现金净流入', '计息额',
                       '月内序', '凭证键'], height=36)
    acc = '账户'
    for r in range(R0, ZJ1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDEFG':
            inp(ws, r, c)
        inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I', None, MONEY)
        for c in 'JKLM':
            inp(ws, r, c)
        tr = f'$P$4:$P{r},"内部转账"'
        bal = (f'INDEX(账户期初,MATCH($C{r},{acc},0))'
               f'+SUMIFS($H$4:$H{r},$C$4:$C{r},$C{r})-SUMIFS($I$4:$I{r},$C$4:$C{r},$C{r})'
               f'+SUMIFS($I$4:$I{r},$J$4:$J{r},$C{r},{tr})-SUMIFS($H$4:$H{r},$J$4:$J{r},$C{r},{tr})')
        auto(ws, r, 'N', f'=IF($C{r}="","",IFERROR({bal},""))', MONEY)
        key = f'$D{r}&"|"&$F{r}'
        auto(ws, r, 'P', f'=IF($D{r}="","",IFERROR(INDEX(科目属性,MATCH({key},科目键,0)),IFERROR(INDEX(科目属性,MATCH($D{r},总帐科目,0)),"?")))')
        auto(ws, r, 'Q', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'R', f'=IF($C{r}="","",IFERROR(INDEX(账户类型,MATCH($C{r},{acc},0))&"",""))')
        auto(ws, r, 'S', f'=IF($J{r}="","",IFERROR(INDEX(账户类型,MATCH($J{r},{acc},0))&"",""))')
        auto(ws, r, 'T', f'=IF($C{r}="","",IFERROR(INDEX(账户公私,MATCH($C{r},{acc},0))&"",""))')
        auto(ws, r, 'U', f'=IF($Q{r}="","",IF($B{r}<>"","记-"&$B{r},"记-"&TEXT(--MID($AD{r},8,9),"000")))')
        auto(ws, r, 'V', f'=IF($R{r}="","",INDEX(账户科目,MATCH($C{r},{acc},0)))')
        post = f'AND($V{r}<>"",N($H{r})-N($I{r})<>0)'
        auto(ws, r, 'W', f'=IF(NOT({post}),"",IF($P{r}="内部转账",IFERROR(INDEX(账户科目,MATCH($J{r},{acc},0))&"","待查"),'
                         f'IF(OR($D{r}="",$P{r}="?"),"待查",$D{r})))')
        one = f'IF(COUNTIF(总帐科目,$D{r})=1,INDEX(明细科目,MATCH($D{r},总帐科目,0))&"","")'
        auto(ws, r, 'X', f'=IF(OR($W{r}="",$W{r}="待查"),"",IF($P{r}="内部转账",$J{r},IF($F{r}<>"",$F{r},{one})))')
        auto(ws, r, 'Y', f'=IF($W{r}="","",$W{r}&"|"&$X{r})')
        auto(ws, r, 'Z', f'=IF($W{r}="","",$V{r}&"|"&$C{r})')
        auto(ws, r, 'AB', f'=IF($W{r}="",0,(($R{r}<>"个人代付")-AND($P{r}="内部转账",$S{r}<>"",$S{r}<>"个人代付"))*(N($H{r})-N($I{r})))', MONEY)
        auto(ws, r, 'AA', f'=IF(OR($W{r}="",$AB{r}=0),"",IF($P{r}="内部转账","其他经营",IFERROR(INDEX(科目现金流,MATCH($Y{r},科目键,0))&"","其他经营")))')
        auto(ws, r, 'AC', f'=IF(AND($M{r}<>"",OR($D{r}="短期借款",$D{r}="长期借款")),(N($H{r})-N($I{r}))*IFERROR(INDEX(借款月利率,MATCH($M{r},借款编号,0)),0),0)', '0.00')
        auto(ws, r, 'AD', f'=IF($Q{r}="","",$Q{r}&"-"&COUNTIF($Q$4:$Q{r},$Q{r}))')
        auto(ws, r, 'AE', f'=IF($Q{r}="","",$Q{r}&"|"&$U{r}&"#"&COUNTIFS($Q$4:$Q{r},$Q{r},$U$4:$U{r},$U{r}))')
        fkey = f'MATCH($D{r}&"|"&$F{r},科目键,0)'
        tip = codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前的余额填在期初）'),
            (f'$C{r}=""', '缺账户'),
            (f'$R{r}=""', '账户不在基础资料'),
            (f'$D{r}=""', '缺科目'),
            (f'$P{r}="?"', '科目不在基础资料'),
            (f'AND($F{r}<>"",ISNA({fkey}))', '明细科目不属于这个科目（或不在科目表）'),
            (f'IF($F{r}<>"",IFERROR(INDEX(科目自动,{fkey})="是",FALSE),COUNTIFS(总帐科目,$D{r},科目自动,"<>是")=0)',
             '这是自动记账的科目（销售、采购、工资表、折旧、成本结转生成），资金台帐不能选'),
            (f'AND(N($H{r})<>0,N($I{r})<>0)', '收入、支出只填一边'),
            (f'N($H{r})+N($I{r})=0', '缺金额'),
            (f'AND($P{r}="内部转账",$J{r}="")', '内部转账要填对方账户'),
            (f'AND($J{r}<>"",$J{r}=$C{r})', '对方账户不能是本账户'),
            (f'AND($J{r}<>"",$S{r}="")', '对方账户不在基础资料'),
            (f'AND($J{r}<>"",$P{r}<>"内部转账")', '填了对方账户的话，科目要选内部转账'),
            (f'AND(OR($D{r}="应收账款",$D{r}="应付账款"),$E{r}="")', '往来款要选往来单位'),
            (f'AND($E{r}<>"",ISNA(MATCH($E{r}&"",往来单位,0)),ISNA(MATCH($E{r}&"",员工,0)))', '往来单位不在基础资料（也不在员工名册）'),
            (f'AND(OR($D{r}="短期借款",$D{r}="长期借款"),$M{r}="")', '借款要填借款编号（先在「借款」表登记）'),
            (f'AND($M{r}<>"",OR($D{r}="短期借款",$D{r}="长期借款"),ISNA(MATCH($M{r},借款编号,0)))', '借款编号不在「借款」表'),
            (f'AND($M{r}<>"",OR($D{r}="短期借款",$D{r}="长期借款"),IFERROR(INDEX(借款类型,MATCH($M{r},借款编号,0)),$D{r})<>$D{r})',
             '科目跟「借款」表的类型（短期／长期）不一样'),
            (f'AND($D{r}="财务费用",$F{r}="借款利息",$M{r}<>"",IFERROR(INDEX(借款计提,MATCH($M{r},借款编号,0)),"")="是")',
             '这笔借款按月计提利息，付利息科目选 应付利息'),
            (f'AND($X{r}="",$W{r}<>"",$W{r}<>"待查",COUNTIF(总帐科目,$D{r})>1)', '注意：最好选明细科目'),
            (f'AND(N($N{r})<0,$R{r}<>"个人代付")', '注意：余额为负：期初没填或漏记收入'),
        ], empty_if=f'AND($A{r}="",$C{r}="",N($H{r})=0,N($I{r})=0)')
        auto(ws, r, 'O', tip)
    ws.auto_filter.ref = f'A3:AE{ZJ1}'
    dv_list(ws, '=L_账户', f'C{R0}:C{ZJ1}'); dv_list(ws, '=L_账户', f'J{R0}:J{ZJ1}')
    dv_list(ws, '=L_科目', f'D{R0}:D{ZJ1}')
    dv = dv_list(ws, '=L_往来', f'E{R0}:E{ZJ1}')
    dv.showErrorMessage = False       # employees can be typed too
    dv_list(ws, f'=OFFSET(明细首格,MATCH($D{R0},总帐科目,0)-1,0,MAX(1,COUNTIF(总帐科目,$D{R0})),1)', f'F{R0}:F{ZJ1}')
    dv_list(ws, '=L_借款', f'M{R0}:M{ZJ1}')
    tip_rules(ws, 'O', R0, ZJ1)


# ===================================================================== 销售对账
def _xs(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 销售对账（生产系统导出的产值表直接粘：A～Y 跟导出一样）', 'AO')
    note(ws, '每个月从生产系统导出产值表，从第一笔（第 2 行）开始复制，粘到这里 A 列最下面的空行（表头、合计行一起粘进来也没关系，不会算）。'
             '同一批数据不小心粘了两次，后面那批会提示「重复」、不算。Q～Y（已对账、对账日期、已开票、发票号、开票单位、开票日期、已收款、收款日期、财务备注）可以对账时填。'
             'Z～AC 手填：类型（空＝销售；退货、调整（让价、少收）金额填正数，自动从应收里减）、是否含税（空＝按往来单位设定）、税点（空＝按往来单位）、批次（可不填，填了就按批次分开）。'
             '客户名称要跟基础资料往来单位的简称一样。收款在资金台帐记（科目选应收账款、往来单位选客户）。灰色列自动。', 'AO', height=60)
    ws.freeze_panes = 'C4'
    w = [6, 14, 13, 12, 10, 22, 8, 9, 7, 10, 17, 14, 12, 7, 6, 6, 6, 10, 6, 10, 12, 10, 6, 10, 12,
         8, 8, 7, 9, 11, 8, 12, 6, 6, 10, 26, 6, 14, 5, 5, 5]
    for i, x in enumerate(w):
        ws.column_dimensions[get_column_letter(1 + i)].width = x
    for i, h in enumerate(XS_EXPORT):
        inp(ws, 3, 1 + i, h).alignment = A_HEAD
    heads(ws, 3, 'Z', ['类型\n(空＝销售)', '是否含税\n(开票)', '税点\n(空＝默认)', '批次\n(可不填)', '日期(用)', '年月', '金额(用)', '开票',
                       '税点', '应收税点', '问题提示', '类型(用)', '键', '块号', '首次块', '计入'], height=42)
    X = XSc
    for r in range(R0, XS1 + 1):
        for i in range(25):
            inp(ws, r, 1 + i)
        ws.cell(r, col(X['date_raw'])).number_format = DATETIME_S
        for k in ('qty',):
            ws.cell(r, col(X[k])).number_format = QTY
        ws.cell(r, col(X['amt_raw'])).number_format = MONEY
        inp(ws, r, 'Z'); inp(ws, r, 'AA'); inp(ws, r, 'AB', None, '0%'); inp(ws, r, 'AC')
        has = f'AND($B{r}<>"",$B{r}<>"客户")'
        auto(ws, r, X['date'], f'=IF(NOT({has}),"",IF(ISNUMBER($K{r}),INT($K{r}),IFERROR(INT(--LEFT($K{r}&"",10)),"")))', DATE)
        auto(ws, r, X['ym'], f'=IF(ISNUMBER($AD{r}),YEAR($AD{r})*100+MONTH($AD{r}),"")', INT)
        auto(ws, r, X['knd'], f'=IF(NOT({has}),"",IF(OR($Z{r}="退货",ISNUMBER(FIND("退",$P{r}&""))),"退货",IF($Z{r}="调整","调整","销售")))')
        raw = f'IF(ISNUMBER($J{r}),$J{r},IF($J{r}&""="",N($H{r})*N($I{r}),IFERROR(--$J{r},0)))'
        auto(ws, r, X['amt'], f'=IF(OR(NOT({has}),$AO{r}<>1),0,IF($AK{r}="销售",{raw},-ABS({raw})))', MONEY)
        auto(ws, r, X['inv'], f'=IF(NOT({has}),"",IF($AA{r}<>"",IF(OR($AA{r}="是",$AA{r}="含税",$AA{r}="开票"),"是","否"),'
                              f'IF(IFERROR(INDEX(单位开票,MATCH($B{r}&"",往来单位,0)),"")="是","是","否")))')
        auto(ws, r, X['rate'], f'=IF($AG{r}<>"是",0,IF($AB{r}<>"",N($AB{r}),N(IFERROR(INDEX(单位税点,MATCH($B{r}&"",往来单位,0)),0))))', '0%')
        auto(ws, r, X['taxpt'], f'=IF($AG{r}="是",ROUND($AF{r}*N($AH{r}),2),0)', MONEY)
        auto(ws, r, X['key'], f'=IF(NOT({has}),"",$B{r}&"|"&$C{r}&"|"&$D{r}&"|"&$F{r}&"|"&$G{r}&"|"&$H{r}&"|"&$J{r}&"|"&$K{r})')
        if r == R0:
            auto(ws, r, X['blk'], '=1', INT)
        else:
            p = r - 1
            tot = '+'.join(f'COUNTIF($A{p}:$K{p},"{t}")' for t in ('合计', '合计:', '合计：'))
            auto(ws, r, X['blk'], f'=$AM{p}+IF(OR($AC{r}&""<>$AC{p}&"",$B{p}="客户",{tot}>0),1,0)', INT)
        auto(ws, r, X['first'], f'=IF($AL{r}="","",INDEX($AM${R0}:$AM{r},MATCH($AL{r},$AL${R0}:$AL{r},0)))', INT)
        auto(ws, r, X['cnt'], f'=IF($AL{r}="",0,IF($AN{r}=$AM{r},1,0))', INT)
        pos = f'MATCH($B{r}&"",往来单位,0)'
        auto(ws, r, X['tip'], codechain([
            (f'$AO{r}=0', '重复：前面已经粘过这一笔（这行不算）'),
            (f'$AD{r}=""', '缺日期（K 列）'),
            (f'$AF{r}=0', '缺金额'),
            (f'ISNA({pos})', '客户不在基础资料（往来单位加上，简称跟系统一样）'),
            (f'AND(INDEX(单位类型,{pos})<>"客户",INDEX(单位类型,{pos})<>"客户+供应商")', '这个单位类型不是客户'),
            (f'$AD{r}<开账日期', '日期在开账日期以前'),
            (f'AND(N($H{r})*N($I{r})-ABS({raw})>1,$L{r}&$Y{r}="")', '注意：金额小于数量×单价（备注写原因就不提示）'),
        ], empty_if=f'NOT({has})'))
    ws.auto_filter.ref = f'A3:AO{XS1}'
    dv_list(ws, '销售,退货,调整', f'Z{R0}:Z{XS1}')
    dv_list(ws, '是,否', f'AA{R0}:AA{XS1}')
    tip_rules(ws, X['tip'], R0, XS1)


# ===================================================================== 采购入账
def _cg(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 采购入账（应付：供应商对账单／送货；每月自动记应付）', 'S')
    note(ws, '供应商的货、外发加工、配件等每笔（或每月对账单）记一行：日期、供应商、金额（或数量×单价）。退货、少付、让价在类型选「退货」或「调整」，金额填正数，自动从应付里减掉。'
             '每月自动生成转账凭证：借 生产成本等（按供应商的供应类别，基础资料可以改记到哪个科目）、贷 应付账款。「要开票」不填就按往来单位的设定；'
             '付款在资金台帐记（科目选应付账款、往来单位选供应商）。', 'S', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 16, 'C': 7, 'D': 14, 'E': 26, 'F': 10, 'G': 9, 'H': 12, 'I': 7, 'J': 18,
                'K': 12, 'L': 9, 'M': 8, 'N': 7, 'O': 28, 'P': 6, 'Q': 7, 'R': 10, 'S': 18})
    heads(ws, 3, 'A', ['日期', '供应商', '类型\n(空＝采购)', '对账单号', '品名／摘要', '数量', '单价', '金额', '要开票', '备注',
                       '金额(用)', '供应类别', '年月', '要开票(用)', '问题提示', '记账行', '类型(用)', '记账总帐', '记账科目键'])
    for r in range(R0, CG1 + 1):
        inp(ws, r, 'A', None, DATE)
        for c in 'BCDE':
            inp(ws, r, c)
        inp(ws, r, 'F', None, QTY); inp(ws, r, 'G', None, 'General'); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I'); inp(ws, r, 'J')
        has = f'OR($A{r}<>"",$B{r}<>"",N($H{r})<>0)'
        raw = f'IF(ISNUMBER($H{r}),$H{r},IF($H{r}&""="",N($F{r})*N($G{r}),IFERROR(--$H{r},0)))'
        auto(ws, r, 'K', f'=IF(NOT({has}),0,IF(OR($C{r}="退货",$C{r}="调整"),-ABS({raw}),{raw}))', MONEY)
        auto(ws, r, 'L', f'=IF($B{r}="","",IFERROR(INDEX(供应类别,MATCH($B{r}&"",往来单位,0))&"",""))')
        auto(ws, r, 'M', f'=IF(ISNUMBER($A{r}),YEAR($A{r})*100+MONTH($A{r}),"")', INT)
        auto(ws, r, 'N', f'=IF(NOT({has}),"",IF($I{r}<>"",IF($I{r}="是","是","否"),IF(IFERROR(INDEX(单位开票,MATCH($B{r}&"",往来单位,0)),"")="是","是","否")))')
        fb = 'IFERROR(MATCH("其他",采购类别表,0),1)'
        auto(ws, r, 'P', f'=IF(NOT({has}),"",IF($L{r}="",{fb},IFERROR(MATCH($L{r},采购类别表,0),{fb})))', INT)
        auto(ws, r, 'Q', f'=IF(NOT({has}),"",IF($C{r}="退货","退货",IF($C{r}="调整","调整","采购")))')
        mg = f'INDEX(采购记账总帐,$P{r})&""'
        auto(ws, r, 'R', f'=IF($P{r}="","",IF({mg}="","{WIP}",{mg}))')
        auto(ws, r, 'S', f'=IF($P{r}="","",IF({mg}="","{WIP}|其他生产成本",{mg}&"|"&INDEX(采购记账明细,$P{r})))')
        pos = f'MATCH($B{r}&"",往来单位,0)'
        auto(ws, r, 'O', codechain([
            (f'NOT(ISNUMBER($A{r}))', '日期没填或不是日期'),
            (f'$B{r}=""', '缺供应商'),
            (f'ISNA({pos})', '供应商不在基础资料'),
            (f'AND(INDEX(单位类型,{pos})<>"供应商",INDEX(单位类型,{pos})<>"客户+供应商")', '这个单位类型不是供应商'),
            (f'$K{r}=0', '缺金额'),
            (f'$A{r}<开账日期', '日期在开账日期以前（开账前欠的填期初应付）'),
            (f'AND(N($F{r})<>0,N($G{r})<>0,ISNUMBER($H{r}),ABS(N($F{r})*N($G{r})-N($H{r}))>1,$J{r}="")', '注意：数量×单价≠金额（备注写原因就不提示）'),
        ], empty_if=f'NOT({has})'))
    ws.auto_filter.ref = f'A3:S{CG1}'
    dv_list(ws, '=L_往来', f'B{R0}:B{CG1}')
    dv_list(ws, '采购,退货,调整', f'C{R0}:C{CG1}')
    dv_list(ws, '是,否', f'I{R0}:I{CG1}')
    tip_rules(ws, 'O', R0, CG1)


# ===================================================================== 成本明细
def _cb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{CO} 成本明细（每月结转到主营业务成本的数）', 'H')
    note(ws, '每个月把生产系统导出或整理好的成本按类别记进来：月份（填那个月任意一天，例如 2026-01-01）、成本类别（科目表里生产成本的明细）、金额。'
             '有录的月份，按这里结转成本（借 主营业务成本、贷 生产成本）；没录的月份，自动按本月采购＋资金台帐直接付的生产成本结转（采购即成本）。'
             '工资、水电、房租、折旧在制造费用，这里不要再记。库存在基础资料「库存盘点」填，账面跟盘点的差额自动调整。', 'H', height=48)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 11, 'B': 14, 'C': 24, 'D': 13, 'E': 14, 'F': 20, 'G': 8, 'H': 28})
    heads(ws, 3, 'A', ['月份', '成本类别', '明细／供应商', '金额', '来源', '备注', '年月', '问题提示'])
    for r in range(R0, CB1 + 1):
        inp(ws, r, 'A', None, 'yyyy-mm'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, MONEY); inp(ws, r, 'E'); inp(ws, r, 'F')
        has = f'OR($A{r}<>"",$B{r}<>"",N($D{r})<>0)'
        d = f'IF(ISNUMBER($A{r}),$A{r},--$A{r})'
        auto(ws, r, 'G', f'=IF(OR(NOT({has}),$A{r}&""=""),"",IFERROR(YEAR({d})*100+MONTH({d}),""))', INT)
        auto(ws, r, 'H', codechain([
            (f'OR($G{r}="",N($G{r})<200001,N($G{r})>210012)', '月份没填或不是日期'),
            (f'$B{r}=""', '缺成本类别'),
            (f'ISNA(MATCH($B{r},成本类别表,0))', '类别不是科目表里生产成本的明细'),
            (f'N($D{r})=0', '缺金额'),
        ], empty_if=f'NOT({has})'))
    ws.auto_filter.ref = f'A3:H{CB1}'
    dv_list(ws, '=L_成本类别', f'B{R0}:B{CB1}')
    tip_rules(ws, 'H', R0, CB1)


# ===================================================================== 员工名册
def _yg(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 员工名册（工资明细按这里核对漏登的员工）＋每月核对数', 'T')
    note(ws, '左边：每个员工一行（姓名要跟工资明细一样）。入职、离职日期填了，薪资汇总表就能查出哪个月该有工资却没登；工资计入选「管理」的，工资记管理费用，空＝制造费用。'
             '期初公帐未付、期初私卡未付＝开账那天还欠他的工资（原来汇总表「25年未付」那列）。'
             '右边：每个月个税系统申报的工资总额、个税合计等，薪资汇总表拿来跟工资明细核对（原来工资表下面手写的核对数）。', 'T', height=48)
    ws.freeze_panes = 'B4'
    widths(ws, {'A': 10, 'B': 6, 'C': 12, 'D': 8, 'E': 11, 'F': 11, 'G': 13, 'H': 13, 'I': 20, 'J': 6, 'K': 24, 'L': 2,
                'M': 10, 'N': 14, 'O': 12, 'P': 12, 'Q': 14, 'R': 18, 'S': 8, 'T': 22})
    heads(ws, 3, 'A', ['姓名', '编号', '部门', '工资计入\n(空＝制造)', '入职日期', '离职日期', '期初公帐未付', '期初私卡未付', '备注',
                       '状态', '问题提示'], height=36)
    for r in range(R0, YG1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E', None, DATE); inp(ws, r, 'F', None, DATE)
        inp(ws, r, 'G', None, MONEY); inp(ws, r, 'H', None, MONEY); inp(ws, r, 'I')
        auto(ws, r, 'J', f'=IF(A{r}="","",IF(ISNUMBER(F{r}),"离职","在职"))')
        auto(ws, r, 'K', codechain([
            (f'A{r}=""', '缺姓名'),
            (f'COUNTIF($A${R0}:$A${YG1},A{r})>1', '姓名重复了（同名的加个区别，例如 张三2）'),
            (wild(f'A{r}'), WILD_MSG),
            (f'AND(D{r}<>"",D{r}<>"制造",D{r}<>"管理")', '工资计入选 制造 或 管理'),
            (f'AND(ISNUMBER(E{r}),ISNUMBER(F{r}),F{r}<E{r})', '离职日期早于入职日期'),
        ], empty_if=f'AND(A{r}="",N(G{r})=0,N(H{r})=0)'))
    dv_list(ws, '制造,管理', f'D{R0}:D{YG1}')
    tip_rules(ws, 'K', R0, YG1)
    total(ws, YG1 + 1, 'A', '合计')
    for c in 'BCDEF':
        total(ws, YG1 + 1, c)
    total(ws, YG1 + 1, 'G', f'=SUM(G{R0}:G{YG1})', MONEY); total(ws, YG1 + 1, 'H', f'=SUM(H{R0}:H{YG1})', MONEY)
    # -- 每月核对数
    heads(ws, 3, 'M', ['工资月份', '申报工资总额\n（个税系统）', '个税合计\n（个税系统）', '社保合计\n（参考）', '工资表合计\n（手工／参考）', '备注', '年月', '问题提示'], height=36)
    for r in range(R0, YC1 + 1):
        inp(ws, r, 'M', None, 'yyyy-mm'); inp(ws, r, 'N', None, MONEY); inp(ws, r, 'O', None, MONEY); inp(ws, r, 'P', None, MONEY)
        inp(ws, r, 'Q', None, MONEY); inp(ws, r, 'R')
        v = f'IF(ISNUMBER(M{r}),M{r},IFERROR(--M{r},0))'
        auto(ws, r, 'S', f'=IF(M{r}="","",IF(AND({v}>=190001,{v}<=210012),{v},IFERROR(YEAR({v})*100+MONTH({v}),"")))', INT)
        auto(ws, r, 'T', codechain([
            (f'S{r}=""', '月份没填对（填 2026-07 或 202607）'),
            (f'COUNTIF($S${R0}:$S${YC1},S{r})>1', '这个月份登了两行'),
        ], empty_if=f'AND(M{r}="",N(N{r})=0,N(O{r})=0,N(Q{r})=0)'))
    tip_rules(ws, 'T', R0, YC1)


# ===================================================================== 工资明细
GZ_HEAD = [('A', '月份'), ('B', '编号'), ('C', '部门'), ('D', '姓名'), ('E', '基本工资'), ('F', '应出勤天数'), ('G', '白班/天'),
           ('H', '夜班/天'), ('I', '带薪假'), ('J', '请假/天'), ('K', '加班时间\n*20/h'), ('L', '计价工资'), ('M', '计时工资'),
           ('N', '质量\n考核工资'), ('O', '餐费补贴'), ('P', '加班工资'), ('Q', '房补'), ('R', '请假'), ('S', '小计'),
           ('T', '补缴'), ('U', '社保'), ('V', '个税'), ('W', '小计'), ('X', '实发工资'), ('Y', '备注'),
           ('Z', '申报工资\n＝公帐'), ('AA', '私卡\n(泰隆8796)'), ('AB', '公帐\n发薪日期'), ('AC', '公帐\n实发金额'),
           ('AD', '私卡\n发薪日期'), ('AE', '私卡\n实发金额'), ('AF', '发放备注'),
           ('AG', '年月'), ('AH', '计入'), ('AI', '公帐发放年月'), ('AJ', '私卡发放年月'), ('AK', '试算：应发小计'),
           ('AL', '试算：实发'), ('AM', '试算：计时工资'), ('AN', '本行公帐未付'), ('AO', '本行私卡未付'), ('AP', '问题提示'),
           ('AQ', '人月键'), ('AR', '有工资')]
GZ_GROUPS = [('A', 'A', ''), ('B', 'D', '人员'), ('E', 'K', '基本信息（出勤）'), ('L', 'S', '应发工资'), ('T', 'W', '应扣款项'),
             ('X', 'X', '实发'), ('Y', 'Y', ''), ('Z', 'AA', '申报工资／私卡（原表右边）'), ('AB', 'AF', '发放（发薪日期、实际发放金额）'),
             ('AG', 'AR', '自动核对（灰色）')]


def _gz(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 工资明细（每月工资表：B～Y 跟原来的工资表一样，一个人一个月一行）', 'AR')
    note(ws, 'A 列填工资月份（202607 或 2026-07），B～Y 跟原来工资表有框线的部分一样：可以把每月工资表第 6 行起的 B～Y 直接复制粘过来（小计、实发的公式会跟着过来）。'
             'Z 申报工资＝公帐发的部分，AA 私卡（泰隆银行尾号 8796）＝实发－申报，自动算。AB～AF 记发放：公帐、私卡的发薪日期和实际发放金额、备注（例如「26.9.19泰发4300」）；'
             '分几次发的，另加一行（同一个月份、姓名，只填发放那几格）。每月自动计提工资（借 制造费用／管理费用、贷 应付职工薪酬，按实发）；'
             '灰色列自动核对：小计、实发对不对，计时工资跟「基本工资÷应出勤×（白班＋夜班＋带薪假＋请假）」试算，固定工资（部门有「固」）有没有加班费。', 'AR', height=72)
    ws.freeze_panes = 'E5'
    w = {'A': 8, 'B': 4, 'C': 10, 'D': 8, 'E': 8, 'F': 6, 'G': 6, 'H': 6, 'I': 6, 'J': 6, 'K': 7, 'L': 10, 'M': 10, 'N': 8,
         'O': 8, 'P': 8, 'Q': 7, 'R': 7, 'S': 11, 'T': 8, 'U': 8, 'V': 8, 'W': 9, 'X': 11, 'Y': 10, 'Z': 11, 'AA': 11,
         'AB': 11, 'AC': 11, 'AD': 11, 'AE': 11, 'AF': 20, 'AG': 7, 'AH': 5, 'AI': 7, 'AJ': 7, 'AK': 11, 'AL': 11,
         'AM': 10, 'AN': 10, 'AO': 10, 'AP': 30, 'AQ': 6, 'AR': 4}
    widths(ws, w)
    for a, b, t in GZ_GROUPS:
        if a != b:
            ws.merge_cells(f'{a}3:{b}3')
        head(ws, 3, a, t, helper=(a == 'AG'))
        for c in range(col(a) + 1, col(b) + 1):
            head(ws, 3, c, None, helper=(a == 'AG'))
    for c, t in GZ_HEAD:
        head(ws, 4, c, t, helper=(col(c) >= col('AG') and c != 'AP'))
    ws.row_dimensions[4].height = 42
    G = GZc
    for r in range(G0, GZ1 + 1):
        inp(ws, r, 'A', None, 'General')
        for c in 'BCD':
            inp(ws, r, c)
        for c in 'EFGHIJK':
            inp(ws, r, c, None, '0.##;-0.##;""')
        for c in 'LMNOPQRTUV':
            inp(ws, r, c, None, MONEY)
        auto(ws, r, 'S', f'=SUM(L{r}:R{r})', MONEY)
        auto(ws, r, 'W', f'=SUM(T{r}:V{r})', MONEY)
        auto(ws, r, 'X', f'=S{r}-W{r}', MONEY)
        inp(ws, r, 'Y'); inp(ws, r, 'Z', None, MONEY)
        auto(ws, r, 'AA', f'=IF(AND(D{r}="",N(X{r})=0),"",N(X{r})-N(Z{r}))', MONEY)
        inp(ws, r, 'AB', None, DATE); inp(ws, r, 'AC', None, MONEY); inp(ws, r, 'AD', None, DATE); inp(ws, r, 'AE', None, MONEY)
        inp(ws, r, 'AF')
        v = f'IF(ISNUMBER(A{r}),A{r},IFERROR(--(A{r}&""),0))'
        auto(ws, r, 'AG', f'=IF(A{r}&""="","",IF(AND({v}>=190001,{v}<=210012),{v},IF({v}>0,YEAR({v})*100+MONTH({v}),"")))', INT)
        auto(ws, r, 'AH', f'=IF(D{r}="","",IF(IFERROR(INDEX(员工计入,MATCH(D{r},员工,0)),"")="管理","管理","制造"))')
        auto(ws, r, 'AI', f'=IF(ISNUMBER(AB{r}),YEAR(AB{r})*100+MONTH(AB{r}),"")', INT)
        auto(ws, r, 'AJ', f'=IF(ISNUMBER(AD{r}),YEAR(AD{r})*100+MONTH(AD{r}),"")', INT)
        auto(ws, r, 'AK', f'=SUM(L{r}:R{r})', MONEY)
        auto(ws, r, 'AL', f'=SUM(L{r}:R{r})-SUM(T{r}:V{r})', MONEY)
        auto(ws, r, 'AM', f'=IF(OR(N(E{r})=0,N(F{r})=0),"",ROUND(E{r}/F{r}*(N(G{r})+N(H{r})+N(I{r})+N(J{r})),2))', MONEY)
        auto(ws, r, 'AN', f'=N(Z{r})-N(AC{r})', MONEY)
        auto(ws, r, 'AO', f'=N(AA{r})-N(AE{r})', MONEY)
        auto(ws, r, 'AQ', f'=IF(OR(D{r}="",AG{r}=""),"",D{r}&"|"&AG{r})')
        auto(ws, r, 'AR', f'=IF(OR(N(E{r})<>0,N(L{r})<>0,N(M{r})<>0,N(S{r})<>0,N(X{r})<>0),1,0)', INT)
        fixed = f'ISNUMBER(FIND("{FIXED_MARK}",C{r}&""))'
        auto(ws, r, 'AP', codechain([
            (f'D{r}=""', '缺姓名'),
            (f'AG{r}=""', '缺月份（A 列填 202607 或 2026-07）'),
            (f'ISNA(MATCH(D{r},员工,0))', '员工名册里没有这个人（先加到员工名册）'),
            (f'AND(AR{r}=1,AG{r}<YEAR(开账日期)*100+MONTH(开账日期))', '工资月份在开账以前（开账前欠的工资填员工名册「期初未付」）'),
            (f'AND(AR{r}=1,COUNTIFS($AQ${G0}:$AQ${GZ1},AQ{r},$AR${G0}:$AR${GZ1},1)>1)', '同一个人同一个月登了两行工资（另发的一笔只填发放那几格）'),
            (f'ABS(N(S{r})-AK{r})>0.01', '应发小计≠计价＋计时＋质量＋餐补＋加班＋房补＋请假'),
            (f'ABS(N(W{r})-SUM(T{r}:V{r}))>0.01', '扣款小计≠补缴＋社保＋个税'),
            (f'ABS(N(X{r})-(N(S{r})-N(W{r})))>0.01', '实发≠应发小计－扣款小计'),
            (f'N(Z{r})>N(X{r})+0.01', '申报工资大于实发'),
            (f'AND(N(AC{r})<>0,NOT(ISNUMBER(AB{r})))', '公帐有实发金额，缺发薪日期'),
            (f'AND(N(AE{r})<>0,NOT(ISNUMBER(AD{r})))', '私卡有实发金额，缺发薪日期'),
            (f'AND(ISNUMBER(AB{r}),N(AC{r})=0)', '公帐有发薪日期，缺实发金额'),
            (f'AND(ISNUMBER(AD{r}),N(AE{r})=0)', '私卡有发薪日期，缺实发金额'),
            (f'AND({fixed},N(P{r})>0)', '注意：月固定工资人员没有加班费（原表备注）'),
            (f'AND(NOT({fixed}),N(M{r})<>0,AM{r}<>"",ABS(N(M{r})-N(AM{r}))>1)', '注意：计时工资跟试算的不一样（看 AM 列）'),
            (f'AND(AR{r}=0,N(AC{r})+N(AE{r})<>0)', '（只登记发放）'),
        ], empty_if=f'AND(D{r}="",A{r}&""="",N(X{r})=0,N(AC{r})=0,N(AE{r})=0)'))
    ws.auto_filter.ref = f'A4:AR{GZ1}'
    dv = dv_list(ws, '=L_员工', f'D{G0}:D{GZ1}')
    dv.showErrorMessage = False
    tip_rules(ws, 'AP', G0, GZ1)


# ===================================================================== 固定资产
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 固定资产（固定资产、无形资产、长期待摊费用：每月自动折旧摊销）', 'X')
    note(ws, '每项资产一行：类别、费用归属（制造＝生产用，折旧记制造费用；管理＝记管理费用）、取得日期、原值、折旧／摊销月数（例如机器 120、电脑 36、装修 60）、残值率（固定资产一般 5% 填 0.05，无形资产和装修填 0）。'
             '开账前就有的资产，「开账前已提折旧」填到开账那天为止已经提的。固定资产从取得的下个月开始提，无形资产、长期待摊费用当月开始摊；提满为止。卖掉、报废填处置日期，自动转销（卖的钱在资金台帐记 营业外收入/其它收入）。'
             '取得以后自动入账：借 固定资产、贷 其他应付款/设备款；付设备款在资金台帐科目选 其他应付款/设备款。', 'X', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 8, 'B': 20, 'C': 12, 'D': 8, 'E': 11, 'F': 13, 'G': 8, 'H': 7, 'I': 13, 'J': 11, 'K': 18,
                'L': 10, 'M': 11, 'N': 7, 'O': 7, 'P': 11, 'Q': 6, 'R': 7, 'S': 9, 'T': 7, 'U': 7, 'V': 11, 'W': 5, 'X': 30})
    heads(ws, 3, 'A', ['编号', '名称', '类别', '费用归属\n(制造/管理)', '取得日期', '原值', '折旧/摊销\n月数', '残值率', '开账前\n已提折旧',
                       '处置日期', '备注', '残值', '月折旧额', '取得月序', '起提月序', '开账时已提', '要提月数', '末月序', '末月差额',
                       '止提月序', '处置月序', '处置时累计', '开账前有', '问题提示'], height=36)
    for r in range(R0, GD1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D'); inp(ws, r, 'E', None, DATE); inp(ws, r, 'F', None, MONEY)
        inp(ws, r, 'G', None, INT); inp(ws, r, 'H', None, '0%'); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J', None, DATE); inp(ws, r, 'K')
        auto(ws, r, 'L', f'=IF(N(F{r})=0,0,ROUND(N(F{r})*N(H{r}),2))', MONEY)
        auto(ws, r, 'M', f'=IF(OR(N(F{r})=0,N(G{r})<=0),0,ROUND((N(F{r})-L{r})/G{r},2))', MONEY)
        auto(ws, r, 'N', f'=IF(ISNUMBER(E{r}),YEAR(E{r})*12+MONTH(E{r})-1,0)', INT)
        auto(ws, r, 'O', f'=IF(N{r}=0,0,MAX(N{r}+IF(OR(C{r}="无形资产",C{r}="长期待摊费用"),0,1),开账序))', INT)
        auto(ws, r, 'P', f'=IF(AND(N{r}>0,N{r}<开账序),MIN(N(I{r}),N(F{r})-L{r}),0)', MONEY)
        auto(ws, r, 'Q', f'=IF(M{r}<=0,0,MAX(0,ROUNDUP(ROUND((N(F{r})-L{r}-P{r})/M{r},6)-0.01,0)))', INT)
        auto(ws, r, 'R', f'=IF(Q{r}=0,0,O{r}+Q{r}-1)', INT)
        auto(ws, r, 'S', f'=IF(Q{r}=0,0,ROUND(N(F{r})-L{r}-P{r}-M{r}*Q{r},2))', MONEY)
        auto(ws, r, 'U', f'=IF(ISNUMBER(J{r}),YEAR(J{r})*12+MONTH(J{r})-1,99999)', INT)
        auto(ws, r, 'T', f'=IF(Q{r}=0,0,MIN(R{r},U{r}))', INT)
        auto(ws, r, 'V', f'=IF(U{r}=99999,0,P{r}+M{r}*MAX(0,T{r}-O{r}+1)*(Q{r}>0)+IF(AND(Q{r}>0,R{r}<=U{r}),S{r},0))', MONEY)
        auto(ws, r, 'W', f'=IF(AND(N{r}>0,N{r}<开账序,U{r}>=开账序),1,0)', INT)
        auto(ws, r, 'X', codechain([
            (f'B{r}=""', '缺名称'),
            (f'ISNA(MATCH(C{r},{arr(FA_CATS)},0))', '类别选 固定资产／无形资产／长期待摊费用'),
            (f'AND(D{r}<>"",D{r}<>"制造",D{r}<>"管理")', '费用归属选 制造 或 管理'),
            (f'NOT(ISNUMBER(E{r}))', '缺取得日期'),
            (f'N(F{r})<=0', '缺原值'),
            (f'N(G{r})<=0', '缺折旧月数（例如机器 120、电脑 36）'),
            (f'OR(N(H{r})<0,N(H{r})>=1)', '残值率填 0～1 之间（5% 填 0.05）'),
            (f'AND(ISNUMBER(J{r}),J{r}<E{r})', '处置日期早于取得日期'),
            (f'AND(A{r}<>"",COUNTIF($A${R0}:$A${GD1},A{r})>1)', '编号重复了'),
            (f'N(I{r})>N(F{r})-L{r}+0.005', '开账前已提折旧大于原值－残值'),
            (f'U{r}<开账序', '（开账前已处置，不计）'),
            (f'AND(N{r}<开账序,N{r}+IF(OR(C{r}="无形资产",C{r}="长期待摊费用"),0,1)<开账序,N(I{r})=0)',
             '注意：开账前买的，开账前已提折旧没填（会从开账月重新提）'),
        ], empty_if=f'AND(B{r}="",N(F{r})=0)'))
    tip_rules(ws, 'X', R0, GD1)
    dv_list(ws, ','.join(FA_CATS), f'C{R0}:C{GD1}')
    dv_list(ws, ','.join(FA_GRPS), f'D{R0}:D{GD1}')
    total(ws, GD1 + 1, 'A', '合计')
    for c in 'BCDE':
        total(ws, GD1 + 1, c)
    total(ws, GD1 + 1, 'F', f'=SUM(F{R0}:F{GD1})', MONEY); total(ws, GD1 + 1, 'I', f'=SUM(I{R0}:I{GD1})', MONEY)


# ===================================================================== 借款
def _jk(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, f'{CO} 借款（长、短期借款台帐：借入、还本、利息）', 'R')
    note(ws, '每笔借款一行，借款编号自己编（例如 J01）。借入、还本金在资金台帐记：科目选 短期借款／长期借款，借款编号填这里的编号，自动汇总到这张表。'
             '开账前借的，「开账时余额」填开账那天还欠的本金。「按月计提利息」选是：每月按月末余额×年利率÷12 自动计提（借 财务费用/借款利息、贷 应付利息），付利息时科目选 应付利息；'
             '选否或不填：付利息时直接记 财务费用/借款利息。长期借款一年内到期的，资产负债表自动放在「一年内到期的非流动负债」。', 'R', height=60)
    ws.freeze_panes = 'C4'
    widths(ws, {'A': 8, 'B': 16, 'C': 10, 'D': 11, 'E': 11, 'F': 13, 'G': 8, 'H': 8, 'I': 13, 'J': 20,
                'K': 13, 'L': 13, 'M': 13, 'N': 12, 'O': 8, 'P': 30, 'Q': 8, 'R': 9})
    heads(ws, 3, 'A', ['借款编号', '贷款方', '类型', '借入日期', '到期日期', '合同本金', '年利率', '按月\n计提利息', '开账时余额', '备注',
                       '借入\n(资金台帐)', '已还本金', '当前余额', '已付利息', '状态', '问题提示', '月利率', '开账余额月息'], height=36)
    zj = q(ZJ)
    Z = lambda c: f'{zj}${ZJc[c]}${R0}:${ZJc[c]}${ZJ1}'
    for r in range(R0, JK1 + 1):
        inp(ws, r, 'A'); inp(ws, r, 'B'); inp(ws, r, 'C'); inp(ws, r, 'D', None, DATE); inp(ws, r, 'E', None, DATE)
        inp(ws, r, 'F', None, MONEY); inp(ws, r, 'G', None, '0.00%'); inp(ws, r, 'H'); inp(ws, r, 'I', None, MONEY); inp(ws, r, 'J')
        g = f'A{r}=""'
        auto(ws, r, 'K', f'=IF({g},0,SUMIFS({Z("inc")},{Z("ref")},A{r},{Z("gl")},C{r}))', MONEY)
        auto(ws, r, 'L', f'=IF({g},0,SUMIFS({Z("out")},{Z("ref")},A{r},{Z("gl")},C{r}))', MONEY)
        auto(ws, r, 'M', f'=IF({g},0,N(I{r})+K{r}-L{r})', MONEY)
        auto(ws, r, 'N', f'=IF({g},0,SUMIFS({Z("out")},{Z("ref")},A{r},{Z("gl")},"财务费用")+SUMIFS({Z("out")},{Z("ref")},A{r},{Z("gl")},"应付利息")'
                         f'-SUMIFS({Z("inc")},{Z("ref")},A{r},{Z("gl")},"财务费用")-SUMIFS({Z("inc")},{Z("ref")},A{r},{Z("gl")},"应付利息"))', MONEY)
        auto(ws, r, 'O', f'=IF({g},"",IF(ABS(M{r})<0.005,IF(K{r}+N(I{r})>0,"已还清","未借入"),"未还清"))')
        auto(ws, r, 'Q', f'=IF(AND(A{r}<>"",H{r}="是"),N(G{r})/12,0)', '0.0000%')
        auto(ws, r, 'R', f'=N(I{r})*Q{r}', '0.00')
        auto(ws, r, 'P', codechain([
            (f'A{r}=""', '缺借款编号'),
            (f'COUNTIF($A${R0}:$A${JK1},A{r})>1', '借款编号重复了'),
            (f'ISNA(MATCH(C{r},{arr(LOAN_KINDS)},0))', '类型选 短期借款 或 长期借款'),
            (f'NOT(ISNUMBER(D{r}))', '缺借入日期'),
            (f'AND(H{r}="是",N(G{r})=0)', '按月计提利息要填年利率'),
            (f'AND(N(I{r})<>0,D{r}>=开账日期)', '开账以后借的，开账时余额不用填（借入记资金台帐）'),
            (f'M{r}<-0.005', '还的本金比借的多'),
            (f'AND(D{r}<开账日期,N(I{r})=0,K{r}=0)', '注意：开账前借的，开账时余额要填'),
            (f'AND(H{r}<>"是",H{r}<>"否",H{r}<>"")', '按月计提利息选 是 或 否'),
        ], empty_if=f'AND(A{r}="",B{r}="",N(F{r})=0,N(I{r})=0)'))
    tip_rules(ws, 'P', R0, JK1)
    dv_list(ws, ','.join(LOAN_KINDS), f'C{R0}:C{JK1}')
    dv_list(ws, '是,否', f'H{R0}:H{JK1}')
    total(ws, JK1 + 1, 'A', '合计')
    for c in 'BCDEGHJ':
        total(ws, JK1 + 1, c)
    for c in 'FIKLMN':
        total(ws, JK1 + 1, c, f'=SUM({c}{R0}:{c}{JK1})', MONEY)


# ===================================================================== 发票粘贴区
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
        auto(ws, r, 'AK', codechain([
            (f'AC{r}=""', f'缺{other}名称（表头要粘上）'),
            (f'AI{r}=""', '对方没对上：去基础资料往来单位「开票全称」填上这个名字'),
            (f'AB{r}=""', '缺开票日期'),
        ], empty_if=f'NOT({has})'))
    ws.auto_filter.ref = f'A3:AK{FP1}'
    tip_rules(ws, 'AK', R0, FP1)
