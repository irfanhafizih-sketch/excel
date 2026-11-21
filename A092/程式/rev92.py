"""rev92.py：把她传的《资金日报表混合录入版（集团多公司）》改成 A092 版（直接改她的檔，说明、格式都保留）。

apply(wb) 依序做：
  1. 基础资料：账户档案 30 → 100 个（44 个在用＋预留 56），公司清单按 _块 的账户合计算；隐藏的「支出类别累计」（报表列支出类别用）。
  2. 数据录入：2 万行；每一行的辅助列（隐藏 U:AR）都是 O(1)；账户余额用「同一账户的上一行」接着算；
     名称（流水*、每一块的 收1…）。
  3. _块（隐藏）：每块的最早、最晚日期和跟各报表查询期间有没有交集；每块每个账户的收支合计；截至某一天的账户余额；
     每块每家公司的净额和月度汇报表的月末资金总额。
  4. 汇报表 ①②③、月度汇报表一二、收支分类报表、收支报表、任意时间段收支报表：账户清单 100 行，公式换成按块加
     （只加日期跟查询期间有交集的块）。
  5. 核对表、使用说明、说明；删掉 14 张账户子表（移到 A092-2_账户明细）。
只适用 2026-11-21 那次上传的《资金日报表混合录入版（集团多公司）-2026.11.14(2)》（改之前都 assert 原来的内容）。"""
import re
from copy import copy

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import Rule

import xlmod
from layout92 import *

SUBS = ['现金', '微信', '工行', '民生', '建行', '农行', '中行', '支付宝', '农商行', '备用', '备用1', '备用2', '备用3', '备用4']
STY = {}
QK = f"'{KB}'"                                    # _块 的表名（带引号）


# ---------------------------------------------------------------- 小工具
def keep_styles(wb):
    for key, (sh, a) in dict(label=('汇报表', 'A3'), input=('汇报表', 'B3'), note=('月度汇报表', 'C21'),
                             money=('数据录入', 'H5'), total=('数据录入', 'B3'), gray_int=('基础资料', 'A5'),
                             gray_txt=('基础资料', 'G5'), inp=('基础资料', 'B5'), hdr=('基础资料', 'A4'),
                             title=('基础资料', 'A3')).items():
        STY[key] = copy(wb[sh][a]._style)


def cp(src, dst, number_format=None, **align):
    dst._style = copy(src if isinstance(src, StyleArray) else src._style)
    if number_format is not None:
        dst.number_format = number_format
    if align:
        a = copy(dst.alignment)
        dst.alignment = Alignment(horizontal=align.get('horizontal', a.horizontal),
                                  vertical=align.get('vertical', a.vertical),
                                  wrap_text=align.get('wrap_text', a.wrap_text),
                                  shrink_to_fit=align.get('shrink_to_fit', a.shrink_to_fit), indent=a.indent)


def setname(wb, name, ref):
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def delname(wb, name):
    if name in wb.defined_names:
        del wb.defined_names[name]


def name_ref(wb, name):
    return wb.defined_names[name].attr_text


def ins_rows(wb, ws, at, n, style_from=None):
    return xlmod.insert_rows(wb, ws, at, n, style_from)


def fill_style(ws, src_row, r1, r2, c1, c2, height=None):
    """把 src_row 那一行 c1..c2 的格式抄到 r1..r2 行"""
    src = [copy(ws.cell(src_row, c)._style) for c in range(c1, c2 + 1)]
    for r in range(r1, r2 + 1):
        for i, c in enumerate(range(c1, c2 + 1)):
            ws.cell(r, c)._style = copy(src[i])
        if height:
            ws.row_dimensions[r].height = height


def remap_cf(ws, mapping):
    """条件格式换范围（openpyxl 的条件格式按范围当字典的键，不能直接改 sqref）"""
    from openpyxl.formatting.formatting import ConditionalFormattingList
    old = [(str(cf.sqref), cf.rules) for cf in ws.conditional_formatting]
    ws.conditional_formatting = ConditionalFormattingList()
    for sq, rules in old:
        for rule in rules:
            ws.conditional_formatting.add(mapping.get(sq, sq), rule)


def bsum(term, guard):
    """按块加：每一块 IF(这一块跟查询期间有交集, 这一块的 SUMIF, 0)"""
    return '+'.join(f'IF({guard(b)},{term(b)},0)' for b in range(1, NB + 1))


def kflag(col):
    """_块 第 b 块那一行、col 那一列的旗标（1＝这一块跟查询期间有交集）"""
    return lambda b: f'{QK}!${col}${KB_B0 - 1 + b}'


def day_guard(d):
    return lambda b: f'AND(块始{b}<={d},块末{b}>={d})'


# ---------------------------------------------------------------- 1. 基础资料
ACC_CHECK = ('=IF($B{r}="","",IF(COUNTIF($B${a1}:$B${a2},$B{r})>1,"※账户名称重复了，后面按名字取数会串",'
             'IF($C{r}="","※所属公司没选（按公司的报表不会算这个账户）",'
             'IF(ISNA(MATCH($C{r},公司表,0)),"※所属公司不在【二、公司清单】里",'
             'IF($E{r}="","※期初余额没填（没有就填 0）",'
             'IF(SUMPRODUCT(--ISNUMBER(FIND({{"/","\\","?","*","[","]",":"}},$B{r})))>0,'
             '"※账户名称里不能有 / \\ ? * [ ] :（【账户明细】的工作表要用这个名字）",'
             'IF(LEN($B{r})>31,"※账户名称太长（最多 31 个字，【账户明细】的工作表要用这个名字）",'
             'IF(AND($F{r}<>"",N({QK}!$F{kr})>0),"※有流水的日期早于启用日期，请检查启用日期或流水日期",""))))))))')


def jichu(wb):
    ws = wb['基础资料']
    assert str(ws['B4'].value) == '账户名称 ★（唯一）' and str(ws['C4'].value) == '所属公司 ★' and str(ws['G4'].value) == '核对'
    assert str(ws['J4'].value) == '公司名称 ★' and str(ws['T4'].value) == '收/支类别 ★' and str(ws['AC4'].value) == '参数'
    assert ws['AD5'].value == 2026 and str(ws['AC7'].value) == '非账户工作表数'
    assert all(ws.cell(r, c).value is None for r in range(35, ACC2 + 1) for c in range(1, 9))
    assert name_ref(wb, '账户表') == '基础资料!$B$5:$B$34'
    # 1a. 账户档案 5..104
    fill_style(ws, 34, 35, ACC2, 1, 8, height=ws.row_dimensions[34].height)
    for r in range(ACC1, ACC2 + 1):
        ws[f'A{r}'] = f'=IF($B{r}="","",COUNTA($B${ACC1}:$B{r}))'
        ws[f'G{r}'] = ACC_CHECK.format(r=r, a1=ACC1, a2=ACC2, QK=QK, kr=KB_ACC0 + r - ACC1)
        ws[f'AG{r}'] = f'=IF(OR($B{r}="",$C{r}=""),0,IFERROR(MATCH($C{r},公司表,0),0))'
    for nm, col in (('账户表', 'B'), ('账户公司', 'C'), ('账户类型表', 'D'), ('账户期初', 'E'), ('账户启用', 'F'),
                    ('账户公司序', 'AG')):
        setname(wb, nm, f'基础资料!${col}${ACC1}:${col}${ACC2}')
    for dv in ws.data_validations.dataValidation:
        if str(dv.sqref) == 'C5:C34':
            dv.sqref = xlmod.MultiCellRange(f'C{ACC1}:C{ACC2}')
    remap_cf(ws, {'G5:G34': f'G{ACC1}:G{ACC2}'})
    # 1b. 公司清单：按 _块 每个账户的合计（只算有日期的流水），合计那一行直接从流水算（核对用）
    ac = KB_ACCT_COLS
    rng = lambda k: f'{QK}!${ac[k]}${KB_ACC0}:${ac[k]}${KB_ACC0 + N_ACC}'
    crng = f'{QK}!$C${KB_ACC0}:$C${KB_ACC0 + N_ACC}'
    for r in range(CO1, CO2 + 1):
        i = f'ROWS($J${CO1}:$J{r})'
        for col, k in zip('MNOP', ('收', '支', '入', '出')):
            ws[f'{col}{r}'] = f'=IF($J{r}="","",ROUND(SUMIF({crng},{i},{rng(k)}),2))'
    rn, rt = CO2 + 1, CO2 + 2
    assert str(ws[f'J{rn}'].value) == '没选公司的账户' and str(ws[f'J{rt}'].value) == '全部公司合计'
    for col, k in zip('MNOP', ('收', '支', '入', '出')):
        ws[f'{col}{rn}'] = f'=ROUND(SUMIF({crng},0,{rng(k)}),2)'
    ws[f'M{rt}'] = '=ROUND(SUMIFS(流水收入,流水日序,">0",流水属性码,"<>3"),2)'
    ws[f'N{rt}'] = '=ROUND(SUMIFS(流水支出,流水日序,">0",流水属性码,"<>3"),2)'
    ws[f'O{rt}'] = '=ROUND(SUMIFS(流水收入,流水日序,">0",流水属性码,3),2)'
    ws[f'P{rt}'] = '=ROUND(SUMIFS(流水支出,流水日序,">0",流水属性码,3),2)'
    # 1c. 隐藏的「支出类别累计」：收支报表、任意时间段收支报表按它列支出类别
    assert all(ws.cell(r, c).value is None for r in range(4, CAT2 + 1) for c in (CI('AJ'), CI('AK')))
    ws['AJ4'] = '支出累计'
    for r in range(CAT1, CAT2 + 1):
        ws[f'AJ{r}'] = f'=N(AJ{r - 1})+IF($U{r}="支出",1,0)'
    ws.column_dimensions['AJ'].hidden = True
    setname(wb, '支出类别累计', f'基础资料!$AJ${CAT1}:$AJ${CAT2}')
    # 1d. 参数：「非账户工作表数」不用了（账户明细在另一本）
    for c in ('AC7', 'AD7', 'AE7'):
        ws[c] = None
    delname(wb, '非账户表数')
    # 1e. 文字
    a2 = str(ws['A2'].value)
    assert a2.startswith('淡黄色格子是要你填的，灰色是公式算的。账户名称必须唯一'), a2
    ws['A2'] = a2.replace('账户名称必须唯一', '账户名称必须唯一（也是【账户明细】那张工作表的名字，最多 31 个字，不能有 / \\ ? * [ ] :）', 1)
    assert str(ws['A3'].value).startswith('一、账户档案'), ws['A3'].value
    ws['A3'] = (f'一、账户档案（最多 {N_ACC} 个）　——　加一个账户：这里接着写一行（要选所属公司），'
                '再到【A092-2_账户明细】复制「空白模板」改名')
    v = str(ws['R4'].value)
    assert v == '核对', v
    ws['J' + str(rn)].value = '没选公司的账户（含流水里不在档案的账户）'
    ws['I3'] = ('二、公司清单　——　先在这里写公司，账户档案再选「所属公司」；右边是每家公司的数（有日期的流水），'
                '最下面是全部公司合计')


# ---------------------------------------------------------------- 2. 数据录入
CHECK_LR = ('=IF($D{r}="",IF(OR($G{r}<>"",$H{r}<>""),"※没选公司账户（这一笔不会进任何账户的余额）",""),IF($U{r}=0,"※这个账户不在【基础资料】的账户档案里",'
            'IF($R{r}=0,"※这个账户在【基础资料】没选所属公司（或所属公司不在公司清单里），按公司的报表都不会算它",'
            'IF($C{r}<>INDEX(账户公司,$U{r})&"","※「公司」跟账户的所属公司不一样（这一列跟着账户自动带，别手改；用别家公司的账户收付请按内部转账记）",'
            'IF($B{r}="","※没填日期，这一笔不会进任何报表",'
            'IF(NOT(ISNUMBER($B{r})),"※日期是文本不是日期（像 2026.6.28 这种），按日期取数的报表全会漏掉这一笔",'
            'IF(AND($G{r}<>"",$H{r}<>""),"※收入和支出不能同时填",'
            'IF(AND(N($G{r})=0,N($H{r})=0),"※收入和支出都没填",'
            'IF(OR(N($G{r})<0,N($H{r})<0),"※金额不能填负数，方向反了就换一列填",'
            'IF($E{r}="","※没填收支类别，分类报表会漏掉这一笔",'
            'IF($V{r}=0,"※收支类别不在【基础资料】的清单里",'
            'IF(AND($W{r}=3,$N{r}=""),"△内部转账要在「对方账户」写上另一头",'
            'IF(AND($W{r}=3,$N{r}=$D{r}),"※对方账户跟本账户是同一个",'
            'IF(AND($N{r}<>"",ISNA(MATCH($N{r},账户表,0))),"※对方账户不在【基础资料】的账户档案里",'
            'IF(AND($W{r}<>3,$N{r}<>""),"△填了对方账户，但类别不是内部转账",'
            'IF(YEAR($B{r})<>管理年度,"△不是管理年度的单据，按月的三张报表里看不到",'
            'IF(N($I{r})<0,"△这一笔之后该账户余额成负数了，核一下","")))))))))))))))))')


def flow_formulas(r):
    """数据录入第 r 行的公式（可见列＋隐藏辅助列）"""
    lo = r - W_PREV
    if lo <= R1:
        prev = (f'=IF($U{r}=0,0,IFERROR(LOOKUP(2,1/($U${R1 - 1}:$U{r - 1}=$U{r}),ROW($U${R1 - 1}:$U{r - 1})),0))')
    else:
        prev = (f'=IF($U{r}=0,0,IFERROR(LOOKUP(2,1/($U{lo}:$U{r - 1}=$U{r}),ROW($U{lo}:$U{r - 1})),'
                f'IFERROR(LOOKUP(2,1/($U${R1 - 1}:$U{lo - 1}=$U{r}),ROW($U${R1 - 1}:$U{lo - 1})),0)))')
    co = lambda kname: f'OR({kname}=0,$R{r}={kname})'
    return {
        'A': f'=IF($D{r}="","",$AB{r})',
        'C': f'=IF($U{r}=0,"",INDEX(账户公司,$U{r})&"")',
        'I': (f'=IF($U{r}=0,"",ROUND(IF($AA{r}=0,N(INDEX(账户期初,$U{r})),INDEX($I${R1 - 1}:$I{r - 1},$AA{r}-{R1 - 2}))'
              f'+N($G{r})-N($H{r}),2))'),
        'L': f'=IF(ISNUMBER($B{r}),YEAR($B{r})*100+MONTH($B{r}),"")',
        'M': f'=IF($V{r}=0,"",INDEX(类别属性,$V{r})&"")',
        'Q': CHECK_LR.format(r=r),
        'R': f'=IF($U{r}=0,0,N(INDEX(账户公司序,$U{r})))',
        'S': f'=IF($N{r}="",0,IFERROR(INDEX(账户公司序,MATCH($N{r},账户表,0)),0))',
        'T': f'=IF(AND($W{r}=3,$R{r}>0,$S{r}>0,$R{r}<>$S{r}),1,0)',
        'U': f'=IF($D{r}="",0,IFERROR(MATCH($D{r},账户表,0),0))',
        'V': f'=IF($E{r}="",0,IFERROR(MATCH($E{r},类别表,0),0))',
        'W': f'=IF($M{r}="收入",1,IF($M{r}="支出",2,IF($M{r}="内部转账",3,0)))',
        'X': f'=IF(ISNUMBER($B{r}),INT($B{r}),"")',
        'Y': f'=IF(ISNUMBER($B{r}),IF(YEAR($B{r})=管理年度,MONTH($B{r}),0),0)',
        'Z': f'=N($G{r})-N($H{r})',
        'AA': prev,
        'AB': f'=N(AB{r - 1})+IF($D{r}="",0,1)',
        'AC': f'=IF(OR($U{r}=0,NOT(ISNUMBER($X{r}))),0,IF($W{r}=3,-$U{r},$U{r}))',
        'AD': f'=IF(OR($U{r}=0,NOT(ISNUMBER($X{r}))),0,$U{r}*100000+$X{r})',
        'AE': f'=IF($W{r}=3,-$AD{r},$AD{r})',
        'AF': f'=IF($AD{r}=0,0,IF($W{r}=3,-1,1)*($U{r}*1000000+$L{r}))',
        'AG': f'=IF(AND($V{r}>0,$Y{r}>0,{co("分类公司序")}),$V{r}*100+$Y{r},0)',
        'AH': f'=IF(AND($AQ{r}>0,$Y{r}>0,$W{r}<>3,{co("报表公司序")}),$AQ{r}*100+$Y{r},0)',
        'AI': f'=IF(AND($V{r}>0,$Y{r}>0,$W{r}<>3,{co("报表公司序")}),$V{r}*100+$Y{r},0)',
        'AJ': f'=IF(AND($AR{r}>0,$Y{r}>0,$W{r}<>3,{co("报表公司序")}),$AR{r}*100+$Y{r},0)',
        'AK': f'=IF(AND($Y{r}>0,$W{r}<>3,{co("报表公司序")}),$Y{r},0)',
        'AL': f'=IF(AND($Y{r}>0,{co("月报公司序")}),IF($W{r}=3,100,0)+$Y{r},0)',
        'AM': f'=IF(AND($AP{r}=1,$AQ{r}>0),$AQ{r},0)',
        'AN': f'=IF(AND($AP{r}=1,$V{r}>0),$V{r},0)',
        'AO': f'=IF(AND($AP{r}=1,$AR{r}>0),$AR{r},0)',
        'AP': (f'=IF(OR(NOT(ISNUMBER($X{r})),$W{r}=3,NOT({co("时段公司序")})),0,'
               f'IF(AND(N($X{r})>=N(时段开始),N($X{r})<=N(时段结束),ISNUMBER(时段开始),ISNUMBER(时段结束)),1,0))'),
        'AQ': f'=IF($J{r}="",0,IFERROR(MATCH($J{r},客户表,0),0))',
        'AR': f'=IF($K{r}="",0,IFERROR(MATCH($K{r},供应商表,0),0))',
    }


def shuju(wb):
    ws = wb['数据录入']
    heads = [str(ws.cell(4, c).value) for c in range(1, 21)]
    assert heads[:4] == ['序号', '日期 ★', '公司\n(自动带)', '公司账户 ★'] and heads[16] == '核对' and heads[17:] == ['公司序', '对方公司序', '公司间'], heads
    assert str(ws['M3'].value) == '=COUNTA($D$5:$D$5004)&" / 5000"'
    assert all(ws.cell(r, 4).value is None for r in range(R1 + 30, 5079))      # 示范资料只在最上面
    # 2a. 格式：第 5 行抄到 5..R2（她的檔 5005..5078 有 WPS 拉出来的零碎格式，一起盖掉）
    fill_style(ws, 6, R1, R2, 1, 17, height=ws.row_dimensions[5].height)
    for r in range(5005, 5079):
        for c in range(18, 21):
            ws.cell(r, c)._style = copy(ws.cell(5, c)._style)
    # 2b. 公式
    for r in range(R1, R2 + 1):
        for col, f in flow_formulas(r).items():
            ws[f'{col}{r}'] = f
    for col, h in HELP:
        ws[f'{col}4'] = h
    for c in range(CI('R'), CI(LAST_COL) + 1):
        ws.column_dimensions[CL(c)].hidden = True
        ws.column_dimensions[CL(c)].width = 10
    # 2c. 名称
    for nm, col in (('流水日期', 'B'), ('流水公司', 'C'), ('流水账户', 'D'), ('流水类别', 'E'), ('流水收入', 'G'),
                    ('流水支出', 'H'), ('流水客户', 'J'), ('流水供应商', 'K'), ('流水月份', 'L'), ('流水属性', 'M'),
                    ('流水对方', 'N'), ('流水项目', 'O'), ('流水核对', 'Q'), ('流水公司序', 'R'), ('流水对方公司序', 'S'),
                    ('流水公司间', 'T'), ('流水账户序', 'U'), ('流水类别序', 'V'), ('流水属性码', 'W'), ('流水日序', 'X'),
                    ('流水余额', 'I')):
        setname(wb, nm, f'数据录入!${col}${R1}:${col}${R2}')
    for b in range(1, NB + 1):
        lo, hi = block_rows(b)
        for nm, col in BLOCK_COLS.items():
            setname(wb, f'{nm}{b}', f'数据录入!${col}${lo}:${col}${hi}')
        setname(wb, f'块始{b}', f"{QK}!$D${KB_B0 - 1 + b}")
        setname(wb, f'块末{b}', f"{QK}!$E${KB_B0 - 1 + b}")
    # 2d. 第 3 行
    ws['B3'] = '=ROUND(SUMIFS(流水收入,流水属性码,"<>3"),2)'
    ws['E3'] = '=ROUND(SUMIFS(流水支出,流水属性码,"<>3"),2)'
    ws['I3'] = '=ROUND(SUMIFS(流水收入,流水属性码,3)-SUMIFS(流水支出,流水属性码,3),2)'
    ws['M3'] = f'=COUNTA(流水账户)&" / {N_FLOW}"'
    # 2e. 数据验证、条件格式：她的檔 5005..5078 有零碎的，重新设
    old_dv = {str(dv.formula1): dv for dv in ws.data_validations.dataValidation}
    ws.data_validations.dataValidation = []
    for f1, cols in (('DATE(2000,1,1)', 'B'), ('账户表', 'DN'), ('类别表', 'E'), ('客户表', 'J'), ('供应商表', 'K'), ('项目表', 'O')):
        dv0 = old_dv[f1]
        dv = copy(dv0)
        dv.sqref = xlmod.MultiCellRange(' '.join(f'{c}{R1}:{c}{R2}' for c in cols))
        ws.add_data_validation(dv)
    rules = {}
    for cf in ws.conditional_formatting:
        key = str(cf.sqref)
        rules[key] = cf.rules
    keep = [('Q5:Q5004', f'Q{R1}:Q{R2}'), ('B5:B5078', f'B{R1}:B{R2}'), ('D5:D5078', f'D{R1}:D{R2}'),
            ('E5:E5078', f'E{R1}:E{R2}'), ('I5:I5071', f'I{R1}:I{R2}'), ('J5:J5078', f'J{R1}:J{R2}'),
            ('K5:K5078', f'K{R1}:K{R2}'), ('N5:N5078', f'N{R1}:N{R2}'), ('O5:O5078', f'O{R1}:O{R2}'),
            ('A5:Q5004 I5005:I5071', f'A{R1}:Q{R2}')]
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws.conditional_formatting = ConditionalFormattingList()
    for old, new in keep:
        for rule in rules[old]:
            ws.conditional_formatting.add(new, rule)
    ws.auto_filter.ref = f'A4:Q{R2}'
    a2 = str(ws['A2'].value)
    assert a2.startswith('选账户 →「公司」自动带出来'), a2
    ws['A2'] = a2 + f'（预留 {N_FLOW} 行，录一整年也不卡：右边隐藏的列是给报表用的，别删）'


# ---------------------------------------------------------------- 3. _块
# 账户块的列：A 账户序 B 账户名 C 公司序 D 期初 E 启用日期 F 流水早于启用的笔数；第 b 块 5 列（收 支 入 出 净），后面合计 5 列、查询 4 列
def _acct_cols():
    cols = {}
    base = CI('G')
    for b in range(1, NB + 1):
        for t, k in enumerate(('收', '支', '入', '出', '净')):
            cols[(b, k)] = CL(base + 5 * (b - 1) + t)
    tot = base + 5 * NB
    for t, k in enumerate(('收', '支', '入', '出', '净')):
        cols[k] = CL(tot + t)
    for t, k in enumerate(('Q1', 'Q2', 'Q3', 'Q4')):
        cols[k] = CL(tot + 5 + t)
    return cols


KB_ACCT_COLS = _acct_cols()


def kuai(wb):
    """_块：块信息（第 5..4+NB 行）、账户块（40..139，第 140 行＝流水里不在账户档案的账户）、公司块（150..171）"""
    assert KB not in wb.sheetnames
    ws = wb.create_sheet(KB)
    ws.sheet_state = 'hidden'
    ws['A1'] = '_块 · 给报表用的计算表（隐藏，别改）：流水每 ' + str(BLK) + ' 行一块，报表只算日期跟查询期间有交集的块'
    # 查询的日子
    q = {'日报起始': '汇报表!$B$3', '日报日': '汇报表!$B$111', '日报月': '汇报表!$K$111', '月报月': '月度汇报表!$B$21'}
    ws['A2'], ws['B2'] = '汇报表①起始', f'=IF(ISNUMBER({q["日报起始"]}),INT({q["日报起始"]}),"")'
    ws['C2'], ws['D2'] = '汇报表②那天', f'=IF(ISNUMBER({q["日报日"]}),INT({q["日报日"]}),"")'
    ws['E2'], ws['F2'] = '汇报表③那个月 1 号', f'=IF(ISNUMBER({q["日报月"]}),DATE(YEAR({q["日报月"]}),MONTH({q["日报月"]}),1),"")'
    ws['G2'], ws['H2'] = '月度汇报表二那个月 1 号', f'=IF(ISNUMBER({q["月报月"]}),DATE(YEAR({q["月报月"]}),MONTH({q["月报月"]}),1),"")'
    ws['I2'], ws['J2'] = '③月键', f'=IF(ISNUMBER(F2),YEAR(F2)*100+MONTH(F2),0)'
    ws['K2'], ws['L2'] = '月度二月键', f'=IF(ISNUMBER(H2),YEAR(H2)*100+MONTH(H2),0)'
    for nm, a in (('块_①起始', 'B2'), ('块_②日', 'D2'), ('块_③月首', 'F2'), ('块_月二月首', 'H2'), ('块_③月键', 'J2'),
                  ('块_月二月键', 'L2')):
        setname(wb, nm, f"{QK}!${a[0]}${a[1:]}")
    # 块信息
    heads = ['块', '首行', '末行', '块始', '块末', '笔数'] + [f'{m}月' for m in range(1, 13)] + ['任意时间段', '②那天', '③那个月', '月度二']
    for i, h in enumerate(heads):
        ws.cell(KB_B0 - 1, 1 + i, h)
    for b in range(1, NB + 1):
        r = KB_B0 - 1 + b
        lo, hi = block_rows(b)
        ws[f'A{r}'], ws[f'B{r}'], ws[f'C{r}'] = b, lo, hi
        ws[f'D{r}'] = f'=IF($F{r}=0,0,MIN(日序{b}))'
        ws[f'E{r}'] = f'=IF($F{r}=0,0,MAX(日序{b}))'
        ws[f'F{r}'] = f'=COUNT(日序{b})'
        for m in range(1, 13):
            ws[f'{KB_MON[m - 1]}{r}'] = (f'=IF(AND($F{r}>0,$D{r}<=EOMONTH(DATE(管理年度,{m},1),0),'
                                          f'$E{r}>=DATE(管理年度,{m},1)),1,0)')
        ws[f'S{r}'] = (f'=IF(AND($F{r}>0,ISNUMBER(时段开始),ISNUMBER(时段结束)),'
                       f'IF(AND($D{r}<=时段结束,$E{r}>=时段开始),1,0),0)')
        ws[f'T{r}'] = f'=IF(AND($F{r}>0,ISNUMBER(块_②日)),IF(AND($D{r}<=块_②日,$E{r}>=块_②日),1,0),0)'
        ws[f'U{r}'] = f'=IF(AND($F{r}>0,ISNUMBER(块_③月首)),IF(AND($D{r}<=EOMONTH(块_③月首,0),$E{r}>=块_③月首),1,0),0)'
        ws[f'V{r}'] = f'=IF(AND($F{r}>0,ISNUMBER(块_月二月首)),IF(AND($D{r}<=EOMONTH(块_月二月首,0),$E{r}>=块_月二月首),1,0),0)'
    # 账户块
    ac = KB_ACCT_COLS
    r0 = KB_ACC0 - 1
    for i, h in enumerate(['账户序', '账户', '公司序', '期初', '启用日期', '早于启用']):
        ws.cell(r0, 1 + i, h)
    for b in range(1, NB + 1):
        for k in ('收', '支', '入', '出', '净'):
            ws[f'{ac[(b, k)]}{r0}'] = f'{b}{k}'
    for k in ('收', '支', '入', '出', '净'):
        ws[f'{ac[k]}{r0}'] = f'{k}合计'
    for k, h in (('Q1', '①起始前'), ('Q2', '②那天前'), ('Q3', '③月初前'), ('Q4', '月度二月初前')):
        ws[f'{ac[k]}{r0}'] = h
    qd = {'Q1': '块_①起始', 'Q2': '块_②日', 'Q3': '块_③月首', 'Q4': '块_月二月首'}
    for a in range(0, N_ACC + 1):
        r = KB_ACC0 + a - 1 if a > 0 else KB_ACC0 + N_ACC
        if a > 0:
            ws[f'A{r}'] = a
            ws[f'B{r}'] = f'=IF(INDEX(账户表,$A{r})="","",INDEX(账户表,$A{r})&"")'
            ws[f'C{r}'] = f'=N(INDEX(账户公司序,$A{r}))'
            ws[f'D{r}'] = f'=N(INDEX(账户期初,$A{r}))'
            ws[f'E{r}'] = f'=IF(INDEX(账户启用,$A{r})="","",INDEX(账户启用,$A{r}))'
            early = '+'.join(f'IF(块始{b}<$E{r},COUNTIFS(账序{b},$A{r},日序{b},"<"&$E{r}),0)' for b in range(1, NB + 1))
            ws[f'F{r}'] = f'=IF(OR($B{r}="",NOT(ISNUMBER($E{r}))),0,{early})'
            for b in range(1, NB + 1):
                ws[f'{ac[(b, "收")]}{r}'] = f'=IF($B{r}="",0,SUMIF(账签{b},$A{r},收{b}))'
                ws[f'{ac[(b, "支")]}{r}'] = f'=IF($B{r}="",0,SUMIF(账签{b},$A{r},支{b}))'
                ws[f'{ac[(b, "入")]}{r}'] = f'=IF($B{r}="",0,SUMIF(账签{b},-$A{r},收{b}))'
                ws[f'{ac[(b, "出")]}{r}'] = f'=IF($B{r}="",0,SUMIF(账签{b},-$A{r},支{b}))'
        else:                                  # 流水里的账户不在账户档案（账户序 0）：算在「没选公司」
            ws[f'A{r}'], ws[f'B{r}'], ws[f'C{r}'] = 0, '（流水里的账户不在账户档案）', 0
            for b in range(1, NB + 1):
                base = f'账序{b},0,日序{b},">0"'
                ws[f'{ac[(b, "收")]}{r}'] = f'=SUMIFS(收{b},{base},属{b},"<>3")'
                ws[f'{ac[(b, "支")]}{r}'] = f'=SUMIFS(支{b},{base},属{b},"<>3")'
                ws[f'{ac[(b, "入")]}{r}'] = f'=SUMIFS(收{b},{base},属{b},3)'
                ws[f'{ac[(b, "出")]}{r}'] = f'=SUMIFS(支{b},{base},属{b},3)'
        for b in range(1, NB + 1):
            s, z, i_, o = (ac[(b, k)] for k in ('收', '支', '入', '出'))
            ws[f'{ac[(b, "净")]}{r}'] = f'={s}{r}+{i_}{r}-{z}{r}-{o}{r}'
        for k in ('收', '支', '入', '出', '净'):
            ws[f'{ac[k]}{r}'] = '=' + '+'.join(f'{ac[(b, k)]}{r}' for b in range(1, NB + 1))
        if a > 0:
            for qk, qn in qd.items():
                terms = '+'.join(f'IF(块末{b}<{qn},{ac[(b, "净")]}{r},IF(块始{b}>={qn},0,SUMIFS(净{b},账序{b},$A{r},日序{b},"<"&{qn})))'
                                 for b in range(1, NB + 1))
                ws[f'{ac[qk]}{r}'] = (f'=IF(OR($B{r}="",NOT(ISNUMBER({qn}))),0,ROUND(IF(OR($E{r}="",N($E{r})<={qn}),$D{r},0)'
                                      f'+{terms},2))')
    # 公司块：第 KB_CO0+k 行（k=0 没选公司（含不在档案的账户），1..20），最后一行全部；G 起每块的净额
    ws[f'A{KB_CO0 - 1}'], ws[f'B{KB_CO0 - 1}'] = '公司序', '公司'
    crng = f'$C${KB_ACC0}:$C${KB_ACC0 + N_ACC}'
    for k in range(0, N_CO + 2):
        r = KB_CO0 + k
        if k <= N_CO:
            ws[f'A{r}'] = k
            ws[f'B{r}'] = '没选公司' if k == 0 else f'=IF(INDEX(公司表,{k})="","",INDEX(公司表,{k})&"")'
        else:
            ws[f'A{r}'], ws[f'B{r}'] = '全部', '全部公司'
        for b in range(1, NB + 1):
            col = ac[(b, '净')]
            src = f'${col}${KB_ACC0}:${col}${KB_ACC0 + N_ACC}'
            ws.cell(r, CI('G') + b - 1, f'=SUMIF({crng},$A{r},{src})' if k <= N_CO else f'=SUM({src})')
    # 月度汇报表 一 的「月末资金总额」（按月度汇报表选的公司）：第 KB_CO0+N_CO+3 行，G..R＝1..12 月
    rm = KB_CO0 + N_CO + 3
    ws[f'A{rm}'] = '月度汇报表月末资金总额'
    for m in range(1, 13):
        x = f'EOMONTH(DATE(管理年度,{m},1),0)'
        idx = 'IF(月报公司序=0,' + str(N_CO + 2) + ',月报公司序+1)'
        terms = '+'.join(
            f'IF(块末{b}<={x},INDEX(${CL(CI("G") + b - 1)}${KB_CO0}:${CL(CI("G") + b - 1)}${KB_CO0 + N_CO + 1},{idx}),'
            f'IF(块始{b}>{x},0,SUMIFS(净{b},公序{b},月报公司条件,日序{b},"<="&{x})))' for b in range(1, NB + 1))
        ws[f'{KB_MON[m - 1]}{rm}'] = (f'=IF(月报公司序=-1,0,ROUND(SUMIFS(账户期初,账户公司序,月报公司条件,账户启用,"<="&{x},'
                                       f'账户启用,"<>")+SUMIFS(账户期初,账户公司序,月报公司条件,账户启用,"")+{terms},2))')
    setname(wb, '块_月末资金', f"{QK}!${KB_MON[0]}${rm}:${KB_MON[-1]}${rm}")
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 16


# ---------------------------------------------------------------- 4. 报表
def acct_col(k):
    """_块 账户块某一列（第 1..N_ACC 个账户）的范围"""
    c = KB_ACCT_COLS[k]
    return f'{QK}!${c}${KB_ACC0}:${c}${KB_ACC0 + N_ACC - 1}'


def write_sums(ws, row, cols, r1, r2):
    for c in cols:
        ws[f'{c}{row}'] = f'=ROUND(SUM({c}{r1}:{c}{r2}),2)'


def huibao(wb):
    ws = wb['汇报表']
    assert str(ws['A38'].value) == '合计' and str(ws['A73'].value) == '合计' and str(ws['A40'].value).startswith('② 货币资金日报表')
    assert ws['A8'].value == '=IFERROR(INDEX(账户表,MATCH(ROWS($A$8:A8),$BQ$8:$BQ$37,0)),"")', ws['A8'].value
    assert str(ws['A41'].value) == '日期：' and str(ws['J41'].value) == '月份：' and ws['BP8'].value is None
    n_add = N_ACC - 30
    ins_rows(wb, ws, 37, n_add, style_from=36)              # ① 8..107，合计 108
    a1, a2 = 8, 7 + N_ACC
    t1 = a2 + 1
    h2 = 40 + n_add                                          # ②③ 标题
    assert str(ws[f'A{h2}'].value).startswith('② 货币资金日报表') and str(ws[f'A{h2 + 33}'].value) == '合计'
    ins_rows(wb, ws, h2 + 32, n_add, style_from=h2 + 31)     # ②③ 数据 h2+3 .. h2+2+N_ACC，合计在下面
    d1, d2 = h2 + 3, h2 + 2 + N_ACC
    t2 = d2 + 1
    assert str(ws[f'A{t2}'].value) == '合计' and str(ws[f'A{h2 + 1}'].value) == '日期：'
    assert (h2 + 1, d1) == (111, 113), (h2, d1)             # _块 里写死的 汇报表!$B$111 / $K$111
    for r in range(a1, a2 + 1):
        ws.row_dimensions[r].height = 16.5
    for r in range(d1, d2 + 1):
        ws.row_dimensions[r].height = 16.5
    q1 = acct_col('Q1')
    # ①
    for r in range(a1, a2 + 1):
        ws[f'BQ{r}'] = (f'=N(BQ{r - 1})+IF(AND(INDEX(账户表,ROWS($BQ${a1}:BQ{r}))<>"",OR(日报公司序=0,'
                        f'INDEX(账户公司序,ROWS($BQ${a1}:BQ{r}))=日报公司序)),1,0)')
        ws[f'BP{r}'] = f'=IFERROR(MATCH(ROWS($BQ${a1}:BQ{r}),$BQ${a1}:$BQ${a2},0),0)'
        ws[f'A{r}'] = f'=IF($BP{r}=0,"",INDEX(账户表,$BP{r})&"")'
        ws[f'B{r}'] = f'=IF(OR($A{r}="",NOT(ISNUMBER($H$3))),"",ROUND(INDEX({q1},$BP{r}),2))'
        for c in range(3, 65):
            L = CL(c)
            v = '收' if (c - 3) % 2 == 0 else '支'
            s = bsum(lambda b: f'SUMIF(日键{b},$BP{r}*100000+{L}$6,{v}{b})', day_guard(f'{L}$6'))
            ws[f'{L}{r}'] = f'=IF(OR($A{r}="",{L}$6=""),"",ROUND({s},2))'
        ws[f'BM{r}'] = f'=IF($A{r}="","",ROUND(SUMIF($C$7:$BL$7,"收款",C{r}:BL{r}),2))'
        ws[f'BN{r}'] = f'=IF($A{r}="","",ROUND(SUMIF($C$7:$BL$7,"付款",C{r}:BL{r}),2))'
        ws[f'BO{r}'] = f'=IF($A{r}="","",ROUND(N($B{r})+N(BM{r})-N(BN{r}),2))'
    write_sums(ws, t1, ['B'] + [CL(c) for c in range(3, 65)] + ['BM', 'BN', 'BO'], a1, a2)
    ws['B5'] = f'=ROUND(SUM(B{a1}:B{a2}),2)'
    ws['D5'] = f'=ROUND(SUM(BM{a1}:BM{a2}),2)'
    ws['F5'] = f'=ROUND(SUM(BN{a1}:BN{a2}),2)'
    ws['H5'] = f'=ROUND(SUM(BO{a1}:BO{a2}),2)'
    ws.column_dimensions['BP'].hidden = True
    ws['BP7'] = '账户序'
    # ②③
    q2, q3 = acct_col('Q2'), acct_col('Q3')
    for i, r in enumerate(range(d1, d2 + 1)):
        ra = a1 + i
        k = f'$BP{ra}'
        ws[f'A{r}'] = f'=IF($B{r}="","",{i + 1})'
        ws[f'B{r}'] = f'=IF($A{ra}="","",$A{ra})'
        g2 = f'OR($B{r}="",$B${h2 + 1}="")'
        ws[f'C{r}'] = f'=IF({g2},"",ROUND(INDEX({q2},{k}),2))'
        for col, v, sg in (('D', '收', ''), ('E', '支', ''), ('F', '收', '-'), ('G', '支', '-')):
            s = bsum(lambda b: f'SUMIF(日签{b},{sg}({k}*100000+块_②日),{v}{b})', kflag('T'))
            ws[f'{col}{r}'] = f'=IF({g2},"",ROUND({s},2))'
        ws[f'H{r}'] = f'=IF({g2},"",ROUND($C{r}+$D{r}-$E{r}+$F{r}-$G{r},2))'
        ws[f'J{r}'] = f'=IF($K{r}="","",{i + 1})'
        ws[f'K{r}'] = f'=IF($A{ra}="","",$A{ra})'
        g3 = f'OR($K{r}="",$K${h2 + 1}="")'
        ws[f'L{r}'] = f'=IF({g3},"",ROUND(INDEX({q3},{k}),2))'
        for col, v, sg in (('M', '收', ''), ('N', '支', ''), ('O', '收', '-'), ('P', '支', '-')):
            s = bsum(lambda b: f'SUMIF(月签{b},{sg}({k}*1000000+块_③月键),{v}{b})', kflag('U'))
            ws[f'{col}{r}'] = f'=IF({g3},"",ROUND({s},2))'
        ws[f'Q{r}'] = f'=IF({g3},"",ROUND($L{r}+$M{r}-$N{r}+$O{r}-$P{r},2))'
    write_sums(ws, t2, 'CDEFGH', d1, d2)
    write_sums(ws, t2, 'LMNOPQ', d1, d2)
    a2t = str(ws['A2'].value)
    ws['A2'] = a2t + f'（账户清单 {N_ACC} 行：在用的账户排在前面，没用到的行空着。）'


def yuedu(wb):
    ws = wb['月度汇报表']
    assert str(ws['A6'].value) == '=DATE(管理年度,1,1)' and str(ws['A18'].value) == '全年合计' and str(ws['A53'].value) == '合计'
    assert ws['A23'].value == '=IFERROR(INDEX(账户表,MATCH(ROWS($A$23:A23),$J$23:$J$52,0)),"")', ws['A23'].value
    ins_rows(wb, ws, 52, N_ACC - 30, style_from=51)          # 二：23..122，合计 123
    r1, r2 = 23, 22 + N_ACC
    t = r2 + 1
    assert str(ws[f'A{t}'].value) == '合计' and str(ws['A21'].value) == '报表月份'
    for r in range(r1, r2 + 1):
        ws.row_dimensions[r].height = ws.row_dimensions[22].height or 16.5
    rm = KB_CO0 + N_CO + 3
    for m in range(1, 13):
        r = 5 + m
        fl = kflag(KB_MON[m - 1])
        ws[f'B{r}'] = f'=ROUND({bsum(lambda b: f"SUMIF(月报{b},{m},收{b})", fl)},2)'
        ws[f'C{r}'] = f'=ROUND({bsum(lambda b: f"SUMIF(月报{b},{m},支{b})", fl)},2)'
        ws[f'E{r}'] = f'=ROUND({bsum(lambda b: f"SUMIF(月报{b},{100 + m},收{b})", fl)},2)'
        ws[f'F{r}'] = f'=ROUND({bsum(lambda b: f"SUMIF(月报{b},{100 + m},支{b})", fl)},2)'
        ws[f'G{r}'] = f"=ROUND({QK}!${KB_MON[m - 1]}${rm},2)"
        ws[f'I{r}'] = (f'=ROUND({bsum(lambda b: f"SUMIFS(收{b},月报{b},{100 + m},间{b},1)-SUMIFS(支{b},月报{b},{100 + m},间{b},1)", fl)},2)')
    q4 = acct_col('Q4')
    for r in range(r1, r2 + 1):
        ws[f'J{r}'] = (f'=N(J{r - 1})+IF(AND(INDEX(账户表,ROWS($J${r1}:J{r}))<>"",OR(月报公司序=0,'
                       f'INDEX(账户公司序,ROWS($J${r1}:J{r}))=月报公司序)),1,0)')
        ws[f'I{r}'] = f'=IFERROR(MATCH(ROWS($J${r1}:J{r}),$J${r1}:$J${r2},0),0)'
        ws[f'A{r}'] = f'=IF($I{r}=0,"",INDEX(账户表,$I{r})&"")'
        g = f'OR($A{r}="",$B$21="")'
        ws[f'B{r}'] = f'=IF({g},"",ROUND(INDEX({q4},$I{r}),2))'
        for col, v, sg in (('C', '收', ''), ('D', '支', ''), ('E', '收', '-'), ('F', '支', '-')):
            s = bsum(lambda b: f'SUMIF(月签{b},{sg}($I{r}*1000000+块_月二月键),{v}{b})', kflag('V'))
            ws[f'{col}{r}'] = f'=IF({g},"",ROUND({s},2))'
        ws[f'G{r}'] = f'=IF({g},"",ROUND($B{r}+$C{r}-$D{r}+$E{r}-$F{r},2))'
        ws[f'H{r}'] = f'=IF(OR($A{r}="",N($G${t})=0),"",$G{r}/$G${t})'
    write_sums(ws, t, 'BCDEFG', r1, r2)
    ws[f'H{t}'] = f'=IF(N($G${t})=0,"",SUM(H{r1}:H{r2}))'
    ws['I22'] = '账户序'


def fenlei(wb):
    ws = wb['收支分类报表']
    assert ws['A12'].value == '=IF(基础资料!$T5="","",基础资料!$T5)' and ws['A51'].value == '=IF(基础资料!$T44="","",基础资料!$T44)'
    for r in range(12, 12 + N_CAT):
        for m in range(1, 13):
            L = CL(2 + m)
            s = bsum(lambda b: f'SUMIF(分类{b},ROWS($A$12:$A{r})*100+{m},净{b})', kflag(KB_MON[m - 1]))
            ws[f'{L}{r}'] = f'=IF($A{r}="","",ROUND(IF($B{r}="支出",-1,1)*({s}),2))'


def shouzhi(wb):
    ws = wb['收支报表']
    assert str(ws['B5'].value) == '收入总额（不含内部转账）' and str(ws['B50'].value) == '支出总额（不含内部转账）'
    assert str(ws['B94'].value) == '支出总额（不含内部转账）' and ws['B8'].value == '=IF(基础资料!$W5="","",基础资料!$W5)'
    assert ws['B97'].value == '=IF(基础资料!$Y5="","",基础资料!$Y5)' and ws['B136'].value == '=IF(基础资料!$Y44="","",基础资料!$Y44)'
    for m in range(1, 13):
        L = CL(2 + m)
        fl = kflag(KB_MON[m - 1])
        ws[f'{L}5'] = f'=ROUND({bsum(lambda b: f"SUMIF(收月{b},{m},收{b})", fl)},2)'
        ws[f'{L}50'] = f'=ROUND({bsum(lambda b: f"SUMIF(收月{b},{m},支{b})", fl)},2)'
        ws[f'{L}94'] = f'=ROUND({bsum(lambda b: f"SUMIF(收月{b},{m},支{b})", fl)},2)'
        ws[f'{L}7'] = f'=ROUND({L}5-SUM({L}8:{L}48),2)'
        ws[f'{L}52'] = f'=ROUND({L}50-SUM({L}53:{L}92),2)'
        ws[f'{L}96'] = f'=ROUND({L}94-SUM({L}97:{L}136),2)'
        for r in range(8, 49):
            s = bsum(lambda b: f'SUMIF(收客{b},ROWS($B$8:$B{r})*100+{m},收{b})', fl)
            ws[f'{L}{r}'] = f'=IF($B{r}="","",ROUND({s},2))'
        for r in range(53, 93):
            s = bsum(lambda b: f'SUMIF(收类{b},$R{r}*100+{m},支{b})', fl)
            ws[f'{L}{r}'] = f'=IF($B{r}="","",ROUND({s},2))'
        for r in range(97, 137):
            s = bsum(lambda b: f'SUMIF(收供{b},ROWS($B$97:$B{r})*100+{m},支{b})', fl)
            ws[f'{L}{r}'] = f'=IF($B{r}="","",ROUND({s},2))'
    for r in range(53, 93):          # 支出类别清单：原来用 INDEX(…):… 组范围找下一个（WPS 会当成每次都重算），改成累计个数
        ws[f'R{r}'] = f'=IFERROR(MATCH(ROWS($R$53:R{r}),支出类别累计,0),0)'
        ws[f'B{r}'] = f'=IF($R{r}=0,"",INDEX(类别表,$R{r})&"")'


def shiduan(wb):
    ws = wb['任意时间段收支报表']
    assert str(ws['A3'].value) == '开始日期' and str(ws['A4'].value) == '结束日期' and str(ws['F7'].value) == '未列示（自动补差，别删）'
    assert ws['B48'].value == '=IF(基础资料!$W45="","",基础资料!$W45)' and ws['P8'].value is None
    fl = kflag('S')
    ws['D3'] = f'=ROUND({bsum(lambda b: f"SUMIF(时总{b},1,收{b})", fl)},2)'
    ws['F3'] = f'=ROUND({bsum(lambda b: f"SUMIF(时总{b},1,支{b})", fl)},2)'
    for r in range(8, 49):
        ws[f'C{r}'] = f'=IF($B{r}="","",ROUND({bsum(lambda b: f"SUMIF(时客{b},ROWS($B$8:$B{r}),收{b})", fl)},2))'
        ws[f'P{r}'] = f'=IFERROR(MATCH(ROWS($P$8:P{r}),支出类别累计,0),0)'
        ws[f'F{r}'] = f'=IF($P{r}=0,"",INDEX(类别表,$P{r})&"")'
        ws[f'G{r}'] = f'=IF($F{r}="","",ROUND({bsum(lambda b: f"SUMIF(时类{b},$P{r},支{b})", fl)},2))'
        ws[f'K{r}'] = f'=IF($J{r}="","",ROUND({bsum(lambda b: f"SUMIF(时供{b},ROWS($J$8:$J{r}),支{b})", fl)},2))'
    ws.column_dimensions['P'].hidden = True
    setname(wb, '时段开始', '任意时间段收支报表!$B$3')
    setname(wb, '时段结束', '任意时间段收支报表!$B$4')


# ---------------------------------------------------------------- 5. 核对表、使用说明
def hedui(wb):
    ws = wb['核对表']
    assert str(ws['C11'].value) == '账户子表张数 = 账户档案里的账户数' and str(ws['D11'].value) == '=(_xlfn.SHEETS()-非账户表数)-COUNTA(账户表)'
    assert str(ws['D15'].value) == '=COUNTIF(基础资料!$G$5:$G$34,"※*")' and str(ws['C28'].value) == '流水已用行数 / 预留行数'
    assert str(ws['C26'].value) == '有流水、但不在账户档案里的账户数'
    ac = KB_ACCT_COLS
    tot = lambda k: f'SUM({QK}!${ac[k]}${KB_ACC0}:${ac[k]}${KB_ACC0 + N_ACC})'
    ws['C11'] = '分块合计（【基础资料】公司清单、余额用的）= 直接从流水算'
    ws['D11'] = (f'=ROUND(ABS({tot("收")}-SUMIFS(流水收入,流水日序,">0",流水属性码,"<>3"))'
                 f'+ABS({tot("支")}-SUMIFS(流水支出,流水日序,">0",流水属性码,"<>3"))'
                 f'+ABS({tot("入")}-SUMIFS(流水收入,流水日序,">0",流水属性码,3))'
                 f'+ABS({tot("出")}-SUMIFS(流水支出,流水日序,">0",流水属性码,3)),2)')
    ws['F11'] = ('报表按每 ' + str(BLK) + ' 行一块加总（录全年也不卡）。这一项把分块加出来的跟整列直接加的比，'
                 '不是 0 就是隐藏的计算列被改坏了（数据录入 R 列以后、_块 表），要告诉我。')
    ws['D15'] = f'=COUNTIF(基础资料!$G${ACC1}:$G${ACC2},"※*")'
    ws['D26'] = '=COUNTIFS(流水账户,"<>",流水账户序,0)'
    ws['C26'] = '有流水、但账户不在账户档案里的笔数'
    ws['D28'] = f'=COUNTA(流水账户)&" / {N_FLOW}"'
    # 票据：插两行（在第 31 行前面），编号重排
    assert str(ws['C31'].value).startswith('各报表现在选的公司') and str(ws['A33'].value) == '勾稽通过'
    ins_rows(wb, ws, 31, 2, style_from=29)
    for r, kind, text, f, note in (
            (31, '待办', '票据台帐里的红字（※）', '=COUNTIF(票据核对,"※*")',
             '去【票据台帐】最后一列看：公司、收到/开出、日期、票号、金额、到期日、去向填错的。'),
            (32, '待办', '票据汇总里「期初＋增加−减少≠期末」的公司数', '=COUNTIF(票据汇总!$N$7:$N$16,"※*")',
             '台帐里有去向日期早于收票日期、或者日期不是日期的票；改好台帐就对了。')):
        ws[f'B{r}'], ws[f'C{r}'], ws[f'D{r}'], ws[f'F{r}'] = kind, text, f, note
        ws[f'E{r}'] = f'=IF(ROUND(N($D{r}),2)=0,"✓ 没有","△ 有")'
    for r in range(5, 34):
        ws[f'A{r}'] = r - 4
    assert str(ws['A35'].value) == '勾稽通过', ws['A35'].value
    ws['F28'] = (f'预留 {N_FLOW} 行，一年够用。满了不要自己往下复制公式（报表只算到第 {R2} 行）：'
                 '年底换一本新的（期初填各账户年末余额），或者找我们加大。')


def drop_subsheets(wb):
    for n in SUBS:
        af = wb[n]['A5'].value
        assert 'FILTER(' in str(getattr(af, 'text', af)), n
        xlmod.delete_sheet(wb, n)


def shuoming(wb):
    ws = wb['使用说明']
    assert str(ws['A23'].value) == '账户子表' and str(ws['A27'].value) == '加一个账户' and str(ws['A30'].value) == '行数'
    assert str(ws['A31'].value) == '加 / 删一张工作表'
    ws['A23'], ws['B23'] = '账户明细', '在另一本【A092-2_账户明细】'
    ws['C23'] = ('每个账户一张明细，单独放在 A092-2_账户明细.xlsx（跟这本放同一个文件夹），首页有账户索引，点账户名就跳过去，'
                 '每张左上角有「返回首页」。明细是公式从这本的【数据录入】读过去的，不用填；先开这本、再开明细本，'
                 '提示更新链接时选「更新」。')
    ws['B27'] = '两步'
    ws['C27'] = (f'① 在【基础资料】账户档案下一空行填写名称、所属公司、类型、期初余额（没有余额填 0）、启用日期（最多 {N_ACC} 个），'
                 '看 G 列核对提示。账户名称也是明细表的名字：最多 31 个字，不能有 / \\ ? * [ ] :，不同公司的账户也不能同名。\n'
                 '② 打开【A092-2_账户明细】，右键「空白模板」标签→移动或复制→勾「建立副本」，把新表改成账户名称，'
                 'B2 也填账户名称；首页的索引会自动多一行。')
    ws['C30'] = (f'流水预留 {N_FLOW} 行（一年够用）、账户 {N_ACC} 个（全部公司合计）、公司 20 家、收支类别 {N_CAT} 个；'
                 '客户和供应商在【基础资料】各能放 200 个，但【收支报表】每块只排 41 行。报表按每 '
                 f'{BLK} 行一块算，只算日期跟查询期间有交集的那几块，录满一年也不卡。')
    ws['A31'], ws['B31'] = '别删的东西', '隐藏的列和表'
    ws['C31'] = ('【数据录入】R 列以后的隐藏列、隐藏的【_块】表是给报表算数用的，别删、别改；'
                 '【核对表】第 7 项会查分块算的跟直接加的一样不一样。')
    # 票据：账户明细下面插两行
    ins_rows(wb, ws, 24, 2, style_from=23)
    for r, a, b, c in ((24, '票据台帐', '银行承兑汇票，一张一行',
                        '收到的、开出的都记在这一张：公司（【基础资料】八、票据公司）、收到/开出、日期、票号、到期日、金额、前手/收款人。'
                        '收到的票背书、贴现、托收、退回时选「去向」、填去向日期（贴现填贴现息）；开出的票到期兑付选「到期兑付」。'
                        '贴现、托收收到的钱照样在【数据录入】记一笔收入，台帐只管票。'),
                       (25, '票据汇总', '按公司、在手明细、按月',
                        '选起止日期：每家公司期初在手＋本期收到−背书−贴现−托收−退回＝期末在手（开出的票：期初未兑付＋开出−兑付＝期末）；'
                        '截止日还在手上、还没兑付的票按到期日排，7 天、30 天内到期的标出来；下面是管理年度每个月。')):
        ws[f'A{r}'], ws[f'B{r}'], ws[f'C{r}'] = a, b, c
        ws.merge_cells(f'C{r}:D{r}')
        ws.row_dimensions[r].height = 48


# ---------------------------------------------------------------- 全部
def bill_companies(wb):
    """票据公司的默认：她的公司清单（前 5 家）＋创盛𨫎（还没登进台帐，先设好）"""
    jc = wb['基础资料']
    cos = [str(jc[f'J{r}'].value) for r in range(CO1, CO2 + 1) if jc[f'J{r}'].value not in (None, '')][:5]
    return cos + ['创盛𨫎']


def apply(wb, bill_cos=None):
    keep_styles(wb)
    wb['汇报表'].freeze_panes = 'C8'
    huibao(wb)
    yuedu(wb)
    jichu(wb)
    shuju(wb)
    import bills92
    bills92.apply(wb, bill_cos if bill_cos is not None else bill_companies(wb))
    kuai(wb)
    fenlei(wb)
    shouzhi(wb)
    shiduan(wb)
    hedui(wb)
    shuoming(wb)
    drop_subsheets(wb)
    assert name_ref(wb, '账户期初') == f'基础资料!$E${ACC1}:$E${ACC2}' and name_ref(wb, '类别表') == '基础资料!$T$5:$T$44'
    assert name_ref(wb, '流水账户') == f'数据录入!$D${R1}:$D${R2}'
    assert name_ref(wb, '日报期末合计') == f'汇报表!$BO${8 + N_ACC}', name_ref(wb, '日报期末合计')
    for n in wb.defined_names:
        t = wb.defined_names[n].attr_text
        assert '#REF' not in t, (n, t)
    return wb
