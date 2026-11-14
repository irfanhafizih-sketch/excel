"""revzj.py: 把她的「资金日报表混合录入版」改成集团多公司版。直接改她传来的檔（openpyxl + xlmod），资料、格式都保留。

apply(wb, sample=True) 依序做：
  1. 基础资料：账户档案加「所属公司」（C 列），加「二、公司清单」（I:R，每家公司的期初、收支、当前余额，最下面全部公司合计），
     隐藏的辅助列 AG:AI（账户公司序、公司选项）。
  2. 数据录入：加「公司」列（C 列，跟着账户自动带），隐藏的 R 公司序、S 对方公司序、T 公司间；核对列加公司的检查；自动筛选。
  3. 账户子表：加「公司」列，D2 显示所属公司，第 3 行最后加「核对」（公司一致、明细合计＝汇总）。
  4. 汇报表、月度汇报表、收支分类报表、收支报表、任意时间段收支报表：各加一个「公司」选择（空着或「全部公司」＝全集团）。
  5. 核对表：原来的检查按各报表选的公司算，加公司的检查。
  6. 使用说明。
sample=True 时在示范资料里填三家公司（甲公司、乙公司、丙公司）、账户的所属公司，再加两行跨公司划转（民生→农行）。
只适用 2026-11-14 那次上传（每一处改动前都 assert 原来的内容）。"""
import re
from copy import copy

from openpyxl.styles import Alignment
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

import xlmod

N_CO = 20                      # 公司清单 5..24
CO1, CO2 = 5, 24
ACC1, ACC2 = 5, 34             # 账户档案 5..34
R1, R2 = 5, 5004               # 流水 5..5004
SUBS = ['现金', '微信', '工行', '民生', '建行', '农行', '中行', '支付宝', '农商行', '备用', '备用1', '备用2', '备用3', '备用4']
REPORTS = ['汇报表', '月度汇报表', '收支分类报表', '收支报表', '任意时间段收支报表']
SAMPLE_CO = ['甲公司', '乙公司', '丙公司']
SAMPLE_ACC_CO = {'现金': '甲公司', '微信': '甲公司', '工行': '甲公司', '民生': '甲公司', '建行': '甲公司',
                 '农行': '乙公司', '中行': '乙公司', '支付宝': '乙公司', '农商行': '乙公司',
                 '备用': '丙公司', '备用1': '丙公司', '备用2': '丙公司', '备用3': '丙公司', '备用4': '丙公司'}
ALL = '全部公司'

# 各报表的公司选择格、辅助格（k＝公司序：0 全部、-1 不在清单；条件＝给 SUMIFS 用的 ">=0" / "=k"）
SEL = {
    '汇报表': dict(label='J3', sel='K3', merge='K3:L3', note='M3', note_merge='M3:T3', k='BQ3', crit='BR3',
                kname='日报公司序', cname='日报公司条件', hide=('BQ', 'BR')),
    '月度汇报表': dict(label='A3', sel='B3', merge='B3:C3', note='D3', note_merge='D3:H3', k='J3', crit='K3',
                  kname='月报公司序', cname='月报公司条件', hide=('I', 'K')),
    '收支分类报表': dict(label='A3', sel='B3', merge='B3:C3', note='D3', note_merge='D3:P3', k='R3', crit='S3',
                   kname='分类公司序', cname='分类公司条件', hide=('R', 'S')),
    '收支报表': dict(label='A3', sel='B3', merge=None, note='C3', note_merge='C3:P3', k='R3', crit='S3',
                 kname='报表公司序', cname='报表公司条件', hide=('R', 'S')),
    '任意时间段收支报表': dict(label='I3', sel='J3', merge=None, note='K3', note_merge='K3:L4', k='N3', crit='O3',
                      kname='时段公司序', cname='时段公司条件', hide=('N', 'O')),
}


# ---------------------------------------------------------------- 小工具
STY = {}                       # apply() 一开始先存下要借用的格式（原檔的格子），后面插列插行以后位置会变


def keep_styles(wb):
    for key, (sh, a) in dict(label=('汇报表', 'A3'), input=('汇报表', 'B3'), note=('月度汇报表', 'C20'),
                             money=('数据录入', 'H5'), total=('数据录入', 'B3')).items():
        STY[key] = copy(wb[sh][a]._style)


def cp(src, dst, number_format=None, **align):
    """dst 套用 src 的格式（格子或存下来的 StyleArray，同一本）；number_format / 对齐可以另外改。"""
    dst._style = copy(src if isinstance(src, StyleArray) else src._style)
    if number_format is not None:
        dst.number_format = number_format
    if align:
        a = copy(dst.alignment)
        dst.alignment = Alignment(horizontal=align.get('horizontal', a.horizontal),
                                  vertical=align.get('vertical', a.vertical),
                                  wrap_text=align.get('wrap_text', a.wrap_text),
                                  shrink_to_fit=align.get('shrink_to_fit', a.shrink_to_fit),
                                  indent=a.indent)


def remap_arrays(wb, rm):
    """xlmod 不处理 ArrayFormula（账户子表的 FILTER、任意时间段的 C8）：公式文字和范围在这里跟着改。"""
    for ws in wb.worksheets:
        for c in list(ws._cells.values()):
            v = c._value
            if isinstance(v, ArrayFormula):
                v.text = xlmod.remap_formula(v.text, ws.title, rm)
                if v.ref and rm.touches(ws.title):
                    v.ref = xlmod._map_range_str(ws.title, v.ref.replace('$', ''), rm)


def ins_cols(wb, ws, at, n=1, style_from=None):
    rm = xlmod.insert_cols(wb, ws, at, n, style_from)
    remap_arrays(wb, rm)
    return rm


def ins_rows(wb, ws, at, n=1, style_from=None):
    rm = xlmod.insert_rows(wb, ws, at, n, style_from)
    remap_arrays(wb, rm)
    return rm


def shift(wb, ws, r1, r2, c1, c2, dr=0, dc=0):
    rm = xlmod.shift_region(wb, ws, r1, r2, c1, c2, dr, dc)
    remap_arrays(wb, rm)
    return rm


def setname(wb, name, ref):
    if name in wb.defined_names:
        del wb.defined_names[name]
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def name_ref(wb, name):
    return wb.defined_names[name].attr_text


def copy_cf(ws_from, idx, ws_to, rng):
    """把 ws_from 第 idx 个条件格式的规则（※ 红、△ 琥珀）加到 ws_to 的 rng，第一个格换成 rng 的左上角。"""
    cf = list(ws_from.conditional_formatting)[idx]
    old_tl = re.match(r'[A-Z]+\d+', str(cf.sqref).split()[0]).group(0)
    new_tl = rng.split(':')[0]
    for r in cf.rules:
        nr = copy(r)
        nr.formula = [f.replace(old_tl, new_tl) for f in r.formula]
        ws_to.conditional_formatting.add(rng, nr)


def unmerge_at(ws, coord):
    for mr in list(ws.merged_cells.ranges):
        if coord in mr:
            ws.unmerge_cells(mr.coord)
            return mr.coord
    return None


def set_formula_rows(ws, col, r1, r2, make):
    for r in range(r1, r2 + 1):
        ws[f'{col}{r}'] = make(r)


def add_crit(f, cname, with_open=False):
    """给 SUMIFS / COUNTIFS 加上公司条件：流水的按 流水公司序，账户期初的按 账户公司序。
    只改没有指定账户的（指定了账户的，账户本身就属于一家公司，按账户列出来就行）。"""
    out = f
    out = out.replace('SUMIFS(流水收入,', f'SUMIFS(流水收入,流水公司序,{cname},')
    out = out.replace('SUMIFS(流水支出,', f'SUMIFS(流水支出,流水公司序,{cname},')
    out = out.replace('COUNTIFS(流水日期,', f'COUNTIFS(流水公司序,{cname},流水日期,')
    if with_open:
        out = out.replace('SUMIFS(账户期初,账户启用,', f'SUMIFS(账户期初,账户公司序,{cname},账户启用,')
    return out


# ---------------------------------------------------------------- 1. 基础资料
def jichu(wb, sample):
    ws = wb['基础资料']
    assert str(ws['B4'].value) == '账户名称 ★（唯一）' and str(ws['C4'].value) == '账户类型' and str(ws['F4'].value) == '核对'
    assert str(ws['H4'].value) == '收/支类别 ★' and str(ws['Q4'].value) == '参数' and ws['R5'].value == 2026
    # 1a. 账户档案加「所属公司」
    ins_cols(wb, ws, 3, 1, style_from=3)
    ws.column_dimensions['C'].width = 14
    ws['C4'] = '所属公司 ★'
    # 1b. 公司清单：在账户档案后面（H 是空隔）插 11 列 I:S
    ins_cols(wb, ws, 9, 11)
    assert str(ws['T4'].value) == '收/支类别 ★' and str(ws['AC4'].value) == '参数' and ws['AD5'].value == 2026
    widths = dict(I=5.5, J=16, K=7.5, L=13.5, M=13.5, N=13.5, O=12.5, P=12.5, Q=14, R=32, S=2.5)
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    hdr, title = ws['A4'], ws['A3']
    ws['I3'] = '二、公司清单　——　先在这里写公司，账户档案再选「所属公司」；右边是每家公司的数（全部流水），最下面是全部公司合计'
    for c in range(9, 19):
        cp(title, ws.cell(3, c))
    ws.merge_cells('I3:R3')
    heads = ['序号', '公司名称 ★', '账户数', '期初余额', '收入\n(不含内部转账)', '支出\n(不含内部转账)',
             '内部转入\n(含跨公司)', '内部转出\n(含跨公司)', '当前余额', '核对']
    for i, h in enumerate(heads):
        c = ws.cell(4, 9 + i, h)
        cp(hdr, c)
    gray_int, gray_txt, inp = ws['A5'], ws['G5'], ws['B5']
    money = STY['money']                 # 灰底 #,##0.00
    for r in range(CO1, CO2 + 1):
        i = f'ROWS($J${CO1}:$J{r})'
        ws[f'I{r}'] = f'=IF($J{r}="","",COUNTA($J${CO1}:$J{r}))'
        cp(gray_int, ws[f'I{r}'])
        cp(inp, ws[f'J{r}'])
        ws[f'K{r}'] = f'=IF($J{r}="","",COUNTIF(账户公司序,{i}))'
        cp(gray_int, ws[f'K{r}'])
        ws[f'L{r}'] = f'=IF($J{r}="","",ROUND(SUMIF(账户公司序,{i},账户期初),2))'
        ws[f'M{r}'] = f'=IF($J{r}="","",ROUND(SUMIFS(流水收入,流水公司序,{i},流水属性,"<>内部转账"),2))'
        ws[f'N{r}'] = f'=IF($J{r}="","",ROUND(SUMIFS(流水支出,流水公司序,{i},流水属性,"<>内部转账"),2))'
        ws[f'O{r}'] = f'=IF($J{r}="","",ROUND(SUMIFS(流水收入,流水公司序,{i},流水属性,"内部转账"),2))'
        ws[f'P{r}'] = f'=IF($J{r}="","",ROUND(SUMIFS(流水支出,流水公司序,{i},流水属性,"内部转账"),2))'
        ws[f'Q{r}'] = f'=IF($J{r}="","",ROUND(L{r}+M{r}-N{r}+O{r}-P{r},2))'
        for col in 'LMNOPQ':
            cp(money, ws[f'{col}{r}'], horizontal='right')
        ws[f'R{r}'] = (f'=IF($J{r}="","",IF(COUNTIF($J${CO1}:$J${CO2},$J{r})>1,"※公司名称重复了",'
                       f'IF(OR(ISNUMBER(FIND("*",$J{r})),ISNUMBER(FIND("?",$J{r})),ISNUMBER(FIND("~",$J{r}))),'
                       f'"※名称里不能有 * ? ~",IF(N(K{r})=0,"△还没有账户（在账户档案「所属公司」选它）",""))))')
        cp(gray_txt, ws[f'R{r}'])
    rn, rt = CO2 + 1, CO2 + 2              # 25 没设所属公司的账户，26 全部公司合计
    ws[f'J{rn}'] = '没选公司的账户'
    cp(gray_txt, ws[f'I{rn}'])
    cp(gray_txt, ws[f'J{rn}'])
    ws[f'K{rn}'] = '=COUNTIFS(账户表,"<>",账户公司序,0)'
    cp(gray_int, ws[f'K{rn}'])
    ws[f'L{rn}'] = '=ROUND(SUMIFS(账户期初,账户公司序,0),2)'
    ws[f'M{rn}'] = '=ROUND(SUMIFS(流水收入,流水公司序,0,流水属性,"<>内部转账"),2)'
    ws[f'N{rn}'] = '=ROUND(SUMIFS(流水支出,流水公司序,0,流水属性,"<>内部转账"),2)'
    ws[f'O{rn}'] = '=ROUND(SUMIFS(流水收入,流水公司序,0,流水属性,"内部转账"),2)'
    ws[f'P{rn}'] = '=ROUND(SUMIFS(流水支出,流水公司序,0,流水属性,"内部转账"),2)'
    ws[f'Q{rn}'] = f'=ROUND(L{rn}+M{rn}-N{rn}+O{rn}-P{rn},2)'
    for col in 'LMNOPQ':
        cp(money, ws[f'{col}{rn}'], horizontal='right')
    ws[f'R{rn}'] = (f'=IF(AND(K{rn}=0,ROUND(ABS(L{rn})+ABS(M{rn})+ABS(N{rn})+ABS(O{rn})+ABS(P{rn}),2)=0),"",'
                    f'"※有账户没选所属公司，或者流水里的账户不在账户档案里；各公司的报表都不算它们")')
    cp(gray_txt, ws[f'R{rn}'])
    tot_lbl, tot_num = ws['A4'], STY['total']
    ws[f'J{rt}'] = '全部公司合计'
    cp(tot_lbl, ws[f'I{rt}'])
    cp(tot_lbl, ws[f'J{rt}'])
    ws[f'K{rt}'] = '=COUNTA(账户表)'
    ws[f'L{rt}'] = '=ROUND(SUM(账户期初),2)'
    ws[f'M{rt}'] = '=ROUND(SUMIFS(流水收入,流水属性,"<>内部转账"),2)'
    ws[f'N{rt}'] = '=ROUND(SUMIFS(流水支出,流水属性,"<>内部转账"),2)'
    ws[f'O{rt}'] = '=ROUND(SUMIFS(流水收入,流水属性,"内部转账"),2)'
    ws[f'P{rt}'] = '=ROUND(SUMIFS(流水支出,流水属性,"内部转账"),2)'
    ws[f'Q{rt}'] = f'=ROUND(L{rt}+M{rt}-N{rt}+O{rt}-P{rt},2)'
    cp(tot_num, ws[f'K{rt}'], number_format='#,##0')
    for col in 'LMNOPQ':
        cp(tot_num, ws[f'{col}{rt}'], horizontal='right')
    parts = ','.join(f'ROUND(SUM({c}{CO1}:{c}{rn})-{c}{rt},2)=0' for c in 'LMNOPQ')
    ws[f'R{rt}'] = f'=IF(AND(SUM(K{CO1}:K{rn})=K{rt},{parts}),"✓ 各公司加起来＝合计","※各公司加起来跟合计对不上")'
    cp(gray_txt, ws[f'R{rt}'])
    copy_cf(ws, 0, ws, f'R{CO1}:R{rt}')    # 账户档案核对列的 ※ 红 △ 琥珀
    for r in range(CO1, rt + 1):
        if ws.row_dimensions[r].height is None:
            ws.row_dimensions[r].height = 16.5
    ws.row_dimensions[4].height = 30
    # 1c. 隐藏的辅助列：AG 账户公司序，AH 公司选项（第一个是「全部公司」），AI 累计个数
    assert ws['AE5'].value and ws['AF5'].value is None and ws['AG5'].value is None
    ws['AG4'], ws['AH4'], ws['AI4'] = '账户公司序', '公司选项', '累计'
    for r in range(ACC1, ACC2 + 1):
        ws[f'AG{r}'] = f'=IF(OR($B{r}="",$C{r}=""),0,IFERROR(MATCH($C{r},公司表,0),0))'
    ws['AH5'] = ALL
    for r in range(CO1, CO2 + 1):
        ws[f'AI{r}'] = f'=N(AI{r - 1})+IF($J{r}="",0,1)'
        ws[f'AH{r + 1}'] = f'=IFERROR(INDEX(公司表,MATCH(ROWS($AH$6:AH{r + 1}),$AI${CO1}:$AI${CO2},0)),"")'
    for col in ('AG', 'AH', 'AI'):
        ws.column_dimensions[col].hidden = True
    setname(wb, '公司表', f'基础资料!$J${CO1}:$J${CO2}')
    setname(wb, '账户公司', f'基础资料!$C${ACC1}:$C${ACC2}')
    setname(wb, '账户公司序', f'基础资料!$AG${ACC1}:$AG${ACC2}')
    setname(wb, '公司选项', f'OFFSET(基础资料!$AH$5,0,0,1+MAX(基础资料!$AI${CO1}:$AI${CO2}),1)')
    setname(wb, '公司下拉', f'OFFSET(基础资料!$AH$6,0,0,MAX(1,MAX(基础资料!$AI${CO1}:$AI${CO2})),1)')
    dv = DataValidation(type='list', formula1='公司下拉', allow_blank=True, showErrorMessage=False)
    dv.add(f'C{ACC1}:C{ACC2}')
    ws.add_data_validation(dv)
    # 1d. 账户档案核对：名称重复以后查所属公司
    old = ws['G5'].value
    assert old.startswith('=IF($B5="","",IF(COUNTIF($B$5:$B$34,$B5)>1,"※账户名称重复了，后面按名字取数会串",IF($E5="",'), old
    for r in range(ACC1, ACC2 + 1):
        f = ws[f'G{r}'].value
        a = f'IF(COUNTIF($B$5:$B$34,$B{r})>1,"※账户名称重复了，后面按名字取数会串",'
        assert a in f
        ws[f'G{r}'] = f.replace(a, a + f'IF($C{r}="","※所属公司没选（按公司的报表不会算这个账户）",'
                                    f'IF(ISNA(MATCH($C{r},公司表,0)),"※所属公司不在【二、公司清单】里",') + '))'
    # 1e. 文字
    assert str(ws['A1'].value) == '基础资料 · 账户、收支类别、客户、供应商都在这里维护'
    ws['A1'] = '基础资料 · 公司、账户、收支类别、客户、供应商都在这里维护'
    a2 = str(ws['A2'].value)
    assert a2.startswith('淡黄色格子是要你填的，灰色是公式算的。账户名称必须唯一。'), a2
    ws['A2'] = a2.replace('账户名称必须唯一。', '账户名称必须唯一（不同公司的同一家银行请起不同的名字，例如「甲-工行」「乙-工行」），'
                          '每个账户要选「所属公司」——【数据录入】的「公司」列、各报表按公司统计都按它。')
    ws['A3'] = '一、账户档案　——　加一个账户：这里接着写一行（要选所属公司），再复制一张账户子表改 B2'
    for cell, old_t, new_t in (('T3', '二、', '三、'), ('W3', '三、', '四、'), ('Y3', '四、', '五、'),
                               ('AA3', '五、', '六、'), ('AC3', '六、', '七、')):
        v = str(ws[cell].value)
        assert v.startswith(old_t), (cell, v)
        ws[cell] = new_t + v[len(old_t):]
    if sample:
        for i, n in enumerate(SAMPLE_CO):
            ws[f'J{CO1 + i}'] = n
        for r in range(ACC1, ACC2 + 1):
            acc = ws[f'B{r}'].value
            if acc:
                ws[f'C{r}'] = SAMPLE_ACC_CO[str(acc)]


# ---------------------------------------------------------------- 2. 数据录入
CHECK_LR = ('=IF($D{r}="","",IF(ISNA(MATCH($D{r},账户表,0)),"※这个账户不在【基础资料】的账户档案里",'
            'IF($R{r}=0,"※这个账户在【基础资料】没选所属公司（或所属公司不在公司清单里），按公司的报表都不会算它",'
            'IF($C{r}<>INDEX(账户公司,MATCH($D{r},账户表,0))&"","※「公司」跟账户的所属公司不一样（这一列跟着账户自动带，别手改；用别家公司的账户收付请按内部转账记）",'
            'IF($B{r}="","※没填日期，这一笔不会进任何月份的报表",'
            'IF(NOT(ISNUMBER($B{r})),"※日期是文本不是日期（像 2026.6.28 这种），按日期取数的报表全会漏掉这一笔",'
            'IF(AND($G{r}<>"",$H{r}<>""),"※收入和支出不能同时填",'
            'IF(AND(N($G{r})=0,N($H{r})=0),"※收入和支出都没填",'
            'IF(OR(N($G{r})<0,N($H{r})<0),"※金额不能填负数，方向反了就换一列填",'
            'IF($E{r}="","※没填收支类别，分类报表会漏掉这一笔",'
            'IF(ISNA(MATCH($E{r},类别表,0)),"※收支类别不在【基础资料】的清单里",'
            'IF(AND($M{r}="内部转账",$N{r}=""),"△内部转账要在「对方账户」写上另一头",'
            'IF(AND($M{r}="内部转账",$N{r}=$D{r}),"※对方账户跟本账户是同一个",'
            'IF(AND($N{r}<>"",ISNA(MATCH($N{r},账户表,0))),"※对方账户不在【基础资料】的账户档案里",'
            'IF(AND($M{r}<>"内部转账",$N{r}<>""),"△填了对方账户，但类别不是内部转账",'
            'IF(YEAR($B{r})<>管理年度,"△不是管理年度的单据，按月的三张报表里看不到",'
            'IF($I{r}<0,"△这一笔之后该账户余额成负数了，核一下","")))))))))))))))))')


def shuju(wb, sample):
    ws = wb['数据录入']
    heads = [str(ws.cell(4, c).value) for c in range(1, 17)]
    assert heads[:4] == ['序号', '日期 ★', '公司账户 ★', '收/支类别 ★'] and heads[15] == '核对', heads
    old_p = ws['P5'].value
    assert old_p.startswith('=IF($C5="","",IF(ISNA(MATCH($C5,账户表,0)),') and old_p.endswith('余额成负数了，核一下",""))))))))))))))'), old_p
    assert str(ws['H5'].value) == '=IFERROR(ROUND(VLOOKUP($C5,基础资料!$B$5:$F$34,3,0)+SUMIF($C$5:$C5,$C5,$F$5:$F5)-SUMIF($C$5:$C5,$C5,$G$5:$G5),2),"")', ws['H5'].value
    ins_cols(wb, ws, 3, 1, style_from=12)            # 新的 C 列套「类别属性」（灰底公式）的格式
    ws.column_dimensions['C'].width = 12.5
    ws['C4'] = '公司\n(自动带)'
    for r in range(R1, R2 + 1):
        ws[f'C{r}'] = f'=IF($D{r}="","",IFERROR(INDEX(账户公司,MATCH($D{r},账户表,0))&"",""))'
        ws[f'I{r}'] = (f'=IFERROR(ROUND(INDEX(账户期初,MATCH($D{r},账户表,0))+SUMIF($D$5:$D{r},$D{r},$G$5:$G{r})'
                       f'-SUMIF($D$5:$D{r},$D{r},$H$5:$H{r}),2),"")')
        ws[f'Q{r}'] = CHECK_LR.format(r=r)
        ws[f'R{r}'] = f'=IF($D{r}="",0,IFERROR(INDEX(账户公司序,MATCH($D{r},账户表,0)),0))'
        ws[f'S{r}'] = f'=IF($N{r}="",0,IFERROR(INDEX(账户公司序,MATCH($N{r},账户表,0)),0))'
        ws[f'T{r}'] = f'=IF(AND($M{r}="内部转账",$R{r}>0,$S{r}>0,$R{r}<>$S{r}),1,0)'
    ws['R4'], ws['S4'], ws['T4'] = '公司序', '对方公司序', '公司间'
    for col in 'RST':
        ws.column_dimensions[col].hidden = True
    setname(wb, '流水公司', '数据录入!$C$5:$C$5004')
    setname(wb, '流水公司序', '数据录入!$R$5:$R$5004')
    setname(wb, '流水对方公司序', '数据录入!$S$5:$S$5004')
    setname(wb, '流水公司间', '数据录入!$T$5:$T$5004')
    # 第 3 行：插列空出来的 C3 跟 B3（收入总额）合并，其他格跟着原来的欄走（欄宽不变）；说明还在 N3:Q3
    assert ws['C3'].value is None and str(ws['D3'].value) == '支出总额' and str(ws['L3'].value) == '已用行数'
    assert any(str(m) == 'N3:Q3' for m in ws.merged_cells.ranges)
    cp(ws['B3'], ws['C3'])
    ws.merge_cells('B3:C3')
    assert str(ws['N3'].value).startswith('收入总额、支出总额都不含内部转账')
    ws['N3'] = ('收入总额、支出总额都不含内部转账；内部转账净额应该是 0，不为 0 就是有一头没录。'
                '这一行是全部公司的合计，每家公司的数看【基础资料】二、公司清单。')
    a2 = str(ws['A2'].value)
    assert a2.startswith('选账户 → 余额自动结；'), a2
    ws['A2'] = a2.replace('选账户 → 余额自动结；', '选账户 →「公司」自动带出来（账户在【基础资料】选了所属公司）、余额自动结；')
    ws.auto_filter.ref = f'A4:Q{R2}'
    ws.freeze_panes = 'C5'
    if sample:
        rows = [(31, '民生', '内部转账', '转给乙公司（公司间调拨）', None, 3000, '农行'),
                (32, '农行', '内部转账', '收到甲公司（民生）转入', 3000, None, '民生')]
        import datetime
        for r, acc, cat, memo, inc, out, opp in rows:
            assert ws[f'D{r}'].value is None and ws[f'B{r}'].value is None
            ws[f'B{r}'] = datetime.datetime(2026, 6, 30)
            ws[f'D{r}'], ws[f'E{r}'], ws[f'F{r}'] = acc, cat, memo
            ws[f'G{r}'], ws[f'H{r}'], ws[f'N{r}'], ws[f'O{r}'] = inc, out, opp, '内部调拨'


# ---------------------------------------------------------------- 3. 账户子表
SUB_CHECK = ('=IF($B$2="","",IFERROR(IF($D$2="","※这个账户在【基础资料】没选所属公司",'
             'IF(COUNTIFS(流水账户,$B$2,流水公司,"<>"&$D$2)>0,"※有 "&COUNTIFS(流水账户,$B$2,流水公司,"<>"&$D$2)&" 笔流水的「公司」跟所属公司不一样",'
             'IF(OR(ROUND(SUM($G$5:$G$5004)-$E$3-$I$3,2)<>0,ROUND(SUM($H$5:$H$5004)-$G$3-$K$3,2)<>0),'
             '"※下面明细的合计跟上面汇总对不上（明细里打了字？）","✓ 公司一致，明细合计＝汇总"))),'
             '"※下面的明细没算出来（FILTER 函数要 WPS 或 Excel 2021 以上）"))')


def subsheet(wb, name):
    ws = wb[name]
    assert str(ws['C4'].value) == '公司账户 ★' and str(ws['P4'].value) == '核对' and str(ws['A2'].value) == '账户名称'
    af = ws['A5'].value
    assert isinstance(af, ArrayFormula) and 'FILTER(' in af.text, af
    ins_cols(wb, ws, 3, 1, style_from=3)
    ws.column_dimensions['C'].width = 12.5
    ws['C4'] = '公司'
    # 第 2 行：C2 所属公司（标签）D2 公式，说明挪到 E2:Q2
    m = unmerge_at(ws, 'D2')
    assert m == 'D2:Q2', m
    note_style = ws['D2']
    for c in range(5, 18):
        cp(note_style, ws.cell(2, c))
    ws['E2'] = ('← B2 是拆分依据，别改；D2 是这个账户属于哪家公司（在【基础资料】账户档案改）。'
                '下面整块是一条公式的结果，在里面打字会把公式顶掉；要改数据去【数据录入】改。')
    ws.merge_cells('E2:Q2')
    ws['C2'] = '所属公司'
    cp(ws['A2'], ws['C2'])
    ws['D2'] = '=IF($B$2="","",IFERROR(INDEX(账户公司,MATCH($B$2,账户表,0))&"",""))'
    cp(ws['B2'], ws['D2'])
    # 第 3 行：插列空出来的 C3 跟 B3（期初余额）合并，其他格跟着原来的欄走（欄宽不变）；最后加「核对」
    assert ws['C3'].value is None and str(ws['D3'].value) == '收入合计' and str(ws['L3'].value) == '当前余额'
    assert ws['N3'].value is None and ws['O3'].value is None
    cp(ws['B3'], ws['C3'])
    ws.merge_cells('B3:C3')
    ws['N3'] = '核对'
    cp(ws['A3'], ws['N3'])
    ws['O3'] = SUB_CHECK
    for c in range(15, 18):
        cp(ws['B3'], ws.cell(3, c), number_format='General', horizontal='left', wrap_text=True)
    ws.merge_cells('O3:Q3')
    t = ws['A1'].value
    assert t == '=IF($B$2="","","【"&$B$2&"】账户流水明细 · 自动从【数据录入】拆出来，不用填")', t
    ws['A1'] = '=IF($B$2="","","【"&IF($D$2="","",$D$2&" · ")&$B$2&"】账户流水明细 · 自动从【数据录入】拆出来，不用填")'
    af = ws['A5'].value
    assert af.text == ('=_xlfn._xlws.FILTER(IF(数据录入!$A$5:$Q$5004="","",数据录入!$A$5:$Q$5004),'
                       '数据录入!$D$5:$D$5004=$B$2,"这个账户还没有流水")'), af.text


# ---------------------------------------------------------------- 4. 报表的公司选择
def selector(wb, name):
    ws = wb[name]
    s = SEL[name]
    lab_src, inp_src, note_src = STY['label'], STY['input'], STY['note']
    for a in (s['label'], s['sel'], s['note']):
        assert ws[a].value is None, (name, a, ws[a].value)
    ws[s['label']] = '公司'
    cp(lab_src, ws[s['label']])
    ws[s['sel']] = ALL
    cp(inp_src, ws[s['sel']], number_format='General', shrink_to_fit=True)
    if s['merge']:
        a, b = s['merge'].split(':')
        cr = xlmod.CellRange(s['merge'])
        for c in range(cr.min_col, cr.max_col + 1):
            cp(inp_src, ws.cell(cr.min_row, c), number_format='General', shrink_to_fit=True)
        ws.merge_cells(s['merge'])
    k, crit = s['k'], s['crit']
    sel = '$' + re.sub(r'(\d+)', r'$\1', s['sel'])
    ws[k] = f'=IF(OR({sel}="",{sel}="{ALL}"),0,IFERROR(MATCH({sel},公司表,0),-1))'
    ws[crit] = f'=IF({k}=0,">=0","="&{k})'
    setname(wb, s['kname'], f"{name}!${re.sub(r'(\d+)', r'$\1', k)}")
    setname(wb, s['cname'], f"{name}!${re.sub(r'(\d+)', r'$\1', crit)}")
    ws[s['note']] = (f'=IF({s["kname"]}=-1,"※这个公司不在【基础资料】的公司清单里，下面都是 0",'
                     f'IF({s["kname"]}=0,"全部公司：全集团所有账户合计（选一家公司只看这家的账户和流水）",'
                     f'"只看「"&{sel}&"」的账户和流水（按账户的所属公司）"))')
    cr = xlmod.CellRange(s['note_merge'])
    for r in range(cr.min_row, cr.max_row + 1):
        for c in range(cr.min_col, cr.max_col + 1):
            cp(note_src, ws.cell(r, c), wrap_text=True, vertical='center')
    ws.merge_cells(s['note_merge'])
    dv = DataValidation(type='list', formula1='公司选项', allow_blank=True, showErrorMessage=False)
    dv.add(s['sel'])
    ws.add_data_validation(dv)
    a, b = s['hide']
    for c in range(xlmod.CI(a), xlmod.CI(b) + 1):
        ws.column_dimensions[CL(c)].hidden = True


def filtered_list(ws, list_col, r1, r2, helper_col, kname):
    """账户清单只列选的公司的账户：helper 列累计符合的个数，清单第 j 行＝累计第一次到 j 的那个账户。"""
    ws[f'{helper_col}{r1 - 1}'] = '累计'
    for r in range(r1, r2 + 1):
        j = f'ROWS(${helper_col}${r1}:{helper_col}{r})'
        ws[f'{helper_col}{r}'] = (f'=N({helper_col}{r - 1})+IF(AND(INDEX(账户表,{j})<>"",'
                                  f'OR({kname}=0,INDEX(账户公司序,{j})={kname})),1,0)')
        ws[f'{list_col}{r}'] = (f'=IFERROR(INDEX(账户表,MATCH(ROWS(${list_col}${r1}:{list_col}{r}),'
                                f'${helper_col}${r1}:${helper_col}${r2},0)),"")')


def fix_tail(ws, col, r1, r2):
    """「INDEX(基础资料!$U$5:$U$204,…):基础资料!$I$204」这种用 INDEX 组的范围，冒号后面那半 xlmod 认不出来、没跟着插列改，
    这里补成 $U$204（收/支类别的「属性」现在在 U 列）。"""
    n = 0
    for r in range(r1, r2 + 1):
        f = ws[f'{col}{r}'].value
        assert f.count('):基础资料!$I$204,') == 1 and 'INDEX(基础资料!$U$5:$U$204,' in f, (ws.title, r, f)
        ws[f'{col}{r}'] = f.replace('):基础资料!$I$204,', '):基础资料!$U$204,')
        n += 1
    return n


def huibao(wb):
    ws = wb['汇报表']
    assert str(ws['A8'].value) == '=IF(基础资料!$B$5="","",基础资料!$B$5)', ws['A8'].value
    assert str(ws['B43'].value) == '=IF(基础资料!$B$5="","",基础资料!$B$5)' and ws['K43'].value == ws['B43'].value
    assert ws['BQ8'].value is None and ws['BR3'].value is None
    selector(wb, '汇报表')
    filtered_list(ws, 'A', 8, 37, 'BQ', '日报公司序')
    for i in range(30):
        ws[f'B{43 + i}'] = f'=IF($A{8 + i}="","",$A{8 + i})'
        ws[f'K{43 + i}'] = f'=IF($A{8 + i}="","",$A{8 + i})'
    a2 = str(ws['A2'].value)
    assert a2.endswith('不混进本月收入和本月支出。'), a2
    ws['A2'] = a2 + '上面「公司」选一家公司时，三块都只列这家公司的账户（按账户的所属公司）；空着或选「全部公司」列全部账户。'


def yuedu(wb):
    ws = wb['月度汇报表']
    assert str(ws['A3'].value) == '一、按月汇总' and str(ws['A20'].value) == '报表月份' and str(ws['A22'].value) == '=IF(基础资料!$B$5="","",基础资料!$B$5)'
    ins_rows(wb, ws, 3, 1)
    ws.row_dimensions[3].height = 26
    selector(wb, '月度汇报表')
    assert str(ws['A6'].value) == '=DATE(管理年度,1,1)' and str(ws['A18'].value) == '全年合计' and ws['B21'].value is not None
    for m in range(1, 13):
        r = 5 + m
        for col in 'BCEF':
            f = ws[f'{col}{r}'].value
            assert f.startswith('=ROUND(SUMIFS(流水') and '流水公司序' not in f, f
            ws[f'{col}{r}'] = add_crit(f, '月报公司条件')
        g = ws[f'G{r}'].value
        assert g.startswith('=ROUND(SUMIFS(账户期初,账户启用,'), g
        ws[f'G{r}'] = add_crit(g, '月报公司条件', with_open=True)
        ws[f'I{r}'] = (f'=ROUND(SUMIFS(流水收入,流水公司间,1,流水公司序,月报公司条件,流水月份,(管理年度*100+{m}))'
                       f'-SUMIFS(流水支出,流水公司间,1,流水公司序,月报公司条件,流水月份,(管理年度*100+{m})),2)')
        h = ws[f'H{r}'].value
        assert h == f'=IF(ROUND($E{r}-$F{r},2)=0,"","※内部转入比转出多 "&TEXT($E{r}-$F{r},"#,##0.00")&"，有一头没录")', h
        ws[f'H{r}'] = (f'=IF(月报公司序<=0,{h[1:]},IF(ROUND($E{r}-$F{r}-$I{r},2)<>0,'
                       f'"※本公司账户之间互转差 "&TEXT($E{r}-$F{r}-$I{r},"#,##0.00")&"，有一头没录",'
                       f'IF(ROUND($I{r},2)=0,"","跟其他公司："&IF($I{r}>0,"净转入 ","净转出 ")&TEXT(ABS($I{r}),"#,##0.00"))))')
    ws['I5'] = '公司间净转入'
    filtered_list(ws, 'A', 23, 52, 'J', '月报公司序')
    a2 = str(ws['A2'].value)
    assert a2.endswith('就是公司手上的钱。'), a2
    ws['A2'] = (a2 + '上面「公司」选一家公司时，一、二两块都只算这家公司的账户和流水；跟其他公司之间的划转算在这家公司的'
                '内部转入/内部转出里（两边不相等是正常的，说明列写净转入/净转出多少）。')
    ws.row_dimensions[2].height = 52


def fenlei(wb):
    ws = wb['收支分类报表']
    assert ws['A3'].value is None and str(ws['A9'].value) == '内部转账净额不为 0 就是有一头没录，去【数据录入】核对列看。'
    selector(wb, '收支分类报表')
    ws.row_dimensions[3].height = 26
    n = 0
    for r in range(12, 52):
        for c in range(3, 15):
            cell = ws.cell(r, c)
            f = cell.value
            assert f.startswith('=IF($A') and 'SUMIFS(流水收入,流水类别' in f, f
            cell.value = add_crit(f, '分类公司条件')
            n += 1
    assert n == 480
    ws['A9'] = ('=IF(分类公司序<=0,"内部转账净额不为 0 就是有一头没录，去【数据录入】核对列看。",'
                '"选了一家公司：内部转账净额里有跟其他公司之间的划转（转进来是正、转出去是负），不是 0 是正常的；有没有漏录看【核对表】。")')


def shouzhi(wb):
    ws = wb['收支报表']
    assert str(ws['B3'].value) == '收支盈亏' and str(ws['B6'].value) == '未列示（自动补差，别删）'
    ins_rows(wb, ws, 3, 1)
    ws.row_dimensions[3].height = 26
    selector(wb, '收支报表')
    n = 0
    for row in ws.iter_rows(min_row=4, max_row=136, min_col=3, max_col=14):
        for cell in row:
            f = cell.value
            if isinstance(f, str) and ('SUMIFS(流水收入' in f or 'SUMIFS(流水支出' in f):
                cell.value = add_crit(f, '报表公司条件')
                n += 1
    assert n == 12 * (1 + 41 + 1 + 40 + 1 + 40), n
    # 未列示（自动补差）：原来 E7:N7、D52:N52 的 SUM 从别的月份起算，多个月有数时会错，改成每个月自己那一列
    assert str(ws['B7'].value) == '未列示（自动补差，别删）' and str(ws['B52'].value) == '未列示（自动补差，别删）'
    for c in range(3, 15):
        L = CL(c)
        ws[f'{L}7'] = f'=ROUND({L}5-SUM({L}8:INDEX({L}:{L},ROW($B$50)-2)),2)'
        ws[f'{L}52'] = f'=ROUND({L}50-SUM({L}53:INDEX({L}:{L},ROW($B$94)-2)),2)'
    assert fix_tail(ws, 'B', 54, 92) == 39
    a2 = str(ws['A2'].value)
    assert a2.endswith('属正常。'), a2
    ws['A2'] = a2 + '上面「公司」选一家公司时，只算这家公司的账户的流水。'
    ws.row_dimensions[2].height = 44


def shiduan(wb):
    ws = wb['任意时间段收支报表']
    assert str(ws['A3'].value) == '开始日期' and ws['I3'].value is None and str(ws['F7'].value) == '未列示（自动补差，别删）'
    selector(wb, '任意时间段收支报表')
    for a in ('D3', 'F3', 'D4', 'F4'):
        f = ws[a].value
        assert 'SUMIFS(流水' in f or 'COUNTIFS(流水日期' in f, (a, f)
        ws[a] = add_crit(f, '时段公司条件')
    c8 = ws['C8'].value
    assert isinstance(c8, ArrayFormula), c8
    ws['C8'] = add_crit(c8.text, '时段公司条件')         # 原来是单格数组公式，换成一般公式
    for r in range(8, 49):
        for col in 'CGK':
            if col == 'C' and r == 8:
                continue
            f = ws[f'{col}{r}'].value
            assert 'SUMIFS(流水' in f and '时段公司条件' not in f, f
            ws[f'{col}{r}'] = add_crit(f, '时段公司条件')
    assert fix_tail(ws, 'F', 9, 48) == 40
    a2 = str(ws['A2'].value)
    assert a2.startswith('左边按客户'), a2
    ws['A2'] = a2 + '上面「公司」选一家公司时，只算这家公司的账户的流水（内部转账净额里有跟其他公司之间的划转）。'


# ---------------------------------------------------------------- 5. 核对表
def hedui(wb):
    ws = wb['核对表']
    assert str(ws['C11'].value) == '账户子表张数 = 账户档案里的账户数' and str(ws['C14'].value) == '账户档案里的红字（※）'
    assert str(ws['C15'].value) == '内部转账净额（收 − 支，应该是 0）' and str(ws['C25'].value) == '本年经营净额（收入 − 支出，不含内部转账）'
    assert str(ws['A27'].value) == '勾稽通过'
    ins_rows(wb, ws, 12, 1, style_from=11)         # 8 各公司加起来＝合计（勾稽）
    ins_rows(wb, ws, 16, 3, style_from=15)         # 12 公司清单红字、13 没选所属公司、14 公司不一样
    ins_rows(wb, ws, 20, 1, style_from=19)         # 16 公司之间划转
    ins_rows(wb, ws, 31, 1, style_from=30)         # 27 各报表选的公司（提示）
    assert str(ws['C11'].value) == '账户子表张数 = 账户档案里的账户数' and str(ws['C15'].value) == '账户档案里的红字（※）'
    assert str(ws['C19'].value) == '内部转账净额（收 − 支，应该是 0）' and str(ws['C30'].value) == '本年经营净额（收入 − 支出，不含内部转账）'
    assert str(ws['A33'].value) == '勾稽通过'
    yr = '流水月份,">="&管理年度*100+1,流水月份,"<="&管理年度*100+12'
    ws['F5'] = '按【收支分类报表】上面选的公司算。' + str(ws['F5'].value)
    ws['D5'] = (f'=ROUND((分类收入合计-分类支出合计+分类转账净额)-(SUMIFS(流水收入,流水公司序,分类公司条件,{yr})'
                f'-SUMIFS(流水支出,流水公司序,分类公司条件,{yr})),2)')
    ws['C6'] = '收支报表、月度汇报表的全年收入 = 直接从流水算'
    ws['D6'] = (f'=ROUND(ABS(报表收入总额-SUMIFS(流水收入,流水公司序,报表公司条件,{yr},流水属性,"<>内部转账"))'
                f'+ABS(月报收入合计-SUMIFS(流水收入,流水公司序,月报公司条件,{yr},流水属性,"<>内部转账")),2)')
    ws['F6'] = '两张表各按自己上面选的公司，跟流水直接算的比，都要一致（两张表选的公司不一样时，两张表的数本来就不一样）。'
    ws['C7'] = '收支报表、月度汇报表的全年支出 = 直接从流水算'
    ws['D7'] = (f'=ROUND(ABS(报表支出总额-SUMIFS(流水支出,流水公司序,报表公司条件,{yr},流水属性,"<>内部转账"))'
                f'+ABS(月报支出合计-SUMIFS(流水支出,流水公司序,月报公司条件,{yr},流水属性,"<>内部转账")),2)')
    d8 = ws['D8'].value
    assert d8 == ('=ROUND(日报期末合计-(SUMIFS(账户期初,账户启用,"<="&汇报表!$E$3,账户启用,"<>")+SUMIFS(账户期初,账户启用,"")'
                  '+SUMIFS(流水收入,流水日期,"<="&汇报表!$E$3)-SUMIFS(流水支出,流水日期,"<="&汇报表!$E$3)),2)'), d8
    ws['D8'] = add_crit(d8, '日报公司条件', with_open=True)
    ws['F8'] = '按【汇报表】上面选的公司算。' + str(ws['F8'].value)
    d9 = ws['D9'].value
    assert d9.startswith('=ROUND(汇报表!$Q$73-(SUMIFS(账户期初,账户启用,'), d9
    ws['D9'] = add_crit(d9, '日报公司条件', with_open=True)
    ws['F9'] = '按【汇报表】上面选的公司算。' + str(ws['F9'].value)
    d10 = ws['D10'].value
    assert d10 == '=ROUND((月报收入合计-月报支出合计+月报转入合计-月报转出合计)-(SUM(流水收入)-SUM(流水支出)),2)', d10
    ws['D10'] = ('=ROUND((月报收入合计-月报支出合计+月报转入合计-月报转出合计)'
                 '-(SUMIFS(流水收入,流水公司序,月报公司条件)-SUMIFS(流水支出,流水公司序,月报公司条件)),2)')
    ws['F10'] = '按【月度汇报表】上面选的公司算。' + str(ws['F10'].value)
    for r, kind, text, f, note in (
            (12, '勾稽', '各公司加起来 = 全部公司合计（【基础资料】二、公司清单）',
             '=ROUND(' + '+'.join(f'ABS(SUM(基础资料!{c}5:{c}25)-基础资料!{c}26)' for c in 'LMNOPQ') + ',2)',
             '每家公司的数加上「没选所属公司的账户」那一行，要等于最下面的全部公司合计。'),
            (16, '待办', '公司清单里的红字（※）', '=COUNTIF(基础资料!$R$5:$R$26,"※*")',
             '公司名称重复、名称里有 * ? ~、有账户没选所属公司。'),
            (17, '待办', '没选所属公司（或所属公司不在清单里）的账户数', '=COUNTIFS(账户表,"<>",账户公司序,0)',
             '这些账户的流水只算在「全部公司」里，每家公司的报表都不算。去【基础资料】账户档案选「所属公司」。'),
            (18, '待办', '流水的「公司」跟账户的所属公司不一样的笔数', '=COUNTIF(流水核对,"※「公司」*")',
             '「公司」列跟着账户自动带，被手改了才会不一样：改回公式（从上一行往下拉），或者换成对的账户。'),
            (20, '待办', '公司之间划转：转入合计 − 转出合计（应该是 0）',
             '=ROUND(SUMIFS(流水收入,流水公司间,1)-SUMIFS(流水支出,流水公司间,1),2)',
             '两家公司的账户互转也要两头都录、写清楚对方账户。不为 0 就是有一头没录，或者对方账户写错了。')):
        ws[f'B{r}'], ws[f'C{r}'], ws[f'D{r}'], ws[f'F{r}'] = kind, text, f, note
        ws[f'E{r}'] = (f'=IF(ROUND(N($D{r}),2)=0,"✓ 通过","✗ 算不平")' if kind == '勾稽'
                       else f'=IF(ROUND(N($D{r}),2)=0,"✓ 没有","△ 有")')
    d27 = ws['D27'].value
    assert d27.endswith('SUMPRODUCT((客户表<>"")*(COUNTIF(客户表,客户表&"")>1))'), d27
    ws['D27'] = d27 + '+SUMPRODUCT((公司表<>"")*(COUNTIF(公司表,公司表&"")>1))'
    ws['C27'] = '账户名 / 类别 / 客户 / 公司 清单里的重复项'
    assert str(ws['C24'].value) == '收支报表 · 收入「未列示」全年金额' and str(ws['D24'].value) == '=ROUND(收支报表!$O$7,2)', ws['D24'].value
    ws['F24'] = '按【收支报表】上面选的公司算。' + str(ws['F24'].value)
    assert str(ws['D25'].value) == '=ROUND(收支报表!$O$52,2)', ws['D25'].value
    sels = [('汇报表', '汇报表!$K$3'), ('月度汇报表', '月度汇报表!$B$3'), ('收支分类报表', '收支分类报表!$B$3'),
            ('收支报表', '收支报表!$B$3'), ('任意时间段', '任意时间段收支报表!$J$3')]
    ws['B31'], ws['C31'] = '提示', '各报表现在选的公司（没选全部公司的张数）'
    ws['D31'] = '=' + '+'.join(f'IF(OR({a}="",{a}="{ALL}"),0,1)' for _, a in sels) + '&" 张"'
    ws['E31'] = '—'
    ws['F31'] = '="' + '；'.join(f'{n}："&IF({a}="","{ALL}",{a})&"' for n, a in sels) + '"'
    for r in range(5, 32):
        ws[f'A{r}'] = r - 4
    assert str(ws['D33'].value) == '=COUNTIF($E$5:$E$30,"✓ 通过")&" / 7"', ws['D33'].value
    ws['D33'] = '=COUNTIF($E$5:$E$31,"✓ 通过")&" / "&COUNTIF($B$5:$B$31,"勾稽")'
    ws['F33'] = '=COUNTIF($E$5:$E$31,"△ 有")&" 项没填齐"'
    a2 = str(ws['A2'].value)
    assert a2.startswith('【勾稽】是算法自检'), a2
    ws['A2'] = a2 + '按报表算的几项，跟着那张报表上面选的公司。'
    ws.row_dimensions[2].height = 30


# ---------------------------------------------------------------- 6. 使用说明
def shuoming(wb):
    ws = wb['使用说明']
    assert str(ws['A3'].value) == '一、两步就能用起来' and str(ws['A5'].value) == '第 2 步' and str(ws['A7'].value) == '二、账户之间互转怎么录'
    assert str(ws['A13'].value) == '三、界面说明' and str(ws['A20'].value) == '账户子表' and str(ws['A22'].value) == '四、加东西怎么加'
    assert str(ws['A23'].value) == '加一个账户' and str(ws['A26'].value) == '行数'
    ins_rows(wb, ws, 6, 1, style_from=5)
    ins_rows(wb, ws, 13, 1, style_from=12)
    ins_rows(wb, ws, 17, 1, style_from=17)
    ins_rows(wb, ws, 26, 1, style_from=26)
    for a, b in (('C6', 'D6'), ('C13', 'D13'), ('C17', 'D17'), ('C26', 'D26')):
        ws.merge_cells(f'{a}:{b}')
    t = ws['A1'].value
    ws['A1'] = '资金日报表 · 混合录入版（集团多公司）｜ 使用说明（单币种：人民币）'
    ws['A3'] = '一、三步就能用起来'
    ws['A4'], ws['B4'] = '第 1 步', '【基础资料】二、公司清单'
    ws['C4'] = '把集团里的公司一家一行写上（写简称就行，名称不能重复）。'
    ws['A5'], ws['B5'] = '第 2 步', '【基础资料】一、账户档案'
    ws['C5'] = '把账户档案改成你们真实的账户：账户名称、所属公司、类型、期初余额。收支类别、客户、供应商、项目也在这一页维护。'
    ws['A6'], ws['B6'] = '第 3 步', '【数据录入】'
    ws['C6'] = '每天在这一张录。选账户 →「公司」自动带出来、余额自动结；收入和支出分两列，只填一个。其余所有表全自动。'
    assert str(ws['A12'].value) == '净额应该是 0'
    ws['A13'], ws['B13'] = '跨公司划转', '两家公司的账户互转'
    ws['C13'] = ('一样录两行、类别选「内部转账」、写对方账户。报表选「全部公司」时两头抵掉；选一家公司时，'
                 '跟别家公司之间的划转算这家公司的内部转入 / 内部转出，两边不相等是正常的（【月度汇报表】说明列写净转入 / 净转出多少）。')
    assert str(ws['A16'].value) == '表名'
    ws['A17'], ws['B17'] = '公司选择', '每张报表上面的「公司」格'
    ws['C17'] = ('选「全部公司」（或空着）看全集团合计；选一家公司，只算这家公司的账户和流水（按账户的所属公司）。'
                 '五张报表各选各的。【基础资料】二、公司清单列出每家公司的期初、收支、当前余额，最下面一行是全部公司合计。')
    assert str(ws['A23'].value) == '账户子表'
    ws['C23'] = ('自动从【数据录入】拆，不用填。B2 是拆分依据，D2 是这个账户的所属公司；'
                 '第 3 行最后的「核对」查这个账户的流水公司都一致、下面明细加起来等于上面的汇总。')
    assert str(ws['A25'].value) == '四、加东西怎么加'
    ws['A26'], ws['B26'] = '加一家公司', '一步'
    ws['C26'] = '【基础资料】二、公司清单接着写一行，再在账户档案里把这家公司的账户「所属公司」选上。最多 20 家。'
    assert str(ws['A27'].value) == '加一个账户'
    c27 = str(ws['C27'].value)
    assert c27.startswith('① 在【基础资料】账户档案下一空行填写名称、类型、期初余额（没有余额填0）、启用日期；第15个账户填B19:E19，'), c27
    c27 = c27.replace('填写名称、类型、期初余额（没有余额填0）、启用日期；第15个账户填B19:E19，',
                      '填写名称、所属公司、类型、期初余额（没有余额填0）、启用日期；第15个账户填B19:F19，')
    assert '名称不可重复' in c27
    c27 = c27.replace('名称不可重复', '名称不可重复（不同公司的账户也不能同名）', 1)
    ws['C27'] = c27
    assert str(ws['A30'].value) == '行数'
    c30 = str(ws['C30'].value)
    assert c30.startswith('流水预留 5000 行、账户 30 个、'), c30
    ws['C30'] = c30.replace('账户 30 个、', '账户 30 个（全部公司合计）、公司 20 家、')
    for r, h in ((4, 25), (5, 32), (6, 32), (13, 48), (17, 48), (23, 32), (26, 25)):
        ws.row_dimensions[r].height = h


# ---------------------------------------------------------------- 全部
def apply(wb, sample=True, extra=True):
    """sample：示范资料填三家公司；extra：示范资料再加两行跨公司划转（sample=True 才有）。"""
    keep_styles(wb)
    wb['汇报表'].freeze_panes = 'C8'       # 原檔的 topLeftCell 是捲动位置（C18、C91），先改回真正的冻结格
    wb['收支报表'].freeze_panes = 'C6'
    jichu(wb, sample)
    shuju(wb, sample and extra)
    for n in SUBS:
        subsheet(wb, n)
    huibao(wb)
    yuedu(wb)
    fenlei(wb)
    shouzhi(wb)
    shiduan(wb)
    hedui(wb)
    shuoming(wb)
    assert name_ref(wb, '账户期初') == '基础资料!$E$5:$E$34' and name_ref(wb, '类别表') == '基础资料!$T$5:$T$44'
    assert name_ref(wb, '流水账户') == '数据录入!$D$5:$D$5004' and name_ref(wb, '流水核对') == '数据录入!$Q$5:$Q$5004'
    assert name_ref(wb, '月报收入合计') == '月度汇报表!$B$18' and name_ref(wb, '报表收入总额') == '收支报表!$O$5'
    assert name_ref(wb, '非账户表数') == '基础资料!$AD$7' and name_ref(wb, '管理年度') == '基础资料!$AD$5'
