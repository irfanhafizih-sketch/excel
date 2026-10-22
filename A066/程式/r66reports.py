"""A066 second revision, part 4: the report sheets. Each function handles one sheet; run_all() calls them in order."""
import re
from copy import copy

from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI

import xlmod
from r66common import (setc, copy_style, esc, add_name, list_dv, expr_rule, link, F_IN, F_AUTO, F_GRAY, F_BOLD, F_LINK,
                       FILL_INPUT, A_C, A_CW, A_L, A_LW, A_R, UNLOCK, MONEY, BORDER)

ACCT = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($AB{r},"~","~~"),"*","~*"),"?","~?")'


def _fill_down(ws, ref, last, first=None):
    """copy the formula of `ref` down to row `last` (relative refs follow)"""
    m = re.match(r'([A-Z]+)(\d+)', ref)
    col, r0 = m.group(1), int(m.group(2))
    f = ws[ref].value
    for r in range(first or r0 + 1, last + 1):
        ws[f'{col}{r}'] = Translator(f, ref).translate_formula(f'{col}{r}')


def _style_like(ws, src, dst):
    copy_style(ws[src], ws[dst])


# --------------------------------------------------------------------------------------------------------------------
# 资金报表: 本期收入 / 支出 without the money moved between our own accounts; transfers in their own two columns;
# money in and money out counted gross (a negative 支出 is money coming in)
# --------------------------------------------------------------------------------------------------------------------
def zijin(wb):
    ws = wb['资金报表']
    d1, d2 = '$B$5', '$D$5'
    win = f'收_日期,">="&{d1},收_日期,"<="&{d2}'
    yr = '收_日期,">="&$AA$4,收_日期,"<="&$AA$5'
    for r in range(5, 45):
        a = ACCT.format(r=r)
        own = f'收_账户,{a}'
        opp = f'收_对方账户,{a}'
        ws[f'AG{r}'] = f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流入,{own},收_归类,"<>内部转账",{win}),2))'
        ws[f'AH{r}'] = f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流出,{own},收_归类,"<>内部转账",{win}),2))'
        ws[f'BH{r}'] = (f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流入,{own},收_归类,"内部转账",{win})'
                        f'+SUMIFS(收_流出,{opp},收_归类,"内部转账",{win}),2))')
        ws[f'BI{r}'] = (f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流出,{own},收_归类,"内部转账",{win})'
                        f'+SUMIFS(收_流入,{opp},收_归类,"内部转账",{win}),2))')
        ws[f'AI{r}'] = f'=ROUND(AF{r}+AG{r}+BH{r}-AH{r}-BI{r},2)'
        ws[f'AX{r}'] = f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流入,{own},收_归类,"<>内部转账",{yr}),2))'
        ws[f'AY{r}'] = f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流出,{own},收_归类,"<>内部转账",{yr}),2))'
        ws[f'BJ{r}'] = (f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流入,{own},收_归类,"内部转账",{yr})'
                        f'+SUMIFS(收_流出,{opp},收_归类,"内部转账",{yr}),2))')
        ws[f'BK{r}'] = (f'=IF($AB{r}="",0,ROUND(SUMIFS(收_流出,{own},收_归类,"内部转账",{yr})'
                        f'+SUMIFS(收_流入,{opp},收_归类,"内部转账",{yr}),2))')
    ws['BH4'], ws['BI4'], ws['BJ4'], ws['BK4'] = '转入', '转出', '全年转入', '全年转出'
    # ① table: A 账户 B 类型 C 所属人 D 期初 E 收入 F 转入 G 支出 H 转出 I 期末 J 笔数 K 说明
    hdr = ws['E8']
    heads = {'D8': '期初余额\n（起日前一天）', 'E8': '本期收入\n（不含账户互转）', 'F8': '互转转入\n（别的账户转进来）',
             'G8': '本期支出\n（不含账户互转）', 'H8': '互转转出\n（转到别的账户）', 'I8': '期末余额', 'J8': '本期笔数',
             'K8': '说明'}
    for ref, t in heads.items():
        setc(ws, ref, t, style_of=hdr)
    data_rows = list(range(9, 15)) + list(range(16, 20)) + list(range(21, 29))
    num = ws['E9']
    txt = ws['I9']
    old_notes = {r: ws[f'I{r}'].value for r in (15, 20, 29)}
    txt_style = {r: copy(ws[f'I{r}']._style) for r in (15, 20, 29, 30, 31)}
    for r in data_rows:
        src = {'D': 'AF', 'E': 'AG', 'F': 'BH', 'G': 'AH', 'H': 'BI', 'I': 'AI', 'J': 'AJ'}
        for c, h in src.items():
            ws[f'{c}{r}'] = f'=IF($Z{r}=0,"",INDEX(${h}$5:${h}$44,$Z{r}))'
            copy_style(num, ws[f'{c}{r}'])
        ws[f'J{r}'].number_format = '0'
        ws[f'K{r}'] = (f'=IF($Z{r}=0,"",IF(B{r}="专户",IF(ROUND(I{r},2)<>0,"⚠ 专户有钱没付出去或漏记一边","专户余额为 0 ✓"),'
                       f'IF(B{r}="个人户",IF(I{r}<0,"他替公司垫的钱（公司还了多少看【个人往来】）",IF(I{r}>0,"他手上有公司的钱","")),'
                       f'IF(I{r}<0,"⚠ 余额是负数：漏记收入或记错账户？",""))))')
        copy_style(txt, ws[f'K{r}'])
    for r, g in ((15, 1), (20, 2), (29, 3)):
        sub = ws[f'D{r}']
        for c, h in {'D': 'AF', 'E': 'AG', 'F': 'BH', 'G': 'AH', 'H': 'BI', 'I': 'AI', 'J': 'AJ'}.items():
            ws[f'{c}{r}'] = f'=SUMIFS(${h}$5:${h}$44,$AE$5:$AE$44,{g})'
            copy_style(sub, ws[f'{c}{r}'])
        ws[f'J{r}'].number_format = '0'
        old = old_notes[r]
        ws[f'K{r}'] = old.replace('G20', 'I20') if isinstance(old, str) else old
        ws[f'K{r}']._style = copy(txt_style[r])
    tot = ws['D30']
    for c, h in {'D': 'AF', 'E': 'AG', 'F': 'BH', 'G': 'AH', 'H': 'BI', 'I': 'AI', 'J': 'AJ'}.items():
        ws[f'{c}30'] = f'=SUM(${h}$5:${h}$44)'
        copy_style(tot, ws[f'{c}30'])
    ws['J30'].number_format = '0'
    ws['K30'] = '=IF(ROUND(I15+I20+I29-I30,2)<>0,"⚠ 有账户类型不是 银行/现金/专户/个人户","＝ 银行＋现金 ＋ 专户 ＋ 个人户")'
    ws['K30']._style = copy(txt_style[30])
    ws['A31'] = '其中：账户之间互转（核对）'
    ws['E31'] = None
    ws['F31'] = '=F30'
    ws['G31'] = None
    ws['H31'] = '=H30'
    copy_style(ws['E31'], ws['F31'])
    copy_style(ws['E31'], ws['H31'])
    ws['K31'] = ('=IF(ROUND(F30-H30,2)=0,"内部转账一转一收：转入合计＝转出合计 ✓（不是真的收支，②③都不算）",'
                 '"⚠ 转入、转出对不上：有内部转账的对方账户不对，看【数据校验】")')
    ws['K31']._style = copy(txt_style[31])
    ws['I31'] = None
    for r in range(9, 32):
        ws[f'K{r}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
    # the old 说明 column I is now 期末: number style
    for r in data_rows:
        copy_style(num, ws[f'I{r}'])
    for r in (15, 20, 29, 30):
        copy_style(ws[f'D{r}'], ws[f'I{r}'])
    ws.unmerge_cells('A7:I7')
    ws['A7'] = ('① 各账户本期收支（收入、支出不含账户之间互转的钱，互转单独两列；支出栏记的负数（退款、借进来）算收入；'
                '期初＝起日前一天的余额）')
    ws.merge_cells('A7:K7')
    # conditional format of the old 说明 column → K
    _move_cf(ws, 'I9:I31', 'K9:K31', 'I9', 'K9')
    for c, w in {'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 14, 'J': 8, 'K': 40}.items():
        if ws.column_dimensions[c].width is None or ws.column_dimensions[c].width < w:
            ws.column_dimensions[c].width = w
    # ④ year report: 全年收入 / 支出 gross without transfers, 全年转入 / 转出 in R / S
    setc(ws, 'P123', '全年收入\n（不含互转）', style_of=ws['P123'])
    setc(ws, 'Q123', '全年支出\n（不含互转）', style_of=ws['Q123'])
    setc(ws, 'R123', '全年互转转入', style_of=ws['Q123'])
    setc(ws, 'S123', '全年互转转出', style_of=ws['Q123'])
    for r in list(range(124, 130)) + list(range(131, 135)) + list(range(136, 144)):
        for c, h in (('R', 'BJ'), ('S', 'BK')):
            ws[f'{c}{r}'] = f'=IF($Z{r}=0,"",INDEX(${h}$5:${h}$44,$Z{r}))'
            copy_style(ws[f'Q{r}'], ws[f'{c}{r}'])
    for r, g in ((130, 1), (135, 2), (144, 3)):
        for c, h in (('R', 'BJ'), ('S', 'BK')):
            ws[f'{c}{r}'] = f'=SUMIFS(${h}$5:${h}$44,$AE$5:$AE$44,{g})'
            copy_style(ws[f'Q{r}'], ws[f'{c}{r}'])
    for c, h in (('R', 'BJ'), ('S', 'BK')):
        ws[f'{c}145'] = f'=SUM(${h}$5:${h}$44)'
        copy_style(ws['Q145'], ws[f'{c}145'])
    ws['A146'] = '其中：账户之间互转（全年转入＝全年转出）'
    ws['P146'] = None
    ws['R146'] = '=R145'
    ws['S146'] = '=S145'
    copy_style(ws['Q146'], ws['R146'])
    copy_style(ws['Q146'], ws['S146'])
    for c in ('R', 'S'):
        ws.column_dimensions[c].width = 13
    a2 = ws['A2'].value
    ws['A2'] = a2.replace('账户之间倒钱（内部转账）在①里转出、转入两边各算一次，②③不算收支。',
                          '账户之间倒钱（内部转账）不算收入、支出，单独列在①「互转转入」「互转转出」两列（④是全年的互转），'
                          '②③也不算；支出栏记的负数（退款、借进来的钱）按实际方向算成收入。')
    ws.print_area = 'A1:S204'


def _move_cf(ws, old_sqref, new_sqref, old_anchor, new_anchor):
    from openpyxl.formatting.formatting import ConditionalFormattingList
    new = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        sq = str(cf.sqref)
        for rule in cf.rules:
            if sq == old_sqref:
                rule.formula = [f.replace(old_anchor, new_anchor) for f in rule.formula]
                new.add(new_sqref, rule)
            else:
                new.add(sq, rule)
    ws.conditional_formatting = new


# --------------------------------------------------------------------------------------------------------------------
# 账户明细: the summary splits off the transfers; every row shows money in / out in its real direction
# --------------------------------------------------------------------------------------------------------------------
def zhanghu(wb):
    ws = wb['账户明细']
    win = '收_日期,">="&$E$4,收_日期,"<="&$G$4'
    a = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($AA$3,"~","~~"),"*","~*"),"?","~?")'
    hdr, val = ws['E5'], ws['E6']
    heads = {'D5': '期初余额（起日前一天）', 'E5': '本期收入\n（不含互转）', 'F5': '互转转入', 'G5': '本期支出\n（不含互转）',
             'H5': '互转转出', 'I5': '期末余额', 'J5': '笔数'}
    for ref, t in heads.items():
        setc(ws, ref, t, style_of=hdr)
    ws['E6'] = (f'=ROUND(IF($AA$3="",SUMIFS(收_流入,收_归类,"<>内部转账",{win}),'
                f'SUMIFS(收_流入,收_账户,{a},收_归类,"<>内部转账",{win})),2)')
    ws['G6'] = (f'=ROUND(IF($AA$3="",SUMIFS(收_流出,收_归类,"<>内部转账",{win}),'
                f'SUMIFS(收_流出,收_账户,{a},收_归类,"<>内部转账",{win})),2)')
    ws['F6'] = (f'=ROUND(IF($AA$3="",SUMIFS(收_流入,收_归类,"内部转账",{win})+SUMIFS(收_流出,收_归类,"内部转账",{win}),'
                f'SUMIFS(收_流入,收_账户,{a},收_归类,"内部转账",{win})+SUMIFS(收_流出,收_对方账户,{a},收_归类,"内部转账",{win})),2)')
    ws['H6'] = (f'=ROUND(IF($AA$3="",SUMIFS(收_流入,收_归类,"内部转账",{win})+SUMIFS(收_流出,收_归类,"内部转账",{win}),'
                f'SUMIFS(收_流出,收_账户,{a},收_归类,"内部转账",{win})+SUMIFS(收_流入,收_对方账户,{a},收_归类,"内部转账",{win})),2)')
    ws['I6'] = '=ROUND(D6+E6+F6-G6-H6,2)'
    ws['J6'] = '=$Z$8'
    for c in 'EFGHIJ':
        copy_style(val, ws[f'{c}6'])
    ws['J6'].number_format = '0'
    ws['A7'] = ws['A7'].value.replace('$G$6', '$I$6')
    for r in range(9, 1509):
        ws[f'E{r}'] = (f'=IF($Y{r}=0,"",IF($W{r}=1,INDEX(收_流出,$Y{r}),IF($V{r}=1,INDEX(收_流入,$Y{r})+INDEX(收_流出,$Y{r}),'
                       f'INDEX(收_流入,$Y{r}))))')
        ws[f'F{r}'] = (f'=IF($Y{r}=0,"",IF($W{r}=1,INDEX(收_流入,$Y{r}),IF($V{r}=1,INDEX(收_流入,$Y{r})+INDEX(收_流出,$Y{r}),'
                       f'INDEX(收_流出,$Y{r}))))')
    a2 = ws['A2'].value
    ws['A2'] = a2 + ('（上面汇总：收入、支出不含账户之间互转，互转单独列「互转转入」「互转转出」；下面每一笔按钱实际进出显示，'
                     '支出栏记的负数显示成收入。）')


# --------------------------------------------------------------------------------------------------------------------
# 个人往来: 垫付 / 替公司收 gross (a refund into his card is money in, not a smaller 垫付); transfers split into
# 转出 / 转入; 借款分年 shows the last 8 years up to 止 (was cut at 2030)
# --------------------------------------------------------------------------------------------------------------------
def geren(wb):
    ws = wb['个人往来']
    assert ws['J14'].value.startswith('本期内部转账') and ws['K14'].value.startswith('本期公司')
    xlmod.insert_cols(wb, ws, 11, 1, style_from=10)
    # ③ list (rows 59..561): the inserted column split it; pull L..O back to K..N
    xlmod.shift_region(wb, ws, 59, 561, 12, 15, 0, -1)
    win = '收_日期,">="&$D$4,收_日期,"<="&$F$4'
    hdr = ws['J14']
    setc(ws, 'H14', '本期他垫付\n（他的个人户付出去）', style_of=hdr)
    setc(ws, 'I14', '本期替公司收\n（进他的个人户，含退款）', style_of=hdr)
    setc(ws, 'J14', '本期转出\n（他的户转给别的账户）', style_of=hdr)
    setc(ws, 'K14', '本期转入\n（别的账户转进他的户）', style_of=hdr)
    setc(ws, 'M14', '期末余额\n＝期初−垫付＋收\n−转出＋转入＋已还', style_of=ws['M14'])
    own = '收_账户类型,"个人户"'
    opp = '收_对方类型,"个人户"'
    ws['H15'] = f'=ROUND(SUMIFS(收_流出,{own},收_归类,"<>内部转账",{win}),2)'
    ws['I15'] = f'=ROUND(SUMIFS(收_流入,{own},收_归类,"<>内部转账",{win}),2)'
    ws['J15'] = f'=ROUND(SUMIFS(收_流出,{own},收_归类,"内部转账",{win})+SUMIFS(收_流入,{opp},收_归类,"内部转账",{win}),2)'
    ws['K15'] = f'=ROUND(SUMIFS(收_流入,{own},收_归类,"内部转账",{win})+SUMIFS(收_流出,{opp},收_归类,"内部转账",{win}),2)'
    copy_style(ws['J15'], ws['K15'])
    for r in range(16, 46):
        p = f'$BO{r}'
        o = f'{own},收_账户人,{p}'
        q = f'{opp},收_对方人,{p}'
        ws[f'H{r}'] = f'=IF($A{r}="","",ROUND(SUMIFS(收_流出,{o},收_归类,"<>内部转账",{win}),2))'
        ws[f'I{r}'] = f'=IF($A{r}="","",ROUND(SUMIFS(收_流入,{o},收_归类,"<>内部转账",{win}),2))'
        ws[f'J{r}'] = (f'=IF($A{r}="","",ROUND(SUMIFS(收_流出,{o},收_归类,"内部转账",{win})'
                       f'+SUMIFS(收_流入,{q},收_归类,"内部转账",{win}),2))')
        ws[f'K{r}'] = (f'=IF($A{r}="","",ROUND(SUMIFS(收_流入,{o},收_归类,"内部转账",{win})'
                       f'+SUMIFS(收_流出,{q},收_归类,"内部转账",{win}),2))')
        copy_style(ws[f'J{r}'], ws[f'K{r}'])
    cols = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'P', 'Q', 'R', 'S']
    ws['BB5'] = '=IF(OR(' + ','.join(f'ROUND({c}15-SUM({c}16:{c}45),2)<>0' for c in cols) + '),1,0)'
    # row 46: what the 合计 holds beyond the people listed (个人户 of someone not in ⑧人员, rows without 人员)
    for c in range(1, 22):
        copy_style(ws.cell(45, c), ws.cell(46, c))
    ws['A46'] = '其他'
    ws['B46'] = '不在⑧人员里的'
    for c in cols + ['O', 'T']:
        ws[f'{c}46'] = f'=IF(ROUND({c}15-SUM({c}16:{c}45),2)=0,"",ROUND({c}15-SUM({c}16:{c}45),2))'
    ws['U46'] = '=IF(BB5=0,"",ROUND(N(F46)-N(M46)-N(P46)-N(S46)-N(T46),2))'
    for c in range(1, 22):
        ws.cell(46, c).font = Font(name='微软雅黑', size=9, italic=True, color='FF7F7F7F')
    a12 = ws['A12'].value
    assert '合计里有钱没对上人' in a12
    ws['A12'] = a12.replace('人员没填或不在【人员信息】里（看【收支登记】校验）',
                            '个人户的所属人不在【基本信息】⑧人员里（比如爱思强），或者人员没填：差额在第 46 行「其他」')
    # ② 借款分年: the 8 years ending with the year of 止
    start = 'MAX(MAX(2023,YEAR(P_建账日)),YEAR($F$4)-7)'
    for k in range(8):
        r = 49 + k
        ws[f'A{r}'] = f'=IF({start}+{k}<=YEAR($F$4),{start}+{k},"")'
    ws['G49'] = ws['G49'].value.replace('从建账那年列到「止」那年，最后一年算到止那天。',
                                        '列「止」那年和它前面最多 7 年（更早的年份算在第一年的「年初欠他」里），最后一年算到止那天。')
    # ③ every row: money in / out from his point of view
    mine = f'AND(INDEX(收_账户类型,$BS{{r}})="个人户",INDEX(收_账户人,$BS{{r}})=$BB$3)'
    toyou = f'AND(INDEX(收_归类,$BS{{r}})="内部转账",ISNUMBER(MATCH(INDEX(收_对方账户,$BS{{r}}),$BI$10:$BI$49,0)),NOT({mine}))'
    for r in range(62, 562):
        t = toyou.format(r=r).replace('{r}', str(r))
        ws[f'G{r}'] = f'=IF($BS{r}=0,"",IF({t},INDEX(收_流出,$BS{r}),INDEX(收_流入,$BS{r})))'
        ws[f'H{r}'] = f'=IF($BS{r}=0,"",IF({t},INDEX(收_流入,$BS{r}),INDEX(收_流出,$BS{r})))'
    a2 = ws['A2'].value
    ws['A2'] = a2 + ('「垫付报销」那块：垫付＝他的个人户付出去的钱、替公司收＝进他个人户的钱（退款进他卡里也算收，不再从垫付里扣），'
                     '他的户跟别的账户之间转来转去单独列「转出」「转入」，一笔一笔看下面③。')


# --------------------------------------------------------------------------------------------------------------------
# 应收账款: 保证金 actually paid / returned / still out per project (the contract amount stays in its own column)
# --------------------------------------------------------------------------------------------------------------------
def yingshou(wb):
    ws = wb['应收账款']
    assert ws['Y5'].value == '保证金' and ws['BJ5'].value == '保证金'
    xlmod.insert_cols(wb, ws, CI('Z'), 3, style_from=CI('Y'))
    assert ws['BM5'].value == '保证金'
    xlmod.insert_cols(wb, ws, CI('BN'), 3, style_from=CI('BM'))
    ws['BN5'], ws['BO5'], ws['BP5'] = '保证金已交', '保证金已退', '保证金未退'
    for r in range(7, 207):
        p = esc(f'$AO{r}')
        ws[f'BN{r}'] = (f'=IF($AP{r}=0,0,SUMIFS(收_流出,收_归类,"保证金押金",收_项目,{p},收_日期,"<="&$D$3)'
                        f'+SUMIFS(期初_金额,期初_类型,"保证金押金",期初_项目,{p}))')
        ws[f'BO{r}'] = f'=IF($AP{r}=0,0,SUMIFS(收_流入,收_归类,"保证金押金",收_项目,{p},收_日期,"<="&$D$3))'
        ws[f'BP{r}'] = f'=BN{r}-BO{r}'
        f = ws[f'AS{r}'].value
        assert f.startswith(f'=IF(AP{r}=0,0,IF(OR(') and f'BM{r}<>0' in f, f
        ws[f'AS{r}'] = f.replace(f'BM{r}<>0', f'BM{r}<>0,BN{r}<>0')
    heads = {'Z': ('已交', 'BN'), 'AA': ('已退回', 'BO'), 'AB': ('未退回', 'BP')}
    for r in range(7, 307):
        y = ws[f'Y{r}'].value
        assert '$BM$7:$BM$206' in y and f'Y$6' in y and '"保证金"' in y, (r, y)
        for col, (h, hc) in heads.items():
            ws[f'{col}{r}'] = y.replace('$BM$7:$BM$206', f'${hc}$7:${hc}$206').replace('Y$6', f'{col}$6').replace(
                '"保证金"', f'"{h}"')
    for col, (h, hc) in heads.items():
        ws[f'{col}6'] = f'=SUM(${hc}$7:${hc}$206)'
        copy_style(ws['Y6'], ws[f'{col}6'])
    setc(ws, 'Y5', '保证金\n（合同约定）', style_of=ws['Y5'])
    setc(ws, 'Z5', '保证金\n已交', style_of=ws['Y5'])
    setc(ws, 'AA5', '保证金\n已退回', style_of=ws['Y5'])
    setc(ws, 'AB5', '保证金未退\n（还押在外面）', style_of=ws['Y5'])
    for c in ('Z', 'AA', 'AB'):
        ws.column_dimensions[c].width = 12
    a2 = ws['A2'].value
    ws['A2'] = a2.replace('项目下面接着是「按甲方汇总」。',
                          '保证金：「合同约定」是【项目档案】填的；「已交、已退回、未退回」是【收支登记】收支项目归类「保证金押金」、'
                          '选了这个项目的钱（交出去＝支出，退回来＝收入或支出栏记负数），每一笔看【应收对账】④。项目下面接着是「按甲方汇总」。')
    ws.print_area = 'A1:AH306'


# --------------------------------------------------------------------------------------------------------------------
# 应收对账: a fourth list ④ 保证金 (every payment and return up to 止), and the totals in the header line
# --------------------------------------------------------------------------------------------------------------------
def yingshou_dz(wb):
    ws = wb['应收对账']
    assert ws['K14'].value == 'bF' and ws['AG22'].value == 1
    sel = 'IF($L$4=1,INDEX(收_项目,$AG{r})=$L$2,IF($L$4=2,INDEX(收_客户,$AG{r})=$L$3,FALSE))'
    ws['AJ21'] = '=COUNT(AJ22:AJ5021)'
    for r in range(22, 5022):
        ws[f'AJ{r}'] = (f'=IF(INDEX(收_归类,$AG{r})<>"保证金押金","",IF(AND(INDEX(收_日期,$AG{r})<=$L$6,'
                        f'{sel.format(r=r)}),INDEX(收_日期,$AG{r})*10000+$AG{r},""))')
    scope_p = '收_项目,$L$22'
    scope_c = '收_客户,$L$23'
    ws['K25'], ws['L25'] = 'n4', '=MIN(300,$AJ$21)'
    ws['K26'], ws['L26'] = 'b4', '=$L$13+$L$11+4'
    ws['K27'], ws['L27'] = '保证金交', (f'=IF($L$4=1,SUMIFS(收_流出,收_归类,"保证金押金",{scope_p},收_日期,"<="&$L$6),'
                                      f'IF($L$4=2,SUMIFS(收_流出,收_归类,"保证金押金",{scope_c},收_日期,"<="&$L$6),0))')
    ws['K28'], ws['L28'] = '保证金退', (f'=IF($L$4=1,SUMIFS(收_流入,收_归类,"保证金押金",{scope_p},收_日期,"<="&$L$6),'
                                      f'IF($L$4=2,SUMIFS(收_流入,收_归类,"保证金押金",{scope_c},收_日期,"<="&$L$6),0))')
    for k in ('K25', 'K26', 'K27', 'K28'):
        copy_style(ws['K24'], ws[k])
    for k in ('L25', 'L26', 'L27', 'L28'):
        copy_style(ws['L24'], ws[k])
    ws['L14'] = '=$L$26+$L$25+4'
    sec4 = ('IF($N{r}>$L$26,IF(($N{r}-$L$26)=1,"S4",IF(($N{r}-$L$26)=2,"H4",IF(($N{r}-$L$26)<=$L$25+2,"D4",'
            'IF(($N{r}-$L$26)=$L$25+3,"T4","")))),')
    for r in range(22, 938):
        o = ws[f'O{r}'].value
        head = f'=IF($N{r}>$L$14,IF($N{r}-$L$14=1,"F1",IF($N{r}-$L$14=2,"F2",IF($N{r}-$L$14=3,"F3",""))),'
        assert o.startswith(head), (r, o[:120])
        ws[f'O{r}'] = head + sec4.format(r=r) + o[len(head):] + ')'
        ws[f'P{r}'] = (f'=IF(LEFT($O{r},1)="D",$N{r}-IF($O{r}="D1",0,IF($O{r}="D2",$L$12,IF($O{r}="D3",$L$13,$L$26)))-2,0)')
        q = ws[f'Q{r}'].value
        ws[f'Q{r}'] = (f'=IF($O{r}="D4",IF($P{r}=0,0,IF($P{r}>$AJ$21,0,MOD(SMALL($AJ$22:$AJ$5021,$P{r}),10000))),'
                       + q[1:] + ')')
        rr = ws[f'R{r}'].value
        ws[f'R{r}'] = f'=IF($O{r}="D4",IF($Q{r}=0,0,-INDEX(收_净额,$Q{r})),' + rr[1:] + ')'
        d4 = {
            'A': f'$P{r}',
            'B': f'INDEX(收_日期,$Q{r})',
            'C': f'INDEX(收_项目原,$Q{r})',
            'D': f'INDEX(收_账户,$Q{r})',
            'E': f'INDEX(收_摘要,$Q{r})',
            'F': f'IF(INDEX(收_净额,$Q{r})<0,-INDEX(收_净额,$Q{r}),"")',
            'G': f'IF(INDEX(收_净额,$Q{r})>0,INDEX(收_净额,$Q{r}),"")',
            'H': f'"收支登记第"&INDEX(收_录入行,$Q{r})&"行"',
        }
        h4 = {'A': '"序号"', 'B': '"日期"', 'C': '"项目"', 'D': '"账户"', 'E': '"摘要"', 'F': '"交出"', 'G': '"退回"',
              'H': '"在哪登记"'}
        s4 = {'B': '"④ 保证金（交出、退回）"', 'C': '"共 "&$AJ$21&" 笔"',
              'E': 'IF($AJ$21>300,"超过 300 笔，只显示前 300 笔","收支登记里归类「保证金押金」的，到止日为止的每一笔（不只本期）")'}
        t4 = {'B': '"合计"', 'E': '"还押在外面（交出−退回）："&TEXT($L$27-$L$28,"#,##0.00")', 'F': '$L$27', 'G': '$L$28'}
        for col in 'ABCDEFGH':
            old = ws[f'{col}{r}'].value
            rest = old[1:] if isinstance(old, str) and old.startswith('=') else '""'
            f = f'=IF($O{r}="D4",IF($Q{r}=0,"",{d4[col]}),IF($O{r}="H4",{h4[col]},'
            f += f'IF($O{r}="S4",{s4.get(col, chr(34) * 2)},IF($O{r}="T4",{t4.get(col, chr(34) * 2)},{rest}))))'
            ws[f'{col}{r}'] = f
    ws['A8'] = ws['A8'].value[:-len('&IF($L$5>$L$6,"　✗ 起 晚于 止","")')] + (
        '&IF($L$4=0,"","　｜保证金（到止日）：已交 "&TEXT($L$27,"#,##0.00")&"，已退 "&TEXT($L$28,"#,##0.00")'
        '&"，还押着 "&TEXT($L$27-$L$28,"#,##0.00"))&IF($L$5>$L$6,"　✗ 起 晚于 止","")')
    a2 = ws['A2'].value
    ws['A2'] = a2.replace('下面三张清单：', '下面四张清单：').replace(
        '每张最多显示 300 笔', '④ 保证金交出、退回（到止日的每一笔，看交了多少、收回来没有），每张最多显示 300 笔')
    ws.print_area = 'A6:H937'


TAXMODE = 'P_税金口径="估算"'


# --------------------------------------------------------------------------------------------------------------------
# 项目账: 税金 = 异地预缴（this project's own tax payments）＋ 分摊的本地税, shown on their own lines
# --------------------------------------------------------------------------------------------------------------------
def xiangmu_zhang(wb):
    ws = wb['项目账']
    assert ws['A21'].value == '税金（估算）' and ws['A22'].value == '毛利'
    old_c, old_d = ws['C21'].value, ws['D21'].value
    xlmod.shift_region(wb, ws, 22, 400, 1, 52, 2, 0)
    for r in (22, 23):
        for c in range(1, 6):
            copy_style(ws.cell(21, c), ws.cell(r, c))
        ws.merge_cells(f'A{r}:B{r}')
        ws.row_dimensions[r].height = ws.row_dimensions[21].height
    ws['A21'] = '=IF(' + TAXMODE + ',"税金（估算）","税金（实缴）")'
    ws['C21'] = f'=IF({TAXMODE},{old_c[1:]},C22+C23)'
    ws['D21'] = f'=IF({TAXMODE},{old_d[1:]},D22+D23)'
    ws['E21'] = '=IF(' + TAXMODE + ',"销项税−专票进项税，再加附加税（估算）","＝下面两行：异地预缴＋分摊的本地税")'
    ws['A22'] = '　其中：异地预缴（这个项目交的）'
    ws['A23'] = '　　　　分摊的本地税'
    for col, start in (('C', '$AJ$7'), ('D', '$AJ$6')):
        ws[f'{col}22'] = (f'=IF(OR($AJ$3="",{TAXMODE}),0,SUMIFS(收_异地税,收_项目,$AJ$4,收_日期,">="&{start},'
                          f'收_日期,"<="&$AJ$8))')
        ws[f'{col}23'] = (f'=IF(OR($AJ$3="",{TAXMODE}),0,SUMIFS(应_摊税,应_项目,$AJ$4,应_日期,">="&{start},'
                          f'应_日期,"<="&$AJ$8))')
    ws['E22'] = '收支登记「税款」选了这个项目的（异地预缴）'
    ws['E23'] = '没选项目的税款（本地交的）按当年开票额分到各项目，见【费用分摊】④'
    for r in (22, 23):
        ws[f'A{r}'].alignment = Alignment(horizontal='left', vertical='center')
    g = ws['G18']
    g.value = ('税金：【基本信息】①「税金口径」默认「实缴」＝交了多少算多少——【收支登记】「税款」选了这个项目的（异地预缴）'
               '全算它的；没选项目的（本地交的）按当年各项目开票额分摊。改成「估算」＝开票销项税−收到的专票进项税，再加附加税。')
    a2 = ws['A2'].value
    ws['A2'] = a2


# --------------------------------------------------------------------------------------------------------------------
# 项目利润表: one block. 起 empty = 开工至今 (each project from its own 开工 date); 起 filled = that period
# --------------------------------------------------------------------------------------------------------------------
def xiangmu_lrb(wb):
    ws = wb['项目利润表']
    assert ws['R6'].value == '收入' and ws['AC6'].value == '提示' and ws['G6'].value == '收入'
    for m in ('G5:Q5', 'R5:AB5', 'A1:Q1', 'A2:Q2', 'G3:O3', 'A70:Q70'):
        ws.unmerge_cells(m)
    for r in range(8, 68):
        ws[f'AX{r}'] = f'=IF($AF{r}=0,0,IF(ISNUMBER($C$3),INT($C$3),$AH{r}))'
        for c in ('AO', 'AP', 'AQ'):
            f = ws[f'{c}{r}'].value
            assert f'($AH{r}-1)' in f
            ws[f'{c}{r}'] = f.replace(f'($AH{r}-1)', f'($AX{r}-1)')
        old = {c: ws[f'{c}{r}'].value for c in ('R', 'S', 'T', 'U', 'V', 'W', 'Z', 'AC')}
        sw = lambda f: f.replace(f'$AH{r}', f'$AX{r}')
        ws[f'G{r}'] = old['R']                     # 收入 (pre-start columns AO..AQ now follow AX)
        ws[f'H{r}'] = sw(old['S'])
        ws[f'I{r}'] = sw(old['T'])
        ws[f'J{r}'] = sw(old['U'])
        ws[f'K{r}'] = sw(old['V'])
        ws[f'L{r}'] = sw(old['W'])
        est = (f'(SUMIFS(应_销项税,应_项目,$AG{r},应_日期,">="&$AX{r},应_日期,"<="&$AW$4)-SUMIFS(付_进项税,付_项目,$AG{r},'
               f'付_开票日期,">="&$AX{r},付_开票日期,"<="&$AW$4))*(1+P_附加税率)')
        ws[f'M{r}'] = (f'=IF($B{r}="","",IF({TAXMODE},{est},SUMIFS(收_异地税,收_项目,$AG{r},收_日期,">="&$AX{r},'
                       f'收_日期,"<="&$AW$4)))')
        ws[f'N{r}'] = (f'=IF($B{r}="","",IF({TAXMODE},0,SUMIFS(应_摊税,应_项目,$AG{r},应_日期,">="&$AX{r},'
                       f'应_日期,"<="&$AW$4)))')
        ws[f'O{r}'] = f'=IF($B{r}="","",G{r}-SUM(H{r}:L{r})-M{r}-N{r})'
        ws[f'P{r}'] = sw(old['Z'])
        ws[f'Q{r}'] = f'=IF($B{r}="","",O{r}-P{r})'
        ws[f'R{r}'] = f'=IF(OR($B{r}="",N(G{r})=0),"",Q{r}/G{r})'
        ws[f'S{r}'] = (f'=IF(OR($B{r}="",ISNUMBER($C$3),$AT{r}=0),"","开工日前还有 "&$AT{r}&" 处记在本项目（开工至今不含）")')
        ws[f'C{r}'] = (f'=IF($AF{r}=0,"",INDEX(项目_状态,$AF{r})&IF(INDEX(项目_经营方式,$AF{r})="挂靠",'
                       f'IF(INDEX(项目_状态,$AF{r})="","挂靠","·挂靠"),""))')
        for c in 'GHIJKLMNOPQ':
            copy_style(ws[f'{c}{r}'] if c in 'GHIJKL' else ws[f'H{r}'], ws[f'{c}{r}'])
        copy_style(ws[f'AB{r}'], ws[f'R{r}'])
        copy_style(ws[f'AC{r}'], ws[f'S{r}'])
    for c in 'GHIJKLMNOPQ':
        ws[f'{c}7'] = f'=SUM({c}8:{c}67)'
        copy_style(ws['H7'], ws[f'{c}7'])
    ws['R7'] = '=IF(N(G7)=0,"",Q7/G7)'
    copy_style(ws['AB7'], ws['R7'])
    ws['S7'] = None
    heads = ['收入', '材料', '分包', '机械', '人工', '其他直接费', None, None, '毛利', '分摊管理费', '净利', '净利率', '提示']
    for c, h in zip('GHIJKLMNOPQRS', heads):
        copy_style(ws['R6'], ws[f'{c}6'])
        if h:
            ws[f'{c}6'] = h
    ws['M6'] = '=IF(' + TAXMODE + ',"税金（估算）","异地预缴税")'
    ws['N6'] = '=IF(' + TAXMODE + ',"—","分摊本地税")'
    copy_style(ws['AC6'], ws['S6'])
    for c in ('R', 'S'):
        ws[f'{c}5'] = None
    ws['G5'] = ('=IF(ISNUMBER($C$3),"所选期间 "&TEXT(INT($C$3),"yyyy/m/d")&"～"&TEXT($AW$4,"yyyy/m/d"),'
                '"开工至今（各项目从自己的开工日～"&TEXT($AW$4,"yyyy/m/d")&"）")')
    ws.merge_cells('G5:S5')
    ws['G3'] = ('="实际："&IF(ISNUMBER($C$3),TEXT(INT($C$3),"yyyy/mm/dd"),"各项目的开工日")&"～"&TEXT($AW$4,"yyyy/mm/dd")'
                '&"（起空着＝开工至今，止空着＝首页截止日）"&IF(AND(ISNUMBER($C$3),$AW$3>$AW$4),"　⚠ 起 晚于 止，请改日期","")')
    ws.merge_cells('G3:S3')
    ws['A1'] = '项目利润表（每个工程项目赚了多少：起空着＝开工至今，填了起止＝那段时间）'
    ws.merge_cells('A1:S1')
    ws['A2'] = ('💡 黄格起、止：起空着＝「开工至今」（每个项目从自己的开工日算到止日），想看哪一段就填起止。每个工程项目一行；'
                '收入按会计口径（确认产值，或开票、收款取大）；材料、分包、机械按【应付登记】＋没登记应付直接付的；人工按考勤；'
                '税金按【基本信息】①「税金口径」：实缴＝异地预缴的税直接算那个项目，本地交的税按当年开票额分摊；'
                '分摊管理费见【费用分摊】（挂靠项目不分摊）。状态后面有「·挂靠」的是挂靠项目。'
                '最下面跟公司利润表对账（填了起止才对）。')
    ws.merge_cells('A2:S2')
    # reconciliation (only meaningful for a fixed period)
    on = 'ISNUMBER($C$3)'
    ws['A70'] = '跟公司利润表对账（要在上面黄格填了「起」才对：起空着时每个项目从自己的开工日算，跟公司利润表的期间不一样）'
    ws.merge_cells('A70:S70')
    ws['F72'] = f'=IF({on},$Q$7,"")'
    for r in (73, 75, 76, 77, 78):
        f = ws[f'F{r}'].value
        ws[f'F{r}'] = f'=IF({on},{f[1:]},"")'
    old74 = ws['F74'].value[1:]
    ws['F74'] = (f'=IF({on},IF({TAXMODE},{old74},-(SUMIFS(收_本地税,收_日期,">="&$AW$3,收_日期,"<="&$AW$4)'
                 f'-SUMIFS(应_摊税,应_日期,">="&$AW$3,应_日期,"<="&$AW$4))),"")')
    ws['B74'] = ('=IF(' + TAXMODE + ',"加：上面那些应付里专票的进项税（公司少交的税）",'
                 '"减：本地税（这段时间交的 − 按开票额摊到项目的）")')
    ws['G74'] = ('=IF(' + TAXMODE + ',"","本地税一年一个分摊率：全年交的本地税÷全年开票额，跟一段时间里交的不一定一样多")')
    ws['B72'] = '各项目净利合计（上面合计行「净利」）'
    ws['F79'] = f'=IF({on},SUM(F72:F78),"")'
    ws['F80'] = f'=IF({on},$AW$92,"")'
    ws['F81'] = f'=IF({on},ROUND(F79-F80,2),"")'
    ws['G81'] = ('=IF(NOT(' + on + '),"← 上面黄格填了「起」才对账",IF(F81=0,"✓ 对上了",'
                 '"✗ 对不上：工程项目超过 60 个没列全，或者有数据问题（看【数据校验】）"))')
    aw91 = ws['AW91'].value[1:]
    ws['AW91'] = f'=IF({TAXMODE},{aw91},SUMIFS(收_税额,收_日期,">="&$AW$3,收_日期,"<="&$AW$4))'
    # drop the old 开工至今 block T..AC (now unused)
    for r in range(3, 8):
        for c in range(20, 30):
            ws.cell(r, c).value = None
    for r in range(8, 68):
        for c in range(20, 30):
            ws.cell(r, c).value = None
    xlmod.delete_cols(wb, ws, 20, 29)
    from openpyxl.formatting.formatting import ConditionalFormattingList
    ws.conditional_formatting = ConditionalFormattingList()
    from openpyxl.styles import Font as _F
    ws.conditional_formatting.add('A8:S67', expr_rule('$B8<>""', border=True))
    for c in ('O', 'Q'):
        ws.conditional_formatting.add(f'{c}8:{c}67', expr_rule(f'AND(ISNUMBER({c}8),{c}8<0)', font=_F(color='FFC00000')))
    widths = {'G': 13, 'H': 12, 'I': 12, 'J': 11, 'K': 12, 'L': 11, 'M': 11, 'N': 11, 'O': 13, 'P': 11, 'Q': 13, 'R': 8,
              'S': 30}
    for c, w in widths.items():
        ws.column_dimensions[c].width = w
    ws.freeze_panes = 'C8'


# --------------------------------------------------------------------------------------------------------------------
# 费用分摊: the year table shows the 8 years ending with the selected one (any year up to 2062); 挂靠 note;
# ④ how the 本地 tax is spread over the projects
# --------------------------------------------------------------------------------------------------------------------
def feiyong(wb):
    ws = wb['费用分摊']
    ws['O8'] = '表①从第几年'
    ws['P8'] = '=MAX(1,MIN($P$6,40)-7)'
    cols = {'A': '汇_年', 'B': '汇_待摊池收', 'C': '汇_待摊池考', 'D': '汇_待摊池', 'E': '汇_基数', 'F': '汇_费率',
            'G': '汇_已摊', 'H': '汇_未摊'}
    for k in range(8):
        r = 17 + k
        for c, n in cols.items():
            ws[f'{c}{r}'] = f'=INDEX({n},$P$8+{k})'
    ws['A25'] = '这 8 年合计'
    d3 = ws['D3'].value
    assert '2030' in d3
    ws['D3'] = d3.replace('IF(OR($P$3<2023,$P$3>2030),"　⚠ 只有 2023～2030 年","")',
                          'IF(OR($P$3<2023,$P$3>2062),"　⚠ 只能看 2023～2062 年","")')
    ws['A15'] = '="① 每年的待摊和费率（列到 "&INDEX(汇_年,$P$8+7)&" 年；上面黄格选别的年度，这里跟着往后挪，2062 年以前都会自动算）"'
    ws['A14'] = ('⑨ 挂靠项目（【项目档案】经营方式选「挂靠」，借我们资质、我们只抽管理费）不参加分摊：它的人工、分包、机械不算基数，'
                 '也不摊待摊费用；收入、成本照样进项目账。没选项目的税款（本地交的税）按当年各项目开票额分摊，见右边 ④。')
    copy_style(ws['A13'], ws['A14'])
    ws.merge_cells('A14:M14')
    ws.row_dimensions[14].height = ws.row_dimensions[13].height or 30
    # ④ local tax table K16:P25
    hdr = ws['A16']
    titles = ['年', '本地交的税\n（没选项目的税款）', '当年开票额\n（各项目）', '分摊率', '摊到项目', '没摊出去\n（那年没开票）']
    for c, t in zip('KLMNOP', titles):
        setc(ws, f'{c}16', t, style_of=hdr)
    setc(ws, 'K15', '④ 本地税怎么分到项目：交的本地税 ÷ 当年开票额＝分摊率；项目分到＝它当年开的票 × 分摊率',
         style_of=ws['A15'])
    ws.merge_cells('K15:P15')
    names = {'K': '汇_年', 'L': '汇_本地税', 'M': '汇_开票基数', 'N': '汇_税率', 'O': '汇_已摊税', 'P': '汇_未摊税'}
    for k in range(8):
        r = 17 + k
        for c, n in names.items():
            ws[f'{c}{r}'] = f'=INDEX({n},$P$8+{k})'
            copy_style(ws[f'B{r}'], ws[f'{c}{r}'])
        copy_style(ws[f'A{r}'], ws[f'K{r}'])
        copy_style(ws[f'F{r}'], ws[f'N{r}'])
    setc(ws, 'K25', '合计', style_of=ws['A25'])
    for c in 'LMOP':
        ws[f'{c}25'] = f'=SUM({c}17:{c}24)'
        copy_style(ws['B25'], ws[f'{c}25'])
    for c, w in {'K': 8, 'L': 13, 'M': 15, 'N': 9, 'O': 12, 'P': 12}.items():
        ws.column_dimensions[c].width = max(w, ws.column_dimensions[c].width or 0)


# --------------------------------------------------------------------------------------------------------------------
# 用工成本表: ① (by site) moves to the left, ② (person x site) to its right; 人次 is really 人月
# --------------------------------------------------------------------------------------------------------------------
def yonggong(wb):
    ws = wb['用工成本表']
    assert ws['V8'].value == '工地' and ws['Y8'].value == '人次' and ws['B8'].value == '姓名'
    for r in range(11, 51):
        z = ws[f'Z{r}'].value
        assert z == f'=IF(N(W{r})=0,"",X{r}/W{r})', z
        ws[f'Z{r}'] = f'=IF(OR(N(W{r})=0,V{r}="公司管理（办公室等）"),"",X{r}/W{r})'
    # 合计: 公司管理's 「天数」 are months (1 per person per month), so days and 平均每天 count the 工地 rows only
    assert ws['V10'].value == '合计' and ws['W10'].value == '=SUM(W11:W50)' and ws['Z10'].value == '=IF(N(W10)=0,"",X10/W10)'
    ws['V10'] = '合计（天数只算工地）'
    ws['W10'] = '=SUMIFS(W11:W50,V11:V50,"<>公司管理（办公室等）")'
    ws['Z10'] = '=IF(N(W10)=0,"",SUMIFS(X11:X50,V11:V50,"<>公司管理（办公室等）")/W10)'
    ws['V10'].alignment = A_CW
    ws['Y8'] = '人月\n（几个人×几个月）'
    ws.print_area = None
    xlmod.shift_region(wb, ws, 7, 210, 22, 26, 0, CI('DA') - 22)      # ① out of the way
    xlmod.shift_region(wb, ws, 7, 210, 1, 20, 0, 6)                  # ② A:T -> G:Z
    xlmod.shift_region(wb, ws, 7, 210, CI('DA'), CI('DE'), 0, 1 - CI('DA'))   # ① -> A:E
    widths = {'A': 20, 'B': 9, 'C': 13, 'D': 9, 'E': 11, 'F': 2, 'G': 5, 'H': 10}
    old = {c: w for c, w in zip([CL(i) for i in range(3, 21)], [7, 15] * 9)}
    for i, c in enumerate([CL(i) for i in range(9, 27)]):
        widths[c] = [7, 15][i % 2]
    widths['Y'], widths['Z'] = 8, 15
    for c, w in widths.items():
        ws.column_dimensions[c].width = w
        ws.column_dimensions[c].hidden = False
    ws.freeze_panes = 'A11'
    ws.print_area = 'A1:Z210'
    ws['A7'] = ('="① 按工地"&IF($AL$10>0,"（选了 "&$AL$10&" 个）","（没选＝全部 "&$AH$7&" 个工地）")'
                '&IF(AND($AL$10=0,$AH$7+1>40),"只显示前 39 个","")')
    a2 = ws['A2'].value
    a2 = a2.replace('右边 ① 每个工地', '左边 ① 每个工地').replace('左边 ② 每个人', '右边 ② 每个人')
    ws['A2'] = a2 + ('「人月」＝考勤里这个工地出现了几个人次的「一人一月」（一个人一个月算 1，干了 3 个月算 3），不是人数。'
                     '「公司管理」是在办公室的月薪人员：考勤里每人每月记 1 天，所以天数、人月都是 4 人×6 个月＝24 这种数，'
                     '平均每天对它没有意义，不显示；合计行的天数、平均每天也只算工地（人工成本、人月是全部）。')


# --------------------------------------------------------------------------------------------------------------------
# 工资汇总: a 查找姓名 box: ① lists only the matching people; with one person ③ (by month) is his
# --------------------------------------------------------------------------------------------------------------------
def gongzi_hz(wb):
    ws = wb['工资汇总']
    setc(ws, 'K3', '查找姓名', style_of=ws['B3'])
    setc(ws, 'L3', None, style_of=ws['C3'], unlock=True)
    ws.merge_cells('L3:M3')
    copy_style(ws['C3'], ws['M3'])
    list_dv(ws, 'L3', '人员列表', warn=True, title='查找姓名', msg='可以只填名字的一部分（例如姓）；空着＝全部人')
    ws['L3'].protection = UNLOCK
    setc(ws, 'K4', '← 填名字（或名字的一部分）：① 只列这些人；只剩一个人时 ③ 按月也只算他。空着＝全部',
         font=F_GRAY, align=A_LW)
    ws.merge_cells('K4:N4')
    ws['AK2'] = '查找'
    ws['AK3'] = '=TRIM(L3&"")'
    ws['AK4'] = '=IF(AND($AK$3<>"",$AW$507=1),INDEX($AL$8:$AL$507,$AY$8),"")'
    ws['AK5'] = '=IF($AK$4="","",' + esc('$AK$4') + ')'
    for r in range(8, 508):
        f = ws[f'CA{r}'].value
        assert f == f'=IF(AND(AL{r}<>"",OR(AR{r}<>0,AS{r}<>0,AT{r}<>0,AQ{r}<>0,AU{r}<>0)),1,0)', f
        ws[f'CA{r}'] = (f'=IF(AND(AL{r}<>"",OR(AR{r}<>0,AS{r}<>0,AT{r}<>0,AQ{r}<>0,AU{r}<>0),'
                        f'OR($AK$3="",ISNUMBER(SEARCH($AK$3,AL{r})))),1,0)')
    p = '$AK$5'
    for r in range(32, 92):
        ws[f'L{r}'] = f'=IF(BK{r}>$AJ$4,"",IF($AK$4="",SUMIFS(考_应发,考_年月,BM{r}),SUMIFS(考_应发,考_年月,BM{r},考_姓名,{p})))'
        ws[f'M{r}'] = (f'=IF(BK{r}>$AJ$4,"",IF($AK$4="",-SUMIFS(收_净额,收_归类,"工资发放",收_过账,0,收_年月,BM{r}),'
                       f'-SUMIFS(收_净额,收_归类,"工资发放",收_过账,0,收_年月,BM{r},收_人员,{p})))')
        old = ws[f'N{r}'].value
        assert old.startswith(f'=IF(BK{r}>$AJ$4,"",ROUND(')
        person = (f'ROUND(SUMIFS(人员_期初欠薪,人员_姓名,{p},人员_过账,0)+SUMIFS(期初_金额,期初_类型,"应付工资",期初_对象,{p})'
                  f'+SUMIFS(考_应发,考_姓名,{p},考_年月,">="&P_起算年月,考_年月,"<="&BM{r})'
                  f'+SUMIFS(工资汇总!$BP$8:$BP$5007,收_人员,{p},收_日期,">="&P_考勤起算,收_日期,"<="&BL{r}),2)')
        pre = f'=IF(BK{r}>$AJ$4,"",'
        inner = old[len(pre):-1]
        assert inner.startswith('ROUND(') and inner.endswith(',2)'), inner[-20:]
        ws[f'N{r}'] = f'{pre}IF($AK$4="",{inner},{person}))'
    ws['N31'] = '=IF($AK$4="",$AJ$10,H8)'
    ws['K29'] = ws['K29'].value + '&IF($AK$4="","","（只算 "&$AK$4&"）")'
    ws['A5'] = ('=IF($AK$3="","① 按人（共 "&$AW$507&" 人"&IF($AW$507>300,"，只显示前 300 人","")&"）",'
                '"① 查找「"&$AK$3&"」：找到 "&$AW$507&" 人"&IF($AW$507=0,"（名字不对，或者这段时间没有他的考勤、发放）",""))')


# --------------------------------------------------------------------------------------------------------------------
# 税金口径 in the company statements: 实缴 = the taxes paid in the period; 估算 = the old invoice estimate
# --------------------------------------------------------------------------------------------------------------------
_EST = re.compile(r'^=\(SUMIFS\(应_销项税,应_日期,">"&(?P<a>.+?),应_日期,"<="&(?P<b>.+?)\)-SUMIFS\(付_进项税,')


_EST1 = re.compile(r'^=\(SUMIFS\(应_销项税,应_日期,"<="&(?P<b>.+?)\)-SUMIFS\(付_进项税,')


def _paid_tax(f):
    m = _EST.match(f)
    if m:
        return f'SUMIFS(收_税额,收_日期,">"&{m.group("a")},收_日期,"<="&{m.group("b")})'
    m = _EST1.match(f)
    assert m, f[:120]
    return f'SUMIFS(收_税额,收_日期,"<="&{m.group("b")})'


def tax_statements(wb):
    ws = wb['利润表']
    for c in 'BCDEFGHIJKLMNOP':
        f = ws[f'{c}17'].value
        ws[f'{c}17'] = f'=IF({TAXMODE},{f[1:]},{_paid_tax(f)})'
    ws['A17'] = '=IF(' + TAXMODE + ',"三、税金及附加（估算）","三、税金及附加（实缴：这段时间交的税）")'
    a37 = ws['A37'].value
    ws['A37'] = ('金额都含税。税金及附加按【基本信息】①「税金口径」：实缴（默认）＝【收支登记】「税款」这段时间交了多少算多少'
                 '（异地预缴、本地交的都算）；估算＝销项税（开票额 × 税率 ÷ (1＋税率)）− 进项税（应付登记里的专票），再乘 (1＋附加税率)，'
                 '小规模纳税人按征收率算、不抵进项，交税的钱冲应交税费。')
    ws = wb['盈亏平衡表']
    for c in 'BCDEFGHIJKLMN':
        f = ws[f'{c}9'].value
        ws[f'{c}9'] = f'=IF({TAXMODE},{f[1:]},{_paid_tax(f)})'
    ws['A9'] = '=IF(' + TAXMODE + ',"　　　　　税金及附加（估算）","　　　　　税金及附加（实缴）")'
    a2 = ws['A2'].value
    ws['A2'] = a2.replace('加上按发票估算的税金', '加上税金（【基本信息】①税金口径：实缴＝交的税，估算＝按发票估）')
    ws = wb['资产负债表']
    for c, d in (('J', '汇_日年初前'), ('K', '汇_日负债日')):
        f = ws[f'{c}13'].value
        ws[f'{c}13'] = f'=IF({TAXMODE},{f[1:]},SUMIFS(收_税额,收_日期,"<="&{d}))'
    ws['D14'] = '=IF(' + TAXMODE + ',"应交税费（估算还没交的）","应交税费（期初余额；税金按实缴算）")'
    ws['A30'] = ('应交税费：【基本信息】①「税金口径」选实缴（默认）时，交了多少税就算多少成本，这里只剩期初余额；选估算时＝按发票估算的税金'
                 '（同利润表）− 已交的税费 ＋ 期初，是负数（交多了、进项多）放左边「留抵」。往来款按全部单位/个人的净额，正的放左边、'
                 '负的放右边，每个对象各多少看下面「往来款按对象」。')


# --------------------------------------------------------------------------------------------------------------------
# 资产负债表: 往来款 by counterparty (what the net 往来款 line is made of)
# --------------------------------------------------------------------------------------------------------------------
def balance_wanglai(wb):
    ws = wb['资产负债表']
    top = 34
    d = '汇_日负债日'
    t = ws['A26']
    setc(ws, f'A{top}', '="往来款按对象（截至 "&TEXT(汇_负债日,"yyyy/m/d")&"）：正＝别人欠我们，负＝我们欠别人；合起来就是上面的'
                       '往来款净额。每一笔：【收支登记】筛选收支项目「往来款」，或【个人往来】选这个人"', style_of=t)
    ws.merge_cells(f'A{top}:F{top}')
    ws.row_dimensions[top].height = 30
    ws[f'A{top}'].alignment = A_LW
    hdr = ws['A5']
    for c, h in zip('ABCDEF', ['往来对象（单位/个人）', '余额', '笔数', '最后一笔', '说明', '']):
        setc(ws, f'{c}{top + 1}', h, style_of=hdr)
    n = 30
    for k in range(1, n + 1):
        r = top + 1 + k
        a = f'$A{r}'
        e = esc(a)
        ws[f'A{r}'] = f'=IFERROR(INDEX(收_往来对象,MATCH({k},收_往来序,0))&"","")'
        ws[f'B{r}'] = (f'=IF({a}="","",ROUND(SUMIFS(期初_金额,期初_类型,"其他应收",期初_对象,{e})'
                       f'-SUMIFS(期初_金额,期初_类型,"其他应付",期初_对象,{e})'
                       f'-SUMIFS(收_净额,收_归类,"往来款",收_往来对象,{e},收_日期,"<="&{d}),2))')
        ws[f'C{r}'] = f'=IF({a}="","",COUNTIFS(收_归类,"往来款",收_往来对象,{e},收_日期,"<="&{d}))'
        ws[f'D{r}'] = (f'=IF({a}="","",IF(C{r}=0,"",SUMPRODUCT(MAX((收_往来对象={a})*(收_归类="往来款")'
                       f'*(收_日期<={d})*收_日期))))')
        ws[f'E{r}'] = f'=IF({a}="","",IF(ROUND(B{r},2)>0,"别人欠我们",IF(ROUND(B{r},2)<0,"我们欠别人","已结清")))'
        for c in 'ABCDE':
            copy_style(ws['C9'] if c in 'BC' else ws['A10'], ws[f'{c}{r}'])
        ws[f'B{r}'].number_format = MONEY
        ws[f'C{r}'].number_format = '0'
        ws[f'D{r}'].number_format = 'yyyy/mm/dd'
    r = top + 2 + n
    setc(ws, f'A{r}', '其他（往来对象没填的、超过 30 个的、只在期初余额里的）', style_of=ws['A10'])
    ws[f'B{r}'] = f'=ROUND(K20-SUM(B{top + 2}:B{r - 1}),2)'
    copy_style(ws['C9'], ws[f'B{r}'])
    setc(ws, f'A{r + 1}', '合计（＝上面往来款：左边减右边）', style_of=ws['A9'])
    ws[f'B{r + 1}'] = f'=ROUND(K20,2)'
    ws[f'E{r + 1}'] = f'=IF(ROUND(C14-F12-B{r + 1},2)=0,"✓ 跟上面一致","✗ 跟上面差 "&TEXT(C14-F12-B{r + 1},"#,##0.00"))'
    copy_style(ws['C9'], ws[f'B{r + 1}'])
    ws.print_area = f'A1:F{r + 1}'


# --------------------------------------------------------------------------------------------------------------------
# 期末余额表 (new): every balance on the 资产负债表 date, in the 期初余额 layout, ready to paste into a new book
# --------------------------------------------------------------------------------------------------------------------
def qimo(wb):
    src = wb['期初余额']
    ws = wb.create_sheet('期末余额表', wb.sheetnames.index('资产负债表') + 1)
    ws.sheet_properties.tabColor = wb['资产负债表'].sheet_properties.tabColor
    bs = wb['资产负债表']
    title, note, hdr = bs['A1'], bs['A2'], bs['A5']
    setc(ws, 'A1', '期末余额表（换账套时用：复制到新账套的【期初余额】和【基本信息】②「建账日余额」）', style_of=title)
    ws.merge_cells('A1:K1')
    setc(ws, 'A2', '💡 余额日期＝【资产负债表】的日期（那张表 C3 黄格，空＝首页截止日）。换账套：① 新账套【基本信息】①「建账日期」'
                   '填这个日期的下一天；② 左边这张表从第 7 行起选中 A～E 复制，到新账套【期初余额】A5 右键「选择性粘贴 → 数值」；'
                   '③ 右边账户余额复制到新账套【基本信息】② 对应账户的「建账日余额」；④ 项目、甲方、供应商、人员、工资标准照样复制过去'
                   '（还没完的项目：合同额已经算在期初应收里，新账套的合同金额空着，或开工日填新建账日以前）。'
                   '左边只列不是 0 的；最下面核对跟资产负债表一样就对了。', style_of=note)
    ws.merge_cells('A2:K2')
    ws.row_dimensions[2].height = 62
    setc(ws, 'A3', '余额日期', style_of=bs['B4'])
    ws['B3'] = '=汇_负债日'
    ws['B3'].number_format = 'yyyy-mm-dd'
    ws['B3'].font = F_BOLD
    setc(ws, 'C3', '← 跟【资产负债表】同一天；要别的日期就去改资产负债表 C3', font=F_GRAY, align=A_L)
    D = '汇_日负债日'
    # ---- candidates (hidden, AA:AF)
    rows = []

    def add(typ, obj, proj, amt, note):
        rows.append((typ, obj, proj, amt, note))

    for i in range(1, 201):
        p = f'INDEX(项目_名称,{i})'
        add('"应收账款"', f'IFERROR(INDEX(项目_甲方,{i})&"","")', f'{p}&""',
            f'IF({p}="",0,ROUND(INDEX(_汇!$BP$40:$BP$239,{i}),2))',
            'IF(AD{r}<0,"负数＝预收（收的比确认的收入多）","按收入口径确认的收入 − 已收")')
    for i in range(1, 201):
        p = f'INDEX(项目_名称,{i})'
        e = esc(f'{p}&""')
        add('"保证金押金"', f'IFERROR(INDEX(项目_甲方,{i})&"","")', f'{p}&""',
            f'IF({p}="",0,ROUND(SUMIFS(期初_金额,期初_类型,"保证金押金",期初_项目,{e})'
            f'-SUMIFS(收_净额,收_归类,"保证金押金",收_项目原,{e},收_日期,"<="&{D}),2))', '"交出去还没退回的"')
    add('"保证金押金"', '"（没选项目的）"', '""',
        f'ROUND(SUMIFS(期初_金额,期初_类型,"保证金押金")-SUMIFS(收_净额,收_归类,"保证金押金",收_日期,"<="&{D})'
        f'-SUM($AD$207:$AD$406),2)', '"收支项目是保证金、但没选项目（或项目名不在项目档案里）"')
    for i in range(1, 501):
        add('"应付账款"', f'INDEX(供应商_名称,{i})&""', '""', f'IF(INDEX(供应商_名称,{i})="",0,ROUND(INDEX(_汇!$D$250:$D$749,{i}),2))',
            'IF(AD{r}<0,"负数＝预付（付的比应付登记多）","应付登记 − 已付")')
    add('"应付账款"', '"（不在供应商表里的）"', '""', 'ROUND(_汇!$D$752,2)', '"供应商名称不在【基本信息】⑦里"')
    person_specs = [
        ('应付工资', 'INDEX(人员_期初欠薪,{i})+SUMIFS(期初_金额,期初_类型,"应付工资",期初_对象,{e})'
                   '+SUMIFS(考_应发,考_计提,1,考_姓名,{e},考_月,"<="&' + D + ')'
                   '+SUMIFS(收_净额,收_冲工资,1,收_人员,{e},收_日期,"<="&' + D + ')', '"欠他的工资（考勤应发 − 已发）"',
         '资产负债表!$F$8'),
        ('个人借款', 'SUMIFS(期初_金额,期初_类型,"个人借款",期初_对象,{e})'
                   '+SUMIFS(收_净额,收_归类,"个人借款",收_人员,{e},收_日期,"<="&' + D + ')', '"公司欠他的借款"',
         '资产负债表!$F$10'),
        ('备用金', 'SUMIFS(期初_金额,期初_类型,"备用金",期初_对象,{e})'
                 '-SUMIFS(收_净额,收_归类,"备用金",收_人员,{e},收_日期,"<="&' + D + ')', '"他领了还没退的备用金"',
         '资产负债表!$C$12'),
        ('代收代付', 'SUMIFS(期初_金额,期初_类型,"代收代付",期初_对象,{e})'
                   '-SUMIFS(收_净额,收_归类,"代收代付",收_人员,{e},收_日期,"<="&' + D + ')'
                   '-SUMIFS(收_净额,收_归类,"工资发放",收_过账,1,收_人员,{e},收_日期,"<="&' + D + ')',
         '"替他垫的社保、过账工资还没退的"', '资产负债表!$C$13'),
        ('个人垫付', 'SUMIFS(期初_金额,期初_类型,"个人垫付",期初_对象,{e})'
                   '+SUMIFS(收_净额,收_归类,"报销还款",收_人员,{e},收_日期,"<="&' + D + ')',
         '"＝建账前垫付 − 公司已还他的报销款（跟他个人户的余额一起看）"', None),
    ]
    for typ, f, note_, total in person_specs:
        start = len(rows)
        for i in range(1, 501):
            n_ = f'INDEX(人员_姓名,{i})'
            e = esc(f'{n_}&""')
            add(f'"{typ}"', f'{n_}&""', '""', f'IF({n_}="",0,ROUND({f.format(i=i, e=e)},2))', note_)
        if total:
            a, b = start + 7, len(rows) + 6
            add(f'"{typ}"', '"（名字不在人员表里的）"', '""', f'ROUND({total}-SUM($AD${a}:$AD${b}),2)',
                '"人员没填或不在【基本信息】⑧里"')
    start = len(rows)
    for i in range(1, 101):
        n_ = f'IFERROR(INDEX(收_往来对象,MATCH({i},收_往来序,0))&"","")'
        e = esc(f'AB{{r}}')
        bal = (f'ROUND(SUMIFS(期初_金额,期初_类型,"其他应收",期初_对象,{e})-SUMIFS(期初_金额,期初_类型,"其他应付",期初_对象,{e})'
               f'-SUMIFS(收_净额,收_归类,"往来款",收_往来对象,{e},收_日期,"<="&{D}),2)')
        rows.append(('IF(AG{r}<0,"其他应付","其他应收")', n_, '""', 'IF(AB{r}="",0,ABS(AG{r}))',
                     'IF(AG{r}<0,"我们欠他（往来款）","他欠我们（往来款）")', bal))
    a, b = start + 7, len(rows) + 6
    rows.append(('IF(AG{r}<0,"其他应付","其他应收")', '"（往来对象没填的）"', '""', 'ABS(AG{r})', '""',
                 f'ROUND(资产负债表!$K$20-SUM($AG${a}:$AG${b}),2)'))
    add('"短期借款"', '""', '""', 'ROUND(资产负债表!$F$13,2)', '"银行贷款"')
    add('"固定资产"', '""', '""', 'ROUND(资产负债表!$C$16,2)', '"买价，不提折旧"')
    add('"实收资本"', '""', '""', 'ROUND(资产负债表!$F$16,2)', '""')
    add('"应交税费"', '""', '""', 'ROUND(资产负债表!$F$14-资产负债表!$C$15,2)', '"负数＝留抵（交多了）"')
    last = 6 + len(rows)
    for j, row in enumerate(rows):
        r = 7 + j
        typ, obj, proj, amt, nt = row[:5]
        ws[f'AA{r}'] = '=' + typ.format(r=r)
        ws[f'AB{r}'] = '=' + obj.format(r=r)
        ws[f'AC{r}'] = '=' + proj.format(r=r)
        ws[f'AD{r}'] = '=' + amt.replace('{r}', str(r))
        ws[f'AE{r}'] = '=' + nt.replace('{r}', str(r))
        if len(row) > 5:
            ws[f'AG{r}'] = '=' + row[5].replace('{r}', str(r))
        ws[f'AF{r}'] = f'=N(AF{r - 1})+IF(ROUND(AD{r},2)=0,0,1)'
    for c, h in zip(['AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG'], ['类型', '对象', '项目', '金额', '说明', '序', '带正负']):
        ws[f'{c}6'] = h
    # ---- ① visible list in the 期初余额 layout
    setc(ws, 'A5', '① 期初余额（复制到新账套【期初余额】）', style_of=bs['A26'])
    ws.merge_cells('A5:E5')
    for c in 'ABCDE':
        copy_style(src[f'{c}4'], ws[f'{c}6'])
        ws[f'{c}6'] = src[f'{c}4'].value
    nvis = 600
    for k in range(1, nvis + 1):
        r = 6 + k
        m = f'MATCH({k},$AF$7:$AF${last},0)'
        for c, h in zip('ABCDE', ['AA', 'AB', 'AC', 'AD', 'AE']):
            ws[f'{c}{r}'] = f'=IF({k}>$AF${last},"",INDEX(${h}$7:${h}${last},{m}))'
        ws[f'D{r}'].number_format = MONEY
    ws['F6'] = '=IF($AF$' + str(last) + '>' + str(nvis) + ',"⚠ 超过 ' + str(nvis) + ' 行，只列了前 ' + str(nvis) + ' 行","共 "&$AF$' + str(last) + '&" 行")'
    ws['F6'].font = F_GRAY
    ws.conditional_formatting.add(f'A7:E{6 + nvis}', expr_rule('$A7<>""', border=True))
    # ---- ② accounts
    setc(ws, 'H5', '② 账户余额（复制到新账套【基本信息】②「建账日余额」）', style_of=bs['A26'])
    ws.merge_cells('H5:L5')
    for c, h in zip('HIJKL', ['账户名称', '类型', '所属人', '余额', '说明']):
        setc(ws, f'{c}6', h, style_of=hdr)
    for i in range(1, 41):
        r = 6 + i
        ws[f'H{r}'] = f'=INDEX(账户_名称,{i})&""'
        ws[f'I{r}'] = f'=IF(H{r}="","",INDEX(账户_类型,{i})&"")'
        ws[f'J{r}'] = f'=IF(H{r}="","",INDEX(账户_所属人,{i})&"")'
        ws[f'K{r}'] = f'=IF(H{r}="","",ROUND(INDEX(_汇!$E$759:$E$798,{i}),2))'
        ws[f'L{r}'] = (f'=IF(H{r}="","",IF(I{r}="专户",IF(ROUND(K{r},2)<>0,"⚠ 专户应为 0",""),IF(I{r}="个人户",'
                       f'IF(K{r}<0,"负＝公司欠他（他垫的）",IF(K{r}>0,"正＝他手上有公司的钱","")),"")))')
        ws[f'K{r}'].number_format = MONEY
    ws.conditional_formatting.add('H7:L46', expr_rule('$H7<>""', border=True))
    # ---- ③ check against the balance sheet
    chk_top = 49
    setc(ws, f'H{chk_top}', '③ 核对：跟【资产负债表】同一天的数比', style_of=bs['A26'])
    ws.merge_cells(f'H{chk_top}:L{chk_top}')
    for c, h in zip('HIJK', ['项目', '这张表合计', '资产负债表', '差额']):
        setc(ws, f'{c}{chk_top + 1}', h, style_of=hdr)
    S = lambda t: f'SUMIF($AA$7:$AA${last},"{t}",$AD$7:$AD${last})'
    checks = [
        ('应收账款（应收−预收）', S('应收账款'), '资产负债表!$C$7-资产负债表!$F$7'),
        ('应付账款（应付−预付）', S('应付账款'), '资产负债表!$F$6-资产负债表!$C$8'),
        ('应付工资', S('应付工资'), '资产负债表!$F$8'),
        ('个人借款', S('个人借款'), '资产负债表!$F$10'),
        ('备用金', S('备用金'), '资产负债表!$C$12'),
        ('保证金押金', S('保证金押金'), '资产负债表!$C$11'),
        ('代收代付', S('代收代付'), '资产负债表!$C$13'),
        ('往来款（其他应收−其他应付）', f'{S("其他应收")}-{S("其他应付")}', '资产负债表!$C$14-资产负债表!$F$12'),
        ('银行＋现金＋专户', 'SUMIFS($K$7:$K$46,$I$7:$I$46,"<>个人户")', '资产负债表!$C$6'),
        ('个人户（他手上的−他垫的）', f'SUMIFS($K$7:$K$46,$I$7:$I$46,"个人户")-{S("个人垫付")}',
         '资产负债表!$C$10-资产负债表!$F$11'),
    ]
    for j, (lab, mine, theirs) in enumerate(checks):
        r = chk_top + 2 + j
        ws[f'H{r}'] = lab
        ws[f'I{r}'] = f'=ROUND({mine},2)'
        ws[f'J{r}'] = f'=ROUND({theirs},2)'
        ws[f'K{r}'] = f'=ROUND(I{r}-J{r},2)'
        for c in 'IJK':
            ws[f'{c}{r}'].number_format = MONEY
    end = chk_top + 1 + len(checks)
    ws[f'L{chk_top + 1}'] = f'=IF(SUMPRODUCT(ABS($K${chk_top + 2}:$K${end}))<0.01,"✓ 都对上了","✗ 有对不上的，看差额")'
    ws['C4'] = f'=IF(SUMPRODUCT(ABS($K${chk_top + 2}:$K${end}))<0.01,"✓ 合计跟资产负债表一致","✗ 跟资产负债表对不上（看右下③）")'
    ws['C4'].font = F_BOLD
    for c, w in {'A': 12, 'B': 26, 'C': 16, 'D': 15, 'E': 34, 'F': 14, 'G': 2, 'H': 26, 'I': 15, 'J': 15, 'K': 15, 'L': 24}.items():
        ws.column_dimensions[c].width = w
    for c in ['AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG']:
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = 'A7'
    link(ws, 'K3', '← 回首页', '首页', 'A1')
    ws.protection.sheet = True
    ws.protection.formatCells = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.autoFilter = False
    ws.protection.sort = False
    return last


# --------------------------------------------------------------------------------------------------------------------
# 数据校验: two more checks (本地税 not spread; 往来款 without a counterparty)
# --------------------------------------------------------------------------------------------------------------------
def jiaoyan(wb):
    ws = wb['数据校验']
    assert ws['A39'].value == 15 and ws['A41'].value.startswith('④')
    xlmod.shift_region(wb, ws, 40, 700, 1, 7, 2, 0)
    new = [
        (16, '本地税没摊出去的（那一年没有开票，各年合计）', '=ROUND(SUM(汇_未摊税),2)', '⚠',
         '没选项目的税款（本地交的）按当年开票额分到项目；哪一年没开票就分不出去，留在公司。看【费用分摊】④'),
        (17, '往来款没填对象的余额（人员、供应商、客户都空着）',
         '=ROUND(-SUMIFS(收_净额,收_归类,"往来款",收_往来对象,""),2)', '⚠',
         '往来款要填是谁的（人员、供应商或客户），不然【资产负债表】往来款按对象里只能算「其他」'),
    ]
    for j, (no, lab, f, mark, why) in enumerate(new):
        r = 40 + j
        for c in 'ABCDEFG':
            copy_style(ws[f'{c}39'], ws[f'{c}{r}'])
        ws[f'A{r}'] = no
        ws[f'B{r}'] = lab
        ws[f'C{r}'] = f
        ws[f'D{r}'] = f'=IF(ABS(C{r})>=0.01,"{mark}","✓")'
        ws[f'G{r}'] = why
    ws['F4'] = ws['F4'].value + '+IF(ABS(C40)>=0.01,1,0)+IF(ABS(C41)>=0.01,1,0)'


# --------------------------------------------------------------------------------------------------------------------
# 首页: links to the merged 基本信息 blocks and the new sheet; 欠薪补发 gone; how to book the new cases
# --------------------------------------------------------------------------------------------------------------------
def shouye(wb):
    from openpyxl.worksheet.hyperlink import Hyperlink
    ws = wb['首页']
    def setlink(ref, text, sheet, cell='A1', note=None, note_ref=None):
        c = ws[ref]
        c.value = text
        c.hyperlink = Hyperlink(ref=ref, location=f"'{sheet}'!{cell}", display=text)
        if note is not None:
            ws[note_ref] = note
    # 基本信息（灰）block: rows 28-31
    setlink('B28', '项目档案', '项目档案', 'A1', '项目、合同、保证金、质保金、开工、自营/挂靠', 'C28')
    setlink('H28', '基本信息 ⑥甲方', '基本信息', 'V4', '甲方/总包（原「甲方信息」）', 'I28')
    setlink('B29', '基本信息 ⑦供应商', '基本信息', 'AD4', '材料商、分包、机械（原「供应商信息」）', 'C29')
    setlink('H29', '基本信息 ⑧人员', '基本信息', 'AO4', '工人、管理人员、老板、过账人员（原「人员信息」）', 'I29')
    setlink('B30', '基本信息 ⑨工资标准', '基本信息', 'AZ4', '日工资/月薪，涨工资加一行（原「工资标准」）', 'C30')
    setlink('H30', '基本信息 ①～⑤', '基本信息', 'A1', '参数、账户、收支项目、归类说明（五张合成一张）', 'I30')
    # 查看（绿）: 欠薪补发 → 期末余额表
    setlink('B38', '期末余额表', '期末余额表', 'A1', '换账套用：期末余额复制到新账套期初', 'C38')
    # tips
    ws['E54'] = '照常记劳务费，人员＝他；【工资汇总】选他的名字看每个月应发、已发、欠多少'
    tips = [
        ('个税、社保合计交的一笔', '银行那笔记「内部转账」转到「个税社保代缴户」（跟银行流水一致），再在这个户里按人拆：'
                                '员工个税、社保个人部分记工资（人员＝他），公司部分记「办公室-社保费」；拆完余额 0'),
        ('挂靠项目（只抽管理费）', '【项目档案】经营方式选「挂靠」：不分摊公司待摊费用，收入、成本照样进项目账'),
        ('异地预缴税 / 本地交的税', '收支项目「税款」：异地预缴的选那个项目（直接算它的税金）；本地交的项目空着（按开票额分摊到各项目）'),
        ('别人的账户替公司付了钱（如爱思强）', '【基本信息】②加一个账户，类型「个人户」、所属人填他；付的、退的都记这个账户'),
    ]
    last_tip = 57
    assert ws['B59'].value == '注意' and ws['B58'].value is None
    xlmod.shift_region(wb, ws, 58, 70, 1, 12, len(tips), 0)
    for i, (a, b) in enumerate(tips):
        r = last_tip + 1 + i
        for c in range(2, 13):
            copy_style(ws.cell(last_tip, c), ws.cell(r, c))
        ws[f'B{r}'] = a
        ws[f'E{r}'] = b
        ws.merge_cells(f'B{r}:C{r}')
        ws.merge_cells(f'E{r}:L{r}')
    q = wb['期初余额']
    q['A2'] = q['A2'].value + '换账套时：旧账套【期末余额表】左边那张表（A～E）复制过来，选择性粘贴「数值」到这里第 5 行起就行。'
    return len(tips)


def drop_qianxin(wb):
    xlmod.delete_sheet(wb, '欠薪补发')


RENAMES = [('【人员信息】', '【基本信息】⑧人员'), ('【供应商信息】', '【基本信息】⑦供应商'), ('【甲方信息】', '【基本信息】⑥甲方'),
           ('【工资标准】', '【基本信息】⑨工资标准'), ('【欠薪补发】', '【工资汇总】')]


def texts(wb):
    n = 0
    for ws in wb.worksheets:
        for c in ws._cells.values():
            v = c._value
            if isinstance(v, str) and '【' in v:
                nv = v
                for a, b in RENAMES:
                    nv = nv.replace(a, b)
                if nv != v:
                    c._value = nv
                    n += 1
    ws = wb['数据校验']
    fixes = {'B16': ('供应商信息：', '基本信息⑦供应商：'), 'B17': ('人员信息：', '基本信息⑧人员：'),
             'G19': ('在 H 列下拉选一个归类', '在【基本信息】③的「归类」列下拉选一个'),
             'G20': ('在 K 列下拉选一个归类', '在【基本信息】④的「归类」列下拉选一个')}
    for ref, (a, b) in fixes.items():
        v = ws[ref].value
        assert a in v, (ref, v)
        ws[ref] = v.replace(a, b)
    return n


def run_all(wb, report, log):
    zijin(wb); log('资金报表')
    zhanghu(wb); log('账户明细')
    geren(wb); log('个人往来')
    yingshou(wb); log('应收账款')
    yingshou_dz(wb); log('应收对账')
    xiangmu_zhang(wb); log('项目账')
    xiangmu_lrb(wb); log('项目利润表')
    feiyong(wb); log('费用分摊')
    yonggong(wb); log('用工成本表')
    gongzi_hz(wb); log('工资汇总')
    tax_statements(wb); log('利润表/资产负债表/盈亏平衡表 税金口径')
    balance_wanglai(wb); log('资产负债表 往来款')
    report['期末余额表候选行'] = qimo(wb); log('期末余额表')
    jiaoyan(wb); log('数据校验')
    shouye(wb); log('首页')
    drop_qianxin(wb); log('欠薪补发 deleted')
    report['改了说明文字的格子'] = texts(wb); log('texts')
