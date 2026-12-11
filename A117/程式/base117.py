"""base117.py：改她那本「资金台帐报表」原来的表（每一处都先 assert 原来的内容，只适用 2026-12-11 上传的那本）。

  · 基础资料：账户档案、收支类别、客户、供应商、项目的示例资料清掉（build 再写她的或示范的）；参数加公司名称、账簿启用日期、
    默认分成比例、最后记录日期、期初可支配余额（原来的「非账户工作表数」拿掉：她的檔没有核对表，没有公式用它）；
    账户核对加一条；右边加「七、利润项目」。
  · 数据录入：示例流水清掉；右边隐藏的辅助栏 R 账户序、S 日序、T 净额；说明加一句。
  · 收支报表：「未列示」那两行的 SUM 原来从别的月份起算（多个月有数时算错），改成每个月自己那一栏。
  · 「现金」账户子表改名「账户明细」，B2 选账户（原来就有下拉）。
"""
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import FormulaRule

from layout117 import (JC, LR, SZ, ZM, ZM_OLD, HB, YD, RY, LR1, LR2, LR_HELP, ACC1, ACC2, CAT1, CAT2, CUS1, CUS2,
                       PRJ1, PRJ2, PARAM_ROWS as P, PI1, PI2)
import style117 as S


def clear(ws, rng):
    for row in ws[rng]:
        for c in row:
            c.value = None


def jichu(wb):
    ws = wb[JC]
    assert str(ws['A3'].value).startswith('一、账户档案') and str(ws['H3'].value).startswith('二、收支类别')
    assert str(ws['Q5'].value) == '管理年度' and str(ws['Q7'].value) == '非账户工作表数' and ws['Q8'].value is None
    assert str(ws['F5'].value).startswith('=IF($B5="","",IF(COUNTIF($B$5:$B$34,$B5)>1,')
    # 示例资料清掉
    clear(ws, f'B{ACC1}:E{ACC2}')
    clear(ws, f'H{CAT1}:I{CAT2}')
    clear(ws, f'K{CUS1}:K{CUS2}')
    clear(ws, f'M{CUS1}:M{CUS2}')
    clear(ws, f'O{PRJ1}:O{PRJ2}')
    # 账户核对：账簿启用以后才开的账户，期初要填 0（钱进来记一笔流水）
    for r in range(ACC1, ACC2 + 1):
        f = str(ws[f'F{r}'].value)
        assert f.endswith('""))))'), f
        ws[f'F{r}'] = (f[:-len('""))))')] + f'IF(AND(N($D{r})<>0,$E{r}<>"",ISNUMBER(账簿启用日),N($E{r})>账簿启用日),'
                       f'"△账簿启用以后才开的账户：期初余额填 0，钱进来记一笔流水（不然每日账簿那天对不上）",""))))')
    # 参数：原来的「非账户工作表数」拿掉（她的檔没有核对表，公式里没用到），换成这次的
    del wb.defined_names['非账户表数']
    for c in 'QRS':
        ws[f'{c}7'].value = None
    rows = [
        ('company', '公司名称', None, None, '首页标题用，空着也行。'),
        ('start', '账簿启用日期', None, S.DATE, '第一笔业务那天（开账以前没清的往来填【往来单位】的期初）。'),
        ('share', '默认分成比例', 0.8, S.PCT2, '被投资方分给我们的利润比例，填 80% 或 80（【往来单位】可以每家单独填）。'),
    ]
    for key, lab, val, fmt, tip in rows:
        r = P[key]
        S.inp(ws, f'Q{r}', lab)
        S.inp(ws, f'R{r}', val, fmt=fmt)
        S.put(ws, f'S{r}', tip, font=Font(name=S.FONT, size=9, color=S.C_AMBER),
              al=Alignment(horizontal='left', vertical='center'), border=S.NOBOX)
    ws[f'R{P["company"]}'].alignment = Alignment(horizontal='center', vertical='center', shrink_to_fit=True)
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='100', allow_blank=True,
                        showErrorMessage=True, errorTitle='分成比例', error='分成比例填 80% 或 80（0～100）。')
    dv.add(f'R{P["share"]}')
    ws.add_data_validation(dv)
    calcs = [
        ('last', '最后记录日期', '=MAX(MAX(流水日序),MAX(业务日序))', S.DATE,
         '自动算：【数据录入】【业务明细】最后一笔的日期（各报表空着就看这一天）。'),
        ('open', '期初可支配余额', None, S.MONEY, '自动算：开账时各账户余额＋期初应收－期初应付。'),
    ]
    import f117
    for key, lab, f, fmt, tip in calcs:
        r = P[key]
        S.put(ws, f'Q{r}', lab, font=Font(name=S.FONT, size=10), fill_=S.C_VAL)
        S.calc(ws, f'R{r}', f if f else '=' + f117.avail('账簿启用日-1'), fmt=fmt, align='center')
        S.put(ws, f'S{r}', tip, font=Font(name=S.FONT, size=9, color=S.C_AMBER),
              al=Alignment(horizontal='left', vertical='center'), border=S.NOBOX)
    # 七、利润项目
    ws.merge_cells('U3:W3')
    S.section(ws, 'U3', '七、利润项目（【业务明细】经营收入、经营支出分到哪一项）')
    ws.row_dimensions[3].height = 50              # 原来第 3 行就是 50 高（各块的标题会换行）
    S.head(ws, 'U4', '项目名称 ★')
    S.head(ws, 'V4', '收入 / 支出 ★')
    S.head(ws, 'W4', '核对')
    S.head(ws, 'X4', '收入累计')
    S.head(ws, 'Y4', '支出累计')
    for r in range(PI1, PI2 + 1):
        S.inp(ws, f'U{r}')
        S.inp(ws, f'V{r}')
        S.calc(ws, f'W{r}', f'=IF($U{r}="","",IF(COUNTIF($U${PI1}:$U{r},$U{r})>1,"※名称重复了（只认上面那一个）",'
                            f'IF($V{r}="","※没选收入还是支出",IF(AND($V{r}<>"收入",$V{r}<>"支出"),"※收入 / 支出要从下拉选",""))))',
               align='left')
        prev = 0 if r == PI1 else f'N(X{r - 1})'
        prev2 = 0 if r == PI1 else f'N(Y{r - 1})'
        ws[f'X{r}'] = f'={prev}+IF(AND($U{r}<>"",$V{r}="收入",COUNTIF($U${PI1}:$U{r},$U{r})=1),1,0)'
        ws[f'Y{r}'] = f'={prev2}+IF(AND($U{r}<>"",$V{r}="支出",COUNTIF($U${PI1}:$U{r},$U{r})=1),1,0)'
    S.dv_list(ws, f'V{PI1}:V{PI2}', '"收入,支出"')
    S.hint_cf(ws, f'W{PI1}:W{PI2}')
    S.widths(ws, {'T': 2.5, 'U': 18, 'V': 11, 'W': 26})
    S.hide_cols(ws, 'X', 'Y')
    a2 = str(ws['A2'].value)
    assert a2.startswith('淡黄色格子是要你填的'), a2
    ws['A2'] = a2 + '右边「七、利润项目」是【业务明细】经营收入、经营支出用的分项；往来对象（借给谁、谁借给我们）在【往来单位】。'


def luru(wb):
    ws = wb[LR]
    assert str(ws['C4'].value) == '公司账户 ★' and str(ws['P4'].value) == '核对'
    assert ws['R4'].value is None and ws['S5'].value is None
    for r in range(LR1, LR2 + 1):
        for c in 'BCDEFGIJMNO':
            ws[f'{c}{r}'].value = None
    a, d, n = LR_HELP['aidx'], LR_HELP['day'], LR_HELP['net']
    ws[f'{a}4'], ws[f'{d}4'], ws[f'{n}4'] = '账户序', '日序', '净额'
    for r in range(LR1, LR2 + 1):
        ws[f'{a}{r}'] = f'=IF($C{r}="",0,IFERROR(MATCH($C{r},账户表,0),0))'
        ws[f'{d}{r}'] = f'=IF(ISNUMBER($B{r}),IF(AND($B{r}>=DATE(2000,1,1),$B{r}<=DATE(2100,12,31)),INT($B{r}),0),0)'
        ws[f'{n}{r}'] = f'=IF(OR(${a}{r}=0,${d}{r}=0),0,ROUND(N($F{r})-N($G{r}),2))'
    S.hide_cols(ws, 'Q', 'T')
    a2 = str(ws['A2'].value)
    assert a2.startswith('选账户 → 余额自动结'), a2
    ws['A2'] = ('这一张记钱进出哪个账户（流水）。这笔钱是什么业务（借出、收回、借入、归还、利息、项目利润、经营收支）另外记在'
                '【业务明细】，利润只从那里算；每天到【每日账簿】或【首页】看「差额」是不是 0。' + a2)
    ws.row_dimensions[2].height = 36


def shouzhi(wb):
    """「未列示（自动补差）」：原来 E6:N6、D51:N51 的 SUM 从别的月份起算，多个月有数时会错，改成每个月自己那一栏。"""
    ws = wb[SZ]
    assert str(ws['B6'].value) == '未列示（自动补差，别删）' and str(ws['B51'].value) == '未列示（自动补差，别删）'
    assert str(ws['B49'].value) == '支出总额（不含内部转账）' and str(ws['B93'].value) == '支出总额（不含内部转账）'
    assert str(ws['E6'].value) == '=ROUND(E4-SUM(D7:INDEX(E:E,ROW($B$49)-2)),2)', ws['E6'].value
    for c in range(3, 15):
        L = CL(c)
        ws[f'{L}6'] = f'=ROUND({L}4-SUM({L}7:INDEX({L}:{L},ROW($B$49)-2)),2)'
        ws[f'{L}51'] = f'=ROUND({L}49-SUM({L}52:INDEX({L}:{L},ROW($B$93)-2)),2)'


def zhanghu(wb, first_account):
    ws = wb[ZM_OLD]
    assert str(ws['B2'].value) == '=IF(基础资料!B5="","",基础资料!B5)' and str(ws['A3'].value) == '期初余额'
    ws.title = ZM
    ws['B2'] = first_account or None
    c2 = str(ws['C2'].value)
    ws['C2'] = '← 选一个账户（下拉），下面就列出这个账户的每一笔流水。下面整块是一条公式的结果，在里面打字会把公式顶掉；要改数据去【数据录入】改。'


def dates(wb, month_start, month_end, last_day, year):
    """汇报表、月度汇报表、任意时间段收支报表打开时看的日期，管理年度。"""
    hb = wb[HB]
    assert hb['B3'].value is not None and hb['E3'].value is not None and hb['B41'].value is not None
    hb['B3'] = month_start
    hb['E3'] = month_end
    hb['B41'] = last_day
    hb['K41'] = month_start
    yd = wb[YD]
    assert str(yd['A20'].value) == '报表月份'
    yd['B20'] = month_start
    ry = wb[RY]
    assert str(ry['A3'].value) == '开始日期'
    ry['B3'] = month_start
    ry['B4'] = month_end
    wb[JC]['R5'] = year


def apply(wb):
    jichu(wb)
    luru(wb)
    shouzhi(wb)
