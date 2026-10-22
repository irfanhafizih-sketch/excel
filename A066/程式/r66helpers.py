"""A066 second revision, part 3: the hidden helper sheets.
- _参数: 税金口径 (实缴 / 估算);
- _表: 经营方式 per project; drop-down lists without gaps (a row inserted in one block of 基本信息 no longer cuts
  the last name off a list);
- _收: gross money in / out, the other account's type and owner (for transfers), taxes split into 异地 (paid for a
  project) and 本地 (no project), first row of every 往来 counterparty;
- 挂靠 projects leave the 待摊 allocation base (_收 AJ, _付 R, _考 AO / AP..AW);
- _应: every invoice carries its share of the year's 本地 tax (摊税 = 开票额 × that year's rate);
- _汇: the year table now runs 2023～2062 (was 2023～2030: after 2030 nothing was allocated) and carries the tax
  pool, base, rate, allocated and not allocated."""
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI

import xlmod
from r66common import add_name, esc

Y0, Y1 = 2023, 2062            # year table
NY = Y1 - Y0 + 1


def params(wb):
    ws = wb['_参数']
    ws['A20'] = '税金口径'
    ws['B20'] = '=IF(TRIM(基本信息!$B$17&"")="估算","估算","实缴")'
    add_name(wb, 'P_税金口径', '_参数!$B$20')


def table(wb):
    ws = wb['_表']
    ws['N1'] = '经营方式'
    for k in range(1, 201):
        r = k + 1
        ws[f'N{r}'] = (f'=IF(A{r}="","",IF(TRIM(INDEX(项目档案!$M$4:$M$20000,{k}+1)&"")="挂靠","挂靠","自营"))')
    add_name(wb, '项目_经营方式', '_表!$N$2:$N$201')
    # gap-free lists for the drop-downs: (source column, rows, count column, list column, name)
    lists = [('Z', 41, 'BA', 'BB', '账户列表'), ('A', 201, 'BC', 'BD', '项目列表'), ('AE', 201, 'BE', 'BF', '甲方列表'),
             ('O', 501, 'BG', 'BH', '供应商列表'), ('T', 501, 'BI', 'BJ', '人员列表')]
    for src, last, cnt, lst, name in lists:
        ws[f'{cnt}1'] = name + '序'
        ws[f'{lst}1'] = name
        for r in range(2, last + 1):
            ws[f'{cnt}{r}'] = f'=N({cnt}{r - 1})+IF({src}{r}="",0,1)'
            ws[f'{lst}{r}'] = (f'=IF(ROWS(${lst}$2:{lst}{r})>${cnt}${last},"",'
                               f'INDEX(${src}$2:${src}${last},MATCH(ROWS(${lst}$2:{lst}{r}),${cnt}$2:${cnt}${last},0))&"")')
        add_name(wb, name, f'OFFSET(_表!${lst}$2,0,0,MAX(1,_表!${cnt}${last}),1)')


def shou(wb):
    ws = wb['_收']
    cols = {
        'AL': ('流入', '=MAX(J{r},0)'),
        'AM': ('流出', '=MAX(-J{r},0)'),
        'AN': ('对方类型', '=IF(O{r}="","",IFERROR(INDEX(账户_类型,MATCH(O{r},账户_名称,0))&"",""))'),
        'AO': ('对方人', '=IF(O{r}="","",IFERROR(INDEX(账户_所属人,MATCH(O{r},账户_名称,0))&"",""))'),
        'AP': ('税额', '=IF(T{r}="税费",-J{r},0)'),
        'AQ': ('异地税', '=IF(AND(T{r}="税费",W{r}<>""),-J{r},0)'),
        'AR': ('本地税', '=IF(AND(T{r}="税费",W{r}=""),-J{r},0)'),
        'AS': ('往来首行', '=IF(OR(T{r}<>"往来款",AF{r}=""),0,IF(COUNTIFS($T$2:T{r},"往来款",$AF$2:AF{r},'
                          + esc('AF{r}') + ')=1,1,0))'),
        'AT': ('往来序', '=N(AT{p})+AS{r}'),
    }
    for col, (title, f) in cols.items():
        ws[f'{col}1'] = title
        for r in range(2, 5002):
            ws[f'{col}{r}'] = f.format(r=r, p=r - 1)
        add_name(wb, '收_' + title, f'_收!${col}$2:${col}$5001')
    # 挂靠 projects: not part of the base
    for r in range(2, 5002):
        ws[f'AJ{r}'] = (f'=IF(AND(AC{r}="项目成本",W{r}<>"",IFERROR(INDEX(项目_经营方式,MATCH(W{r},项目_名称,0)),"")<>"挂靠"),'
                        f'IF(P_分摊依据="直接成本",-J{r},IF(OR(AB{r}="人工",AB{r}="分包",AB{r}="机械"),-J{r},0)),0)')


def fu(wb):
    ws = wb['_付']
    for r in range(2, 4002):
        ws[f'R{r}'] = (f'=IF(AND(N{r}=1,D{r}<>"",IFERROR(INDEX(项目_经营方式,MATCH(D{r},项目_名称,0)),"")<>"挂靠"),'
                       f'IF(P_分摊依据="直接成本",G{r},IF(OR(F{r}="分包",F{r}="机械"),G{r},0)),0)')


SLOTS = [('P', 'R'), ('S', 'U'), ('V', 'X'), ('Y', 'AA'), ('AB', 'AD'), ('AE', 'AG'), ('AH', 'AJ'), ('AK', 'AM')]
FLAGS = ['AX', 'AY', 'AZ', 'BA', 'BB', 'BC', 'BD', 'BE']
SHARES = ['AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW']


def kao(wb):
    ws = wb['_考']
    for k, f in enumerate(FLAGS):
        ws[f'{f}1'] = f'挂靠{k + 1}'
    for r in range(2, 2002):
        for (proj, amt), f, sh in zip(SLOTS, FLAGS, SHARES):
            ws[f'{f}{r}'] = f'=IF({proj}{r}="",0,IF(IFERROR(INDEX(项目_经营方式,MATCH({proj}{r},项目_名称,0)),"")="挂靠",1,0))'
            ws[f'{sh}{r}'] = (f'=IF(AN{r}*{amt}{r}*(1-{f}{r})=0,0,'
                              f'{amt}{r}*IFERROR(INDEX(汇_费率,YEAR(B{r})-{Y0}+1),0))')
        ws[f'AO{r}'] = f'=AN{r}*(' + '+'.join(f'{amt}{r}*(1-{f}{r})' for (_, amt), f in zip(SLOTS, FLAGS)) + ')'


def ying(wb):
    ws = wb['_应']
    ws['P1'] = '摊税'
    for r in range(2, 1002):
        ws[f'P{r}'] = f'=IF(AND(M{r}=1,J{r}<>0),J{r}*IFERROR(INDEX(汇_税率,YEAR(B{r})-{Y0}+1),0),0)'
    add_name(wb, '应_摊税', '_应!$P$2:$P$1001')


def hui(wb):
    """year table -> _汇!BR2:CE42"""
    ws = wb['_汇']
    g = ws['G3'].value                 # the 已摊 formula of 2023, to rebuild for any row
    e = ws['E3'].value
    assert '$A3' in g and '$A3' in e
    head = ['年', '待摊池收', '待摊池考', '待摊池', '基数', '费率', '已摊', '未摊', '本地税', '开票基数', '税率', '已摊税',
            '未摊税', '异地税']
    cols = ['BR', 'BS', 'BT', 'BU', 'BV', 'BW', 'BX', 'BY', 'BZ', 'CA', 'CB', 'CC', 'CD', 'CE']
    ws['BR1'] = ('① 每年：待摊池÷分摊基数＝管理费率（挂靠项目不算基数）；本地税（没选项目的税款）÷当年开票额＝本地税分摊率'
                 '（2023～2062 年）')
    for c, h in zip(cols, head):
        ws[f'{c}2'] = h
    for i in range(NY):
        r = 3 + i
        d1, d2 = f'DATE($BR{r},1,1)', f'DATE($BR{r},12,31)'
        ws[f'BR{r}'] = Y0 if i == 0 else f'=BR{r - 1}+1'
        ws[f'BS{r}'] = f'=-SUMIFS(收_净额,收_归属,"待摊费用",收_日期,">="&{d1},收_日期,"<="&{d2})'
        ws[f'BT{r}'] = f'=SUMIFS(考_未分摊,考_计提,1,考_年月,">="&$BR{r}*100+1,考_年月,"<="&$BR{r}*100+12)'
        ws[f'BU{r}'] = f'=BS{r}+BT{r}'
        ws[f'BV{r}'] = e.replace('$A3', f'$BR{r}')
        ws[f'BW{r}'] = f'=IF(BV{r}>0,BU{r}/BV{r},0)'
        ws[f'BX{r}'] = g.replace('$A3', f'$BR{r}')
        ws[f'BY{r}'] = f'=ROUND(BU{r}-BX{r},2)'
        ws[f'BZ{r}'] = f'=SUMIFS(收_本地税,收_日期,">="&{d1},收_日期,"<="&{d2})'
        ws[f'CA{r}'] = f'=SUMIFS(应_开票额,应_有效,1,应_日期,">="&{d1},应_日期,"<="&{d2})'
        ws[f'CB{r}'] = f'=IF(CA{r}>0,BZ{r}/CA{r},0)'
        ws[f'CC{r}'] = f'=SUMIFS(应_摊税,应_日期,">="&{d1},应_日期,"<="&{d2})'
        ws[f'CD{r}'] = f'=ROUND(BZ{r}-CC{r},2)'
        ws[f'CE{r}'] = f'=SUMIFS(收_异地税,收_日期,">="&{d1},收_日期,"<="&{d2})'
    last = 2 + NY
    names = ['汇_年', '汇_待摊池收', '汇_待摊池考', '汇_待摊池', '汇_基数', '汇_费率', '汇_已摊', '汇_未摊', '汇_本地税',
             '汇_开票基数', '汇_税率', '汇_已摊税', '汇_未摊税', '汇_异地税']
    for n, c in zip(names, cols):
        add_name(wb, n, f'_汇!${c}$3:${c}${last}')
    # nothing may still point at the old table A2:H10
    refs = xlmod.find_refs(wb, '_汇', lambda r, c: r is not None and c is not None and 2 <= r <= 10 and 1 <= c <= 8)
    import re
    def inside(x):
        if not x.startswith('_汇!'):
            return False
        m = re.match(r'_汇!([A-Z]+)(\d+)$', x)
        return CI(m.group(1)) <= 8 and int(m.group(2)) <= 10
    refs = [x for x in refs if not inside(x)]
    assert not refs, refs
    for r in range(1, 11):
        for c in range(1, 9):
            ws.cell(r, c).value = None
    ws['A1'] = '① 年度表移到 BR 列（2023～2062 年）'
