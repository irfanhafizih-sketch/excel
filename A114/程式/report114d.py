"""Report book, part D (2026-12-17): 站点经营分析 (three blocks: 本月, 本年累计, 累计 since 开账 / 竣工), 分时电量分析 (one station or all:
尖峰平谷 kWh of the platform and the power bills, the income and the power cost of each period estimated by kWh × the price ratio),
枪口利用率 (充电总时长 ÷ 可用枪时, month / year / cumulative), 站点月度趋势 (① 单站点趋势 ② 单站盈利趋势 for the year picked on 首页).

Period values come from the 站点矩阵 running totals (c_*): value of station i over months lo..hi = c(hi) − c(lo − 1)."""
from rbase114 import *
from report114 import lined, table
from ledger114 import TOUK, BILLK

NL = 12 if SMALL else N_ST                 # 每张表最多列几个站点
D_ = lambda k: lambda i: f'INDEX(zdd_{k},{i})'
PCT = '0.00%;[Red]-0.00%;"-"'
MONTHS1 = '0.0'
# the three blocks: (label formula, lo, hi, days)
BLOCKS = [('本月', '="① 本月（"&期间&"）"', '本月起', '本月止', '本月天数'),
          ('本年', '="② 本年累计（"&选年&"年1～"&选月&"月）"', '年起序', '末序', '本年天数'),
          ('累计', '="③ 累计（开账以来："&TEXT(开账日期,"yyyy年m月")&"～"&期间&"；开账以后竣工的＝从竣工开始）"', '1', '末序', '累计天数')]


def period_names(ws):
    """the month numbers of the three blocks (named cells on the 站点经营分析 sheet, hidden columns)"""
    items = [('本月起', '=IF(本月序<1,1,本月序)', INT), ('本月止', '=IF(本月序<1,0,本月序)', INT),
             ('本月天数', '=IF(本月序<1,0,当月天数)', INT),
             ('本年天数', '=IF(末序<年起序,0,DATE(YEAR(开账日期),MONTH(开账日期)+末序,1)-DATE(YEAR(开账日期),MONTH(开账日期)+年起序-1,1))', INT),
             ('累计天数', '=IF(末序<1,0,DATE(YEAR(开账日期),MONTH(开账日期)+末序,1)-DATE(YEAR(开账日期),MONTH(开账日期),1))', INT)]
    hidden_names(ws, items, 'AL', 'AM')


def pv(x, i, lo, hi):
    """station i's value of 站点矩阵 column x over months lo..hi (running totals)"""
    r0 = f'INDEX(zdd_r0,{i})'
    return f'IF({hi}<{lo},0,INDEX(zdm_c_{x},{r0}+{hi})-IF({lo}>1,INDEX(zdm_c_{x},{r0}+{lo}-1),0))'


def ratio_total(ws, rr, col_, num, den, fmt):
    c = auto(ws, rr, col_, '=' + div(num, den), fmt)
    c.font, c.fill = F_TOTAL, FILL_TOTAL


# ===================================================================== 站点经营分析
JY_COLS = [('A', '序号'), ('B', '站点'), ('C', '竣工日期'), ('D', '订单数'), ('E', '充电量（度）'), ('F', '尖段电量'), ('G', '峰段电量'),
           ('H', '平段电量'), ('I', '谷段电量'), ('J', '售电收入\n（电费）'), ('K', '服务费收入'), ('L', '总收入\n（电费＋服务费）'),
           ('M', '平均售价\n（元/度）'), ('N', '功率利用率'), ('O', '枪口利用率'), ('P', '电费\n（电费账单）'), ('Q', '度电电费\n（元/度）'),
           ('R', '场地费\n（租金＋分成）'), ('S', '毛利'), ('T', '毛利率'), ('U', '净利润'), ('V', '投资成本'), ('W', '开账以来\n净利润'),
           ('X', '回本进度'), ('Y', '运营月数'), ('Z', '月均净利润'), ('AA', '预计回本\n周期（月）'), ('AB', '净利润\n排名')]
JY_HC = ['AD', 'AE', 'AF']          # listing helper column of each block
PICK_LIST, PICK_CELL = 'BX', 'BY'   # 站点下拉的本地清单、选的站点序号（分时电量分析、站点月度趋势：隐藏的 AQ～BN 放每个月、每个期间的数）


def build_jy(ws, r):
    last = 'AB'
    title(ws, '=公司名&" · 站点经营分析（"&期间&"）"', last)
    note(ws, '每个站点分三块：① 本月 ② 本年累计 ③ 累计（开账以来；开账以后竣工的站点就是从竣工开始，开账以前竣工的只有开账以后的数）。'
             '售电收入只算电费，服务费收入另外一栏，总收入＝电费＋服务费（只算一次）；平均售价＝总收入÷充电量。尖峰平谷是平台给的四段电量'
             '（加起来跟充电量的差看【分时电量分析】的「未分时」）。功率利用率＝充电量÷(总功率×24 小时×天数)；枪口利用率＝平台的充电总时长÷可用枪时'
             '（多个月也是加起来再除）。毛利、净利润不含公共费用（看站点利润表）。运营月数＝这一块里竣工以后的月数（没填竣工日期的从第一个有电量的月份算），'
             '月均净利润＝净利润÷运营月数，预计回本周期（月）＝投资成本÷月均净利润（亏损的不算）；回本进度＝开账以来净利润÷投资成本。',
         last, height=86)
    period_names(ws)
    widths(ws, {'A': 6, 'B': 26, 'C': 12, 'D': 9, 'E': 13, 'F': 11, 'G': 11, 'H': 12, 'I': 12, 'J': 14, 'K': 13, 'L': 14, 'M': 10,
                'N': 10, 'O': 10, 'P': 13, 'Q': 10, 'R': 13, 'S': 13, 'T': 13, 'U': 13, 'V': 14, 'W': 14, 'X': 10, 'Y': 8, 'Z': 12,
                'AA': 10, 'AB': 7})                 # T 毛利率：刚开的站收入很少时比率很大
    x = 3
    for bi, (bk, lab, lo, hi, days) in enumerate(BLOCKS):
        section(ws, x, lab, 'A')
        hc = JY_HC[bi]
        v = lambda key, lo=lo, hi=hi: (lambda i: pv(key, i, lo, hi))
        sal = lambda i, lo=lo, hi=hi: f'({pv("re", i, lo, hi)}+{pv("rs", i, lo, hi)})'
        om = lambda i, lo=lo, hi=hi: (f'IF(OR(INDEX(zdd_s0,{i})=0,{hi}<{lo}),0,MAX(0,{hi}-MAX({lo},INDEX(zdd_s0,{i}))+1))')
        mavg = lambda i, om=om, lo=lo, hi=hi: f'IF({om(i)}=0,"",{pv("np", i, lo, hi)}/{om(i)})'
        pay = lambda i, om=om, lo=lo, hi=hi: (f'IF(INDEX(zdd_inv,{i})<=0,"",IF({om(i)}=0,"",IF({pv("np", i, lo, hi)}<=0,"亏损",'
                                              f'INDEX(zdd_inv,{i})/({pv("np", i, lo, hi)}/{om(i)}))))')
        cols = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False),
                ('C', '竣工日期', lambda i: f'IF(INDEX(zdd_done,{i})>0,INDEX(zdd_done,{i}),"")', DATE, False),
                ('D', '订单数', v('ord'), '#,##0', True), ('E', '充电量（度）', v('kwh'), KWH, True)]
        cols += [(c_, h, v(k_), KWH, True) for (c_, h), k_ in zip(JY_COLS[5:9], TOUK)]
        cols += [('J', JY_COLS[9][1], v('re'), MONEY, True), ('K', JY_COLS[10][1], v('rs'), MONEY, True),
                 ('L', JY_COLS[11][1], sal, MONEY, True),
                 ('M', JY_COLS[12][1], lambda i, sal=sal, v=v: div(sal(i), v('kwh')(i)), UPRICE, False),
                 ('N', JY_COLS[13][1], lambda i, v=v, days=days: div(v('kwh')(i), f'INDEX(zdd_kw,{i})*24*{days}'), PCT, False),
                 ('O', JY_COLS[14][1], lambda i, v=v: div(v('hrs')(i), v('ghrs')(i)), PCT, False),
                 ('P', JY_COLS[15][1], v('ce'), MONEY, True),
                 ('Q', JY_COLS[16][1], lambda i, v=v: div(v('ce')(i), v('kwh')(i)), UPRICE, False),
                 ('R', JY_COLS[17][1], lambda i, v=v: f'{v("rent")(i)}+{v("shr")(i)}', MONEY, True),
                 ('S', JY_COLS[18][1], v('mgp'), MONEY, True),
                 ('T', JY_COLS[19][1], lambda i, v=v: div(v('mgp')(i), v('mrev')(i)), PCT, False),
                 ('U', JY_COLS[20][1], v('np'), MONEY, True), ('V', JY_COLS[21][1], D_('inv'), MONEY, True),
                 ('W', JY_COLS[22][1], D_('c_np'), MONEY, True),
                 ('X', JY_COLS[23][1], lambda i: div(f'INDEX(zdd_c_np,{i})', f'INDEX(zdd_inv,{i})'), PCT, False),
                 ('Y', JY_COLS[24][1], om, INT, False), ('Z', JY_COLS[25][1], mavg, MONEY, True),
                 ('AA', JY_COLS[26][1], pay, MONTHS1, False), ('AB', JY_COLS[27][1], lambda i: '""', INT, False)]
        first, end = table(ws, x + 1, cols, NL, 'zdd_cnt', hc, total_label='全部站点')
        tr_ = first - 1
        ratio_total(ws, tr_, 'M', f'L{tr_}', f'E{tr_}', UPRICE)
        ratio_total(ws, tr_, 'N', f'E{tr_}', f'SUM(zdd_kw)*24*{days}', PCT)
        auto(ws, tr_, 'O', f'=IF({hi}<{lo},"",' + div(f'SUM(AH{first}:AH{end})', f'SUM(AI{first}:AI{end})') + ')', PCT)
        ws.cell(tr_, CI('O')).font, ws.cell(tr_, CI('O')).fill = F_TOTAL, FILL_TOTAL
        ratio_total(ws, tr_, 'Q', f'P{tr_}', f'E{tr_}', UPRICE)
        ratio_total(ws, tr_, 'T', f'S{tr_}', f'SUM(AJ{first}:AJ{end})', PCT)
        ratio_total(ws, tr_, 'X', f'W{tr_}', f'V{tr_}', PCT)
        auto(ws, tr_, 'AA', f'=IF(V{tr_}<=0,"",IF(N(Z{tr_})<=0,"",V{tr_}/Z{tr_}))', MONTHS1)
        ws.cell(tr_, CI('AA')).font, ws.cell(tr_, CI('AA')).fill = F_TOTAL, FILL_TOTAL
        for rr in range(first, end + 1):
            i = f'${hc}{rr}'
            helper(ws, rr, 'AH', f'=IF({i}=0,0,{v("hrs")(i)})', HRS)          # 合计的枪口利用率、毛利率用
            helper(ws, rr, 'AI', f'=IF({i}=0,0,{v("ghrs")(i)})', HRS)
            helper(ws, rr, 'AJ', f'=IF({i}=0,0,{v("mrev")(i)})', MONEY)
            ws.cell(rr, CI('AB')).value = f'=IF({i}=0,"",RANK(U{rr},$U${first}:$U${end}))'
        cf_bad(ws, f'U{first}:U{end}', f'AND(ISNUMBER(U{first}),U{first}<0)')
        cf_remind(ws, f'AA{first}:AA{end}', f'AA{first}="亏损"')
        ROWS[f'jy_first{bi}'] = first
        ROWS[f'jy_total{bi}'] = tr_
        x = end + 2
    for c_ in ('AD', 'AE', 'AF', 'AH', 'AI', 'AJ'):
        ws.column_dimensions[c_].hidden = True
    ws.freeze_panes = 'C4'
    landscape(ws)
    ws.print_title_cols = 'A:B'
    ws.print_area = f'A1:{last}{x - 2}'


# ===================================================================== 站点选择（分时电量分析、站点月度趋势）
def station_picker(ws, row, label_col, cell_col, note_text):
    """a yellow cell to pick one station (empty = 全部站点); the hidden list of station names for the drop-down is on this sheet"""
    plain(ws, row, label_col, '站点：')
    inp(ws, row, cell_col, None)
    ws.cell(row, CI(label_col)).font = F_TOTAL
    c = ws.cell(row, CI(cell_col) + 1, note_text)
    c.font = F_NOTE
    # 下拉清单的本地副本（报表本的下拉不能指到另一本）
    lc = PICK_LIST
    helper(ws, 1, lc, '站点清单')
    for k in range(1, NL + 1):
        helper(ws, 1 + k, lc, f'=IFERROR(INDEX(zdd_name,MATCH({k},zdd_cnt,0)),"")', None)
    ws.column_dimensions[lc].hidden = True
    from openpyxl.worksheet.datavalidation import DataValidation
    d = DataValidation(type='list', formula1=f'${lc}$2:${lc}${1 + NL}', allow_blank=True)
    d.showErrorMessage = True
    d.errorStyle = 'warning'
    d.error = '不在站点清单里（空着＝全部站点）'
    ws.add_data_validation(d)
    d.add(f'{cell_col}{row}')


def warn_cell(ws, row, col_, formula):
    """red text that only shows when something is wrong (no fill, no border: empty most of the time)"""
    c = ws.cell(row, CI(col_), formula)
    c.font = F_WARN
    return c


def picked(ws, cell, name):
    """named cell: the station number picked (0 = 全部站点, −1 = not a station)"""
    helper(ws, 3, PICK_CELL, f'=IF(TRIM({cell}&"")="",0,IFERROR(MATCH({esc(tr(cell))},zdd_name,0),-1))', INT)
    ws.column_dimensions[PICK_CELL].hidden = True
    nm(name, f"'{ws.title}'!${PICK_CELL}$3")


def sval(x, k, lo, hi):
    """value of 站点矩阵 column x over months lo..hi: station k (k = 0: all stations)"""
    one = pv(x, k, lo, hi)
    allst = f'SUMIFS(zdm_{x},zdm_i,">="&{lo},zdm_i,"<="&{hi})'
    return f'IF({k}=0,IF({hi}<{lo},0,{allst}),IF({k}<0,0,{one}))'


# ===================================================================== 分时电量分析
FS_HEAD = ['时段', '充电电量\n（度，平台）', '电量占比', '购电电量\n（度，电费单）', '购电占比', '购电成本\n（估）', '电费收入\n（估）',
           '充电服务费\n（估）', '时段总收入\n（估）', '收入占比', '度电毛利\n（元/度，估）']
FS_ROWS = ['尖', '峰', '平', '谷', '未分时', '合计']
FS_FIELDS = ['kwh', 'k1', 'k2', 'k3', 'k4', 'kb', 'b1', 'b2', 'b3', 'b4', 'b5', 'ce', 're', 'rs']


def build_fs(ws, r):
    last = 'K'
    title(ws, '=公司名&" · 分时电量分析（"&IF(分时站点=0,"全部站点",IF(分时站点<0,"站点不对",INDEX(zdd_name,分时站点)))&"，"&期间&"）"', last)
    note(ws, '选一个站点（B3，空着＝全部站点，对不上站点的平台电量不算），看本月、本年累计、累计（开账以来）四个时段的电量和收入结构。充电电量是平台给的尖峰平谷四段，'
             '四段加起来跟总电量的差列在「未分时」（平台的四段常常没分完，照原数，不当成哪一段）；购电电量是电费单的尖峰平谷深谷（谷＝谷＋深谷），没填分段的账单算未分时。'
             '平台没有按时段的金额，所以购电成本、电费收入是估算：按电量×录入本【基础资料】① 的分时电价比例（平段＝1，空着＝1，就是按电量）分，服务费按电量分；'
             '度电毛利＝(时段总收入－购电成本)÷充电电量：电费单有没填分段的（购电的未分时不是 0），各时段的度电毛利不算，看合计那一行。', last, height=86)
    station_picker(ws, 3, 'A', 'B', '')
    ws.cell(3, 3).value = ('="空着＝全部站点。电价比例（平段＝1）：尖 "&TEXT(报_尖价比,"0.00")&"、峰 "&TEXT(报_峰价比,"0.00")&"、谷 "&TEXT(报_谷价比,"0.00")'
                           '&"、深谷 "&TEXT(报_深谷价比,"0.00")&"（录入本基础资料①）"')
    ws.cell(3, 3).font = F_NOTE
    picked(ws, '$B$3', '分时站点')
    widths(ws, {'A': 20, 'B': 15, 'C': 10, 'D': 15, 'E': 10, 'F': 14, 'G': 14, 'H': 14, 'I': 15, 'J': 10, 'K': 12})
    k = '分时站点'
    x = 5
    for bi, (bk, lab, lo, hi, _days) in enumerate(BLOCKS):
        section(ws, x, lab, 'A')
        # hidden period sums (columns AQ..)
        for j, fld in enumerate(FS_FIELDS):
            helper(ws, x, CL(43 + j), f'={sval(fld, k, lo, hi)}', MONEY)
        H = {fld: f'${CL(43 + j)}${x}' for j, fld in enumerate(FS_FIELDS)}
        for col_, h in zip('ABCDEFGHIJK', FS_HEAD):
            head(ws, x + 1, col_, h)
        ws.row_dimensions[x + 1].height = 44
        rows = {n: x + 2 + j for j, n in enumerate(FS_ROWS)}
        psum = '+'.join(H[f'k{j}'] for j in range(1, 5))
        bsum = '+'.join(H[f'b{j}'] for j in range(1, 6))
        pk = {'尖': H['k1'], '峰': H['k2'], '平': H['k3'], '谷': H['k4'], '未分时': f'({H["kwh"]}-({psum}))'}
        bk_ = {'尖': H['b1'], '峰': H['b2'], '平': H['b3'], '谷': f'({H["b4"]}+{H["b5"]})', '未分时': f'({H["kb"]}-({bsum}))'}
        rat = {'尖': '报_尖价比', '峰': '报_峰价比', '平': '1', '谷': '报_谷价比', '未分时': '1'}
        wp = {n: f'MAX(0,{pk[n]})*{rat[n]}' for n in FS_ROWS[:5]}
        wb_ = {'尖': f'MAX(0,{H["b1"]})*报_尖价比', '峰': f'MAX(0,{H["b2"]})*报_峰价比', '平': f'MAX(0,{H["b3"]})',
               '谷': f'(MAX(0,{H["b4"]})*报_谷价比+MAX(0,{H["b5"]})*报_深谷价比)', '未分时': f'MAX(0,{bk_["未分时"]})'}
        swp = '(' + '+'.join(wp.values()) + ')'
        swb = '(' + '+'.join(wb_.values()) + ')'
        for n in FS_ROWS[:5]:
            rr = rows[n]
            plain(ws, rr, 'A', n if n != '谷' else '谷（电费单含深谷）')
            last_ = n == '未分时'
            auto(ws, rr, 'B', f'={pk[n]}', KWH)
            auto(ws, rr, 'C', '=' + div(pk[n], H['kwh']), PCT1)
            auto(ws, rr, 'D', f'={bk_[n]}', KWH)
            auto(ws, rr, 'E', '=' + div(bk_[n], H['kb']), PCT1)
            # 购电成本、电费收入：按电量×比例分；全是 0 的放在未分时
            cost = f'IF({swb}>0,{H["ce"]}*{wb_[n]}/{swb},{"" + H["ce"] if last_ else "0"})'
            ein = f'IF({swp}>0,{H["re"]}*{wp[n]}/{swp},{"" + H["re"] if last_ else "0"})'
            sfee = f'IF({H["kwh"]}>0,{H["rs"]}*MAX(0,{pk[n]})/({swp_k(pk)}),{"" + H["rs"] if last_ else "0"})'
            auto(ws, rr, 'F', f'={cost}', MONEY)
            auto(ws, rr, 'G', f'={ein}', MONEY)
            auto(ws, rr, 'H', f'={sfee}', MONEY)
            auto(ws, rr, 'I', f'=G{rr}+H{rr}', MONEY)
            auto(ws, rr, 'J', '=' + div(f'I{rr}', f'({H["re"]}+{H["rs"]})'), PCT1)
            # 度电毛利：未分时那一行不算；电费单有没分段的（购电的未分时不是 0），各时段的购电成本是估不出来的，也不算（看合计）
            bgap = f'MAX(0,{bk_["未分时"]})'
            auto(ws, rr, 'K', '=""' if last_ else f'=IF(OR(ABS(B{rr})<0.0005,{bgap}>0.005),"",(I{rr}-F{rr})/B{rr})', UPRICE)
        rt = rows['合计']
        total(ws, rt, 'A', '合计')
        for col_, fmt in (('B', KWH), ('D', KWH), ('F', MONEY), ('G', MONEY), ('H', MONEY), ('I', MONEY)):
            total(ws, rt, col_, f'=SUM({col_}{rows["尖"]}:{col_}{rows["未分时"]})', fmt)
        for col_ in ('C', 'E', 'J'):
            total(ws, rt, col_, f'=SUM({col_}{rows["尖"]}:{col_}{rows["未分时"]})', PCT1)
        total(ws, rt, 'K', f'=IF(ABS(B{rt})<0.0005,"",(I{rt}-F{rt})/B{rt})', UPRICE)
        ROWS[f'fs_rows{bi}'] = rows
        x = rt + 2
    for j in range(len(FS_FIELDS)):
        ws.column_dimensions[CL(43 + j)].hidden = True
    warn_cell(ws, 4, 'A', f'=IF(分时站点<0,"B3 的站点不在站点信息里（空着＝全部站点）","")')
    ws.freeze_panes = 'B5'
    landscape(ws)
    ws.print_area = f'A1:{last}{x - 2}'


def swp_k(pk):
    """platform kWh of the five rows (negative 未分时 counts as 0): the service fee is shared by kWh"""
    return '+'.join(f'MAX(0,{pk[n]})' for n in ('尖', '峰', '平', '谷', '未分时'))


# ===================================================================== 枪口利用率
def build_qk(ws, r):
    last = 'L'
    title(ws, '=公司名&" · 枪口利用率（"&期间&"）"', last)
    note(ws, '平台的运营明细每个站点每个月有枪数、可用枪时（小时）、充电总时长（小时）：枪口利用率＝充电总时长÷可用枪时，几个月合计也是充电总时长加起来÷可用枪时'
             '加起来（不是把每个月的利用率平均）。平台表上的「枪口利用率」是四舍五入的，这里按时长算。以前一个桩一行的经营列表没有这两栏，那几个月空着。',
         last, height=44)
    widths(ws, {'A': 6, 'B': 26, 'C': 8, 'D': 13, 'E': 13, 'F': 10, 'G': 13, 'H': 13, 'I': 10, 'J': 13, 'K': 13, 'L': 10})
    period_heads = [(lab, lo, hi) for _bk, lab, lo, hi, _d in BLOCKS]
    v = lambda key, lo, hi: (lambda i: pv(key, i, lo, hi))
    guns = lambda i: f'IF(本月序<1,"",INDEX(zdm_guns,INDEX(zdd_r0,{i})+本月序))'
    cols = [('A', '序号', D_('k'), INT, False), ('B', '站点', D_('name'), None, False), ('C', '枪数\n（本月）', guns, INT, True)]
    for (lab, lo, hi), (cg, ch, cu) in zip(period_heads, (('D', 'E', 'F'), ('G', 'H', 'I'), ('J', 'K', 'L'))):
        nm_ = {'本月起': '本月', '年起序': '本年', '1': '累计'}[lo]
        cols += [(cg, f'{nm_}\n可用枪时（时）', v('ghrs', lo, hi), HRS, True), (ch, f'{nm_}充电\n占用时长（时）', v('hrs', lo, hi), HRS, True),
                 (cu, f'{nm_}\n利用率', lambda i, lo=lo, hi=hi: div(pv('hrs', i, lo, hi), pv('ghrs', i, lo, hi)), PCT, False)]
    section(ws, 3, '="每个站点（本月＝"&期间&"，本年＝"&选年&"年1～"&选月&"月，累计＝开账以来）"', 'A')
    first, end = table(ws, 4, cols, NL, 'zdd_cnt', 'N', total_label='全部站点')
    tr_ = first - 1
    for cg, ch, cu in (('D', 'E', 'F'), ('G', 'H', 'I'), ('J', 'K', 'L')):
        ratio_total(ws, tr_, cu, f'{ch}{tr_}', f'{cg}{tr_}', PCT)
    ROWS['qk_first'] = first
    ws.column_dimensions['N'].hidden = True
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_area = f'A1:{last}{end}'


# ===================================================================== 站点月度趋势（单站点趋势、单站盈利趋势）
TF = ['kwh', 'mrev', 'mgp', 'hrs', 'ghrs'] + TOUK + ['kb', 'kwhb', 'ce', 'shr', 'zv', 'rent', 'd1', 'd2', 'd3', 'zf', 'zc', 'gain', 'zo', 'np', 'p12']


def build_qs(ws, r):
    last = 'P'
    title(ws, '=公司名&" · 站点月度趋势（"&IF(趋势站点=0,"全部站点",IF(趋势站点<0,"站点不对",INDEX(zdd_name,趋势站点)))&"，"&选年&"年）"', last)
    note(ws, '选一个站点（B3，空着＝全部站点，不含公共），看首页选的那一年 1 月到选的月份。① 单站点趋势：总电量、环比（跟上个月比）、同比（跟去年同一个月比）、营业收入、毛利、'
             '度电毛利、枪口利用率（充电总时长÷可用枪时），尖峰平谷各时段的利用率是估算（充电总时长按这个时段的电量占比分，可用枪时按录入本基础资料① 填的每天几小时分；'
             '没填小时数就空着），设备在线率、故障次数、备注从录入本【运维登记】来（没登记的空着），线损率＝(购电量－充电量)÷购电量（全部站点只算那个月有电费账单的站点）。② 单站盈利趋势：收入合计（营业收入）'
             '－购电成本－变动费用（场地分成、填了这个站点的税金和手续费）－固定成本（场地租金、折旧摊销、运维、材料、管理销售费用…）＋其他收支（补贴、营业外）＝当月净利'
             '（跟站点利润表一样，不含公共费用）。', last, height=86)
    station_picker(ws, 3, 'A', 'B', '')
    ws.cell(3, 3).value = '空着＝全部站点（站点加起来，不含公共）'
    ws.cell(3, 3).font = F_NOTE
    picked(ws, '$B$3', '趋势站点')
    k = '趋势站点'
    widths(ws, {'A': 12, 'B': 14, 'C': 10, 'D': 10, 'E': 14, 'F': 13, 'G': 11, 'H': 11, 'I': 10, 'J': 10, 'K': 10, 'L': 10, 'M': 10,
                'N': 9, 'O': 10, 'P': 34})
    # hidden: each month's values (columns AQ..)
    hcol = {f: CL(43 + j) for j, f in enumerate(TF)}
    rows1 = list(range(6, 18))
    for j in range(12):
        rr = rows1[j]
        mi = ym(j + 1)
        inb = f'AND({mi}>=1,{mi}<={N_MON},{mi}<=末序,{mi}<=最后月序号)'
        for f in TF:
            if f == 'p12':           # 去年同一个月的电量
                m2 = f'({mi}-12)'
                e = (f'IF(AND({m2}>=1,{m2}<={N_MON}),IF({k}=0,SUMIF(zdm_i,{m2},zdm_kwh),IF({k}<0,0,INDEX(zdm_kwh,({k}-1)*{N_MON}+{m2}))),"")')
            else:
                e = f'IF({k}=0,SUMIF(zdm_i,{mi},zdm_{f}),IF({k}<0,0,INDEX(zdm_{f},({k}-1)*{N_MON}+{mi})))'
            helper(ws, rr, hcol[f], f'=IF({inb},{e},"")', MONEY)
        helper(ws, rr, 'AO', f'=IF({inb},1,0)', INT)
        helper(ws, rr, 'AP', f'={mi}', INT)
    H = lambda f, rr: f'${hcol[f]}{rr}'
    # ① 单站点趋势
    section(ws, 4, '① 单站点趋势', 'A')
    heads(ws, 5, 'A', ['统计月份', '总电量（度）', '环比电量', '同比电量', '总营收\n（营业收入）', '总毛利', '平均度电毛利\n（元/度）',
                       '平均枪口\n利用率', '尖段利用率\n（估）', '峰段利用率\n（估）', '平段利用率\n（估）', '谷段利用率\n（估）', '设备在线率',
                       '故障次数', '线损率', '备注（异动原因：调价／故障／竞品／活动）'], height=44)
    hours = {'1': '报_尖时数', '2': '报_峰时数', '3': '报_平时数', '4': '报_谷时数'}
    for j, rr in enumerate(rows1):
        on = f'$AO{rr}=1'
        z = lambda e: f'=IF(NOT({on}),"",{e})'
        auto(ws, rr, 'A', f'=DATE(选年,{j + 1},1)', MONTH_CN)
        auto(ws, rr, 'B', z(H('kwh', rr)), KWH)
        prev = f'$B{rr - 1}' if j > 0 else None
        if j > 0:
            auto(ws, rr, 'C', z(f'IF(OR($AO{rr - 1}=0,N({prev})<=0),"",{H("kwh", rr)}/{prev}-1)'), PCT1)
        else:
            mi = ym(1)
            pm = f'IF(AND({mi}-1>=1,{mi}-1<={N_MON}),IF({k}=0,SUMIF(zdm_i,{mi}-1,zdm_kwh),IF({k}<0,0,INDEX(zdm_kwh,({k}-1)*{N_MON}+{mi}-1))),0)'
            auto(ws, rr, 'C', z(f'IF({pm}<=0,"",{H("kwh", rr)}/{pm}-1)'), PCT1)
        auto(ws, rr, 'D', z(f'IF(N({H("p12", rr)})<=0,"",{H("kwh", rr)}/{H("p12", rr)}-1)'), PCT1)
        auto(ws, rr, 'E', z(H('mrev', rr)), MONEY)
        auto(ws, rr, 'F', z(H('mgp', rr)), MONEY)
        auto(ws, rr, 'G', z('IF(ABS(N(B{0}))<0.0005,"",F{0}/B{0})'.format(rr)), UPRICE)
        auto(ws, rr, 'H', z(div(H('hrs', rr), H('ghrs', rr))), PCT1)
        ksum = '+'.join(H(f'k{t}', rr) for t in range(1, 5))
        for t, col_ in zip('1234', 'IJKL'):
            e = (f'IF(OR({hours[t]}<=0,N({H("ghrs", rr)})<=0,({ksum})<=0),"",'
                 f'({H("hrs", rr)}*{H("k" + t, rr)}/({ksum}))/({H("ghrs", rr)}*{hours[t]}/24))')
            auto(ws, rr, col_, z(e), PCT1)
        key = f'{k}*1000+$AP{rr}'
        pos = f'MATCH({key},{r.yw("key")},0)'
        auto(ws, rr, 'M', z(f'IF({k}=0,IFERROR(AVERAGEIFS({r.yw("onu")},{r.yw("mi")},$AP{rr},{r.yw("ok")},1),""),'
                           f'IF({k}<0,"",IFERROR(INDEX({r.yw("onu")},{pos}),"")))'), PCT1)
        auto(ws, rr, 'N', z(f'IF({k}=0,IF(COUNTIFS({r.yw("mi")},$AP{rr},{r.yw("ok")},1,{r.yw("fltu")},">=0")=0,"",'
                           f'SUMIFS({r.yw("fltu")},{r.yw("mi")},$AP{rr},{r.yw("ok")},1)),IF({k}<0,"",IFERROR(INDEX({r.yw("fltu")},{pos}),"")))'), '#,##0')
        auto(ws, rr, 'O', z(f'IF(N({H("kb", rr)})<=0,"",({H("kb", rr)}-{H("kwhb", rr)})/{H("kb", rr)})'), PCT1)
        auto(ws, rr, 'P', z(f'IF({k}<=0,"",IFERROR(IF(INDEX({r.yw("ok")},{pos})=1,INDEX({r.yw("note")},{pos})&"",""),""))'), None)
    rt1 = rows1[-1] + 1
    total(ws, rt1, 'A', '本年累计')
    sm = lambda col_: f'SUM({col_}{rows1[0]}:{col_}{rows1[-1]})'
    hs = lambda f: f'SUM(${hcol[f]}${rows1[0]}:${hcol[f]}${rows1[-1]})'
    total(ws, rt1, 'B', f'={sm("B")}', KWH)
    total(ws, rt1, 'C', None)
    total(ws, rt1, 'D', None)
    total(ws, rt1, 'E', f'={sm("E")}', MONEY)
    total(ws, rt1, 'F', f'={sm("F")}', MONEY)
    total(ws, rt1, 'G', f'=IF(ABS(B{rt1})<0.0005,"",F{rt1}/B{rt1})', UPRICE)
    total(ws, rt1, 'H', '=' + div(hs('hrs'), hs('ghrs')), PCT1)
    ksum = '+'.join(hs(f'k{t}') for t in range(1, 5))
    for t, col_ in zip('1234', 'IJKL'):
        total(ws, rt1, col_, (f'=IF(OR({hours[t]}<=0,{hs("ghrs")}<=0,({ksum})<=0),"",'
                              f'({hs("hrs")}*{hs("k" + t)}/({ksum}))/({hs("ghrs")}*{hours[t]}/24))'), PCT1)
    total(ws, rt1, 'M', f'=IFERROR(AVERAGE(M{rows1[0]}:M{rows1[-1]}),"")', PCT1)
    total(ws, rt1, 'N', f'=IF(COUNT(N{rows1[0]}:N{rows1[-1]})=0,"",{sm("N")})', '#,##0')
    total(ws, rt1, 'O', f'=IF({hs("kb")}<=0,"",({hs("kb")}-{hs("kwhb")})/{hs("kb")})', PCT1)
    total(ws, rt1, 'P', None)
    cf_bad(ws, f'F{rows1[0]}:F{rows1[-1]}', f'AND(ISNUMBER(F{rows1[0]}),F{rows1[0]}<0)')
    ROWS['qs_rows1'] = rows1
    ROWS['qs_total1'] = rt1
    # ② 单站盈利趋势
    y0 = rt1 + 2
    section(ws, y0, '② 单站盈利趋势', 'A')
    heads(ws, y0 + 1, 'A', ['月份', '收入合计\n（营业收入）', '购电成本\n（电费账单）', '变动费用\n（分成、税金、\n手续费）', '固定成本\n（租金、折旧、\n运维、管理等）',
                            '其他收支\n（补贴、营业外）', '当月净利', '净利率'], height=58)
    rows2 = list(range(y0 + 2, y0 + 14))
    for j, rr in enumerate(rows2):
        r1 = rows1[j]
        on = f'$AO{r1}=1'
        z = lambda e: f'=IF(NOT({on}),"",{e})'
        auto(ws, rr, 'A', f'=DATE(选年,{j + 1},1)', MONTH_CN)
        auto(ws, rr, 'B', z(H('mrev', r1)), MONEY)
        auto(ws, rr, 'C', z(H('ce', r1)), MONEY)
        auto(ws, rr, 'D', z(f'{H("shr", r1)}-{H("zv", r1)}'), MONEY)
        auto(ws, rr, 'E', z(f'{H("rent", r1)}+{H("d1", r1)}+{H("d2", r1)}+{H("d3", r1)}-{H("zc", r1)}-{H("zf", r1)}'), MONEY)
        auto(ws, rr, 'F', z(f'{H("gain", r1)}+{H("zo", r1)}'), MONEY)
        auto(ws, rr, 'G', z(f'B{rr}-C{rr}-D{rr}-E{rr}+F{rr}'), MONEY)
        auto(ws, rr, 'H', z(div(f'G{rr}', f'B{rr}')), PCT1)
    rt2 = rows2[-1] + 1
    total(ws, rt2, 'A', '本年累计')
    for col_ in 'BCDEFG':
        total(ws, rt2, col_, f'=SUM({col_}{rows2[0]}:{col_}{rows2[-1]})', MONEY)
    total(ws, rt2, 'H', '=' + div(f'G{rt2}', f'B{rt2}'), PCT1)
    cf_bad(ws, f'G{rows2[0]}:G{rt2}', f'AND(ISNUMBER(G{rows2[0]}),G{rows2[0]}<0)')
    ROWS['qs_rows2'] = rows2
    ROWS['qs_total2'] = rt2
    for c_ in list(hcol.values()) + ['AO', 'AP']:
        ws.column_dimensions[c_].hidden = True
    warn_cell(ws, 3, 'F', '=IF(趋势站点<0,"B3 的站点不在站点信息里（空着＝全部站点）","")')
    ws.freeze_panes = 'B6'
    landscape(ws)
    ws.print_area = f'A1:{last}{rt2}'
