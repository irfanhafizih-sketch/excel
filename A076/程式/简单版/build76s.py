"""A076 简单版产生程式。python3 build76s.py <输出文件夹> [资料文件夹]
资料文件夹里放她的导出档（文件名开头：账务、营销、服务费、管家婆、博远），没有就出空白版。"""
import glob, os, re, shutil, subprocess, sys, tempfile, time, zipfile
from openpyxl import Workbook, load_workbook
from lay76 import *
from inject import inject
from shared import share

L10 = '#,##0.00;[Red]-#,##0.00'


def s_set(wb):
    ws = sheet(wb, SZ, 'A076 拼多多线上核对和利润表', '黄色格子自己填，灰色格子自动算。', [18, 34, 24, 15, 34, 13, 13, 46], '1F3864', freeze='A4')
    ws.column_dimensions['I'].hidden = ws.column_dimensions['J'].hidden = ws.column_dimensions['K'].hidden = ws.column_dimensions['L'].hidden = ws.column_dimensions['M'].hidden = True
    put(ws, 'A4', '每月怎么做', bold=True, size=12, color='1F4E79', box=False)
    for i, t in enumerate((
            '① 粘数据：后面 5 张绿色的表，把导出来的明细从表头下一行复制，接着上次最后一行往下粘（用「粘贴为数值」）。同一段时间不要重复粘。',
            '② 选店铺：【账务明细】每粘一家店，在 H 列第一行选店铺，双击格子右下角的小方块往下填满。',
            '③ 看核对：【到账核对】看线上出库的钱到了没有，【营销服务费核对】看补贴和返还。带 ✘ 的就是要查的。',
            '④ 抄数、看利润：【分店铺利润表】选月份，照最下面那一块填进进销存；【总利润表】的黄格填费用支出和其他收入。'), 5):
        put(ws, f'A{i}', t, box=False)
    r = R_CHK
    put(ws, f'A{r-1}', '数据检查（有 ✘ 先处理，再看报表）', bold=True, size=12, color='1F4E79', box=False)
    for c, t in zip('ABCDE', ('表', '检查结果', '已经粘了几行', '最多能粘几行', '还能粘几行')): head(ws, f'{c}{r}', t)
    ord_ = '"??????-???????????????"'
    datebad = lambda sh, key, res: f'COUNTIF({rg(sh,key)},"?*")-1-COUNTIF({dy(sh,res)},"*|20??-??*")'
    noshop = lambda sh, note, res: f'COUNTIF({rg(sh,note)},{ord_})-COUNTIFS({dy(sh,note)},{ord_},{dy(sh,res)},"*|*|*")'
    chk = {
        ZW: ('G', [(f'COUNTIF({LG},"?*")-1-COUNTIFS({LG},"?*",{LB},">0")', '"✘ 有 "&{}&" 行的发生时间是文字：选中 B 列 → 数据 → 分列 → 完成"'),
                   (f'COUNTIF({LG},"?*")-1-COUNT({LC})', '"✘ 有 "&{}&" 行的收入金额是文字：选中 C、D 列 → 数据 → 分列 → 完成"'),
                   (f'COUNTIF({LA},{ord_[:-1]}*")-COUNTIF({LA},{ord_})', '"✘ 有 "&{}&" 行的订单号后面有看不见的字符：选中 A 列 → 数据 → 分列 → 完成"'),
                   (f'COUNTIF({LG},"?*")-1-COUNT({LK})', '"✘ 有 "&{}&" 行没有核对公式（I～L 列），从上一行往下拉"'),
                   (f'COUNTIF({LG},"?*")-COUNTIFS({LG},"?*",{LH},"?*")', '"✘ 有 "&{}&" 行没选店铺（H 列）"'),
                   (f'COUNTIF({LH},"?*")-1-SUM({sz("E")})', '"✘ 有 "&{}&" 行的店铺名称不在下面的店铺表里"')]),
        YX: ('A', [(f'COUNTIF({dy(YX,"N")},"✘*")', '"✘ 有 "&{}&" 行没对上，看 N 列"')]),
        FW: ('A', [(f'COUNTIF({dy(FW,"N")},"✘*")', '"✘ 有 "&{}&" 行没对上，看 N 列"')]),
        GJ: ('B', [(f'COUNTIF({rg(GJ,"B")},"?*")-COUNTIF({GK},"?*")', '"✘ 有 "&{}&" 行没有核对公式，从上一行往下拉"'),
                   (datebad(GJ, "B", "P"), '"✘ 有 "&{}&" 行日期看不懂"'), (f'COUNTIF({rg(GJ,"B")},"?*")-1-COUNT({GM})', '"✘ 有 "&{}&" 行的金额是文字：选中 M、N 列 → 数据 → 分列 → 完成"'), (noshop(GJ, 'F', 'P'), '"✘ 有 "&{}&" 行带平台订单号，但客户不在店铺表 B 列"')]),
        BY: ('I', [(f'COUNTIF({rg(BY,"I")},"?*")-COUNTIF({BK},"?*")', '"✘ 有 "&{}&" 行没有核对公式，从上一行往下拉"'),
                   (datebad(BY, "I", "T"), '"✘ 有 "&{}&" 行日期看不懂"'), (f'COUNTIF({rg(BY,"I")},"?*")-1-COUNT({BG})', '"✘ 有 "&{}&" 行的金额是文字：选中 E、G 列 → 数据 → 分列 → 完成"'), (noshop(BY, 'O', 'T'), '"✘ 有 "&{}&" 行带平台订单号，但客户不在店铺表 C 列"')])}
    for i, sh in enumerate((ZW, YX, FW, GJ, BY), r + 1):
        key, tests = chk[sh]
        put(ws, f'A{i}', sh, bg=AUTO, bold=True)
        put(ws, f'C{i}', f'=COUNTIF({rg(sh,key)},"?*")-1', CNT, 'right', bg=AUTO)
        put(ws, f'D{i}', f'=ROWS({rg(sh,"A")})-1', CNT, 'right', bg=AUTO)
        put(ws, f'E{i}', f'=D{i}-M{i}+1', CNT, 'right', bg=AUTO)
        k = rg(sh, key); put(ws, f'M{i}', f'=MAX(2,SUMPRODUCT(MAX(({k}<>"")*ROW({k})))-ROW({sh}!${key}${H0})+1)', box=False)
        f = f'IF(C{i}=0,"（还没粘）",IF(E{i}<D{i}*0.1,"✘ 只剩 "&E{i}&" 行，把最早几个月另存一份后删掉","✔ 没问题"))'
        for cond, msg in reversed(tests): f = f'IF({cond}>0,{msg.format(cond)},{f})'
        put(ws, f'B{i}', '=' + f, bg=AUTO, wrap=True); ws.row_dimensions[i].height = 30
    i = r + 6
    put(ws, f'A{i}', '业务描述', bg=AUTO, bold=True)
    oth = f'COUNTIF({LG},"?*")-1-SUMPRODUCT(COUNTIF({LG},{sz("I",C0,C1)}))'
    put(ws, f'B{i}', f'=IF({oth}>0,"✘ 账务明细有 "&({oth})&" 行是下面没列出的业务描述，请补到备用行","✔ 都列出来了")', bg=AUTO, wrap=True); ws.row_dimensions[i].height = 30
    for c in 'CDE': put(ws, f'{c}{i}', None, bg=AUTO)
    marks(ws, f'B{r+1}:B{i}')
    # 店铺
    r = R_SHOP
    put(ws, f'A{r-1}', '店铺（最多 20 家；新开一家就加一行）', bold=True, size=12, color='1F4E79', box=False)
    for c, t in zip('ABCDEFGH', ('店铺名称 ★', '管家婆里的单位名称\n（跟导出来的一模一样）', '博远里的客户名称\n（跟导出来的一模一样）', '数填进哪里', '账务明细已粘行数', '账务从', '账务到', '提示')): head(ws, f'{c}{r}', t)
    ws.row_dimensions[r].height = 34
    for k in range(NSHOP):
        i = S0 + k; n, g, b = SHOPS[k] if k < len(SHOPS) else (None,) * 3
        for c, v in zip('ABC', (n, g, b)): put(ws, f'{c}{i}', v, bg=IN)
        put(ws, f'D{i}', f'=IF(A{i}="","",IF(B{i}<>"","管家婆",IF(C{i}<>"","博远","")))', bg=AUTO, h='center')
        put(ws, f'E{i}', f'=IF(A{i}="",0,COUNTIF({LH},A{i}))', CNT, 'right', bg=AUTO)
        put(ws, f'F{i}', f'=IF(E{i}=0,"",IFERROR(_xlfn.MINIFS({LB},{LH},A{i},{LB},">0"),""))', DAY, 'center', bg=AUTO)
        put(ws, f'G{i}', f'=IF(E{i}=0,"",IFERROR(_xlfn.MAXIFS({LB},{LH},A{i},{LB},">0"),""))', DAY, 'center', bg=AUTO)
        put(ws, f'H{i}', f'=IF(A{i}="",IF(B{i}&C{i}="","","✘ 没填店铺名称"),IF(B{i}&C{i}="","✘ 没填管家婆或博远里的名称，出库会当成线下",IF(COUNTIF({sz("A")},A{i})>1,"✘ 店铺名称重复了",IF(E{i}=0,"○ 账务明细还没粘","✔"))))', bg=AUTO)
        put(ws, f'I{i}', f'=IF(E{i}=0,2958465,INT(N(F{i})))', box=False)
        put(ws, f'J{i}', f'=IF(A{i}="","",A{i})', box=False); put(ws, f'L{i}', f'=IF(E{i}=0,0,INT(N(G{i})))', box=False)
    marks(ws, f'H{S0}:H{S1}')
    # 业务描述
    r = R_CODE
    put(ws, f'A{r-1}', '账务明细的业务描述，在进销存填哪种单据（单据名称跟你的管家婆不一样就直接改，报表会跟着变）', bold=True, size=12, color='1F4E79', box=False)
    for c, t in zip('ABCDE', ('代码（前 7 位）', '业务描述', '归到', '进销存单据', '怎么填')): head(ws, f'{c}{r}', t)
    kinds = ['平台费用'] * NF + ['平台收入'] * NS + ['货款'] * NH + ['转账'] * NZ
    for k, (c, n, d, h) in enumerate(CODES):
        i = C0 + k
        put(ws, f'A{i}', c, '@', bg=IN); put(ws, f'B{i}', n, bg=IN); put(ws, f'C{i}', kinds[k], bg=AUTO); put(ws, f'D{i}', d, bg=IN); put(ws, f'E{i}', h, bg=IN)
        put(ws, f'I{i}', f'=IF(A{i}="","※无",A{i}&"*")', box=False)
    # 到账核对的下拉
    for i, t in enumerate(('全部',), S0): put(ws, f'K{i}', t, box=False)
    for k in range(NSHOP): put(ws, f'K{S0+1+k}', f'=IF(A{S0+k}="","",A{S0+k})', box=False)


PASTE = {
    ZW: (['商户订单号', '发生时间', '收入金额（+元）', '支出金额（-元）', '账务类型', '备注', '业务描述'], [25, 20, 16, 16, 13, 62, 40],
         '拼多多后台「账务明细」：从「商户订单号」下一行复制 7 列，接着往下粘。粘完在 H 列选店铺，双击格子右下角的小方块往下填满。最后几行「#支出合计…」粘进来也没关系。灰色四列不要盖掉。'),
    YX: (['订单号', '账单类型', '活动类型', '商品ID', '商品名称', '商品售价(元)', '成本金额(元)', '结算总金额(元)', '批次号', '结算方式', '结算时间', '备注'], [25, 14, 12, 16, 44, 13, 13, 14, 22, 11, 20, 18],
         '拼多多后台「营销活动结算」：从「订单号」下一行复制 12 列，接着往下粘。灰色两列自动算，不要盖掉。'),
    FW: (['订单号', '账单类型', '活动类型', '商品ID', '商品名称', '商品售价(元)', '成本金额(元)', '结算总金额(元)', '批次号', '结算方式', '结算时间', '备注'], [25, 14, 17, 9, 9, 13, 13, 14, 22, 11, 20, 14],
         '拼多多后台「技术服务费返还」：从「订单号」下一行复制 12 列，接着往下粘。灰色两列自动算，不要盖掉。'),
    GJ: (['行号', '单位名称', '录单日期', '单据类型', '单据编号', '明细备注', '仓库', '商品名称', '序列号', '单据明细数量', '单位', '单价', '金额', '销售成本', '销售毛利'], [7, 24, 20, 18, 21, 25, 12, 38, 18, 9, 6, 11, 13, 13, 12],
         '管家婆「销售明细查询-按商品统计」：从「行号」下一行复制 15 列，接着往下粘。明细备注要有拼多多订单号才能核对。灰色一列自动算，不要盖掉。'),
    BY: (['序号', '串号', '商品', '出库日期', '数量', '单价', '金额', '仓库', '客户', '单据号', '供应商', '入库日期', '物流单号', '采购价', '头部备注', '制单人名称', '明细备注', '制单时间'],
         [7, 20, 38, 12, 7, 11, 13, 8, 20, 10, 16, 12, 18, 11, 25, 10, 18, 20], '博远「出库串号查询」：从「序号」下一行复制 18 列，接着往下粘。头部备注要有拼多多订单号才能核对。灰色两列自动算，不要盖掉。'),
}


def order(o, amt, own, hit, day):
    """线上出库一行 → 到账了没有"""
    o1 = f'TRIM({o})'
    mine = f'SUMIFS({amt},{own},{o})'
    d = f'IF(ISNUMBER({day}),{day},DATEVALUE(LEFT({day},10)))'         # 订单比账务早，或出库比账务晚：账务还没粘到
    early = f'IFERROR(OR(DATE(2000+LEFT({o1},2),MID({o1},3,2),MID({o1},5,2))<INDEX({SMIN},{hit}),INT({d})>INDEX({SMAX},{hit})),FALSE)'
    none = f'IF({early},"○账务没粘到","✘未到账")'                      # 先看订单号在不在账务里（MATCH 很快），不在就不用汇总
    return (f'IF(LEN({o1})<>22,"✘没写订单号",IF(ISNUMBER(MATCH({o1},{LA},0)),IF(ABS(SUMIF({LA},{o1},{LI})-{mine})<0.005,IF(ABS({mine})<0.005,"✔退货退款","✔已到账"),'
            f'IF(ABS(SUMIF({LA},{o1},{LI}))>=0.005,"✘金额不符",IF(COUNTIFS({LA},{o1},{LI},">0")>0,"✘金额不符",{none}))),IF(ABS({mine})<0.005,"✔退货退款",{none})))')


def f_paste(sh, r):
    if sh == ZW:
        g = f'LEFT($G{r},3)'
        return {'I': f'=IF(OR({g}="001",{g}="002"),$K{r},"")', 'J': f'=IF(ISNUMBER($B{r}),IFERROR(VALUE(TEXT($B{r},"yyyymm")&LEFT($G{r},7)),""),"")',
                'K': f'=IF($G{r}="","",N($C{r})+N($D{r}))', 'L': f'=IF(LEFT($G{r},7)="0030003",$K{r},"")'}
    ym = lambda d: f'IF(ISNUMBER({d}),TEXT({d},"yyyy-mm"),LEFT({d},7))'
    if sh == GJ:
        hit = f'MATCH($B{r},{SG},0)'
        return {'P': f'=IF($B{r}="","",IF(ISNUMBER({hit}),INDEX({SN},{hit})&"|"&{ym(f"$C{r}")}&"|"&{order(f"$F{r}", GM, dy(GJ,"F"), hit, f"$C{r}")},"线下|"&{ym(f"$C{r}")}))'}
    if sh == BY:
        hit = f'MATCH($I{r},{SB},0)'
        return {'S': f'=IF($I{r}="","",IFERROR(ROUND($E{r}*$N{r},2),0))',
                'T': f'=IF($I{r}="","",IF(ISNUMBER({hit}),INDEX({SN},{hit})&"|"&{ym(f"$D{r}")}&"|"&{order(f"$O{r}", BG, dy(BY,"O"), hit, f"$D{r}")},"线下|"&{ym(f"$D{r}")}))'}
    m = f'=IF($A{r}="","",IFERROR(--$H{r},0))'
    if sh == YX:
        q = f'IFERROR(--MID($L{r},FIND("券",$L{r})+1,FIND("元",$L{r})-FIND("券",$L{r})-1),0)'
        return {'M': m, 'N': f'=IF($A{r}="","",IF(ABS(IFERROR($M{r}-($G{r}-$F{r})-{q},0))>0.005,"✘结算额≠成本－售价＋券",IF(ISNUMBER(MATCH($I{r},{PC}!$D$7:$D${7+PCN},0)),"✔已到账","✘账务明细没有这批")))'}
    o = f'LEFT($A{r},22)'; own = '+'.join(f'SUMIF({dy(FW,"A")},{o}{t},{dy(FW,"M")})' for t in ('', '&"-t01"', '&"-t02"'))     # -t01 是返还以后又扣回的
    return {'M': m, 'N': f'=IF($A{r}="","",IF(ISNUMBER(MATCH($I{r},{PC}!$M$7:$M${7+FCN},0)),IF(ISNUMBER(MATCH({o},{LA},0)),IF(ABS(SUMIF({LA},{o},{LL})+{own})<0.005,"✔已到账，跟扣费一样",'
            f'IF(COUNTIFS({LA},{o},{LL},"<0")>0,"✘跟扣费不一样","✔已到账（扣费那个月的账务没粘）")),"✔已到账（扣费那个月的账务没粘）"),"✘账务明细没有这批"))'}


AUTOH = {ZW: [('H', '店铺 ★', 16), ('I', '货款\n（自动）', 13), ('J', '年月＋代码\n（自动）', 17), ('K', '净额\n（自动）', 13), ('L', '百亿费\n（自动）', 11)], YX: [('M', '金额（数字）', 12), ('N', '核对结果', 30)], FW: [('M', '金额（数字）', 12), ('N', '核对结果', 34)],
         GJ: [('P', '核对结果\n店铺｜月份｜到账', 34)], BY: [('S', '成本\n数量×采购价', 13), ('T', '核对结果\n店铺｜月份｜到账', 34)]}


QTY = {GJ: 'J', BY: 'E'}


def s_paste(wb, sh, rows):
    hd, wd, note = PASTE[sh]
    ws = sheet(wb, sh, sh, note, wd + [w for *_, w in AUTOH[sh]], '30561E', freeze='A4')
    ws.row_dimensions[H0].height = 34
    for i, t in enumerate(hd, 1): head(ws, (H0, i), t, GREEN)
    for c, t, _ in AUTOH[sh]: head(ws, f'{c}{H0}', t, BLUE if '★' in t else GREY)
    money = {ZW: 'CDIKL', YX: 'M', FW: 'M', GJ: 'LMNO', BY: 'FGNS'}[sh]
    for c in range(1, len(wd) + len(AUTOH[sh]) + 1):
        d = ws.column_dimensions[CL(c)]; d.font = ft(); d.alignment = al('right' if CL(c) in money or CL(c) == QTY.get(sh) else 'left')
        if CL(c) in money: d.number_format = L10
    if sh == ZW:
        ws.column_dimensions['B'].number_format = 'yyyy-mm-dd hh:mm:ss'; ws.column_dimensions['H'].fill = IN
        dv(ws, f'H{T0}:H{END[sh]}', f'{sz("A")}', ('店铺', '每批第一行选好店铺，双击格子右下角的小方块往下填满。'), True)
    st = Stamp(ws)
    for i, row in enumerate(rows or [], T0):
        ws.row_dimensions[i].height = 17                     # 序列号里有换行，不固定会把一行撑得很高
        for j, v in enumerate(row, 1):
            c = CL(j)
            if v is None and not (sh == ZW and c == 'H'): continue
            kw = dict(box=False, h='right' if c in money or c == QTY.get(sh) else 'left')
            if c in money: kw['fmt'] = L10
            if sh == ZW and c == 'B': kw['fmt'] = 'yyyy-mm-dd hh:mm:ss'
            if sh == ZW and c == 'H': kw['bg'] = IN
            st(i, j, v, ('d', c), **kw)
    if True:
        cols = [(c, ord(c) - 64) for c, t, _ in AUTOH[sh] if '★' not in t]
        for r in range(T0, END[sh] + 1):
            f = f_paste(sh, r)
            for c, n in cols: st(r, n, f[c], ('f', c), bg=AUTO, fmt=L10 if c in money else '0' if sh == ZW else None, h='right' if c in money else 'left')
        c = cols[-1][0]; sh != ZW and marks(ws, f'{c}{T0}:{c}{END[sh]}')
    ws.auto_filter.ref = f'A{H0}:{CL(len(wd)+len(AUTOH[sh]))}{END[sh]}'


def s_dz(wb):
    """到账核对：把两张出库表的线上出库，按条件一笔一笔列出来"""
    ws = sheet(wb, DZ, '到账核对（线上出库的钱到了没有）', '在黄格选店铺、月份、看哪种。同一个订单号，出库金额（含退货）要等于账务明细里的 订单收入＋优惠券－退款。',
               [6, 9, 12, 12, 25, 40, 13, 14, 13, 13, 13, 13, 15, 40, 3, 13, 14, 14, 14, 14, 14, 14], '1F4E79', freeze='A11')
    for c, t, v in (('B', '店铺', '全部'), ('D', '年份', YEAR), ('F', '月份', '全年'), ('H', '看哪种', '没对上的')):
        put(ws, f'{c}4', t, h='right', bold=True, box=False); put(ws, f'{chr(ord(c)+1)}4', v, bg=KEY, h='center', bold=True)
    ws['G4'].alignment = al('center')
    dv(ws, 'C4', sz('K', S0, S1 + 1)); dv(ws, 'G4', '"全年,1,2,3,4,5,6,7,8,9,10,11,12"'); dv(ws, 'I4', '"没对上的,未到账,金额不符,没写订单号,账务没粘到,已到账,全部"')
    # 条件（藏在 X 列）
    put(ws, 'X4', '=IF(OR(C4="",C4="全部"),"*",C4)&"|"&IF(D4="","*",D4)&"-"&IF(OR(G4="",G4="全年"),"*",TEXT(G4,"00"))&"|"', box=False)
    ws['X4'].value = '=IF(OR(C4="",C4="全部"),"*",C4)&"|"&IF(E4="","*",E4)&"-"&IF(OR(G4="",G4="全年"),"*",TEXT(G4,"00"))&"|"'
    put(ws, 'X5', '=IF(OR(I4="",I4="没对上的"),"✘*",IF(I4="全部","*","*"&I4&"*"))', box=False)
    put(ws, 'X6', '=X4&X5', box=False)
    for c, t in zip('CDEFGHI', ('', '✔已到账\n（含退货退款）', '✘未到账', '✘金额不符', '✘没写订单号', '○账务没粘到', '合计')): t and head(ws, f'{c}6', t)
    ws.row_dimensions[6].height = 48
    pats = {'D': '✔*', 'E': '✘未到账*', 'F': '✘金额不符*', 'G': '✘没写订单号*', 'H': '○*', 'I': '*'}
    for r, t in ((7, '笔数'), (8, '出库金额')):
        put(ws, f'C{r}', t, bold=True, bg=AUTO)
        for c, p in pats.items():
            v = f'=COUNTIF({GK},$X$4&"{p}")+COUNTIF({BK},$X$4&"{p}")' if r == 7 else f'=SUMIFS({GM},{GK},$X$4&"{p}")+SUMIFS({BG},{BK},$X$4&"{p}")'
            put(ws, f'{c}{r}', v, CNT if r == 7 else MON, 'right', bg=AUTO)
    put(ws, 'J7', '=IF(COUNT($W$11:$W$%d)<COUNTIF(%s,$X$6)+COUNTIF(%s,$X$6),"下面只显示前 %d 笔，请选店铺或月份再看","")' % (10 + LIST, GK, BK, LIST), box=False, color='C00000', bold=True)
    put(ws, 'J8', '「○账务没粘到」＝这笔钱不在已经粘的账务明细的时间里，把那几个月的粘进来就会自动核。', box=False, color='8B5E00')
    hs = ['序号', '哪个系统', '店铺', '出库日期', '订单号', '商品', '这笔出库金额', '同一单出库合计', '账务收款', '账务退款', '账务净到账', '差额', '结果', '怎么查']
    for i, t in enumerate(hs, 1): head(ws, (10, i), t)
    ws.row_dimensions[10].height = 30
    put(ws, 'W10', 0, box=False)
    st = Stamp(ws)
    ng = f'ROWS({rg(GJ,"P")})'
    pick = lambda g, b, r: f'IF($W{r}<={ng},INDEX({rg(GJ,g)},$W{r}),INDEX({rg(BY,b)},$W{r}-{ng}))'
    for r in range(11, 11 + LIST):
        p = f'$W{r-1}'; ok = lambda f, z='""': f'=IF($W{r}="",{z},{f})'
        nxt = lambda sh, col, a: f'MATCH($X$6,INDEX({rg(sh,col)},{a}+1):INDEX({rg(sh,col)},MAX({a}+1,{NROW[sh]})),0)'
        W = f'=IF({p}="","",IFERROR({p}+{nxt(GJ, "P", p)},IFERROR({ng}+MAX({p}-{ng},0)+{nxt(BY, "T", f"MAX({p}-{ng},0)")},"")))'
        key = pick('P', 'T', r)
        day = pick('C', 'D', r); no = f'OR(LEN($E{r})<>22,LEFT($M{r},1)="○",$M{r}="✘未到账")'       # 账务里没有货款的，不用查
        fs = [ok(f'ROW()-10'), ok(f'IF($W{r}<={ng},"管家婆","博远")'), ok(f'LEFT({key},FIND("|",{key})-1)'), ok(f'IF(ISNUMBER({day}),TEXT({day},"yyyy-mm-dd"),LEFT({day},10))'),
              ok(f'TRIM({pick("F","O",r)}&"")'), ok(pick('H', 'C', r)), ok(pick('M', 'G', r)),
              ok(f'IF(LEN($E{r})<>22,$G{r},IF($W{r}<={ng},SUMIFS({GM},{dy(GJ,"F")},{pick("F","O",r)}),SUMIFS({BG},{dy(BY,"O")},{pick("F","O",r)})))'),
              ok(f'IF({no},0,SUMIFS({LI},{LA},$E{r},{LI},">0"))'), ok(f'ROUND($K{r}-$I{r},2)'), ok(f'IF({no},0,ROUND(SUMIF({LA},$E{r},{LI}),2))'), ok(f'ROUND($H{r}-$K{r},2)'), ok(f'MID({key},FIND("|",{key},FIND("|",{key})+1)+1,20)'),
              ok(f'IF(LEFT($M{r},1)="✔","",IF($M{r}="✘没写订单号","在出库单或退货单的备注补上拼多多订单号",IF(LEFT($M{r},1)="○",IF(INDEX({sz("E")},MATCH($C{r},{SN},0))=0,"这家店的账务明细还没粘",IF(INT(DATEVALUE($D{r}))>INDEX({SMAX},MATCH($C{r},{SN},0)),"账务明细只粘到 "&TEXT(INDEX({SMAX},MATCH($C{r},{SN},0)),"yyyy-mm-dd")&"，往后的还没粘","订单是 20"&LEFT($E{r},2)&"-"&MID($E{r},3,2)&" 的，先粘那个月的账务明细")),'
                 f'IF($M{r}="✘未到账","已出库 "&IFERROR(MAX(INT(INDEX({sz("G")},MATCH($C{r},{SN},0))-DATEVALUE($D{r})),0),"?")&" 天，买家还没确认收货或漏了退货单",'
                 f'IF(AND($K{r}=0,$H{r}>0),"账务已全额退款，没做退货单",IF(AND($K{r}=0,$H{r}<0),"只有退货单，原来的出库单没粘进来",IF(AND($K{r}>0,$H{r}<=0),"已做退货单，账务还没退款",IF($L{r}>0,"少到账 "&TEXT($L{r},"0.00"),"多到账 "&TEXT(-$L{r},"0.00")))))))))')]
        for c, f in enumerate(fs, 1):
            num = 7 <= c <= 12
            st(r, c, f, c, box=False, fmt=MON if num else None, h='right' if num else 'center' if c in (1, 2, 4) else 'left')
        st(r, 23, W, 'W', box=False)
    marks(ws, f'M11:M{10+LIST}')
    ws.conditional_formatting.add(f'A11:N{10+LIST}', FormulaRule(formula=['$W11<>""'], border=BOX))
    # 右边：各店铺一览
    put(ws, 'P9', '各店铺一览（出库金额，按上面选的年份、月份）', bold=True, color='1F4E79', box=False)
    for c, t in zip('PQRSTUV', ('店铺', '✔已到账', '✘未到账', '✘金额不符', '✘没写订单号', '○账务没粘到', '合计')): head(ws, f'{c}10', t)
    ymp = '"|"&IF($E$4="","*",$E$4)&"-"&IF(OR($G$4="",$G$4="全年"),"*",TEXT($G$4,"00"))&"|"'
    for k in range(NSHOP):
        r = 11 + k
        put(ws, f'P{r}', f'={SZ}!J{S0+k}', bg=AUTO)
        for c, p in zip('QRSTUV', pats.values()):
            put(ws, f'{c}{r}', f'=IF($P{r}="",0,SUMIFS({GM},{GK},$P{r}&{ymp}&"{p}")+SUMIFS({BG},{BK},$P{r}&{ymp}&"{p}"))', MON, 'right', bg=AUTO)
    r = 11 + NSHOP; put(ws, f'P{r}', '合计', bold=True, bg=SUB)
    for c in 'QRSTUV': put(ws, f'{c}{r}', f'=SUM({c}11:{c}{r-1})', MON, 'right', bold=True, bg=SUB)
    ws.column_dimensions['W'].hidden = ws.column_dimensions['X'].hidden = True


def s_pc(wb):
    """营销服务费核对：账务明细里的每一批，跟明细表的同一批比"""
    ws = sheet(wb, PC, '营销服务费核对（按批次）', '账务明细里每笔「补贴汇入」「技术服务费返还」的备注都有批次号，跟营销活动表、服务费表里同一批次的合计比。',
               [2, 19, 12, 21, 14, 14, 12, 24, 3, 2, 19, 12, 21, 14, 14, 12, 24, 3, 14, 17, 15, 15], '1F4E79', freeze='A7')
    for a, t in (('B4', '一、营销活动补贴'), ('K4', '二、技术服务费返还'), ('S4', '三、百亿补贴技术服务费还有多少没返')): put(ws, a, t, bold=True, size=12, color='1F4E79', box=False)
    st = Stamp(ws)
    for p, code, n, sh, nm in (('A', '0090001', PCN, YX, '营销活动表'), ('J', '0030001', FCN, FW, '服务费表')):
        o = ord(p); c = [CL(o - 64 + i) for i in range(8)]     # 指针、时间、店铺、批次、账务、明细、差额、结果
        for i, t in enumerate(('到账时间', '店铺', '批次号', '账务到账', nm + '合计', '差额', '结果'), 1): head(ws, f'{c[i]}6', t)
        put(ws, f'{c[1]}5', f'="共 "&COUNT({c[4]}7:{c[4]}{6+n})&" 批，没对上 "&COUNTIF({c[7]}7:{c[7]}{6+n},"✘*")&" 批；账务到账 "&TEXT(SUM({c[4]}7:{c[4]}{6+n}),"#,##0.00")&"，{nm} "&TEXT(SUM({dy(sh,"M")}),"#,##0.00")&IF({c[0]}{6+n}="","","　✘ 超过 {n:,} 批，后面的列不下")', box=False)
        put(ws, f'{c[0]}6', 0, box=False, color='FFFFFF')
        amt = dy(sh, 'M'); bat = dy(sh, 'I')
        for r in range(7, 7 + n):
            ok = lambda f: f'=IF(${c[0]}{r}="","",{f})'
            at = lambda k: f'INDEX({rg(ZW,k)},${c[0]}{r})'
            fs = [f'=IF({c[0]}{r-1}="","",IFERROR({c[0]}{r-1}+MATCH("{code}*",INDEX({rg(ZW,"G")},{c[0]}{r-1}+1):INDEX({rg(ZW,"G")},MAX({c[0]}{r-1}+1,{NROW[ZW]})),0),""))',
                  ok(at('B')), ok(at('H') + '&""'), ok(f'IFERROR(MID({at("F")},FIND("BO",{at("F")}),17),"备注里没有批次号")'), ok(f'ROUND({at("K")},2)'),
                  ok(f'ROUND(SUMIFS({amt},{bat},${c[3]}{r}),2)'), ok(f'ROUND(${c[4]}{r}-${c[5]}{r},2)'),
                  ok(f'IF(COUNTIF({bat},${c[3]}{r})=0,"✘{nm}里没有这批",IF(${c[6]}{r}=0,"✔对上了","✘金额不一样"))')]
            for i, f in enumerate(fs):
                num = 4 <= i <= 6
                st(r, o - 64 + i, f, i, box=False, fmt=MON if num else 'yyyy-mm-dd hh:mm' if i == 1 else None, h='right' if num else 'left', color='FFFFFF' if i == 0 else None)
        marks(ws, f'{c[7]}7:{c[7]}{6+n}')
        ws.conditional_formatting.add(f'{c[1]}7:{c[7]}{6+n}', FormulaRule(formula=[f'${c[0]}7<>""'], border=BOX))
    for c, t in zip('STUV', ('店铺', '已扣（减掉退回的）', '已返还', '还没返还')): head(ws, f'{c}6', t)
    put(ws, 'S5', '按已粘的全部账务明细算；刚确认收货的单，过一个月左右才返；负数＝返的是还没粘进来的月份。', box=False, color='8B5E00')
    for k in range(NSHOP):
        r = 7 + k; put(ws, f'S{r}', f'={SZ}!J{S0+k}', bg=AUTO)
        s = lambda code: f'SUMIFS({LK},{LG},"{code}*",{LH},$S{r})'
        put(ws, f'T{r}', f'=IF($S{r}="",0,ROUND(-({s("0030003")}),2))', MON, 'right', bg=AUTO); put(ws, f'U{r}', f'=IF($S{r}="",0,ROUND({s("0030001")},2))', MON, 'right', bg=AUTO)
        put(ws, f'V{r}', f'=IF($S{r}="",0,T{r}-U{r})', MON, 'right', bg=AUTO)
    r = 7 + NSHOP; put(ws, f'S{r}', '合计', bold=True, bg=SUB)
    for c in 'TUV': put(ws, f'{c}{r}', f'=SUM({c}7:{c}{r-1})', MON, 'right', bold=True, bg=SUB)
    ws.row_dimensions[6].height = 30


def lines():
    """线上利润表、分店铺利润表共用的行：[(种类, 项目, 单据, 参数)]"""
    o = [('t', '一、销售（进销存里已经有）', None, None),
         ('s', '线上销售收入－管家婆', '已在销售出库单、退货单，不用再填', (GM, GK)), ('s', '线上销售收入－博远', '已在博远出库单，不用再填', (BG, BK)),
         ('s', '减：销售成本－管家婆', '进销存自动算，不用填', (GN, GK)), ('s', '减：销售成本－博远', '博远自动算，不用填', (BC, BK)),
         ('gp', '线上毛利', None, None), ('t', '二、账务明细里的平台费用和收入（进销存里没有，要补填）', None, None)]
    o += [('c', None, None, C0 + i) for i in range(NF + NS)]
    o += [('oth', '其他没列出来的业务描述', '看【设置】的提示', None), ('pf', '平台费用和收入合计', None, None), ('np', '三、线上利润', None, None), ('rt', '利润率', None, None),
          ('t', '四、货款到账（只用来核对，不算利润）', None, None)]
    o += [('c', None, None, C0 + NF + NS + i) for i in range(NH)]
    o += [('hk', '货款净到账', '合起来填一张收款单', None), ('df', '线上销售收入－货款净到账', '还没到账或时间差，看【到账核对】', None), ('t', '五、店铺余额转出（不算利润）', None, None)]
    o += [('c', None, None, C0 + NF + NS + NH + i) for i in range(NZ)]
    o += [('all', '账务明细合计（＝拼多多导出最后一行的「#总计」）', None, None)]
    return o


def pl(ws, top, cols, tot, per):
    """cols: 每个月／每家店一栏；per(栏) → (d1, d2, 出库表年月, 账务年月文字, 店铺格或 None, 空白条件)"""
    LN = lines(); R = {}
    st = Stamp(ws)
    first, last = cols[0], cols[-1]
    cr = [i for i, l in enumerate(LN) if l[0] == 'c']
    g = lambda a, b: (top + cr[a], top + cr[b])
    plat, good, tran = g(0, NF + NS - 1), g(NF + NS, NF + NS + NH - 1), g(NF + NS + NH, NF + NS + NH + NZ - 1)
    for i, l in enumerate(LN):
        l[0] in ('gp', 'oth', 'pf', 'np', 'hk', 'all') and R.__setitem__(l[0], top + i)
    s0 = top + 1
    for i, (k, t, d, a) in enumerate(LN):
        r = top + i; big = k in ('gp', 'pf', 'np', 'hk', 'all')
        if k == 't':
            for c in ['A', 'B'] + cols + [tot]: st(r, c_(c), t if c == 'A' else None, 't' + ('A' if c == 'A' else ''), bold=True, bg=SUB, color='1F4E79')
            continue
        bg = KEY if k == 'np' else AUTO if big else None
        if k == 'c':
            t, d = f'=IF({SZ}!$A${a}="","（备用）",{SZ}!$B${a})', f'=IF({SZ}!$A${a}="","",{SZ}!$D${a})'
        st(r, 1, t, ('A', big, k == 'np'), bold=big, bg=bg, indent=1 if big else 2); st(r, 2, d, ('B', k == 'np', big), bg=bg, color='8B5E00')
        for c in cols + [tot]:
            fmt = PCT if k == 'rt' else MON
            if k == 'rt': f = f'=IF({c}{s0}+{c}{s0+1}=0,0,{c}{R["np"]}/({c}{s0}+{c}{s0+1}))'
            elif k == 'gp': f = f'={c}{s0}+{c}{s0+1}-{c}{s0+2}-{c}{s0+3}'
            elif k == 'pf': f = f'=SUM({c}{plat[0]}:{c}{plat[1]+1})'
            elif k == 'np': f = f'={c}{R["gp"]}+{c}{R["pf"]}'
            elif k == 'hk': f = f'=SUM({c}{good[0]}:{c}{good[1]})'
            elif k == 'df': f = f'={c}{s0}+{c}{s0+1}-{c}{R["hk"]}'
            elif c == tot: f = f'=SUM({first}{r}:{last}{r})'
            else:
                d1, d2, ym, shop, blank, year = per(c)
                if k == 's': f = f'SUMIFS({a[0]},{a[1]},{shop or chr(34)+"*"+chr(34)}&"|"&{ym}&"|*")'
                elif k == 'c': f = f'IF({SZ}!$A${a}="",0,ROUND({f"IF({year},SUMPRODUCT({net(f'{SZ}!$A${a}', '$Y$5:$Y$16', shop)}),{net(f'{SZ}!$A${a}', ym, shop)})" if year else net(f"{SZ}!$A${a}", ym, shop)},2))'
                elif k == 'all': f = f'ROUND({net_all(d1, d2, shop)},2)'
                elif k == 'oth': f = f'ROUND({c}{R["all"]}-SUM({c}{plat[0]}:{c}{plat[1]})-SUM({c}{good[0]}:{c}{good[1]})-SUM({c}{tran[0]}:{c}{tran[1]}),2)'
                f = f'=IF({blank},0,{f})' if blank else '=' + f
            st(r, c_(c), f, ('v', k == 'np', big, c == tot, k == 'rt'), fmt=fmt, h='right', bold=big or c == tot, bg=bg or (AUTO if c == tot else None))
    R.update(s=s0, plat=plat, good=good, tran=tran, end=top + len(LN) - 1)
    a = f'A{plat[0]}:A{tran[1]}'
    ws.conditional_formatting.add(a, FormulaRule(formula=[f'$A{plat[0]}="（备用）"'], font=Font(color='FFBFBFBF')))
    ws.conditional_formatting.add(f'A{R["oth"]}:{tot}{R["oth"]}', FormulaRule(formula=[f'${tot}${R["oth"]}<>0'], fill=PatternFill(bgColor='FFFFD7D7')))
    return R


def c_(x):
    from openpyxl.utils import column_index_from_string as CI
    return CI(x)


def s_xs(wb):
    ws = sheet(wb, XS, '线上利润表（全部店铺，按月）', '第 3 行选年份。收入为正、扣款为负。第二栏写着这一行要填进进销存的哪种单据；要抄的数在【分店铺利润表】最下面。', [46, 36] + [13.5] * 12 + [15], '806000', freeze='C5')
    put(ws, 'A3', '年份', h='right', bold=True, box=False); put(ws, 'B3', YEAR, bg=KEY, h='center', bold=True)
    head(ws, 'A4', '项目'); head(ws, 'B4', '进销存里填哪种单据')
    cols = [CL(3 + i) for i in range(12)]
    for i, c in enumerate(cols): head(ws, f'{c}4', i + 1).number_format = '0"月"'
    head(ws, 'O4', '全年'); ws.row_dimensions[4].height = 24
    return pl(ws, 5, cols, 'O', lambda c: (f'DATE($B$3,{c}$4,1)', f'DATE($B$3,{c}$4+1,1)', f'TEXT(DATE($B$3,{c}$4,1),"yyyy-mm")', None, None, None))


def s_fd(wb):
    ws = sheet(wb, FD, '分店铺利润表', '第 3 行选年份、月份（选「全年」看整年）。要抄进进销存的数在最下面那一块，也跟着这里选的月份变。', [46, 36, 15] + [13.5] * NSHOP, '806000', freeze='D6')
    put(ws, 'A3', '年份 →', h='right', bold=True, box=False); put(ws, 'B3', YEAR, bg=KEY, h='center', bold=True); put(ws, 'C3', MONTH, '0"月"', bg=KEY, h='center', bold=True); put(ws, 'D3', '← 月份', box=False, bold=True)
    dv(ws, 'C3', '"全年,1,2,3,4,5,6,7,8,9,10,11,12"')
    for a, f in (('Y1', '=IF(ISNUMBER(C3),DATE(B3,C3,1),DATE(B3,1,1))'), ('Y2', '=IF(ISNUMBER(C3),DATE(B3,C3+1,1),DATE(B3+1,1,1))'), ('Y3', '=B3&"-"&IF(ISNUMBER(C3),TEXT(C3,"00"),"*")')): put(ws, a, f, box=False)
    put(ws, 'Y4', '=IF(ISNUMBER(C3),0,1)', box=False)
    for m in range(12): put(ws, f'Y{5+m}', f'=B3&"-{m+1:02}"' .replace('B3', '$B$3'), box=False)
    ws.column_dimensions['Y'].hidden = True
    cols = [CL(4 + i) for i in range(NSHOP)]
    head(ws, 'A4', '项目'); head(ws, 'B4', '进销存里填哪种单据'); head(ws, 'C4', '合计')
    put(ws, 'A5', '这家店的数填进哪里', color='8B5E00'); put(ws, 'B5', None); put(ws, 'C5', None)
    for k, c in enumerate(cols):
        head(ws, f'{c}4', f'={SZ}!J{S0+k}'); put(ws, f'{c}5', f'={SZ}!D{S0+k}', h='center', color='8B5E00')
    ws.row_dimensions[4].height = 24
    R = pl(ws, 6, cols, 'C', lambda c: ('$Y$1', '$Y$2', '$Y$3', f'{c}$4', f'{c}$4=""', '$Y$4=1'))
    # 抄进进销存
    r = R['end'] + 3; R['copy'] = r
    put(ws, f'A{r}', f'="抄进进销存的数："&B3&" 年 "&IF(ISNUMBER(C3),C3&" 月","全年")&"（都已经换成正数，照着填就行；0 的不用填）"', bold=True, size=12, color='C00000', box=False)
    head(ws, f'A{r+1}', '单据 · 项目', GREEN); head(ws, f'B{r+1}', '怎么填', GREEN); head(ws, f'C{r+1}', '合计', GREEN)
    for c in cols: head(ws, f'{c}{r+1}', f'={c}4', GREEN)
    p, q, h, z = R['plat'][0], R['plat'][0] + NF, R['good'][0], R['tran'][0]
    dn = lambda k: f'{SZ}!$D${C0+k}'
    rows = [(f'={dn(NF+NS)}&" · 货款（订单收入＋优惠券－退款）"', '往来单位选这家店铺，账户选店铺余额', '{c}%d' % R['hk']),
            (f'={dn(0)}&" · 平台技术服务费（基础＋百亿补贴）"', '费用单', '-({c}%d+{c}%d)' % (p, p + 1)),
            (f'={dn(2)}&" · 平台售后费用（小额打款＋补偿＋运费）"', '费用单', '-({c}%d+{c}%d+{c}%d)' % (p + 2, p + 3, p + 4)),
            (f'={dn(5)}&" · 消费者体验提升计划"', '费用单', '-{c}%d' % (p + 5)),
            (f'={dn(6)}&" · 其他平台费用（【设置】里备用的）"', '费用单', '-({c}%d+{c}%d)' % (p + 6, p + 7)),
            (f'={dn(NF)}&" · 技术服务费返还"', '其他收入单', '{c}%d' % q),
            (f'={dn(NF+1)}&" · 平台补贴"', '其他收入单', '{c}%d' % (q + 1)),
            (f'={dn(NF+2)}&" · 申诉补回和其他收入"', '其他收入单', '{c}%d+{c}%d' % (q + 2, q + 3)),
            (f'={dn(NF+NS+NH)}&" · 提现"', '店铺余额 → 银行', '-{c}%d' % z),
            (f'={dn(NF+NS+NH+1)}&" · 保证金等转账"', '店铺余额 → 保证金（红字＝转回）', '-SUM({c}%d:{c}%d)' % (z + 1, z + 3))]
    acct = {'费用单': '账户选店铺余额，费用项目照左边名称', '其他收入单': '账户选店铺余额，收入项目照左边名称'}
    for i, (t, n, f) in enumerate(rows):
        x = r + 2 + i
        put(ws, f'A{x}', t, bold=True); put(ws, f'B{x}', acct.get(n, n), color='8B5E00')
        put(ws, f'C{x}', f'=SUM({cols[0]}{x}:{cols[-1]}{x})', MON, 'right', bold=True, bg=AUTO)
        for c in cols: put(ws, f'{c}{x}', '=' + f.format(c=c), MON, 'right')
    x = r + 2 + len(rows); R['copy_end'] = x
    put(ws, f'A{x}', '检查：填完以后店铺余额变动，要等于账务明细合计', bg=AUTO); put(ws, f'B{x}', None, bg=AUTO)
    a, b = r + 2, x - 1
    for c in ['C'] + cols:
        put(ws, f'{c}{x}', f'=IF(ABS({c}{a}-SUM({c}{a+1}:{c}{a+4})+SUM({c}{a+5}:{c}{a+7})-{c}{a+8}-{c}{a+9}+{c}{R["oth"]}-{c}{R["all"]})<0.005,"✔","✘")', h='center', bg=AUTO)
    marks(ws, f'C{x}:{cols[-1]}{x}')
    return R


def s_zl(wb):
    ws = sheet(wb, ZL, '总利润表（线上＋线下）', '黄格手填：照进销存里的费用支出、其他收入，一个月一格。平台技术服务费、售后费用、平台补贴、服务费返还已经算在「线上」里，黄格里不要再填一次。', [40, 34] + [13.5] * 12 + [15], '806000', freeze='C5')
    put(ws, 'A3', '年份', h='right', bold=True, box=False); put(ws, 'B3', YEAR, bg=KEY, h='center', bold=True)
    put(ws, 'C3', '换新的一年：在下面的表名上点右键 → 创建副本，改年份，清空黄格。旧的一年留着不动。', box=False, color='8B5E00')
    head(ws, 'A4', '项目'); head(ws, 'B4', '数从哪里来')
    cols = [CL(3 + i) for i in range(12)]; tot = 'O'
    for i, c in enumerate(cols): head(ws, f'{c}4', i + 1).number_format = '0"月"'
    head(ws, 'O4', '全年'); ws.row_dimensions[4].height = 24
    d1, d2 = (lambda c: f'DATE($B$3,{c}$4,1)'), (lambda c: f'DATE($B$3,{c}$4+1,1)')
    ym = lambda c: f'TEXT(DATE($B$3,{c}$4,1),"yyyy-mm")'
    r = 5; R = {}

    def title(t):
        nonlocal r
        for c in ['A', 'B'] + cols + [tot]: put(ws, f'{c}{r}', t if c == 'A' else None, bold=True, bg=SUB, color='1F4E79')
        r += 1

    def line(key, name, src, f, big=False, inp=False, fmt=MON):
        nonlocal r
        bg = KEY if key == 'np' else AUTO if big else None
        put(ws, f'A{r}', name, bold=big, bg=IN if inp else bg, indent=1 if big else 2); put(ws, f'B{r}', src, color='8B5E00', bg=bg)
        for c in cols + [tot]:
            v = None if inp and c != tot else f'=SUM({cols[0]}{r}:{cols[-1]}{r})' if c == tot and fmt == MON and not big else '=' + f(c)
            put(ws, f'{c}{r}', v, fmt, 'right', bold=big or c == tot, bg=bg or (IN if inp and c != tot else AUTO if c == tot else None))
        R[key] = r; r += 1
    two = lambda a, b, pat: lambda c: f'SUMIFS({a},{GK},{pat(c)})+SUMIFS({b},{BK},{pat(c)})'
    on, off = (lambda c: f'"*|"&{ym(c)}&"|*"'), (lambda c: f'"线下|"&{ym(c)}')
    title('一、线上')
    line('os', '线上销售收入', '两张销售出库表，客户是店铺的', two(GM, BG, on)); line('oc', '减：线上销售成本', '两张销售出库表', two(GN, BC, on))
    codes = f'{SZ}!$A${C0+NF+NS}:$A${C1}'                # 货款、转账不算利润，其余全部算
    plat = lambda c: f'ROUND({net_all(d1(c), d2(c))}-SUMPRODUCT({net(codes, ym(c))}),2)'
    line('op', '平台费用和收入（技术服务费、售后、补贴…）', '账务明细，跟【线上利润表】一样', plat)
    line('on', '线上利润', None, lambda c: f'{c}{R["os"]}-{c}{R["oc"]}+{c}{R["op"]}', True)
    title('二、线下')
    line('fg', '线下销售收入－管家婆', '管家婆销售出库，其他客户', lambda c: f'SUMIFS({GM},{GK},{off(c)})'); line('fb', '线下销售收入－博远', '博远销售出库，其他客户', lambda c: f'SUMIFS({BG},{BK},{off(c)})')
    line('fc', '减：线下销售成本', '两张销售出库表', two(GN, BC, off))
    line('fn', '线下毛利', None, lambda c: f'{c}{R["fg"]}+{c}{R["fb"]}-{c}{R["fc"]}', True)
    title('三、费用支出（手填，照进销存的费用单合计）')
    a = r
    for i, n in enumerate(COSTS): line(f'c{i}', n, '手填（填正数）' if i == 0 else None, None, inp=True)
    line('cs', '费用支出合计', None, lambda c: f'SUM({c}{a}:{c}{r-1})', True)
    title('四、其他收入（手填，照进销存的其他收入单合计）')
    b = r
    for i, n in enumerate(INCOME): line(f'i{i}', n, '手填' if i == 0 else None, None, inp=True)
    line('is', '其他收入合计', None, lambda c: f'SUM({c}{b}:{c}{r-1})', True)
    title('五、总利润')
    line('np', '总利润＝线上利润＋线下毛利－费用支出＋其他收入', None, lambda c: f'{c}{R["on"]}+{c}{R["fn"]}-{c}{R["cs"]}+{c}{R["is"]}', True)
    line('rt', '利润率', None, lambda c: f'IF({c}{R["os"]}+{c}{R["fg"]}+{c}{R["fb"]}=0,0,{c}{R["np"]}/({c}{R["os"]}+{c}{R["fg"]}+{c}{R["fb"]}))', fmt=PCT)
    R['cost'], R['inc'] = a, b
    return R


YEAR, MONTH = 2026, 12


def make(path, data=None):
    wb = Workbook(); wb.remove(wb.active); data = data or {}
    s_set(wb)
    for sh in (ZW, YX, FW, GJ, BY): s_paste(wb, sh, data.get(sh))
    s_dz(wb); s_pc(wb); s_xs(wb); s_fd(wb); s_zl(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0; wb.save(path)


def read_data(folder):
    """她的导出档 → 各粘贴表的行；店铺只有账务明细要填（文件名里有店名）"""
    out = {k: [] for k in CAP}
    for p in sorted(glob.glob(folder + '/*.xlsx')):
        b = os.path.basename(p); rows = list(load_workbook(p, data_only=True).worksheets[0].iter_rows(values_only=True))
        if b.startswith('账务'):
            shop = re.match(r'账务_(.+?)[_.]', b)[1]; out[ZW] += [tuple(r[:7]) + (shop,) for r in rows[5:] if r[1]]
        elif b.startswith('营销'): out[YX] += [r[:12] for r in rows[1:] if r[0]]
        elif b.startswith('服务费'): out[FW] += [r[:12] for r in rows[1:] if r[0]]
        elif b.startswith('管家婆'): out[GJ] += [r[:15] for r in rows[5:] if r[1]]
        elif b.startswith('博远'): out[BY] += [r[:18] for r in rows[3:] if r[8]]
    return out


def calc(src, dst_dir):
    out = os.path.join(dst_dir, os.path.basename(src)); prof = tempfile.mkdtemp(prefix='lo76_')
    for f in (out, os.path.join(dst_dir, f'.~lock.{os.path.basename(src)}#')):      # 上次中断留下的锁文件会让 LibreOffice 不写新档、也不报错
        if os.path.exists(f): os.remove(f)
    try: subprocess.run(['soffice', f'-env:UserInstallation=file://{prof}', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', dst_dir, src], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=1800)
    finally: shutil.rmtree(prof, ignore_errors=True)
    assert os.path.exists(out), 'LibreOffice 没有算出新档'
    return out


def finish(path, tmp):
    t = time.time(); c = calc(path, tmp); print('计算', round(time.time() - t), '秒', flush=True)
    t = time.time(); v = load_workbook(c, data_only=True); print("读回", round(time.time() - t), "秒", flush=True); print(inject(path, v, v.sheetnames)); share(path)
    with zipfile.ZipFile(path) as z: e = sum(len(re.findall(r'<c [^>]*t="e"', z.read(n).decode())) for n in z.namelist() if n.startswith('xl/worksheets/sheet'))
    print(os.path.basename(path), round(os.path.getsize(path) / 1e6, 2), 'MB，错误值', e, flush=True)


if __name__ == '__main__':
    out = sys.argv[1]; tmp = os.path.join(out, 'tmp'); os.makedirs(tmp, exist_ok=True)
    p = os.path.join(out, FILE); t = time.time()
    make(p, read_data(sys.argv[2]) if len(sys.argv) > 2 else None); print('写好', round(time.time() - t), '秒', flush=True)
    finish(p, tmp)
