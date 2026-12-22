"""第 4 本的取数表（隐藏，逐格引用录入本）和底稿：每一行只算自己要用的键，报表用 SUMIF 按键加总。
取数表第 1～3 行：B1＝报表实际算到第几行（已用和上限取小的）、B2＝录入本已用行数、B3＝这张表铺了多少行（上限）。
名称一律是 $X$5:INDEX($X$5:$X$外缘, B1)，空白行不进计算；扩充时把最后一行整行往下复制就行，名称不用改。"""
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName
from lay4 import *

FN = '微软雅黑'


class Book:
    def __init__(self, wb, ext):
        self.wb, self.ext = wb, ext

    def src(self, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if self.ext else f"{sheet}!{ref}"

    def name(self, n, ref):
        assert n not in self.wb.defined_names, n
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)


class Mirror:
    """cols: (key, 表头, 来源栏或 None, 公式函数或 None, 't' 文字 / 'n' 数字)；名称＝前缀_key"""
    def __init__(self, bk, sheet, pre, source, has, cap, bound, used, cols):
        self.bk, self.sheet, self.pre, self.cap, self.bound = bk, sheet, pre, cap, bound
        ws = self.ws = bk.wb.create_sheet(sheet)
        ws.sheet_state = 'hidden'
        self.cols = cols
        self.L = {'a': 'A'}
        for i, c_ in enumerate(cols, 2):
            self.L[c_[0]] = CL(i)
        end = bound + 4
        ws['A1'].value, ws['A2'].value, ws['A3'].value = '算到第几行', '录入本已用', '取数上限'
        ws['B1'].value = '=MIN($B$2,$B$3)'
        ws['B2'].value = f"=MAX(0,{bk.src(LK, used)}-4)"
        ws['B3'].value = f'=COUNT($A$5:$A${end})'
        ws['D2'].value, ws['D3'].value = '录入本有几行', '这里取到几行'
        ws['E2'].value = f"=N({bk.src(LK, {'$D$3': '$D$1', '$D$4': '$D$2'}.get(used) or used.replace('D', 'H'))})"
        ws['E3'].value = f'=SUM({pre}_a)'
        ws['D1'].value = f'取数表：逐格引用录入本【{source}】，不要在这里填东西。快满时：取消隐藏 → 复制最后一行整行往下粘贴 → 隐藏 → 改录入本使用说明的上限。'
        ws['A4'].value = '有'
        for c_ in cols:
            ws[f'{self.L[c_[0]]}4'].value = c_[1]
        for i in range(1, len(cols) + 2):
            x = ws.cell(4, i)
            x.font = Font(name=FN, size=9, bold=True, color='FFFFFFFF'); x.fill = PatternFill('solid', fgColor='FF595959')
        for c_ in [('a',)] + list(cols):
            L = self.L[c_[0]]
            bk.name(f'{pre}_{c_[0]}', f"{sheet}!${L}$5:INDEX({sheet}!${L}$5:${L}${end},MAX(1,{sheet}!$B$1))")
        for r in range(5, 5 + cap):
            ws[f'A{r}'].value = f"=IF(ROW()-4>$B$2,0,{bk.src(source, has + str(r))})"
            v = self.at(r)
            for key, title, srcc, fn, typ in cols:
                L = self.L[key]
                if srcc:
                    s = bk.src(source, f'{srcc}{r}')
                    ws[f'{L}{r}'].value = f'=IF($A{r}=0,"",{s}&"")' if typ == 't' else f'=IF($A{r}=0,0,N({s}))'
                else:
                    ws[f'{L}{r}'].value = '=' + fn(v, r)

    def at(self, r):
        return {k: f'${L}{r}' for k, L in self.L.items()}


def ym(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def lines(bk, sheet, pre, source, cap, bound, lk, txt):
    """应收、应付两张取数表：冲抵（同一家按到期日先后）、预计哪个月、账龄"""
    m = COL[source]
    side = 1 if source == AR else 2
    act = '应收明细' if side == 1 else '应付明细'
    def n(k):
        return f'{pre}_{k}'
    cols = [('lx', '类型', m['lxc'], None, 'n'), ('da', '档案序', m['dai'], None, 'n'), ('am', '金额', m['ok'], None, 'n'), ('du', '到期日', m['dued'], None, 'n'),
            ('ex', '预计日', m['expd'], None, 'n'), ('hm', '货款月', m['hmi'], None, 'n'), ('tb', '提报月', m['tbi'], None, 'n'), ('bu', '本行中心', m['bui'], None, 'n')]
    cols += [(k, t, m[k], None, 't') for k, t in txt]
    calc = [
        ('fw', '在范围', lambda v, r: f'IF({v["da"]}=0,0,INDEX(档_fw,{v["da"]}))'),
        ('zx', '中心序', lambda v, r: f'IF({v["da"]}=0,0,IF({v["bu"]}>0,{v["bu"]},INDEX(档_zx,{v["da"]})))'),      # 这一行填了事业部就用它的，没填用往来档案的
        ('sk', '正式键', lambda v, r: f'IF(AND({v["lx"]}=1,{v["da"]}>0,{v["hm"]}<=预算月序),{v["da"]}*10^6+{v["hm"]},0)'),
        ('es', '有效预估', lambda v, r: f'IF(AND({v["lx"]}=2,{v["da"]}>0,{v["am"]}<>0),IF({v["tb"]}=INDEX(算_{"收" if side == 1 else "付"}版,IF({v["zx"]}=0,{N_BU + 1},{v["zx"]})),'
                                        f'IF({v["hm"]}=0,{v["am"]},IF(COUNTIF({n("sk")},{v["da"]}*10^6+{v["hm"]})=0,{v["am"]},0)),0),0)'),
        # 正式的先冲（按到期日），再轮到预估：多收、多付的先抵预估，才不会又算实际又算预估
        ('ps', '正数金额', lambda v, r: f'IF({v["sk"]}>0,MAX(0,{v["am"]}),MAX(0,{v["es"]}))'),
        ('kx', '冲抵先后', lambda v, r: f'IF({v["ps"]}=0,0,{v["da"]}*10^10+IF({v["lx"]}=2,MIN(99999,{v["du"]}+30000),MIN(69999,{v["du"]}))*10^5+ROW())'),
        ('cu', '累计到这行', lambda v, r: f'IF({v["ps"]}=0,0,SUMIFS({n("ps")},{n("kx")},">="&{v["da"]}*10^10,{n("kx")},"<="&{v["kx"]}))'),
        ('w1', '剩余（截止日）', lambda v, r: f'IF({v["ps"]}=0,0,ROUND(MAX(0,MIN({v["ps"]},{v["cu"]}-INDEX(档_c1,{v["da"]}))),2))'),
        ('w0', '剩余（月初）', lambda v, r: f'IF({v["ps"]}=0,0,ROUND(MAX(0,MIN({v["ps"]},{v["cu"]}-INDEX(档_c0,{v["da"]}))),2))'),
        ('wz', '未收付', lambda v, r: f'IF({v["sk"]}>0,{v["w1"]},0)'),
        ('rm', '还要收付', lambda v, r: f'IF({v["es"]}<0,{v["es"]},{v["w1"]})'),
        ('qi', '预计第几个月', lambda v, r: f'IF({v["rm"]}=0,-1,IF({v["ex"]}=0,6,IF(AND({v["lx"]}=2,{ym(v["ex"])}<预算月序+月满),-1,MAX(月满,MIN(5,{ym(v["ex"])}-预算月序)))))'),
        ('qk', '月份键', lambda v, r: f'IF({v["qi"]}<0,0,{v["da"]}*10+{v["qi"]})'),
        ('zk', '中心月份键', lambda v, r: f'IF(AND({v["qi"]}>=0,{v["fw"]}=1),{v["zx"]}*10+{v["qi"]},-1)'),
        ('mk', '期初新增键', lambda v, r: f'IF({v["sk"]}=0,0,{v["da"]}*10+IF({v["hm"]}<预算月序,1,2))'),
        ('zl', '账龄键', lambda v, r: f'IF(AND({v["wz"]}>0,{v["du"]}<截止日),{v["da"]}*10+IF(截止日-{v["du"]}<=30,1,IF(截止日-{v["du"]}<=60,2,IF(截止日-{v["du"]}<=90,3,4))),0)'),
        ('yj', '本月预算键', lambda v, r: f'IF(AND({v["w0"]}>0,{v["ex"]}>0,{v["tb"]}<=预算月序),IF({ym(v["ex"])}<=预算月序,{v["da"]},0),0)'),
        ('fm', '方式码', lambda v, r: f'IF({v["da"]}=0,1,IF(ISNUMBER(SEARCH("票",IF({v["fs"]}="",INDEX(档_fs,{v["da"]}),{v["fs"]}))),2,1))'),
        ('dk', '本月日键', lambda v, r: f'IF(AND({v["qi"]}=0,{v["fw"]}=1),{v["fm"]}*100+IF({v["ex"]}>截止日,DAY({v["ex"]}),DAY(月末)),0)'),
        ('fk2', '月份方式键', lambda v, r: f'IF(AND({v["qi"]}>=0,{v["qi"]}<5,{v["fw"]}=1),{v["fm"]}*10+{v["qi"]},0)'),
        ('dz', '对账键', lambda v, r: f'IF(AND({v["lx"]}=1,{v["da"]}>0,{v["da"]}=对_序),IF({eom_(v["hm"])}<=对_止,{eom_(v["hm"])}*10^7+10^6+ROW(),0),0)'),
        ('qf', '清单旗', lambda v, r: (f'IF(AND({v["rm"]}<>0,{v["fw"]}=1),IF(AND(OR({pre}单_中心=0,{v["zx"]}={pre}单_中心),OR({pre}单_单位="",ISNUMBER(SEARCH({pre}单_单位,INDEX(档_nm,{v["da"]})))),'
                                       f'OR({pre}单_范围=1,AND({pre}单_范围=2,{v["wz"]}>0,{v["du"]}<截止日),AND({pre}单_范围=3,{v["qi"]}=0),AND({pre}单_范围=4,{v["qi"]}>=1,{v["qi"]}<=5),AND({pre}单_范围=5,{v["qi"]}=6))),1,0),0)')),
        ('qn', '清单累计', lambda v, r: f'N({v["_qn0"]})+{v["qf"]}'),
    ]
    out = []
    for k, t, fn in calc:
        if k == 'qn':
            out.append((k, t, None, None, 'n'))
        else:
            out.append((k, t, None, fn, 'n'))
    allc = cols + out
    qn = CL(2 + [x[0] for x in allc].index('qn'))
    qf = CL(2 + [x[0] for x in allc].index('qf'))
    allc = [(k, t, s, (lambda v, r: f'N(${qn}{r - 1})+${qf}{r}') if k == 'qn' else fn, ty) for k, t, s, fn, ty in allc]
    return Mirror(bk, sheet, pre, source, m['has'], cap, bound, lk, allc)


def eom_(mi):
    return f'DATE(INT(({mi}-1)/12),MOD({mi}-1,12)+2,0)'


def build_core(bk, caps=None):
    caps = {**CAP, 'zj': CAP_ZJ, 'pj': CAP_PJ, **(caps or {})}
    wb = bk.wb
    # ---------- 取_设置 ----------
    ws = wb.create_sheet('取_设置'); ws.sheet_state = 'hidden'
    ws['A1'].value = '取数表：公司、账户、预算项目、中心、参数（逐格引用录入本【基础资料】【预算设置】）'
    heads = dict(A='公司', B='进预算', C='在范围', D='预算主体', F='账户公司序', G='账户类型', H='期初余额', I='类型码', J='截止日余额', K='月初余额', L='年初余额', M='账户在范围',
                 O='预算项目', P='概况码', Q='往来码', S='中心', U='参数')
    for L, t in heads.items():
        ws[f'{L}4'].value = t
    x = lambda sh, L, r: bk.src(sh, f'{L}{r}')
    for i in range(N_CO):
        r = 5 + i
        ws[f'A{r}'].value = f'={x(JC, "J", r)}&""'
        ws[f'B{r}'].value = f'={x(JC, "S", r)}&""'
        ws[f'D{r}'].value = f'=IF($A{r}="",0,IF($B{r}="否",0,1))'
        ws[f'C{r}'].value = f'=IF($A{r}="",0,IF(选公司序=0,$D{r},IF(ROW()-4=选公司序,1,0)))'
    for i in range(N_ACC):
        r = 5 + i
        ws[f'F{r}'].value = f'=N({x(JC, "AG", r)})'
        ws[f'G{r}'].value = f'={x(JC, "D", r)}&""'
        ws[f'H{r}'].value = f'=N({x(JC, "E", r)})'
        ws[f'I{r}'].value = f'=IF($G{r}="",2,IF(ISNUMBER(SEARCH("现金",$G{r})),1,IF(ISNUMBER(SEARCH("理财",$G{r})),3,IF(ISNUMBER(SEARCH("银行",$G{r})),2,4))))'
        ws[f'J{r}'].value = f'=IF($F{r}=0,0,ROUND($H{r}+SUMIFS(流_ce,流_zh,ROW()-4,流_rq,"<="&截止日),2))'
        ws[f'K{r}'].value = f'=IF($F{r}=0,0,ROUND($H{r}+SUMIFS(流_ce,流_zh,ROW()-4,流_rq,"<"&月初),2))'
        ws[f'L{r}'].value = f'=IF($F{r}=0,0,ROUND($H{r}+SUMIFS(流_ce,流_zh,ROW()-4,流_rq,"<"&年初),2))'
        ws[f'M{r}'].value = f'=IF($F{r}=0,0,INDEX(设_公司范围,$F{r}))'
    for i in range(N_XM):
        r = 5 + i
        ws[f'O{r}'].value = f'={x(SZ, "B", r)}&""'
        ws[f'P{r}'].value = f'=N({x(SZ, "T", r)})'
        ws[f'Q{r}'].value = f'=N({x(SZ, "U", r)})'
    for i in range(N_BU):
        ws[f'S{5 + i}'].value = f'={x(SZ, "G", 5 + i)}&""'
    for i in range(4):
        ws[f'U{5 + i}'].value = f'=N({x(SZ, "K", 5 + i)})'
    for n, L, k in (('设_公司', 'A', N_CO), ('设_公司范围', 'C', N_CO), ('设_预算主体', 'D', N_CO), ('设_账户公司', 'F', N_ACC), ('设_账户类型', 'I', N_ACC), ('设_账户截止', 'J', N_ACC),
                    ('设_账户月初', 'K', N_ACC), ('设_账户年初', 'L', N_ACC), ('设_账户范围', 'M', N_ACC), ('设_项目', 'O', N_XM), ('设_概况码', 'P', N_XM), ('设_往来码', 'Q', N_XM),
                    ('设_中心', 'S', N_BU)):
        bk.name(n, f'取_设置!${L}$5:${L}${4 + k}')
    for n, L, k in (('设_公司名单', 'A', N_CO), ('设_中心名单', 'S', N_BU)):            # 下拉用：只到最后一个有名字的
        bk.name(n, f'取_设置!${L}$5:INDEX(取_设置!${L}$5:${L}${4 + k},MAX(1,COUNTIF(取_设置!${L}$5:${L}${4 + k},"?*")))')
    for n, r in (('启用日', 5), ('付息日', 6), ('最低备用金', 7), ('提醒天数', 8)):
        bk.name(n, f'取_设置!$U${r}')

    # ---------- _算：日期、范围、版本 ----------
    ws = wb.create_sheet('_算'); ws.sheet_state = 'hidden'
    ws['A1'].value = '底稿：日期、公司范围、每个中心最近一次提报、预算项目 × 公司'
    S = [('选公司序', 'IF(OR(首页!$C$7="",首页!$C$7="全部预算主体"),0,IFERROR(MATCH(首页!$C$7,设_公司,0),-1))'),
         ('末录日', 'MAX(流_rq,启用日-1,36526)'),
         ('填截止', 'IF(ISNUMBER(首页!$C$6),INT(首页!$C$6),0)'),
         ('预算月序', 'IF(N(首页!$C$5)>=190001,INT(首页!$C$5/100)*12+MOD(首页!$C$5,100),YEAR(IF(填截止>0,填截止,末录日)+1)*12+MONTH(IF(填截止>0,填截止,末录日)+1))'),
         ('月初', 'DATE(INT((预算月序-1)/12),MOD(预算月序-1,12)+1,1)'), ('月末', 'DATE(INT((预算月序-1)/12),MOD(预算月序-1,12)+2,0)'),
         ('截止日', 'MAX(月初-1,MIN(月末,IF(填截止>0,填截止,末录日)))'), ('年初', 'DATE(YEAR(月初),1,1)'), ('月满', 'IF(截止日>=月末,1,0)'),
         ('首记日', 'MIN(IF(启用日>0,启用日,99999),IF(COUNTIF(流_rq,">0")=0,99999,_xlfn.MINIFS(流_rq,流_rq,">0")))'),
         ('月初现金', 'ROUND(SUMIF(设_账户范围,1,设_账户月初),2)'), ('月初票据', 'ROUND(SUMIF(票_fw,1,票_h0),2)'),
         ('截止现金', 'ROUND(SUMIF(设_账户范围,1,设_账户截止),2)'), ('截止票据', 'ROUND(SUMIF(票_fw,1,票_h1),2)'),
         ('看谁', 'IF(选公司序=0,"全部预算主体",IF(选公司序<0,"公司名称不对",INDEX(设_公司,选公司序)))'),
         ('年初现金', 'ROUND(SUMIF(设_账户范围,1,设_账户年初),2)'), ('年初票据', 'ROUND(SUMIF(票_fw,1,票_hy),2)')]
    for i, (n, f) in enumerate(S, 2):
        ws[f'A{i}'].value = n; ws[f'B{i}'].value = '=' + f
        bk.name(n, f'_算!$B${i}')
    for j in range(5):                                    # 第 j 个月的月末、月份数字
        ws.cell(20, 2 + j).value = f'=DATE(YEAR(月初),MONTH(月初)+{j + 1},0)'
        ws.cell(21, 2 + j).value = f'=YEAR({CL(2 + j)}20)*100+MONTH({CL(2 + j)}20)'
    ws['A20'].value, ws['A21'].value = '第几个月月末', '月份'
    bk.name('算_月末', '_算!$B$20:$F$20'); bk.name('算_月份', '_算!$B$21:$F$21')
    # 版本：每个中心不晚于预算月份的最近一次提报
    base = 24
    ws.cell(base, 1).value, ws.cell(base, 2).value, ws.cell(base, 3).value, ws.cell(base, 4).value = '中心序', '应收预估版本', '应付预估版本', '费用版本'
    for i in range(N_BU + 1):
        r = base + 1 + i
        z = i + 1 if i < N_BU else 0
        ws.cell(r, 1).value = z
        ws.cell(r, 2).value = f'=_xlfn.MAXIFS(收_tb,收_lx,2,收_zx,$A{r},收_tb,"<="&预算月序)'
        ws.cell(r, 3).value = f'=_xlfn.MAXIFS(付_tb,付_lx,2,付_zx,$A{r},付_tb,"<="&预算月序)'
        ws.cell(r, 4).value = f'=_xlfn.MAXIFS(费_tb,费_zx,$A{r},费_tb,"<="&预算月序)'
    for n, L in (('算_收版', 'B'), ('算_付版', 'C'), ('算_费版', 'D')):
        bk.name(n, f'_算!${L}${base + 1}:${L}${base + 1 + N_BU}')
    # 预算项目 × 公司：预算 b、实际 a、本月预计 e、还没付的比例 q
    r0 = 50
    for t, (nm, c0) in enumerate((('预算', 3), ('实际', 24), ('预计', 45), ('余比', 66))):
        ws.cell(r0 - 1, c0).value = f'本月{nm}：预算项目（行）× 公司（列）'
        bk.name(f'算_{nm}', f'_算!${CL(c0)}${r0}:${CL(c0 + N_CO - 1)}${r0 + N_XM - 1}')
        for i in range(N_XM):
            r = r0 + i
            ws.cell(r, 1).value = i + 1
            ws.cell(r, 2).value = f'=INDEX(设_概况码,$A{r})*10+INDEX(设_往来码,$A{r})'
            for k in range(N_CO):
                cur = CL(c0 + k)
                b, a, e = (f'{CL(o + k)}{r}' for o in (3, 24, 45))
                on = f'OR($B{r}=0,INDEX(设_公司,{k + 1})="")'
                if nm == '预算':
                    f = f'IF({on},0,ROUND(SUMIF(费_gk,$A{r}*1000+{(k + 1) * 10},费_v),2))'
                elif nm == '实际':
                    f = f'IF(OR({on},MOD($B{r},10)>0),0,ROUND(SUMIF(流_xk,$A{r}*100+{k + 1},流_ce)*IF(INT($B{r}/10)=2,1,-1),2))'
                elif nm == '预计':
                    f = f'IF(月满=1,IF(MOD($B{r},10)>0,0,{a}),IF(MOD($B{r},10)>0,{b},IF({a}=0,{b},MAX({a},{b}))))'
                else:
                    f = f'IF({b}=0,0,({e}-{a})/{b})'
                ws[f'{cur}{r}'].value = '=' + f

    # ---------- 取_流水 ----------
    Mirror(bk, '取_流水', '流', ZJ, 'S', caps['zj'], BOUND_ZJ, '$D$3', [
        ('rq', '日期', 'X', None, 'n'), ('co', '公司序', 'R', None, 'n'), ('zh', '账户序', 'U', None, 'n'), ('sx', '属性码', 'W', None, 'n'), ('ce', '收支差额', 'AA', None, 'n'),
        ('wl', '往来序', 'Y', None, 'n'), ('xm', '项目序', 'Z', None, 'n'), ('zy', '摘要', 'F', None, 't'),
        ('fw', '在范围', None, lambda v, r: f'IF(OR({v["co"]}=0,{v["rq"]}=0),0,INDEX(设_公司范围,{v["co"]}))', 'n'),
        ('gk', '概况码', None, lambda v, r: f'IF({v["a"]}=0,0,IF({v["sx"]}=3,15,IF({v["xm"]}=0,16,INDEX(设_概况码,{v["xm"]}))))', 'n'),
        ('nk', '年度月份键', None, lambda v, r: f'IF({v["fw"]}=0,0,IF(OR({v["rq"]}>截止日,{v["rq"]}<年初),0,{v["gk"]}*100+MONTH({v["rq"]})))', 'n'),
        ('xk', '本月项目公司键', None, lambda v, r: f'IF(AND({v["rq"]}>=月初,{v["rq"]}<=截止日,{v["sx"]}<3,{v["co"]}>0),{v["xm"]}*100+{v["co"]},0)', 'n'),
        ('k1', '往来键（截止日）', None, lambda v, r: f'IF(OR({v["wl"]}<=0,{v["rq"]}<启用日,{v["rq"]}>截止日),0,IF({v["wl"]}<100000,{v["wl"]},{v["wl"]}+({v["gk"]}-10)*100000))', 'n'),
        ('k0', '往来键（月初前）', None, lambda v, r: f'IF({v["rq"]}<月初,{v["k1"]},0)', 'n'),
        ('dk', '本月日键', None, lambda v, r: f'IF(AND({v["fw"]}=1,{v["rq"]}>=月初,{v["rq"]}<=截止日),{v["gk"]}*100+DAY({v["rq"]}),0)', 'n'),
        ('dz', '对账键', None, lambda v, r: f'IF(AND({v["wl"]}>0,{v["wl"]}=对_序,{v["rq"]}>=启用日,{v["rq"]}<=对_止),{v["rq"]}*10^7+2*10^6+ROW(),0)', 'n'),
    ])
    # ---------- 取_票据 ----------
    Mirror(bk, '取_票据', '票', PJ, 'AB', caps['pj'], BOUND_PJ, '$D$4', [
        ('co', '公司序', 'AF', None, 'n'), ('rq', '收票开票日', 'X', None, 'n'), ('am', '票面', 'K', None, 'n'), ('fx', '方向', 'W', None, 'n'), ('qx', '去向码', 'Y', None, 'n'),
        ('qr', '去向日', 'Z', None, 'n'), ('dq', '到期日', 'AA', None, 'n'), ('sw', '收往来序', 'AD', None, 'n'), ('fwl', '付往来序', 'AE', None, 'n'), ('pt', '平台码', 'AG', None, 'n'),
        ('ph', '票号', 'E', None, 't'),
        ('fw', '在范围', None, lambda v, r: f'IF({v["co"]}=0,0,INDEX(设_公司范围,{v["co"]}))', 'n'),
        ('h1', '在手（截止日）', None, lambda v, r: f'IF(AND({v["fx"]}=1,{v["rq"]}>0,{v["rq"]}<=截止日,{v["qr"]}>截止日),{v["am"]},0)', 'n'),
        ('h0', '在手（月初前）', None, lambda v, r: f'IF(AND({v["fx"]}=1,{v["rq"]}>0,{v["rq"]}<月初,{v["qr"]}>=月初),{v["am"]},0)', 'n'),
        ('hy', '在手（年初前）', None, lambda v, r: f'IF(AND({v["fx"]}=1,{v["rq"]}>0,{v["rq"]}<年初,{v["qr"]}>=年初),{v["am"]},0)', 'n'),
        ('s1', '收键（截止日）', None, lambda v, r: f'IF(AND({v["sw"]}>0,{v["rq"]}>=启用日,{v["rq"]}<=截止日,NOT(AND({v["qx"]}=5,{v["qr"]}<=截止日))),{v["sw"]},0)', 'n'),
        ('s0', '收键（月初前）', None, lambda v, r: f'IF(AND({v["sw"]}>0,{v["rq"]}>=启用日,{v["rq"]}<月初,NOT(AND({v["qx"]}=5,{v["qr"]}<月初))),{v["sw"]},0)', 'n'),
        ('e1', '背书键（截止日）', None, lambda v, r: f'IF(AND({v["fwl"]}>0,{v["fx"]}=1,{v["qr"]}>=启用日,{v["qr"]}<=截止日),{v["fwl"]},0)', 'n'),
        ('e0', '背书键（月初前）', None, lambda v, r: f'IF({v["qr"]}<月初,{v["e1"]},0)', 'n'),
        ('o1', '开票键（截止日）', None, lambda v, r: f'IF(AND({v["fwl"]}>0,{v["fx"]}=2,{v["rq"]}>=启用日,{v["rq"]}<=截止日,NOT(AND({v["qx"]}=5,{v["qr"]}<=截止日))),{v["fwl"]},0)', 'n'),
        ('o0', '开票键（月初前）', None, lambda v, r: f'IF(AND({v["fwl"]}>0,{v["fx"]}=2,{v["rq"]}>=启用日,{v["rq"]}<月初,NOT(AND({v["qx"]}=5,{v["qr"]}<月初))),{v["fwl"]},0)', 'n'),
        ('mr', '收票月份', None, lambda v, r: f'IF(AND({v["fw"]}=1,{v["fx"]}=1,{v["rq"]}>=年初,{v["rq"]}<=截止日),MONTH({v["rq"]}),0)', 'n'),
        ('mq', '去向月份键', None, lambda v, r: f'IF(AND({v["fw"]}=1,{v["fx"]}=1,{v["qr"]}>=年初,{v["qr"]}<=截止日),{v["qx"]}*100+MONTH({v["qr"]}),0)', 'n'),
        ('dr', '收票日', None, lambda v, r: f'IF(AND({v["mr"]}>0,{v["rq"]}>=月初),DAY({v["rq"]}),0)', 'n'),
        ('dq2', '去向日键', None, lambda v, r: f'IF(AND({v["mq"]}>0,{v["qr"]}>=月初),{v["qx"]}*100+DAY({v["qr"]}),0)', 'n'),
        ('yq', '应付票到期第几个月', None, lambda v, r: f'IF(AND({v["fw"]}=1,{v["fx"]}=2,{v["rq"]}>0,{v["rq"]}<=截止日,{v["qr"]}>截止日,{v["dq"]}>0),MAX(月满,MIN(5,{ym(v["dq"])}-预算月序)),-1)', 'n'),
        ('yd', '应付票到期日', None, lambda v, r: f'IF({v["yq"]}=0,IF({v["dq"]}>截止日,DAY({v["dq"]}),DAY(月末)),0)', 'n'),
        ('dz', '对账键', None, lambda v, r: (f'IF(对_序=0,0,IF(AND({v["sw"]}=对_序,{v["rq"]}>=启用日,{v["rq"]}<=对_止),{v["rq"]}*10^7+3*10^6+ROW(),'
                                           f'IF(AND({v["fwl"]}=对_序,{v["fx"]}=1,{v["qr"]}>=启用日,{v["qr"]}<=对_止),{v["qr"]}*10^7+4*10^6+ROW(),'
                                           f'IF(AND({v["fwl"]}=对_序,{v["fx"]}=2,{v["rq"]}>=启用日,{v["rq"]}<=对_止),{v["rq"]}*10^7+4*10^6+ROW(),0))))'), 'n'),
        ('dt', '退票对账键', None, lambda v, r: f'IF(AND(对_序>0,{v["qx"]}=5,OR({v["sw"]}=对_序,AND({v["fx"]}=2,{v["fwl"]}=对_序)),{v["rq"]}>=启用日,{v["qr"]}<=对_止),{v["qr"]}*10^7+5*10^6+ROW(),0)', 'n'),
    ])
    # ---------- 取_档案 ----------
    m = COL[DA]
    def two(v, a, b, sign=''):
        return f'IF({v["xz"]}=1,{a},IF({v["xz"]}=2,{sign}{b},0))'
    def key(j):
        return lambda v, r, j=j: two(v, f'SUMIF(收_qk,(ROW()-4)*10+{j},收_rm)', f'SUMIF(付_qk,(ROW()-4)*10+{j},付_rm)')
    def age(j):
        return lambda v, r, j=j: two(v, f'SUMIF(收_zl,(ROW()-4)*10+{j},收_wz)', f'SUMIF(付_zl,(ROW()-4)*10+{j},付_wz)')
    dcols = [('xz', '性质', m['xzc'], None, 'n'), ('co', '公司序', m['coi'], None, 'n'), ('nm', '单位名称', m['nm'], None, 't'), ('zx', '中心序', m['bui'], None, 'n'),
             ('ywy', '业务员', m['ywy'], None, 't'), ('zq', '结算周期', m['zq'], None, 't'), ('fs', '收付方式', m['fs'], None, 't'), ('nb', '内部', m['nb'], None, 't'),
             ('fw', '在范围', None, lambda v, r: f'IF({v["co"]}=0,0,INDEX(设_公司范围,{v["co"]}))', 'n'),
             ('l1', '现金收付（截止日）', None, lambda v, r: two(v, 'SUMIF(流_k1,ROW()-4,流_ce)', 'SUMIF(流_k1,ROW()-4,流_ce)', '-'), 'n'),
             ('l0', '现金收付（月初前）', None, lambda v, r: two(v, 'SUMIF(流_k0,ROW()-4,流_ce)', 'SUMIF(流_k0,ROW()-4,流_ce)', '-'), 'n'),
             ('p1', '票据（截止日）', None, lambda v, r: two(v, 'SUMIF(票_s1,ROW()-4,票_am)', 'SUMIF(票_e1,ROW()-4,票_am)'), 'n'),
             ('p0', '票据（月初前）', None, lambda v, r: two(v, 'SUMIF(票_s0,ROW()-4,票_am)', 'SUMIF(票_e0,ROW()-4,票_am)'), 'n'),
             ('o1', '开出票据（截止日）', None, lambda v, r: f'IF({v["xz"]}=2,SUMIF(票_o1,ROW()-4,票_am),0)', 'n'),
             ('o0', '开出票据（月初前）', None, lambda v, r: f'IF({v["xz"]}=2,SUMIF(票_o0,ROW()-4,票_am),0)', 'n'),
             ('ng', '扣款退货', None, lambda v, r: '-' + f'({two(v, "SUMIFS(收_am,收_da,ROW()-4,收_sk,{q}>0{q},收_am,{q}<0{q})".format(q=chr(34)), "SUMIFS(付_am,付_da,ROW()-4,付_sk,{q}>0{q},付_am,{q}<0{q})".format(q=chr(34)))})', 'n'),
             ('c1', '已冲（截止日）', None, lambda v, r: f'ROUND({v["l1"]}+{v["p1"]}+{v["o1"]}+{v["ng"]},2)', 'n'),
             ('c0', '已冲（月初前）', None, lambda v, r: f'ROUND({v["l0"]}+{v["p0"]}+{v["o0"]}+{v["ng"]},2)', 'n'),
             ('qc', '月初未收付', None, lambda v, r: f'ROUND({two(v, "SUMIF(收_mk,(ROW()-4)*10+1,收_am)", "SUMIF(付_mk,(ROW()-4)*10+1,付_am)")}-{v["l0"]}-{v["p0"]}-{v["o0"]},2)', 'n'),
             ('xa', '本月新增', None, lambda v, r: two(v, 'SUMIF(收_mk,(ROW()-4)*10+2,收_am)', 'SUMIF(付_mk,(ROW()-4)*10+2,付_am)'), 'n'),
             ('xj', '本月现金', None, lambda v, r: f'ROUND({v["l1"]}-{v["l0"]},2)', 'n'), ('pj', '本月票据', None, lambda v, r: f'ROUND({v["p1"]}-{v["p0"]},2)', 'n'),
             ('oj', '本月开票', None, lambda v, r: f'ROUND({v["o1"]}-{v["o0"]},2)', 'n'),
             ('qm', '期末未收付', None, lambda v, r: f'ROUND({v["qc"]}+{v["xa"]}-{v["xj"]}-{v["pj"]}-{v["oj"]},2)', 'n')]
    dcols += [(f'a{j}', t, None, age(j), 'n') for j, t in ((1, '逾期30天内'), (2, '31-60'), (3, '61-90'), (4, '90以上'))]
    dcols += [(f'q{j}', f'预计第{j}月', None, key(j), 'n') for j in range(7)]
    dcols += [('yj', '本月预算（月初）', None, lambda v, r: two(v, 'SUMIF(收_yj,ROW()-4,收_w0)', 'SUMIF(付_yj,ROW()-4,付_w0)'), 'n'),
              ('nz', '有数', None, lambda v, r: f'IF({v["fw"]}=0,0,IF(ABS({v["qc"]})+ABS({v["xa"]})+ABS({v["xj"]})+ABS({v["pj"]})+ABS({v["oj"]})+SUM({v["q0"]}:{v["q6"]})>0.004,1,0))', 'n')]
    dcols += [('yu', '多收付（预收预付）', None, lambda v, r: f'ROUND(MIN(0,{v["c1"]})+MAX(0,{v["c1"]}-{two(v, "SUMIFS(收_am,收_da,ROW()-4,收_sk,{q}>0{q},收_am,{q}>0{q})".format(q=chr(34)), "SUMIFS(付_am,付_da,ROW()-4,付_sk,{q}>0{q},付_am,{q}>0{q})".format(q=chr(34)))}),2)', 'n')]
    # 往来对账单的单位名单（选了性质、主体以后，把这些单位排在一起给下拉用）
    dcols += [('ky', '对账键', None, lambda v, r: f'IF({v["xz"]}=0,"",{v["xz"]}&"|"&{v["co"]}&"|"&TRIM({v["nm"]}))', 't')]
    lz, ld = CL(2 + len(dcols)), CL(3 + len(dcols))
    dcols += [('lz', '名单累计', None, lambda v, r: f'N(${lz}{r - 1})+IF(AND({v["xz"]}=对_性质,{v["co"]}=对_主体,对_主体>0),1,0)', 'n'),
              ('ld', '名单', None, lambda v, r: f'IF(ROW()-4>MAX(档_lz),"",INDEX(档_nm,MATCH(ROW()-4,档_lz,0)))', 't')]
    n1, n2 = CL(2 + len(dcols)), CL(3 + len(dcols))
    dcols += [('n1', '应收第几个', None, lambda v, r: f'N(${n1}{r - 1})+IF({v["xz"]}=1,{v["nz"]},0)', 'n'), ('n2', '应付第几个', None, lambda v, r: f'N(${n2}{r - 1})+IF({v["xz"]}=2,{v["nz"]},0)', 'n')]
    Mirror(bk, '取_档案', '档', DA, m['has'], caps[DA], BOUND[DA], f'$D${LK_ROW[DA]}', dcols)
    bk.name('对_名单', f'取_档案!${ld}$5:INDEX(取_档案!${ld}$5:${ld}${BOUND[DA] + 4},MAX(1,MAX(档_lz)))')
    # ---------- 取_应收、取_应付 ----------
    lines(bk, '取_应收', '收', AR, caps[AR], BOUND[AR], f'$D${LK_ROW[AR]}', [('dh', '单号'), ('fs', '方式'), ('ywy', '业务员'), ('bz', '备注')])
    lines(bk, '取_应付', '付', AP, caps[AP], BOUND[AP], f'$D${LK_ROW[AP]}', [('dh', '发票号'), ('fs', '方式'), ('ywy', '采购'), ('bz', '备注'), ('lb', '类别'), ('cp', '产品性质'), ('fk', '付款单')])
    # ---------- 取_费用 ----------
    m = COL[FY]
    off = '({q}-预算月序)'
    Mirror(bk, '取_费用', '费', FY, m['has'], caps[FY], BOUND[FY], f'$D${LK_ROW[FY]}', [
        ('zx', '中心序', m['bui'], None, 'n'), ('co', '公司序', m['coi'], None, 'n'), ('xm', '项目序', m['xmi'], None, 'n'), ('qj', '期间', m['qji'], None, 'n'),
        ('tb', '提报月', m['tbi'], None, 'n'), ('pd', '付款日', m['payd'], None, 'n'), ('am', '金额', m['ok'], None, 'n'),
        ('v', '有效金额', None, lambda v, r: f'IF(OR({v["am"]}=0,{v["zx"]}=0),0,IF(AND({v["tb"]}=INDEX(算_费版,{v["zx"]}),{v["qj"]}>=预算月序,{v["qj"]}<预算月序+5),{v["am"]},0))', 'n'),
        ('gk', '项目公司月份键', None, lambda v, r: f'IF({v["v"]}=0,0,{v["xm"]}*1000+{v["co"]}*10+{v["qj"]}-预算月序)', 'n'),
        ('fw', '在范围', None, lambda v, r: f'IF({v["v"]}=0,0,INDEX(设_公司范围,{v["co"]}))', 'n'),
        ('qk', '项目月份键', None, lambda v, r: f'IF({v["fw"]}=1,{v["xm"]}*10+{v["qj"]}-预算月序,0)', 'n'),
        ('zk', '项目中心月份键', None, lambda v, r: f'IF({v["fw"]}=1,{v["xm"]}*1000+{v["zx"]}*10+{v["qj"]}-预算月序,0)', 'n'),
        ('dk', '本月日键', None, lambda v, r: f'IF(AND({v["fw"]}=1,{v["qj"]}=预算月序),INDEX(设_概况码,{v["xm"]})*100+IF({v["pd"]}>截止日,DAY({v["pd"]}),DAY(月末)),0)', 'n'),
        ('ye', '还没付', None, lambda v, r: f'IF({v["dk"]}=0,0,{v["v"]}*INDEX(算_余比,{v["xm"]},{v["co"]}))', 'n'),
    ])
    # ---------- 取_计划、取_贷款 ----------
    m = COL[JH]
    Mirror(bk, '取_计划', '计', JH, m['has'], caps[JH], BOUND[JH], f'$D${LK_ROW[JH]}', [
        ('ln', '贷款序', m['lni'], None, 'n'), ('rq', '日期', m['rqd'], None, 'n'), ('bj', '本金', m['bjk'], None, 'n'), ('lx', '利息', m['lxk'], None, 'n')])
    m = COL[LN]
    i_ = '(ROW()-4)'
    def E(j):
        return f'INDEX(算_月末,{j + 1})'
    def D(j):                                              # 到第 j 个月月末累计应还
        return lambda v, r, j=j: (f'IF({v["b0"]}=0,0,IF({v["d1"]}<={E(j)},{v["b0"]},IF({v["hb"]}=2,MIN({v["b0"]},SUMIFS(计_bj,计_ln,{i_},计_rq,">="&启用日,计_rq,"<="&{E(j)})),0)))')
    def R(j):                                              # 第 j 个月还要还的本金
        if j == 0:
            return lambda v, r: f'IF(OR(月满=1,{v["fw"]}=0,{v["on"]}=0),0,ROUND(MAX(0,{v["e0"]}-{v["y1"]}),2))'
        return lambda v, r, j=j: f'IF(OR({v["fw"]}=0,{v["on"]}=0),0,ROUND(MAX(0,{v[f"e{j}"]}-MAX({v["y1"]},' + (f'IF(月满=1,0,{v["e0"]})' if j == 1 else f'{v[f"e{j - 1}"]}') + ')),2))'
    def I(j):                                              # 第 j 个月要付的利息
        def fn(v, r):
            e, pe = E(j), f'({E(j)}-DAY({E(j)}))'          # 本月末、上月末
            y, mth = f'YEAR({e})', f'MONTH({e})'
            pd = f'DATE({y},{mth},{v["fr"]})'
            mod = f'MOD({mth},3)'
            prev = f'DATE({y},{mth}-IF({v["fx"]}=1,1,IF({mod}=0,3,{mod})),{v["fr"]})'
            end = f'IF({v["d1"]}<={e},{v["d1"]},{pd})'
            bal = f'IF({v["d0"]}>{pe},{v["b0"]},{v["b0"]}-MAX({v["y0"]},' + ('0' if j == 0 else v[f'e{j - 1}']) + '))'
            rt = f'{v["rt"]}/{v["jt"]}'
            f = (f'IF({v["fx"]}=5,SUMIFS(计_lx,计_ln,{i_},计_rq,">"&{pe},计_rq,"<="&{e}),'
                 f'IF({v["fx"]}=4,IF(AND({v["d0"]}>{pe},{v["d0"]}<={e}),{v["b0"]}*{rt}*({v["d1"]}-{v["d0"]}),0),'
                 f'IF({v["d1"]}<={pe},0,IF({v["fx"]}=3,IF({v["d1"]}<={e},{bal}*{rt}*({v["d1"]}-{v["d0"]}),0),'
                 f'IF(AND({v["fx"]}=2,{mod}>0,{v["d1"]}>{e}),0,{bal}*{rt}*MAX(0,{end}-MAX({v["d0"]},{prev})))))))')
            pre = f'OR({v["fw"]}=0,{v["on"]}=0,{v["b0"]}=0)'
            if j == 0:
                pre = f'OR(月满=1,{v["fw"]}=0,{v["on"]}=0,{v["b0"]}=0,ABS({v["lx1"]}-{v["lx0"]})>0.004)'
            return f'IF({pre},0,ROUND({f},2))'
        return fn
    lc = [('bh', '编号', m['bh'], None, 't'), ('co', '公司序', m['coi'], None, 'n'), ('jg', '机构', m['jg'], None, 't'), ('dl', '大类码', m['dlc'], None, 'n'), ('pz', '品种', m['pz'], None, 't'),
          ('d0', '放款日', m['d0d'], None, 'n'), ('d1', '到期日', m['d1d'], None, 'n'), ('rt', '年利率', m['rate'], None, 'n'), ('am', '放款金额', m['amt'], None, 'n'),
          ('b0', '起算余额', m['bal0'], None, 'n'), ('fx', '付息码', m['fxc'], None, 'n'), ('fr0', '付息日', m['fxr'], None, 'n'), ('hb', '还本码', m['hbc'], None, 'n'),
          ('jt0', '计息天数', m['jt'], None, 'n'), ('zt', '预计', m['ztc'], None, 'n'),
          ('fw', '在范围', None, lambda v, r: f'IF({v["co"]}=0,0,INDEX(设_公司范围,{v["co"]}))', 'n'),
          ('fr', '付息日用', None, lambda v, r: f'IF({v["fr0"]}>0,{v["fr0"]},MAX(1,付息日))', 'n'), ('jt', '天数用', None, lambda v, r: f'IF({v["jt0"]}>0,{v["jt0"]},360)', 'n'),
          ('on', '算不算', None, lambda v, r: f'IF({v["b0"]}=0,0,IF(AND({v["zt"]}=1,{v["d0"]}<=截止日),0,1))', 'n'),
          ('y1', '已还（截止日）', None, lambda v, r: f'IF({v["b0"]}=0,0,-SUMIF(流_k1,100000+{i_},流_ce))', 'n'),
          ('y0', '已还（月初前）', None, lambda v, r: f'IF({v["b0"]}=0,0,-SUMIF(流_k0,100000+{i_},流_ce))', 'n'),
          ('lx1', '已付息（截止日）', None, lambda v, r: f'IF({v["b0"]}=0,0,-SUMIF(流_k1,200000+{i_},流_ce))', 'n'),
          ('lx0', '已付息（月初前）', None, lambda v, r: f'IF({v["b0"]}=0,0,-SUMIF(流_k0,200000+{i_},流_ce))', 'n'),
          ('ye', '余额（截止日）', None, lambda v, r: f'IF(OR({v["on"]}=0,{v["d0"]}>截止日),0,ROUND({v["b0"]}-{v["y1"]},2))', 'n')]
    lc += [(f'e{j}', f'累计应还{j}', None, D(j), 'n') for j in range(5)]
    lc += [(f'r{j}', f'还本{j}', None, R(j), 'n') for j in range(5)]
    lc += [(f'i{j}', f'付息{j}', None, I(j), 'n') for j in range(5)]
    lc += [(f't{j}', f'提款{j}', None, (lambda v, r, j=j: f'IF(AND({v["fw"]}=1,{v["d0"]}>截止日,{v["d0"]}<={E(j)}' + (f',{v["d0"]}>{E(j - 1)}' if j else '') + f'),{v["b0"]},0)'), 'n') for j in range(5)]
    lc += [('rd', '还本日', None, lambda v, r: f'IF({v["r0"]}=0,0,IF({v["d1"]}<=月末,IF({v["d1"]}>截止日,DAY({v["d1"]}),DAY(月末)),DAY(MAX(截止日+1,_xlfn.MAXIFS(计_rq,计_ln,{i_},计_rq,"<="&月末)))))', 'n'),
           ('id', '付息日期', None, lambda v, r: f'IF({v["i0"]}=0,0,IF({v["fx"]}=5,DAY(MAX(截止日+1,_xlfn.MAXIFS(计_rq,计_ln,{i_},计_rq,"<="&月末))),IF({v["fx"]}=4,DAY({v["d0"]}),IF({v["d1"]}<=月末,IF({v["d1"]}>截止日,DAY({v["d1"]}),DAY(月末)),IF(DATE(YEAR(月初),MONTH(月初),{v["fr"]})>截止日,MIN({v["fr"]},DAY(月末)),DAY(月末))))))', 'n'),
           ('td', '提款日', None, lambda v, r: f'IF({v["t0"]}=0,0,DAY({v["d0"]}))', 'n')]
    lc += [('ls', '列出', None, lambda v, r: f'IF(OR({v["fw"]}=0,{v["b0"]}=0),0,IF(ABS({v["ye"]})+{"+".join(v[f"{a}{j}"] for a in "rit" for j in range(5))}>0.004,1,0))', 'n')]
    nn = CL(2 + len(lc))
    lc += [('nn', '第几笔', None, lambda v, r: f'N(${nn}{r - 1})+{v["ls"]}', 'n')]
    Mirror(bk, '取_贷款', '贷', LN, m['has'], caps[LN], BOUND[LN], f'$D${LK_ROW[LN]}', lc)
