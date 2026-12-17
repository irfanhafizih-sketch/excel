"""Entry book, part 3 (第二版): 汽修_结算单导入 (the settlement export pasted as is in A..Z; one row = one settlement), 汽修_补录调整,
管理费计提. Every row's formulas are the same (ROW(), INDEX(…,ROW()−1), ranges from row 4 down to this row), so a blank row copied
down adds rows (轻量版)."""
from ebase118 import *


def _emp_idx(x):
    """员工 row of a name typed in the export (the name, else the 系统里的名字): 0 blank, −1 not there"""
    return f'IF({x}="",0,IFERROR(MATCH({esc(x)},员工,0),IFERROR(MATCH({esc(x)},员工别名,0),-1)))'


def _rate(e):
    return (f'IF(AND({e}>0,INDEX(员工有效,MAX(1,{e}))=1,INDEX(员工提成,MAX(1,{e}))=1),INDEX(员工比例,MAX(1,{e})),0)')


# ===================================================================== 汽修_结算单导入
def build_js(ws):
    C = JSc
    r1 = PHYS[JS]
    ws.sheet_properties.tabColor = TAB_PURPLE
    vis = [k for k, _ in JS_AUTO if k not in JS_HIDDEN]
    last = C[vis[-1]]
    title(ws, f'{CO} 汽修_结算单导入（结算单 → 维修收入、成本、应收、接车提成）', 'Z')
    note(ws, '把汽修系统导出的结算单整张复制（全选，带表头），粘到下面第一个空行的 A 列（表头、最后的合计行一起粘也没关系，会自动跳过）。'
             '一行是一张结算单：应收金额（K）算收入，成本（Y）算成本，接车人（H）拿提成（写两个人「周/蒋」的各一半；简称在【员工】「系统里的名字」）。'
             '付款方按客户来源（F）对【基础资料】⑤、往来单位；业务类型按修理类别（G）对【基础资料】③。同一张单（车牌＋预约进厂时间）后面再贴的不算'
             '（金额改过的有红字：把前面那一行删掉）。接车人、客户来源不对的可以直接改那一格；AB、AC 可以改计提成产值、绩效月份。空行用完了：复制一整行空行往下贴。',
         last, height=64)
    paste_area(ws, JS_HEADERS, JS_POS, JS_POS0)
    for k, h in JS_AUTO:
        head(ws, 3, C[k], h, helper=k in JS_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {'AA': 9, 'AB': 12, 'AC': 12, C['rdate']: 12, C['plate']: 11, C['payer']: 13, C['btype']: 15, C['amt']: 12,
                C['cost']: 11, C['gp']: 11, C['emp']: 11, C['comm']: 10, C['ym']: 8, C['cnt']: 5, C['tip']: 46})
    stats(ws, C['tip'], C['key'], C['cnt'], C['amt'], JS1)
    for r in range(R0, r1 + 1):
        inp(ws, r, JSi['batch'])
        inp(ws, r, JSi['base'], None, MONEY)
        inp(ws, r, JSi['pm'], None, MONTH_CN)
        v = lambda k, opt=True: pv_(JS, k, r, opt)
        c = lambda k: f'{C[k]}{r}'
        up = lambda k: f'${C[k]}${R0}:{C[k]}{r}'
        dat, od, rd, pa, er, ok = c('dat'), c('od'), c('rd'), c('pa'), c('er'), c('ok')
        plate_t = f'TRIM({v("plate")}&"")'
        p1 = f'TRIM(LEFT({er},FIND("/",{er}&"/")-1))'
        p2 = f'IF(ISERROR(FIND("/",{er})),"",TRIM(MID({er},FIND("/",{er})+1,99)))'
        m_src = f'IFERROR(INDEX(来源单位序,MATCH({esc(c("src"))},客户来源,0)),0)'
        f = {
            'flag': f'=IF(COUNTA($A{r}:${JSi["pm"]}{r})=0,0,1)',
            'hdr': f'=IF({c("flag")}=0,0,IF(COUNTIF($A{r}:$Z{r},INDEX($A$3:$Z$3,{posname(JS, "date")})&"")>0,1,0))',
            'ods': f'=IF({c("flag")}=0,"",{dtext(v("date", False))})',
            'od': f'=IF({c("flag")}=0,0,{dval(v("date", False), c("ods"))})',
            'dat': f'=IF(AND({c("flag")}=1,{c("hdr")}=0,{od}>0,{plate_t}<>""),1,0)',
            # 新的一批：表头行、不是明细的行（合计、标题）、批次换了（只看这一行和上一行）
            'bnd': (f'=IF({c("flag")}=0,0,IF(OR({c("hdr")}=1,{dat}=0,AND(ROW()>{R0},$AA{r}<>"",'
                    f'$AA{r}<>INDEX($AA$1:$AA{r},ROW()-1))),1,0))'),
            'br': f'=IF({c("bnd")}=1,ROW(),"")',
            'bs': f'=MAX({R0},{up("br")})',
            'ids': f'=IF({dat}=0,"",{dtext(v("intime"))})',
            'idt': f'=IF({dat}=0,0,{dval(v("intime"), c("ids"), True)})',
            'sds': f'=IF({dat}=0,"",{dtext(v("sdate"))})',
            'sd': f'=IF({dat}=0,0,{dval(v("sdate"), c("sds"))})',
            'dst': f'=IF({dat}=0,"",TRIM({v("dst")}&""))',
            'rd': f'=IF({dat}=0,0,CHOOSE(收入日期码,{od},IF({c("sd")}>0,{c("sd")},{od}),IF({c("sd")}>0,{c("sd")},IF({c("dst")}="已结算",{od},0))))',
            'pk': f'=IF({dat}=0,"",{skey(v("plate", False))})',
            'amt': f'=IF({dat}=0,"",{num(v("amt", False))})',
            'cost': f'=IF({dat}=0,"",{num(v("cost"))})',
            'gp': f'=IF({dat}=0,"",ROUND({c("amt")}-{c("cost")},2))',
            # 一张单＝车牌＋预约进厂时间（到秒）；没有进厂时间的用开单日期＋应收金额
            'key': (f'=IF({dat}=0,"",{c("pk")}&"|"&IF({c("idt")}>0,ROUND({c("idt")}*86400,0),"D"&{od}&"|"&{c("amt")}))'),
            'keye': f'=IF(AND({dat}=1,{rd}>0),{c("key")},"")',
            # 第一次出现在第几行（从第一行找到这一行）；在这一批里（本批起始行以后）的才算
            'first': f'=IF({c("keye")}="","",MATCH({esc(c("keye"))},{up("keye")},0))',
            'cnt': f'=IF({c("keye")}="",0,IF({R0 - 1}+{c("first")}>={c("bs")},1,0))',
            'src': f'=IF({dat}=0,"",TRIM({v("src")}&""))',
            'cust': f'=IF({dat}=0,"",TRIM({v("cust")}&""))',
            'catraw': f'=IF({dat}=0,"",TRIM({v("cat")}&""))',
            'sp': f'=IF({c("src")}="",0,IF({m_src}>0,{m_src},IFERROR(MATCH({esc(c("src"))},单位,0),-1)))',
            'cp': f'=IF({c("cust")}="",0,IFERROR(MATCH({esc(c("cust"))},单位,0),-1))',
            'pa': (f'=IF({dat}=0,0,IF({pv(c("sp"))},{c("sp")},IF({pv(c("cp"))},{c("cp")},'
                   f'IFERROR(IF(INDEX(挂账车辆单位序,MATCH({c("pk")},挂账车辆键,0))>0,INDEX(挂账车辆单位序,MATCH({c("pk")},挂账车辆键,0)),散客序),散客序))))'),
            'payer': f'=IF({pa}>0,INDEX(单位,{pa})&"","")',
            'mapc': f'=IF({c("catraw")}="",0,IFERROR(INDEX(类别对照码,MATCH({esc(c("catraw"))},修理类别,0)),0))',
            'tc': (f'=IF({dat}=0,0,IF({c("mapc")}=1,IF(AND({pa}>0,N(INDEX(单位类型码,MAX(1,{pa})))=3),1,2),'
                   f'IF({c("mapc")}=0,4,{c("mapc")}-1)))'),
            'btype': f'=IF({dat}=0,"",{chooser(BTYPES, "MAX(1," + c("tc") + ")")})',
            'ok': f'=IF({c("cnt")}<>1,0,IF(AND({pa}>0,{rd}>=开账日,{mon(rd)}<={N_MON}),1,0))',
            'mi': f'=IF({ok}=1,{mon(rd)},0)',
            'rdate': f'=IF({rd}>0,{rd},"")',
            'plate': f'=IF({dat}=0,"",{plate_t})',
            'er': (f'=IF({dat}=0,"",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({v("emp")}&""),"／","/"),"、","/"),"，","/"),",","/"))'),
            'e1': f'=IF({er}="",0,{_emp_idx(p1)})',
            'e2': f'=IF({er}="",0,{_emp_idx(p2)})',
            'sh': f'=IF({c("e2")}=0,1,0.5)',
            'baseu': f'=IF(ISNUMBER({JSi["base"]}{r}),{JSi["base"]}{r},N({c("amt")}))',
            'c1': f'=IF(AND({ok}=1,{c("e1")}>0),ROUND({c("baseu")}*{_rate(c("e1"))}*{c("sh")},2),0)',
            'c2': f'=IF(AND({ok}=1,{c("e2")}>0),ROUND({c("baseu")}*{_rate(c("e2"))}*{c("sh")},2),0)',
            'emp': (f'=IF({dat}=0,"",IF({c("e1")}>0,INDEX(员工,{c("e1")})&"",IF({c("e1")}<0,"？",""))'
                    f'&IF({c("e2")}<>0,"/"&IF({c("e2")}>0,INDEX(员工,MAX(1,{c("e2")}))&"","？"),""))'),
            'comm': f'=IF({ok}=1,{c("c1")}+{c("c2")},"")',
            'pm': f'=IF({ok}=0,0,IF(AND(ISNUMBER({JSi["pm"]}{r}),N({JSi["pm"]}{r})>=36526),{mon(JSi["pm"] + str(r))},{c("mi")}))',
            'pkc': f'=IF({ok}=1,{c("pk")},"")',
            'pkd': f'=IF({ok}=1,{c("pk")}&"|"&{rd},"")',
            'model': f'=IF({dat}=0,"",TRIM({v("model")}&""))',
            'itxt': f'=IF({c("idt")}>0,TEXT({c("idt")},"yyyy-m-d h:mm"),"")',
            'ym': f'=IF({rd}>0,YEAR({rd})*100+MONTH({rd}),"")',
        }
        first_amt = f'INDEX({up("amt")},{c("first")})'
        first_cost = f'INDEX({up("cost")},{c("first")})'
        AB, AC = f'{JSi["base"]}{r}', f'{JSi["pm"]}{r}'
        f['tip'] = codechain([
            (f'{c("hdr")}=1', '（表头）'),
            (f'AND({dat}=0,TRIM({v("date", False)}&"")<>"",{od}=0,{plate_t}<>"")', '开单日期认不出来（这一行没算进去）'),
            (f'AND({dat}=0,{od}>0,{plate_t}="")', '没有车牌（这一行没算进去）'),
            (f'{dat}=0', '（不是明细行，不计）'),
            (f'{rd}=0', '（还没结算，先不算：结算以后再导入会自动算进去）'),
            # IF 不用 AND：AND 每一项都算，前面那一行的金额只在重复的行才去取
            (f'IF({c("cnt")}=0,OR(ROUND(N({c("amt")})-N({first_amt}),2)<>0,ROUND(N({c("cost")})-N({first_cost}),2)<>0),FALSE)',
             '重复（前面批次导入过，不计）；应收金额或成本跟前面的不一样：单据改过的话把前面那一行删掉'),
            (f'{c("cnt")}=0', '（重复：前面批次导入过，不计）'),
            (f'{rd}<开账日', '（开账以前的单，不算：开账那天还欠的填【往来单位】期初应收）'),
            (f'{mon(rd)}>{N_MON}', MON_MSG),
            (f'{pa}=0', '付款方找不到（【基础资料】① 散客要在往来单位表）'),
            (f'NOT(OR(ISNUMBER({AB}),{tr(AB)}=""))', '计提成产值要填数字'),
            (f'AND({tr(AC)}<>"",NOT(AND(ISNUMBER({AC}),N({AC})>=36526)))', '绩效月份要填日期（那个月任一天）'),
            (f'{R0 - 1}+{c("first")}<ROW()', '注意：这一批上面有一行同一辆车、同一进厂时间（重复贴的话删掉一行；两张都是真的单就不用管）'),
            (f'IF({ok}=1,COUNTIF({up("pkd")},{c("pkd")})>1,FALSE)', '注意：这辆车同一天上面还有别的单（进厂时间不一样，两张都算，不是重复贴的）'),
            (f'AND({c("src")}<>"",NOT({pv(c("sp"))}))', '注意：客户来源在【基础资料】⑤、【往来单位】都找不到（按客户、挂账车辆、散客记）'),
            (f'{c("catraw")}=""', '注意：没有修理类别（按维修算）'),
            (f'{c("mapc")}=0', '注意：修理类别在【基础资料】③ 没有（按维修算）'),
            (f'{er}=""', '注意：没有接车人（不算提成）'),
            (f'OR({c("e1")}<0,{c("e2")}<0)', '注意：接车人不在【员工】（姓名或「系统里的名字」对不上，不算提成）'),
            (f'AND(N({c("amt")})=0,N({c("cost")})>0)', '注意：应收金额是 0、成本不是 0（系统里还没定价？）'),
            (f'N({c("amt")})=0', '注意：应收金额是 0'),
            (f'N({c("amt")})<0', '注意：应收金额是负数')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        fm = {'rdate': DATE, 'od': DATE, 'sd': DATE, 'rd': DATE, 'idt': 'yyyy-mm-dd hh:mm:ss', 'amt': MONEY, 'cost': MONEY, 'gp': MONEY,
              'comm': MONEY, 'c1': MONEY, 'c2': MONEY, 'baseu': MONEY, 'ym': INT, 'cnt': INT, 'sh': GEN, 'first': INT}
        text_keys = ('ods', 'ids', 'sds', 'dst', 'pk', 'key', 'keye', 'src', 'cust', 'catraw', 'er', 'pkc', 'pkd', 'model', 'itxt',
                     'payer', 'btype', 'plate', 'emp')
        for k, fx in f.items():
            if k in JS_HIDDEN:
                helper(ws, r, C[k], fx, fm.get(k, GEN if k in text_keys else INT))
            else:
                auto(ws, r, C[k], fx, fm.get(k))
    for k in JS_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{last}{r1}'
    tip_rules(ws, C['tip'], R0, r1)


# ===================================================================== 汽修_补录调整
def build_bl(ws):
    C = BLc
    r1 = PHYS[BL]
    last = list_sheet(ws, BL_SPEC, C, BL_INPUT, BL_HIDDEN, r1, f'{CO} 汽修_补录调整（配件进出的调整：漏记的进货、直接领用、盘点差异）',
                      '配件买了就用：现买现付的在资金流水记「支-采购配件」，赊的在应收应付登记记「配件月结（登记应付）」，结算单的成本从这里转成本。'
                      '这张表记其他的调整（有日期、原因，可以追溯）。补录入库：漏记的进货（填供应商，记应付、加配件）。补录直接领用：结算单成本里没有、'
                      '直接用掉的配件耗材，有供应商的记应付；供应商不填＝从已买的配件里拿（减配件）。都算成本。盘盈、盘亏：盘点跟账上的配件差多少'
                      '（金额填正数），盘亏加成本、盘盈减成本。其他调整：金额正数＝加配件减成本，负数＝减配件加成本。空行用完了：复制一整行空行往下贴。',
                      {'date': 16, 'kind': 12, 'sup': 18, 'item': 18, 'qty': 7, 'amt': 12, 'reason': 20, 'doc': 13, 'note': 14, 'tip': 32,
                       'inv': 11, 'cost': 11, 'ap': 11}, 'C4', TAB_PURPLE, note_h=72, hdr_h=36,
                      fmts={'date': DATE_CN, 'qty': QTY, 'amt': MONEY})
    ins_cols = [C[k] for k in BL_INPUT]
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, p, ki = c('du'), c('p'), c('kind_i')
        F = f'N({c("amt")})'
        okr = f'{c("ok")}=1'
        f = {'flag': flag_f(r, ins_cols),
             'du': '=' + dday(c('date')),
             'kind_i': '=' + code_of(c('kind'), BL_KINDS),
             'p': '=' + idx_or_bad(c('sup'), '单位'),
             'ok': (f'=IF({c("flag")}=0,0,IF(AND({du}>=开账日,{mon(du)}<={N_MON},{ki}>0,ISNUMBER({c("amt")}),{F}<>0,OR({F}>0,{ki}=5),'
                    f'OR({tr(c("sup"))}="",{pv(p)}),OR({ki}<>1,{pv(p)})),1,0))'),
             'mi': f'=IF({okr},{mon(du)},0)',
             'inv': f'=IF({okr},CHOOSE({ki},{F},IF({p}>0,0,-{F}),{F},-{F},{F}),0)',
             'cost': f'=IF({okr},CHOOSE({ki},0,{F},-{F},{F},-{F}),0)',
             'ap': f'=IF(AND({okr},{p}>0,OR({ki}=1,{ki}=2)),{F},0)',
             'sk': f'=IF(AND({okr},{p}>0,OR({ki}=1,{ki}=2)),{du}*100000+{SK_OFF["bl"]}+ROW()-{R0 - 1},0)'}
        f['tip'] = codechain(datechk(c('date'), du, '没填日期', '（开账以前的，不算）') + [
            (f'{ki}=0', '没选类型'), (f'{ki}<0', '类型只选 ' + '、'.join(BL_KINDS)),
            (f'NOT(ISNUMBER({c("amt")}))', '金额要填数字'), (f'{F}=0', '缺金额'),
            (f'AND({F}<0,{ki}<>5)', '金额填正数（盘盈、盘亏已经分开了）'),
            (f'AND({ki}=1,{tr(c("sup"))}="")', '补录入库要填供应商（记应付）'),
            (f'AND({tr(c("sup"))}<>"",{p}<0)', '供应商不在【往来单位】'),
            (f'AND({tr(c("sup"))}<>"",NOT({pv(p)}))', '【往来单位】这个供应商那一行有问题'),
            (f'AND(OR({ki}=3,{ki}=4,{ki}=5),{tr(c("reason"))}="")', '注意：盘点调整最好写原因')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, BL_HIDDEN, {'du': DATE, 'inv': MONEY_Z, 'cost': MONEY_Z, 'ap': MONEY_Z, 'sk': '0'})
    finish(ws, C, BL_HIDDEN, C['tip'], r1, last)
    print_to_last(ws, [C['date'], C['kind'], C['amt']], C['err'], last, r1)
    dv(ws, ','.join(BL_KINDS), f'{C["kind"]}{R0}:{C["kind"]}{r1}')
    dv(ws, '=L_单位', f'{C["sup"]}{R0}:{C["sup"]}{r1}', warn=True)


# ===================================================================== 管理费计提
def build_gf(ws):
    C = GFc
    r1 = PHYS[GF]
    last = list_sheet(ws, GF_SPEC, C, GF_INPUT, GF_HIDDEN, r1, f'{CO} · 管理费计提（保险公司每个月要付的管理费）',
                      '保险公司的管理费每个月计提一次：这里有填那家那个月的，就按这里的金额；没填的按【往来单位】的管理费比例×那个月的收款（或产值，'
                      '【基础资料】① 选）自动算。资金流水「收-保险管理费」（保险公司另外转来、要退回的）也算进那个月要付的。下个月实际付的记资金流水'
                      '「支-退保险管理费」（往来单位填保险公司）：跟上个月要付的差额，下个月转收入（付多了是负数）。一家一个月一行。',
                      {'month': 13, 'party': 16, 'amt': 13, 'note': 30, 'tip': 40}, 'A4', TAB_GREEN, note_h=56, hdr_h=36,
                      fmts={'month': MONTH_CN, 'amt': MONEY})
    ins_cols = [C[k] for k in GF_INPUT]
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        du, p, kx = c('du'), c('p'), c('kx')
        mraw = f'IF({du}>0,{mon(du)},0)'
        f = {'flag': flag_f(r, ins_cols),
             'du': '=' + dday(c('month')),
             'p': '=' + idx_or_bad(c('party'), '单位'),
             'kx': f'=IF(AND({mraw}>=1,{mraw}<={N_MON},{pv(p)},ISNUMBER({c("amt")})),{p}*1000+{mraw},0)',
             'ok': f'=IF(AND({kx}>0,COUNTIF(${C["kx"]}${R0}:{C["kx"]}{r},{kx})=1),1,0)',
             'mi': f'=IF({c("ok")}=1,{mraw},0)'}
        f['tip'] = codechain([
            (f'AND({tr(c("month"))}<>"",{du}=0)', '月份要填日期（那个月任何一天）'),
            (f'{du}=0', '没填月份'),
            (f'{mraw}<1', '（开账以前的月份，不算：开账那天还没付的填【往来单位】期初未付管理费）'),
            (f'{mraw}>{N_MON}', MON_MSG),
            (f'{tr(c("party"))}=""', '没填保险公司'), (f'{p}<0', '保险公司不在【往来单位】'),
            (f'NOT({pv(p)})', '【往来单位】这个单位那一行有问题'),
            (f'NOT(ISNUMBER({c("amt")}))', '计提金额要填数字'),
            (f'COUNTIF(${C["kx"]}${R0}:{C["kx"]}{r},{kx})>1', '这家这个月上面已经有一行（只算上面那行）'),
            (f'N(INDEX(单位类型码,MAX(1,{p})))<>3', '注意：往来单位不是保险公司'),
            (f'N({c("amt")})<0', '注意：计提金额是负数')], empty_if=f'{c("flag")}=0')
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, GF_HIDDEN, {'du': DATE})
    finish(ws, C, GF_HIDDEN, C['tip'], r1, last)
    print_to_last(ws, [C['month'], C['party']], C['err'], last, r1)
    dv(ws, '=L_单位', f'{C["party"]}{R0}:{C["party"]}{r1}', warn=True)
