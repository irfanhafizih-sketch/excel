"""市政工程的行业部分：产值计量、分包机械的公式，怎么进总账，几张项目报表。
项目的数只在隐藏的 _项目 算一次（每个项目累计到看的那个月月底），一览、应收、首页都从那里取。名称「目_…」＝_项目 的一栏。"""
import kit_e, kit_v
from openpyxl.worksheet.hyperlink import Hyperlink
from kit_e import *
from kit_v import *

CAPS = {CZ: '每批一次计量一行，约两个月', JX: '每结算一次一行，约两个月', JH: '约两个月；经过仓库的另外最多 1500 笔'}
OLD, NEW = '直接用掉', '直接用到项目'
WIDE = ('首页', '项目一览', '项目成本', '应收工程款', '分包结算', '保证金', '项目垫资', '项目损益', '利润表', '科目余额表', '应收应付', '对账单', '资金汇总', '账户明细', '发票跟进')


def _guide_all(g, biz, f=kit_e.guide_all):
    """底子的使用说明只认得「直接用掉」，写完再换成我们的说法"""
    js, kit_e.JTS = kit_e.JTS, [OLD if t == NEW else t for t in kit_e.JTS]; f(g, biz); kit_e.JTS = js
    for row in g.ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and '建设单位、劳务、分包、机械租赁等' in c.value:
                c.value = c.value.replace('建设单位、劳务、分包、机械租赁等', '往来单位')
            if isinstance(c.value, str) and OLD in c.value:
                c.value = c.value.replace('买来直接用掉，不进库存，选项目', '买来直接到工地，不进库存，马上算进这个项目的材料费；退回去的填负数量').replace(OLD, NEW)


kit_e.guide_all = _guide_all


def _guide_rep(bk, seen=(), how=(), f=kit_v.guide):
    """报表全做好以后：发票的说法改成工程的（业主批的产值），金额栏放宽"""
    a = f(bk, seen, how)
    for ws in (bk.wb['报表说明'], bk.wb['发票跟进']):
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.data_type != 'f':
                    c.value = c.value.replace('应开＝卖给客户的含税金额', '应开＝业主批的产值（含税）').replace('应开＝卖给他的（含税）', '应开＝业主批的产值（含税）')
    for n in WIDE:                                                                   # 合同动不动上亿，金额栏放宽
        for q in bk.wb[n].column_dimensions.values():
            if not q.hidden and 13.5 <= q.width < 16.5:
                q.width = 16.5
    return a


kit_v.guide = _guide_rep


# ====================================================================== 录入本
def checks():
    has = lambda q, k: f'{q(k)}<>""'; no = lambda q, k, w: f'AND({q(k)}<>"",IFERROR(MATCH({q(k)},{jc(w)},0),0)=0)'
    return {'初应': lambda q: f'IF({q("对象")}="","",ROUND(N({q("初产")})-N({q("初收")})-N({q("初质")}),2))',
            '象核': ('对象', [(lambda q: f'{q("业主")}=""', '"※没填建设单位，应收算不到谁"'), (lambda q: no(q, '业主', '单位'), '"※建设单位没登记，请加到右边单位那一块"'), (lambda q: f'IF({q("进率")}="",{pm("默进")},N({q("进率")}))+IF({q("质率")}="",{pm("默质")},N({q("质率")}))>1.0001', '"※进度款＋质保金比例超过 100%"'),
                           (lambda q: f'N({q("合同")})=0', '"△没填合同额，算不出完成率"'), (lambda q: f'{q("状态")}=""', '"△没选状态"'), (lambda q: f'SUM({q("目1")}:{q("目5")})=0', '"△没填目标成本，算不出预计利润"'), (lambda q: f'AND(N({q("初产")})>0,SUM({q("初成1")}:{q("初成5")})=0)', '"△启用前有产值，成本没填，毛利会偏高"')]),
            '保键': lambda q: f'IF({q("保号")}="","","#"&TRIM({q("保号")}))',
            '保核': ('保键', [(lambda q: f'{q("保类")}=""', '"※没选哪一种"'), (lambda q: f'N({q("保额")})=0', '"※没填金额"'), (lambda q: BAD(q('保号')), '"※编号里不要用 * ? ~"'), (lambda q: f'{q("保到")}=""', '"△没填应退日期，到期不会提醒"')])}


def ratio(ox, k, p):
    """项目自己的比例，没填就用最上面的"""
    v = at(m1(ox), k); return f'IF({ox}=0,{pm(p)},IF({v}="",{pm(p)},N({v})))'


def rows(sh, c, F):
    n, on = c.n, c.on; F['ym'] = c.ym(); F['ox'] = '=' + mt(c['对象'], jc('对象')); ox = c['ox']; P = [(f'{c["对象"]}=""', '"※没选项目（先算公共的）"')] + c.obj()
    if sh == CZ:
        F['dx'] = f'=IF({ox}=0,0,{mt(at(m1(ox), "业主"), jc("单位"))})'; F['tp'] = '=' + chain([(f'{c["类型"]}="{t}"', str(i)) for i, t in enumerate(CZT, 1)], '0'); je = n('金额'); tot = f'(N({at(m1(ox), "合同")})+N({at(m1(ox), "补充")}))'
        F['业主'] = on(f'IF({ox}=0,"",{at(m1(ox), "业主")}&"")'); F['进款'] = on(f'ROUND(IF({c["进改"]}<>"",{n("进改")},{je}*{ratio(ox, "进率", "默进")}),2)'); F['质保'] = on(f'ROUND(IF({c["质改"]}<>"",{n("质改")},{je}*{ratio(ox, "质率", "默质")}),2)'); F['应收'] = on(f'ROUND({je}-{n("质保")},2)')
        F['累计'] = on(f'IF(OR({ox}=0,{c["ym"]}=0),"",ROUND(N({at(m1(ox), "初产")})+SUMIFS({c.up("金额")},{c.up("ox")},{ox},{c.up("ym")},">0"),2))'); F['完成'] = on(f'IF(OR({ox}=0,{c["ym"]}=0),"",IF({tot}=0,"",{n("累计")}/{tot}))')
        return c.day() + P + [(f'{c["dx"]}=0', '"※这个项目没填建设单位，或建设单位没登记（应收算不到谁）"'), (f'{c["类型"]}=""', '"※没选类型（先算进度计量）"'), (f'{je}=0', '"※没填计量金额"'), (f'AND({c["期数"]}<>"",COUNTIFS({c.up("ox")},{ox},{c.up("tp")},{c["tp"]},{c.up("期数")},{c["期数"]})>1)', '"△这个项目这一期录过了，对一下"'),
            (f'ABS({n("进款")}+{n("质保")})>ABS({je})+0.005', '"△进度款＋质保金超过计量金额"'), (f'IF({n("累计")}=0,FALSE,IF({tot}=0,FALSE,{n("累计")}>{tot}+0.005))', '"△累计产值超过合同额：有补充协议、签证的，到【基础资料】项目那里加上"')]
    lx = c['lx']; own = f'{lx}=4'; F['dx'] = '=' + mt(c['单位'], jc('单位')); F['lx'] = '=' + chain([(f'{c["类型"]}="{t}"', str(i)) for i, t in enumerate(LXT, 1)], '0')
    F['金额'] = on(f'IF({c["实额"]}<>"",ROUND({n("实额")},2),ROUND({n("数量")}*{n("单价")},2))'); F['成本'] = on(f'IF({own},{n("金额")},ROUND({n("金额")}-{n("扣款")},2))'); F['应付'] = on(f'IF({own},0,ROUND({n("成本")}-{n("质扣")},2))')
    return c.day() + P + [(f'{c["类型"]}=""', '"※没选类型（先算专业分包）"'), (f'AND(NOT({own}),{c["单位"]}="")', '"※没选分包队伍、租赁方"')] + c.party() + [(f'{n("金额")}=0', '"※没填数量、单价，或结算金额"'), (f'AND({own},OR({n("扣款")}<>0,{n("质扣")}<>0,{c["单位"]}<>""))', '"△自有机械只算台班费，单位、扣款、质保金不会算"'),
        (f'OR({n("扣款")}<0,{n("质扣")}<0)', '"△扣款、质保金要填正数"'), (f'AND({n("金额")}>0,{n("质扣")}>{n("成本")})', '"△质保金比结算金额还大"'), (f'AND({c["实额"]}<>"",{n("数量")}*{n("单价")}<>0,ABS({n("实额")}-{n("数量")}*{n("单价")})>1)', '"△结算金额跟数量×单价不一样，照结算金额算"')]


def patch(sh, c, F, Z):
    """标准录入表加几条核对、保证金的辅助栏"""
    n, gm = c.n, c.has('gm') and c['gm']
    if sh == ZJ:
        F['bh'] = f'=IF(OR({gm}<>{BZJ},{c["ym"]}=0,{c["保号"]}=""),"","#"&TRIM({c["保号"]}))'; F['bx'] = f'=IF({c["bh"]}="",0,IFERROR(90000+MATCH({c["bh"]},{jc("保键")},0),IFERROR(MATCH({c["bh"]},{span(ZJ, "bh")},0),0)))'; bz = f'{gm}={BZJ}'
        return Z + [(f'AND(OR({gm}={AR},{gm}={ZB_R}),{c["ox"]}=0)', '"※收工程款、质保金要选项目，不然算不到是哪个项目收的"'), (f'AND({bz},{c["保号"]}="")', '"※保证金要编一个号，退回来的时候填同一个号"'), (f'AND({bz},{BAD(c["保号"])})', '"※编号里不要用 * ? ~"'), (f'AND({bz},{n("收入")}>0,{c["bx"]}=ROWS({c.up("bh")}))', '"※前面没有交过这个编号的保证金"'),
                    (f'AND({bz},{n("支出")}>0,{c["到期"]}="",{c["bx"]}=ROWS({c.up("bh")}))', '"△没填应退日期，到期不会提醒"'), (f'AND(NOT({bz}),{c["保号"]}<>"")', '"△填了保证金编号，类别却不是保证金"'), (f'AND(OR({gm}={AP},{gm}={ZB_P}),{c["ox"]}=0)', '"△没选项目：算不到哪个项目垫的钱（一次付几个项目的，拆成几行）"')]
    if sh == FY:
        return Z + [(f'AND({c["ox"]}=0,OR({",".join(f"{gm}={k}" for k in COST if k != K_JX)}))', '"△工程上的费用没选项目，先算公共的"')]
    if sh == JH:
        Z = [((f'AND({c["tp"]}<>10,{a})', b) if '数量要填正数' in b else (a, b)) for a, b in Z]; return Z[:-1] + [(f'IF(AND(OR({c["tp"]}=10,{c["tp"]}=4),{c["ox"]}=0),IF({c["hx"]}=0,TRUE,{at(m1(c["hx"]), "货归")}<>"机械费"),FALSE)', '"△没选项目，先算公共的"')] + Z[-1:]
    if sh == GZ:                                                    # 一个人一个月可以拆到几个项目
        w = f'COUNTIFS({c.up("月份")},{c["月份"]},{c.up("wx")},{c["wx"]}'; return [(f'{w},{c.up("ox")},{c["ox"]})>1', '"※同一个月、同一个项目，这个人录了两行"') if '录了两行' in b else (a, b) for a, b in Z] + [(f'{w})>1', '"△这个月这个人有几行：底薪、社保要拆开填，不要重复算"')]


def entry_extra(wb):
    """期初：项目的应收、质保金，启用前交的保证金，自动加进【期初数据】；基础资料左边放跳转"""
    q, b = wb[QC], wb[JC]; r = lambda k: QR[k]; nm = jc('对象').split('!')[1]; S = lambda k, sg='': f'SUMIFS({jc(k)},{jc("对象")},"<>"' + (f',{jc(k)},"{sg}0"' if sg else '') + ')'
    for k, f, t in (('应收账款', f'+{S("初应", ">")}', '自动：项目「启用前还欠」＋右边跟项目无关的应收'), ('预收账款', f'-{S("初应", "<")}', '自动：项目收多了的＋右边应收填负数的'), ('应收质保金', f'+{S("初质")}', '自动：项目「启用前扣的质保金」＋右边跟项目无关的')):
        c = q[f'B{r(k)}']; c.value = c.value.replace(',2)', f'{f},2)') if c.value.endswith(',2)') else c.value; assert f in c.value; q[f'C{r(k)}'].value = t
    c = q[f'B{r("存出保证金")}']; c.value = f'=ROUND(SUMIFS({jc("保额")},{jc("保键")},"<>"),2)'; c.fill = AUTO; c.font = ft(10, False, '7F7F7F')
    q['A2'].value = q['A2'].value.replace('没有旧账的', '工程款、质保金跟着项目走，在【基础资料】项目那一块「启用前」几栏填，右边只填跟项目无关的应收、分包材料的应付。没有旧账的')
    for k, x in QR.items():
        if isinstance(x, int) and k not in ('资产总计', '负债合计'):
            q[f'B{x}'].number_format = '#,##0.00;[Red]-#,##0.00;'        # 0 不显示
    for c in b[3]:
        if isinstance(c.value, str) and '劳务、分包、机械租赁等' in c.value:
            c.value = c.value.replace('建设单位、劳务、分包、机械租赁等', '往来单位：建设单位、材料商、分包队伍、租赁等')
    for c in b[4]:
        if str(c.value).startswith('项目\n'):
            b.column_dimensions[c.column_letter].width = 22                          # 员工那一块的项目
    for n in (GD, FL, FY, JH, GZ):                                                    # 项目、单位的名称长，标准宽度会切掉
        for c in wb[n][4]:
            if isinstance(c.value, str) and not wb[n].column_dimensions[c.column_letter].hidden:
                t = c.value.split('\n')[0]; w = 22 if t.startswith('项目') else 25 if '供应商' in t else 0; q = wb[n].column_dimensions[c.column_letter]; q.width = max(q.width, w)
    for n in (JC, CZ, JX, FY, ZJ, JH, GD, FL, XP, JP):                                # 上千万的金额要放得下；发票贴进来的日期带时间
        for c in wb[n][5]:
            t, q = str(wb[n].cell(4, c.column).value or ''), wb[n].column_dimensions[c.column_letter]
            if not q.hidden and '#,##0.00' in (c.number_format or '') and not any(x in t for x in ('单价', '底薪', '社保', '成本\n(', '参考')):
                q.width = max(q.width, 15.5)
            if not q.hidden and ('交给谁' in t or t.startswith(('粘贴', '从这一格'))):
                q.width = max(q.width, 26 if '交给谁' in t else 20)
    r0 = max(x[0] for x in P_.values()) + 2 + 2 * len(P_NOTES) + 1; put(b, f'A{r0}', '跳到哪一块（点一下）', bold=True, size=9, color='1F4E79', box=False)
    for i, s in enumerate(SECTIONS):
        a = f'{"ABC"[i % 3]}{r0 + 1 + i // 3}'; c = b[a]; c.value = s['t'].split('（')[0] if s['id'] != '单位' else s['t'][:2] + '往来单位'; c.font = ft(9, False, '1F4E79', 'single'); c.alignment = al('left'); c.hyperlink = Hyperlink(ref=a, location=f"'{JC}'!{CL(s['a'])}3", display=c.value)


def guide(g):
    s, w = g.sec, g.row
    s('每个月做什么')
    w('1 接了新项目', '【基础资料】项目那一块加一行', '填建设单位、合同额、进度款和质保金比例、五类目标成本。中途接进来的（启用前已经开工），把右边「启用前」的累计产值、已收、质保金、成本也填上。')
    w('2 平时', '材料、分包、费用、收付款', f'材料进场录【{JH}】，分包、劳务、租机械结算录【{JX}】，现场开支录【{FY}】，收钱付钱录【{ZJ}】。每一行都选项目，项目的成本、垫资才准。')
    w('3 业主批了计量', f'【{CZ}】录一行', '填计量金额，质保金、本期应付进度款自动算。收到钱在【资金流水】选「收工程款」、选建设单位和项目。')
    w('4 月底', '工资表、发票', '录工资；电子税务局导出发票贴进来。')
    w('5 看报表', '打开报表本，点「更新」', '首页看检查；【项目一览】看每个项目赚不赚、垫了多少；【项目成本】看哪一类超了目标；【应收工程款】拿去催款；【分包结算】跟队伍对账。')
    s('工程的几种录法')
    w(CZ, '进度计量、变更签证、结算调整', '计量金额（含税）全额算收入，其中质保金单独挂「应收质保金」。最后结算跟累计产值差多少，录一行「结算调整」，审减填负数，再把项目状态改成「已结算」。补充协议、签证增加的合同额，在【基础资料】项目那里加上。')
    w(JX, '劳务、专业分包、机械租赁', '结算金额－扣款＝项目成本；再减质保金＝现在欠他的。退质保金时在【资金流水】选「退分包质保金」。')
    w('', '自有机械台班', '自己的挖机、压路机给项目用，按内部台班价录一行，项目多一笔机械费，公共的机械费减掉同样的数，公司利润不变。机械的折旧、油料、修理、机手工资录的时候不选项目，全部留在公共的机械费里，跟台班费一比就知道机械用得够不够。')
    w('农民工工资专户', '就是一个资金账户', '往专户拨钱录「内部转账」；专户代发队伍工人的工资，录【资金流水】「代发分包工人工资」，单位选那个队伍，自动减掉欠他的。自己请的工人录【工资表】。')
    w('保证金', '投标、履约、农民工工资', '在【资金流水】交的时候编一个号（例 TB-001），填应退日期；退回来填同一个号。报表【保证金】列每一笔退了没有。没中标、被扣掉的，录【其他分录】：借 营业外支出、贷 存出保证金。')
    w('甲供材抵工程款', f'两步', f'【{JH}】选「直接用到项目」，供应商选建设单位；再到【其他分录】录一行：借 应付账款、贷 应收账款，单位选建设单位，选项目。')
    w('异地预缴的税', '录【资金流水】', '类别选「预缴增值税、附加」，选项目，算税金及附加。')


# ====================================================================== 报表本：取数、入账
def bases(bk):
    t, n = 't', 'n'; rt = lambda p: lambda s, a, r: f'IF(TRIM({s}&"")="",{bk.src(JC, "$B$" + str(P_[p][0]))},N({s}))'
    return [('项业主', '业主', t), ('项单位', '业主', lambda s, a, r: f'IF(TRIM({s}&"")="",0,IFERROR(MATCH(TRIM({s}&""),单位表,0),0))'), ('项合同', '合同', n), ('项补充', '补充', n), ('项签订', '签订', n), ('项开工', '开工', n), ('项竣工', '竣工', n), ('项经理', '经理', t), ('项进率', '进率', rt('默进')), ('项质到', '质到', n), ('项管率', '管率', n), ('项状态', '状态', t)] + [
        (f'项目标{i}', f'目{i}', n) for i in range(1, 6)] + [('项初产', '初产', n), ('项初收', '初收', n), ('项初质', '初质', n), ('项初付', '初付', n)] + [(f'项初成{i}', f'初成{i}', n) for i in range(1, 6)] + [('保_类', '保类', t), ('保_号', '保号', t), ('保_目', '保目', t), ('保_位', '保位', t), ('保_日', '保日', n), ('保_额', '保额', n), ('保_到', '保到', n)]


def more(bk):
    """资金流水多取：保证金第一次出现在第几行、应退日期"""
    return {ZJ: [('bx', '保证金序', 'z', 'bx'), ('bt', '保证金编号', 't', '保号'), ('dq', '应退日期', 'z', '到期'), ('bj', '第一笔', 'f', lambda v, r: f'IF({v["bx"]}=0,0,IF({v["bx"]}=ROW()-3,{RW},0))')]}


def core(bk, caps):
    bk.ox |= {'产', '机', '项'}; n, z, f, t = 'n', 'z', 'f', 't'; no0 = lambda k, c: lambda v, r: f'IF({v[k]}=0,0,{c})'; I = lambda p, k: lambda j: f'INDEX({p}_{k},{j})'; U = bk.unit; O = bk.objn; ty = lambda p, k, L: lambda j: f'CHOOSE(INDEX({p}_{k},{j})+1,{",".join(chr(34) + x + chr(34) for x in L)})'; T1, T2 = CZT[:1] + CZT, ['专业分包'] + list(LXT)        # 没选类型的算第一个
    # 启用前的项目：应收工程款、质保金，当作期初
    ws = bk.hidden('取_项目', '启用前接进来的项目：应收、质保金的期初（每个项目一行）'); q = {k: CL(i) for i, k in enumerate('ym rq ox qc zb yk zc ak a3'.split(), 1)}
    for (k, c), h in zip(q.items(), ('年月', '日期', '项目序', '应收', '质保金', '应收码', '质保码', '应收键', '质保键')):
        head(ws, f'{c}4', h); bk.name(f'项_{k}', f'取_项目!${c}$5:${c}${4 + N_OB}')
    for i in range(1, N_OB + 1):
        r = 4 + i; x = {k: f'${c}{r}' for k, c in q.items()}; g = lambda k: f'INDEX({k},{x["ox"]})'
        for k, v in dict(ym=f'=IF({g("对象表")}="",0,IF(AND({x["qc"]}=0,{x["zb"]}=0),0,{OPEN}))', rq=0, ox=i, qc=f'=IF({g("对象表")}="",0,ROUND({g("项初产")}-{g("项初收")}-{g("项初质")},2))', zb=f'=IF({g("对象表")}="",0,{g("项初质")})', yk=f'=IF({x["qc"]}=0,0,{AR})', zc=f'=IF({x["zb"]}=0,0,{ZB_R})',
                         ak=f'=IF({x["ym"]}=0,0,{PKEY(1, g("项单位"))})', a3=f'=IF({x["ym"]}=0,0,{PKEY(3, g("项单位"))})').items():
            ws[f'{q[k]}{r}'].value = v
    bk.opens.add('项'); bk.gl += [('项', 'yk', 'qc', 1, {AR}), ('项', 'zc', 'zb', 1, {ZB_R})]; bk.pty[1].append(('项', 'ak', 'qc', 1, '增')); bk.pty[3].append(('项', 'a3', 'zb', 1, '增'))
    # 产值计量：一行两张凭证（确认产值、扣质保金）
    mirror(bk, '取_产值', '产', CZ, caps[CZ], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '项目序', z, 'ox'), ('dx', '建设单位序', z, 'dx'), ('qs', '期数', t, '期数'), ('tp', '类型', z, 'tp'), ('je', '计量金额', z, '金额'), ('jd', '应付进度款', z, '进款'), ('zb', '质保金', z, '质保'),
        ('qk', '应收工程款', f, lambda v, r: f'ROUND({v["je"]}-{v["zb"]},2)'), ('sr', '收入码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["tp"]}=2,{R_BG},{R_JD}))'), ('yk', '应收码', f, no0('ym', AR)), ('yz', '转出码', f, no0('zb', AR)), ('zc', '质保码', f, no0('zb', ZB_R)), col_ak(1, on=''), col_ak(3, 'a3', on='{zb}=0'), col_dz('ak'), col_dz('a3', k='z3'), col_pz(), col_pz('zb', k='p2')])
    bk.gl += [('产', 'sr', 'je', -1, {R_JD, R_BG}), ('产', 'yk', 'je', 1, {AR}), ('产', 'yz', 'zb', -1, {AR}), ('产', 'zc', 'zb', 1, {ZB_R})]; bk.pty[1].append(('产', 'ak', 'qk', 1, '增')); bk.pty[3].append(('产', 'a3', 'zb', 1, '增')); bk.inv[1].append(('产', 'je', 'dx'))
    qs = lambda j: f'{O("产")(j)}&" "&INDEX(产_qs,{j})&" "&{ty("产", "tp", T1)(j)}'
    bk.vsrc += [dict(p='产', sheet=CZ, am='je', zy=lambda j: '"确认产值 "&' + qs(j), d=(lambda j: str(AR), U('产')), c=(I('产', 'sr'), O('产'))), dict(p='产', sheet=CZ, am='zb', pz='产_p2', zy=lambda j: '"扣质保金 "&' + qs(j), d=(lambda j: str(ZB_R), U('产')), c=(lambda j: str(AR), U('产')))]
    bk.dz += [dict(p='产', up='qk', zy=lambda j: f'INDEX(产_qs,{j})&" "&{ty("产", "tp", T1)(j)}&"（扣质保金后）"'), dict(p='产', k='产_z3', up='zb', zy=lambda j: f'INDEX(产_qs,{j})&" 扣质保金"')]
    # 分包机械：每月汇总一张；自有机械台班＝借 项目的机械费、贷 公共的机械费（「内」跟「机」是同样几栏，但不认项目）
    code = ','.join(str(k) for k in [K_FB] + list(LXT.values()))
    mirror(bk, '取_分包', '机', JX, caps[JX], [('ym', '年月', n, 'ym'), ('rq', '日期', z, '日期'), ('ox', '项目序', z, 'ox'), ('dx', '单位序', z, 'dx'), ('lx', '类型', z, 'lx'), ('bw', '部位', t, '部位'), ('sl', '数量', z, '数量'), ('dj', '单价', z, '单价'), ('je', '结算金额', z, '金额'), ('cb', '算成本', z, '成本'), ('yf', '应付', z, '应付'), ('z0', '质保(录)', z, '质扣'), ('k0', '扣款(录)', z, '扣款'),
        ('zb', '质保金', f, lambda v, r: f'IF({v["lx"]}=4,0,{v["z0"]})'), ('kk', '扣款', f, lambda v, r: f'IF({v["lx"]}=4,0,{v["k0"]})'), ('cm', '成本码', f, lambda v, r: f'IF({v["ym"]}=0,0,CHOOSE({v["lx"]}+1,{code}))'), ('yk', '应付码', f, lambda v, r: f'IF(OR({v["ym"]}=0,{v["lx"]}=4),0,{AP})'), ('zc', '质保码', f, no0('zb', ZB_P)), ('nc', '内部码', f, lambda v, r: f'IF({v["ym"]}=0,0,IF({v["lx"]}=4,{K_JX},0))'), col_ak(2, on='{lx}=4'), col_ak(4, 'a4', on='{zb}=0'), col_dz('ak'), col_dz('a4', k='z4')])
    for k in ('ym', 'nc', 'cb'):
        bk.name(f'内_{k}', bk.wb.defined_names[f'机_{k}'].attr_text)
    bk.gl += [('机', 'cm', 'cb', 1, set(LXT.values())), ('机', 'yk', 'yf', -1, {AP}), ('机', 'zc', 'zb', -1, {ZB_P}), ('内', 'nc', 'cb', -1, {K_JX})]; bk.pty[2].append(('机', 'ak', 'yf', 1, '增')); bk.pty[4].append(('机', 'a4', 'zb', 1, '增')); bk.inv[2].append(('机', 'cb', 'dx', 'yk'))
    S = lambda k, o, x: f'SUMIFS(机_cb,机_ym,看年月,机_cm,{k},机_ox,{o},{x})'; who = lambda o: f'INDEX(对象表,{o})' if o else '"没选项目"'; P = list(range(1, N_OB + 1)) + [0]
    bk.sums += [('本月分包、劳务、机械结算', [('式', k, who(o), S(k, o, f'机_yk,{AP}'), 1) for o in P for k in (K_RG, K_JX, K_FB)] + [('单位', '机', 'ak', 'yf', -1, 2), ('单位', '机', 'a4', 'zb', -1, 4)]),
                ('本月自有机械台班分到项目', [('式', K_JX, who(o), S(K_JX, o, f'机_nc,{K_JX}'), 1) for o in P] + [('式', K_JX, '"公共的机械费"', f'SUMIFS(内_cb,内_ym,看年月,内_nc,{K_JX})', -1)])]
    bw = lambda j: f'{ty("机", "lx", T2)(j)}&" "&INDEX(机_bw,{j})'
    bk.dz += [dict(p='机', up='yf', zy=bw, sl=I('机', 'sl'), dj=I('机', 'dj')), dict(p='机', k='机_z4', up='zb', zy=lambda j: '"扣质保金 "&' + bw(j))]
    bk.dz_mid = [('项目', 'xm', None, 'left', 20), ('数量', 'sl', QTY, 'right', 11), ('单价', 'dj', '#,##0.00##;[Red]-#,##0.00##;""', 'right', 12)]
    for d in bk.dz:
        d['xm'] = O(d['p'])


# ====================================================================== 报表本：项目的底稿
DATE = 'yyyy/mm/dd;;'
CUM = lambda D_: f'+{D_("d0")}+{D_("j2")}-{D_("yt")}'                 # 折旧：启用到现在
CASHP = lambda col, o, cd: (f'SUMIFS(资_sr,资_ox,{o},资_sx,"<=1",{cd("资")})' if col == '收' else f'SUMIFS(资_zc,资_ox,{o},资_sx,"<=1",{cd("资")})+SUMIFS(费_je,费_ox,{o},费_zx,">0",{cd("费")})')      # 项目的收款、付款（借款、转账不算）


def proj(bk):
    ws = bk.hidden('_项目', '每个项目累计到看的那个月月底（启用前的也加进来）；几张项目报表都从这里取'); Z = {'mc': 'B'}; e = T0 + N_OB - 1; E = END
    def col(k, t, f, no='0'):
        L = Z[k] = Z.get(k) or CL(len(Z) + 2); head(ws, f'{L}4', t); bk.name('目_' + k, f'_项目!${L}${T0}:${L}${e}')
        for r in range(T0, e + 1):
            x = {q: f'${c}{r}' for q, c in Z.items()}; g = lambda q: f'INDEX({q},$A{r})'; v = f(x, g, f'$A{r}'); ws[f'{L}{r}'].value = f'=INDEX(对象表,$A{r})&""' if k == 'mc' else f'=IF($B{r}="",{no},{v})'
    head(ws, 'A4', '第几个')
    for i in range(1, N_OB + 1):
        ws[f'A{T0 + i - 1}'].value = i
    R2 = lambda s: f'ROUND({s},2)'; gl = lambda k, o: obj_sum(bk, o, k, E, CUM)
    col('mc', '项目', lambda x, g, o: ''); col('zt', '状态', lambda x, g, o: g('项状态') + '&""', '""'); col('js', '结算了', lambda x, g, o: f'IF(OR({",".join(f"{x["zt"]}={Q_}{t}{Q_}" for t in JS)}),1,0)'); col('ht', '合同总额', lambda x, g, o: R2(f'{g("项合同")}+{g("项补充")}'))
    col('cz', '累计产值', lambda x, g, o: R2(f'{g("项初产")}+SUMIFS(产_je,产_ox,{o},{E("产")})')); col('bc', '本月产值', lambda x, g, o: R2(f'SUMIFS(产_je,产_ox,{o},产_ym,看年月)')); col('kz', '扣质保金', lambda x, g, o: R2(f'{g("项初质")}+SUMIFS(产_zb,产_ox,{o},{E("产")})')); col('jd', '进度款', lambda x, g, o: R2(f'ROUND({g("项初产")}*{g("项进率")},2)+SUMIFS(产_jd,产_ox,{o},{E("产")})'))
    col('sk', '已收工程款', lambda x, g, o: R2(f'{g("项初收")}+SUMIFS(资_je,资_gk,{AR},资_ox,{o},{E("资")})')); col('sz', '收回质保金', lambda x, g, o: R2(f'SUMIFS(资_je,资_gk,{ZB_R},资_ox,{o},{E("资")})')); col('ys', '应收工程款', lambda x, g, o: R2(gl(AR, o))); col('yz', '应收质保金', lambda x, g, o: R2(gl(ZB_R, o)))
    for i, (k, t) in enumerate(CB5, 1):
        col(f'c{i}', t, lambda x, g, o, k=k, i=i: R2(f'{g(f"项初成{i}")}+{gl(k, o)}'))
    col('co', '启用前成本', lambda x, g, o: R2('+'.join(g(f'项初成{i}') for i in range(1, 6)))); col('cb', '累计成本', lambda x, g, o: f'ROUND(SUM({x["c1"]}:{x["c5"]}),2)'); col('mb', '目标成本', lambda x, g, o: R2('+'.join(g(f'项目标{i}') for i in range(1, 6)))); col('s0', '启用前收款', lambda x, g, o: R2(g('项初收'))); col('f0', '启用前付款', lambda x, g, o: R2(g('项初付'))); col('zs', '累计收款', lambda x, g, o: R2(f'{x["s0"]}+{CASHP("收", o, E)}')); col('zf', '累计付款', lambda x, g, o: R2(f'{x["f0"]}+{CASHP("付", o, E)}'))
    col('wc', '完成率', lambda x, g, o: f'IF({x["ht"]}<=0,0,{x["cz"]}/{x["ht"]})'); col('yr', '预计收入', lambda x, g, o: f'IF({x["js"]}=1,{x["cz"]},MAX({x["ht"]},{x["cz"]}))'); col('yc', '预计总成本', lambda x, g, o: f'IF({x["js"]}=1,{x["cb"]},IF({x["mb"]}=0,0,ROUND({x["cb"]}+MAX(0,1-{x["wc"]})*{x["mb"]},2)))'); col('yl', '预计利润', lambda x, g, o: f'IF({x["yc"]}=0,0,ROUND({x["yr"]}-{x["yc"]},2))'); col('gf', '管理费', lambda x, g, o: R2(f'{x["yr"]}*{g("项管率")}'))
    col('dq', '到期该收', lambda x, g, o: f'IF({x["js"]}=1,MAX(0,{x["ys"]}),ROUND(MAX(0,{x["ys"]}-MAX(0,{x["cz"]}-{x["kz"]}-{x["jd"]})),2))')
    col('zx', '质保提醒', lambda x, g, o: f'IF({x["yz"]}<=0.004,0,IF({g("项质到")}=0,IF(OR({x["js"]}=1,{x["zt"]}="已完工"),3,0),IF({g("项质到")}<=月末,1,IF({g("项质到")}<=月末+参_提前,2,0))))')           # 1 到期 2 快到期 3 没填
    col('tx', '成本提醒', lambda x, g, o: f'IF(AND({x["mb"]}>0,{x["cb"]}>{x["mb"]}+0.005),1,IF({x["cz"]}+0.005<{x["cb"]},2,IF(AND({x["mb"]}>0,{x["wc"]}<1,{x["cb"]}>{x["mb"]}*{x["wc"]}*1.05+0.005),3,IF({x["mb"]}=0,4,0))))')                 # 1 超目标 2 亏 3 花得比进度快 4 没填目标
    return Z


TXT = 'IF({0}=1,"※ 成本超过目标了",IF({0}=2,"※ 花的比计量的多",IF({0}=3,"△ 花得比进度快",IF({0}=4,"△ 没填目标成本",""))))'
ZTX = 'IF({0}=1,"※ 质保金到期了，该收回来",IF({0}=2,"△ 质保金快到期",IF({0}=3,"△ 没填质保金到期日","")))'


def nth(ws, n, r0, m, col, cond):
    """右边藏两栏：m 个里符合条件的编号，第 k 行是第几个。回传（那一栏，几个）"""
    a, b = col, CL(CI(col) + 1); rg = f'${a}${r0}:${a}${r0 + m - 1}'
    for i in range(1, m + 1):
        ws[f'{a}{r0 + i - 1}'].value = f'={f"N({a}{r0 + i - 2})+" if i > 1 else ""}IF({cond(i)},1,0)'
    for k in range(1, n + 1):
        ws[f'{b}{r0 + k - 1}'].value = f'=IF({k}>MAX({rg}),0,MATCH({k},{rg},0))'
    hide(ws, a, b); return b, f'MAX({rg})'


def table(ws, r0, n, J, cols, key='A', bold=()):
    """清单：cols [(栏, 公式(j), 格式, 对齐)]；文字栏没有就空白、数字栏没有就 0"""
    st = Stamp(ws)
    for r in range(r0, r0 + n):
        j = f'${J}{r}'
        for c, f, fm, h in cols:
            st(r, CI(c), f'=IF({j}=0,{"0" if h == "right" else Q_ * 2},{f(j)})', (c, fm), fmt=fm, h=h, bold=c in bold)


# ====================================================================== 看得见的报表
def v_all(bk):
    n = N_OB; ws = sheet(bk.wb, '项目一览', '项目一览 · 每个项目做到哪里、赚不赚、垫了多少', '全部是开工到现在累计的（中途接进来的，启用前的也加进去）。年份、月份在【首页】选；只看某一种状态的，在左上角选。', [26, 9, 22, 15.5, 15.5, 9, 15.5, 9, 15, 13.5, 15.5, 15, 9, 15.5, 15, 15.5, 15.5, 15, 13.5, 15, 24], '30561E')
    lab(ws, 'A3', '只看哪一种 →'); choose(ws, 'B3', '全部', ['全部'] + ZT); join(ws, 'B3', 'C3'); G = [('A', 'C', '项目'), ('D', 'F', '做了多少'), ('G', 'J', '收了多少、还欠多少'), ('K', 'M', '花了多少、赚多少'), ('N', 'O', '垫资'), ('P', 'T', '照目标成本估计最后赚多少'), ('U', 'U', '')]
    for a, z, t in G:
        for i in range(CI(a), CI(z) + 1):
            head(ws, (4, i), None, GREEN)
        a == z or ws.merge_cells(f'{a}4:{z}4'); head(ws, f'{a}4', t, GREEN)
    H = [('项目', 'mc', None, 'left'), ('状态', 'zt', None, 'center'), ('建设单位', '项业主', None, 'left'), ('合同总额\n(含补充签证)', 'ht', MON, 'right'), ('累计产值', 'cz', MON, 'right'), ('完成率', 'wc', RATE, 'right'), ('已收工程款', 'sk', MON, 'right'), ('收款率', None, RATE, 'right'), ('应收工程款', 'ys', MON, 'right'), ('应收质保金', 'yz', MON, 'right'), ('累计成本', 'cb', MON, 'right'), ('毛利', None, MON, 'right'), ('毛利率', None, RATE, 'right'),
         ('累计付款', 'zf', MON, 'right'), ('垫资\n(付的－收的)', None, MON, 'right'), ('目标成本', 'mb', MON, 'right'), ('预计总成本', 'yc', MON, 'right'), ('预计利润', 'yl', MON, 'right'), ('公司管理费\n(按比例)', 'gf', MON, 'right'), ('扣管理费以后', None, MON, 'right'), ('提醒', 'tx', None, 'left')]
    for i, (t, *_) in enumerate(H, 1):
        head(ws, (5, i), t, GREEN)
    ws.row_dimensions[4].height, ws.row_dimensions[5].height = 20, 32; a, e = 8, 7 + n; J, cnt = nth(ws, n, a, n, 'W', lambda i: f'AND(INDEX(目_mc,{i})<>"",OR($B$3="全部",INDEX(目_zt,{i})=$B$3))'); g = lambda k: lambda j: f'INDEX({k if k[0] == "项" else "目_" + k},{j})'
    table(ws, a, n, J, [(CL(i), (lambda j: TXT.format(f'INDEX(目_tx,{j})')) if k == 'tx' else g(k), fm, h) for i, (t, k, fm, h) in enumerate(H, 1) if k], bold=('A',)); st = Stamp(ws)
    def calc(r, k, **kw):
        for c, f, fm in (('H', f'=IF(E{r}=0,0,G{r}/E{r})', RATE), ('L', f'=ROUND(E{r}-K{r},2)', MON), ('M', f'=IF(E{r}=0,0,L{r}/E{r})', RATE), ('O', f'=ROUND(N{r}-$Z{r},2)', MON), ('T', f'=ROUND(R{r}-S{r},2)', MON)):
            st(r, CI(c), f, (k, c), fmt=fm, h='right', bold=k != 'r' or c in 'LOT', **kw)
    for r in range(a, e + 1):
        calc(r, 'r'); ws[f'Z{r}'].value = f'=IF(${J}{r}=0,0,INDEX(目_zs,${J}{r}))'
    hide(ws, 'Z'); lab(ws, 'A6', '合计（列出来的）'); [put(ws, f'{c}6', None, bg=SUB) for c in 'BCU']; total(ws, 6, 'DEGIJKNPQRS', a, e); num(ws, 'F6', '=IF(D6=0,0,E6/D6)', RATE, True, SUB, CUR); ws['Z6'].value = f'=ROUND(SUM(Z{a}:Z{e}),2)'; calc(6, 't', bg=SUB, color=CUR)
    pub = lambda k: gd(bk, k, 'R'); C5 = '+'.join(pub(k) for k in COST); put(ws, 'A7', '没选项目的', bg=AUTO); nz = lambda s: f'=ROUND({s},2)'
    for c in 'BCDEFGHIJKLMNOPQRSTU':
        put(ws, f'{c}7', None, bg=AUTO)
    for c, f in (('G', f'SUMIFS(资_je,资_gk,{AR},资_ox,0,{END("资")})'), ('I', f'{pub(AR)}-SUM(目_ys)'), ('J', f'{pub(ZB_R)}-SUM(目_yz)'), ('K', f'{C5}-SUM(目_cb)+SUM(目_co)'), ('N', CASHP('付', 0, END)), ('O', f'N7-{CASHP("收", 0, END)}')):
        num(ws, f'{c}7', nz(f), MON, bg=AUTO, color='7F7F7F')
    say(ws, 'D3', f'=年度&"年"&看月&"月底止　单位：元　共 "&{cnt}&" 个项目"&IF(ABS(I6+I7-{pub(AR)})+ABS(J6+J7-{pub(ZB_R)})<0.01,"　✔ 应收、质保金跟资产负债表一致",IF($B$3="全部","　※ 应收跟资产负债表不一致",""))', color='30561E')
    dim(ws, f'D{a}:T{e}', f'$A{a}'); marks(ws, f'U{a}:U{e}'); ws.conditional_formatting.add(f'L{a}:L{e}', FormulaRule(formula=[f'L{a}<-0.004'], font=RED)); ws.freeze_panes = f'B{a}'; ws.print_title_rows = '4:5'; print_to(bk, ws, 'U', f'{a}+MIN({n},{cnt})'); bk.all = dict(a=a, e=e, pick='B3')


def v_due(bk):
    n = N_OB; ws = sheet(bk.wb, '应收工程款', '应收工程款 · 每个项目业主还欠多少、哪些到期了', '「到期该收」＝已经到付款节点还没收的：平时按进度款比例算；项目状态改成「已结算」以后，除了质保金全部算到期。质保金单独看右边。', [26, 22, 9, 15.5, 14, 15.5, 15.5, 14, 15.5, 15.5, 15.5, 13, 14, 13, 26], '30561E')
    say(ws, 'A3', '=年度&"年"&看月&"月底止　单位：元"'); H = [('项目', 'mc', None, 'left'), ('建设单位', '项业主', None, 'left'), ('状态', 'zt', None, 'center'), ('累计产值', 'cz', MON, 'right'), ('减：扣的\n质保金', 'kz', MON, 'right'), ('应收工程款\n累计', None, MON, 'right'), ('减：已收\n工程款', 'sk', MON, 'right'), ('减：抵扣、\n其他调整', None, MON, 'right'), ('还没收的\n工程款', 'ys', MON, 'right'), ('其中：\n到期该收', 'dq', MON, 'right'), ('其中：没到\n付款节点', None, MON, 'right'), ('最近一次\n收款', None, DATE, 'center'), ('应收质保金', 'yz', MON, 'right'), ('质保金\n到期日', '项质到', DATE, 'center'), ('提醒', None, None, 'left')]
    for i, (t, *_) in enumerate(H, 1):
        head(ws, (4, i), t, GREEN)
    ws.row_dimensions[4].height = 34; a, e = 7, 6 + n; J, cnt = nth(ws, n, a, n, 'Q', lambda i: f'AND(INDEX(目_mc,{i})<>"",OR(INDEX(目_cz,{i})<>0,INDEX(目_ys,{i})<>0,INDEX(目_yz,{i})<>0,INDEX(目_sk,{i})<>0))'); st = Stamp(ws)
    table(ws, a, n, J, [(CL(i), (lambda j, k=k: f'INDEX({k if k[0] == "项" else "目_" + k},{j})'), fm, h) for i, (t, k, fm, h) in enumerate(H, 1) if k] + [('O', lambda j: f'IF(INDEX(目_zx,{j})>0,{ZTX.format(f"INDEX(目_zx,{j})")},IF(INDEX(目_ys,{j})<-0.004,"多收的，算预收",""))', None, 'left')], bold=('A', 'I', 'M'))
    for r in range(a, e + 1):
        j = f'${J}{r}'; st(r, 6, f'=ROUND(D{r}-E{r},2)', 'm', fmt=MON, h='right'); st(r, 8, f'=ROUND(F{r}-G{r}-I{r},2)', 'm'); st(r, 11, f'=ROUND(I{r}-J{r},2)', 'm'); st(r, 12, f'=IF({j}=0,0,_xlfn.MAXIFS(资_rq,资_ox,{j},资_gk,{AR},资_sr,">0",{END("资")}))', 'd', fmt=DATE, h='center')
    lab(ws, 'A5', '合计'); [put(ws, f'{c}5', None, bg=SUB) for c in 'BCLNO']; total(ws, 5, 'DEFGHIJKM', a, e); put(ws, 'A6', '没选项目的', bg=AUTO); [put(ws, f'{CL(c)}6', None, bg=AUTO) for c in range(2, 16)]; num(ws, 'I6', f'=ROUND({gd(bk, AR, "R")}-I5,2)', bg=AUTO, color='7F7F7F'); num(ws, 'M6', f'=ROUND({gd(bk, ZB_R, "R")}-M5,2)', bg=AUTO, color='7F7F7F'); put(ws, 'O6', '=IF(OR(I6<>0,M6<>0),"△ 收款没选项目，或跟项目无关的应收","")', bg=AUTO); marks(ws, 'O6')
    say(ws, 'D3', f'=IF(ABS(I5+I6-_资负!$C${bk.bs["应收账款"]}+_资负!$C${bk.bs["预收账款"]})+ABS(M5+M6-_资负!$C${bk.bs["应收质保金"]})<0.01,"✔ 跟资产负债表的应收账款－预收账款、应收质保金一致","※ 跟资产负债表不一致")', color='30561E'); dim(ws, f'D{a}:K{e}', f'$A{a}'); dim(ws, f'M{a}:M{e}', f'$A{a}'); marks(ws, f'O{a}:O{e}'); ws.freeze_panes = f'B{a}'; ws.print_title_rows = '3:4'; print_to(bk, ws, 'O', f'{a}+MIN({n},{cnt})'); bk.due_ = dict(a=a)


def v_cost(bk):
    ws = sheet(bk.wb, '项目成本', '项目成本 · 一个项目花了多少、哪一类超了目标', '选一个项目。成本按五大类跟【基础资料】填的目标成本比；中途接进来的，启用前的成本也算进累计。', [24] + [14.5] * 14, '30561E'); lab(ws, 'A3', '选项目 →'); choose(ws, 'B3', '=INDEX(选对象,1)', '选对象'); join(ws, 'B3', 'D3'); W = 'O'
    s, = aux(ws, 'Q', [('第几个', PICK('$B$3', '对象表'))]); say(ws, 'E3', f'=IF({s}=0,"※ 请从下拉里选项目",年度&"年"&看月&"月底止　单位：元　"&{TXT.format(f"INDEX(目_tx,{m1(s)})")})', color='30561E'); on = lambda f, no='0': f'=IF({s}=0,{no},{f})'; g = lambda k: f'INDEX({k if k[0] == "项" else "目_" + k},{m1(s)})'
    INFO = [[('建设单位', '项业主', None), ('项目经理', '项经理', None), ('状态', 'zt', None), ('开工日期', '项开工', DATE), ('竣工日期', '项竣工', DATE)], [('合同总额', 'ht', MON), ('累计产值', 'cz', MON), ('完成率', 'wc', RATE), ('已收工程款', 'sk', MON), ('垫资', None, MON)], [('累计成本', 'cb', MON), ('毛利', None, MON), ('预计总成本', 'yc', MON), ('预计利润', 'yl', MON), ('公司管理费', 'gf', MON)]]
    for i, L in enumerate(INFO):
        for k, (t, q, fm) in enumerate(L):
            a, b, z = (CL(1 + 3 * k + d) for d in range(3)); r = 5 + i; f = g(q) if q else f'ROUND({g("zf")}-{g("zs")},2)' if t == '垫资' else f'ROUND({g("cz")}-{g("cb")},2)'; put(ws, f'{a}{r}', t, bold=True, bg=AUTO, h='center'); put(ws, f'{b}{r}', on(f, '""' if fm is None else '0'), fm, 'center' if fm in (None, DATE) else 'right', True); join(ws, f'{b}{r}', f'{z}{r}')
    bar(ws, 9, 'A', W, '="一、目标成本跟实际成本（累计到"&年度&"年"&看月&"月底）"', GREEN); H = ['成本', '目标成本', '照完成率\n现在该花', '去年底以前', '本年累计', '其中：本月', '累计实际', '占目标', '还能花\n(目标－实际)', '比进度\n多花了', '提醒']
    for i, t in enumerate(H, 1):
        head(ws, (10, i), t, GREEN)
    for c in 'LMNO':
        head(ws, f'{c}10', None, GREEN)
    ws.merge_cells('K10:O10'); ws.row_dimensions[10].height = 32; cd1, cd2 = (lambda p: f'{p}_ym,看年月'), (lambda p: IN_(p, '(年零+1)'))
    for i, (k, t) in enumerate(CB5 + [(None, '合计')], 1):
        r = 10 + i; b = k is None; bg = SUB if b else None; put(ws, f'A{r}', t, bold=True, bg=bg); sm = lambda c: f'=ROUND(SUM({c}11:{c}15),2)'; x = dict(bold=b, bg=bg)
        num(ws, f'B{r}', sm('B') if b else on(g(f'项目标{i}')), **x); num(ws, f'C{r}', sm('C') if b else on(f'ROUND(B{r}*MIN(1,{g("wc")}),2)'), **x); num(ws, f'E{r}', sm('E') if b else on(f'ROUND({obj_sum(bk, s, k, cd2, "j2")},2)'), **x); num(ws, f'F{r}', sm('F') if b else on(f'ROUND({obj_sum(bk, s, k, cd1, "j1")},2)'), **x); num(ws, f'G{r}', sm('G') if b else on(g(f'c{i}')), bold=True, bg=bg)
        num(ws, f'D{r}', f'=ROUND(G{r}-E{r},2)', **x); num(ws, f'H{r}', f'=IF(B{r}=0,0,G{r}/B{r})', RATE, **x); num(ws, f'I{r}', f'=IF(B{r}=0,0,ROUND(B{r}-G{r},2))', **x); num(ws, f'J{r}', f'=IF(B{r}=0,0,ROUND(G{r}-C{r},2))', **x)
        put(ws, f'K{r}', f'=IF(AND(B{r}=0,G{r}=0),"",IF(B{r}=0,"△ 没填目标成本",IF(G{r}>B{r}+0.005,"※ 超支 "&TEXT(G{r}-B{r},"#,##0")&" 元",IF(G{r}>C{r}*1.05+0.005,"△ 比进度多花了 "&TEXT(G{r}-C{r},"#,##0")&" 元","✔ 在目标以内"))))', bold=True, bg=bg, color='30561E'); join(ws, f'K{r}', f'O{r}')
    marks(ws, 'K11:K16'); ws.conditional_formatting.add('G11:I16', FormulaRule(formula=['AND($B11>0,$G11>$B11+0.005)'], font=RED, fill=WARN)); ws.conditional_formatting.add('J11:J16', FormulaRule(formula=['J11>0.005'], font=Font(color='FFC00000')))
    bar(ws, 18, 'A', W, '="二、"&年度&"年每个月"', GREEN); head(ws, 'A19', '项目', GREEN); head(ws, 'B19', '去年底以前', GREEN); head(ws, 'O19', '本年合计', GREEN)
    for m in range(1, 13):
        head(ws, (19, 2 + m), f'{m}月', GREEN)
    for i, (k, t) in enumerate([(0, '计量产值')] + CB5 + [(None, '成本合计')]):
        r = 20 + i; b = k in (0, None); bg = SUB if b else None; put(ws, f'A{r}', t, bold=b, bg=bg); tot = lambda c: f'=ROUND(SUM({c}21:{c}25),2)'
        num(ws, f'B{r}', tot('B') if k is None else on(f'ROUND({g("cz")}-O{r},2)' if k == 0 else f'D{10 + i}'), bold=b, bg=bg)
        for m in range(1, 13):
            c = CL(2 + m); f = f'SUMIFS(产_je,产_ox,{s},{AT("产", m)})' if k == 0 else k and obj_sum(bk, s, k, lambda p: AT(p, m), m); num(ws, f'{c}{r}', tot(c) if k is None else f'=IF(OR({s}=0,{m}>看月),0,ROUND({f},2))', bold=b, bg=bg)
        num(ws, f'O{r}', f'=ROUND(SUM(C{r}:N{r}),2)', bold=True, bg=SUB)
    put(ws, 'A27', '毛利', bold=True, bg=SUB); put(ws, 'A28', '毛利率', bold=True)
    for i in range(2, 16):
        c = CL(i); num(ws, f'{c}27', f'=ROUND({c}20-{c}26,2)', bold=True, bg=SUB); num(ws, f'{c}28', f'=IF({c}20=0,0,{c}27/{c}20)', RATE)
    chart(ws, 'A30', '每个月的计量产值和成本（元）', '项目成本!$C$19:$N$19', [('计量产值', '项目成本!$C$20:$N$20'), ('成本合计', '项目成本!$C$26:$N$26')], w=48, h=7.6)
    # 三、材料；四、费用明细
    n = 30; r0 = 49; bar(ws, 46, 'A', 'H', '="三、用了哪些材料（金额大的 30 种，累计到"&看月&"月底；归到措施、机械的也列在这里）"', GREEN); bar(ws, 46, 'J', W, '="四、费用登记的明细（金额大的 30 项）"', GREEN)
    for a, t in zip('ABCDEFGH', ('材料', '单位', '累计数量', '累计金额', '平均单价', '本月数量', '本月金额', '占材料')):
        head(ws, f'{a}47', t, GREEN)
    for a, t in zip('JKLMNO', ('费用项目', None, '本月', '本年累计', '累计', '占全部')):
        head(ws, f'{a}47', t, GREEN)
    ws.merge_cells('J47:K47'); use = lambda col, amt, i, cd: f'SUMIFS(进_sl,进_hx,{i},进_ox,{s},进_tp,10,{cd("进")})+SUMIFS(进_sl,进_hx,{i},进_ox,{s},进_tp,4,{cd("进")})' if col == 's' else f'SUMIFS(进_je,进_hx,{i},进_ox,{s},进_tp,10,{cd("进")})+SUMIFS(进_cx,进_hx,{i},进_ox,{s},进_tp,4,{cd("进")})'
    J1, V1, c1 = ranked(ws, n, r0, N_HP, 'S', [lambda i, r, V: 'ROUND(' + use('s', 0, i, END) + ',4)', lambda i, r, V: 'ROUND(' + use('m', 1, i, END) + ',2)', lambda i, r, V: 'ROUND(' + use('s', 0, i, cd1) + ',4)', lambda i, r, V: 'ROUND(' + use('m', 1, i, cd1) + ',2)'], lambda v: v[1], lambda i: f'OR({s}=0,INDEX(货品表,{i})="")')
    fe = lambda i, cd: f'ROUND(SUMIFS(费_je,费_lb,{i},费_ox,{s},{cd("费")}),2)'; J2, V2, c2 = ranked(ws, n, r0, N_LB, 'Z', [lambda i, r, V: fe(i, cd1), lambda i, r, V: fe(i, cd2), lambda i, r, V: fe(i, END)], lambda v: v[2], lambda i: f'OR({s}=0,INDEX(类别表,{i})="")')
    W1 = lambda k: lambda j: f'INDEX({V1[k]},{j})'; W2 = lambda k: lambda j: f'INDEX({V2[k]},{j})'
    table(ws, r0, n, J1, [('A', lambda j: f'INDEX(货品表,{j})', None, 'left'), ('B', lambda j: f'INDEX(货品单位,{j})', None, 'center'), ('C', W1(0), QTY, 'right'), ('D', W1(1), MON, 'right'), ('E', lambda j: f'IF({W1(0)(j)}=0,0,ROUND({W1(1)(j)}/{W1(0)(j)},2))', MON, 'right'), ('F', W1(2), QTY, 'right'), ('G', W1(3), MON, 'right'), ('H', lambda j: f'IF($D$48=0,0,{W1(1)(j)}/$D$48)', RATE, 'right')], bold=('D',)); st = Stamp(ws)
    table(ws, r0, n, J2, [('J', lambda j: f'INDEX(类别表,{j})', None, 'left'), ('L', W2(0), MON, 'right'), ('M', W2(1), MON, 'right'), ('N', W2(2), MON, 'right'), ('O', lambda j: f'IF($N$48=0,0,{W2(2)(j)}/$N$48)', RATE, 'right')], bold=('N',))
    for r in range(r0, r0 + n):
        join(ws, f'J{r}', f'K{r}')
    lab(ws, 'A48', '合计'); lab(ws, 'J48', '合计'); [put(ws, f'{c}48', None, bg=SUB) for c in 'BCEFHO']; join(ws, 'J48', 'K48')           # 合计从全部材料、全部费用加，不只列出来的
    for c, v in (('D', V1[1]), ('G', V1[3]), ('L', V2[0]), ('M', V2[1]), ('N', V2[2])):
        num(ws, f'{c}48', f'=ROUND(SUM({v}),2)', MON, True, SUB, CUR)
    dim(ws, f'C{r0}:H{r0 + n - 1}', f'$A{r0}'); dim(ws, f'L{r0}:O{r0 + n - 1}', f'$J{r0}'); say(ws, 'A79', f'=IF({c1}>{n},"△ 材料有 "&{c1}&" 种，只列金额大的 {n} 种（合计是全部的）","")&IF({c2}>{n},"　△ 费用有 "&{c2}&" 项，只列金额大的 {n} 项","")', size=9)
    ws.freeze_panes = 'B4'; bk.one = dict(r0=r0, n=n, pick='B3'); return '$A$1:$O$79'


def v_sub(bk):
    """每个队伍：结算、扣款、质保金、已付、还欠。选了项目就只算那个项目的"""
    m, n = N_DW + 1, 150; ws = sheet(bk.wb, '分包结算', '分包结算 · 每个劳务队、分包队伍、机械租赁方', '左上角选项目就只看这个项目的，空着＝全部项目。只列有分包结算的单位；一笔一笔的看【对账单】。付款没选项目的，选了项目以后就算不进来。', [6, 26, 13] + [15] * 8 + [10, 15, 15, 15], '30561E'); W = 'O'; lab(ws, 'A3', '项目'); choose(ws, 'B3', None, '选对象'); H = ['序', '队伍 / 租赁方', '类型', '累计结算', '减：扣款', '减：扣质保金', '应付\n(算到现在)', '加：启用前欠的\n别的表记的', '减：已付款', '还欠他', '其中：本月结算', '付款比例', '本月付款', '质保金退了多少', '质保金还没退']
    s, oc = aux(ws, 'Q', [('项目', PICK('$B$3', '对象表')), ('条件', None)]); ws[oc.replace('$', '')].value = f'=IF({s}=0,">=0",{s})'
    for i, t in enumerate(H, 1):
        head(ws, (4, i), t, GREEN)
    ws.row_dimensions[4].height = 32; O = lambda p: f',{p}_ox,{oc}' if p in bk.ox else ''; only = lambda p, f: f if p in bk.ox else f'IF({s}=0,{f},0)'; mo = lambda p: f'{p}_ym,看年月'; r0 = 6
    key = lambda i, sd: f'{sd * 10 ** 6 + (i if i < m else 9999)}'; u = lambda i: i if i < m else 9999; jx = lambda c, i, cd, sd=2: f'SUMIFS(机_{c},机_{"ak" if sd == 2 else "a4"},{key(i, sd)}{O("机")},{cd("机")})'; pay = lambda i, sd, cd: f'SUMIFS(资_jj,资_ak,{key(i, sd)}{O("资")},{cd("资")})'
    bal = lambda i, sd: f'IF({s}=0,SUMIF(期_dx,{u(i)},期_{SIDES[sd]["t"]}),0)' + ''.join(('+' if g > 0 else '-') + only(p, f'SUMIFS({p}_{am},{p}_{k},{key(i, sd)}{O(p)},{END(p)})') for p, k, am, g, _ in bk.pty[sd])
    head(ws, 'S5', '不用算'); hide(ws, 'S')                                             # 先判断一次，没有结算、没有质保金的单位后面九栏都不算
    for i in range(1, m + 1):
        ws[f'S{r0 + i - 1}'].value = f'=IF(COUNTIFS(机_ak,{key(i, 2)}{O("机")},{END("机")})>0,0,IF(ROUND({bal(i, 4)},2)=0,1,0))'
    J, V, cnt = ranked(ws, n, r0, m, 'T', [lambda i, r, V: f'SUMIFS(机_je,机_ak,{key(i, 2)}{O("机")},{END("机")})', lambda i, r, V: jx('kk', i, END), lambda i, r, V: jx('zb', i, END, 4), lambda i, r, V: f'ROUND({pay(i, 2, END)},2)', lambda i, r, V: f'IF(AND({V[0]}{r}=0,COUNTIFS(机_ak,{key(i, 2)}{O("机")},{END("机")})=0),0,ROUND({bal(i, 2)},2))', lambda i, r, V: f'SUMIFS(机_je,机_ak,{key(i, 2)}{O("机")},{mo("机")})', lambda i, r, V: f'ROUND({pay(i, 2, mo)},2)', lambda i, r, V: f'ROUND({bal(i, 4)},2)', lambda i, r, V: f'ROUND({pay(i, 4, END)},2)'],
                       lambda v: f'{v[4]}+{v[0]}/10^4', lambda i: f'$S{r0 + i - 1}=1'); w = lambda k: lambda j: f'ROUND(INDEX({V[k]},{j}),2)'
    table(ws, r0, n, J, [('B', lambda j: f'IF({j}={m},"（单位没登记）",INDEX(单位表,MIN({N_DW},{j})))', None, 'left'), ('C', lambda j: f'IF({j}={m},"",INDEX(单位类,MIN({N_DW},{j})))', None, 'center'), ('D', w(0), MON, 'right'), ('E', w(1), MON, 'right'), ('F', w(2), MON, 'right'), ('I', w(3), MON, 'right'), ('J', w(4), MON, 'right'), ('K', w(5), MON, 'right'), ('M', w(6), MON, 'right'), ('N', w(8), MON, 'right'), ('O', w(7), MON, 'right')], bold=('J',)); st = Stamp(ws)
    for r in range(r0, r0 + n):
        st(r, 1, f'=IF(${J}{r}=0,"",{r - r0 + 1})', 'a', h='center'); st(r, 7, f'=ROUND(D{r}-E{r}-F{r},2)', 'm', fmt=MON, h='right'); st(r, 8, f'=ROUND(J{r}+I{r}-G{r},2)', 'm'); st(r, 12, f'=IF(G{r}+H{r}<=0,0,I{r}/(G{r}+H{r}))', 'p', fmt=RATE, h='right')
    lab(ws, 'A5', '合'); lab(ws, 'B5', '合计'); put(ws, 'C5', None, bg=SUB)
    for c, k in zip('DEFIJKMNO', (0, 1, 2, 3, 4, 5, 6, 8, 7)):          # 合计从算好的全部单位加，不只列出来的
        num(ws, f'{c}5', f'=ROUND(SUM({V[k]}),2)', MON, True, SUB, CUR)
    num(ws, 'G5', '=ROUND(D5-E5-F5,2)', MON, True, SUB, CUR); num(ws, 'H5', '=ROUND(J5+I5-G5,2)', MON, True, SUB, CUR); num(ws, 'L5', '=IF(G5+H5<=0,0,I5/(G5+H5))', RATE, True, SUB, CUR)
    say(ws, 'C3', f'=年度&"年"&看月&"月底止　单位：元　"&IF($B$3="","全部项目",IF({s}=0,"※ 项目没登记","只看这个项目"))&"　共 "&{cnt}&" 个"&IF({cnt}>{n},"　※ 只列得下 {n} 个（合计是全部的）","")', color='30561E'); dim(ws, f'D{r0}:O{r0 + n - 1}', f'$B{r0}'); ws.freeze_panes = f'C{r0}'; ws.print_title_rows = '3:4'; print_to(bk, ws, W, f'{r0}+MIN({n},{cnt})'); bk.sub = dict(a=r0, n=n, pick='B3')


def v_dep(bk):
    """保证金：_保证金 每个编号一行（启用前的＋资金流水第一次出现的），再照应退日期排出来"""
    M, n = 500, 200; h = bk.hidden('_保证金', f'每个编号一行，前 {N_BZ} 行是启用前交的，后面是资金流水里第一次出现的（新的在前）。最多 {M - N_BZ} 笔'); X = {k: CL(i) for i, k in enumerate('i j key lx no ob dw rq jf tf yu dq st px'.split(), 1)}; B1 = f'COUNTIF(资_bj,">0")'; h['C2'].value = '=' + B1
    for k, t in zip(X, ('第几个', '第几行', '键', '哪一种', '编号', '工程', '交给谁', '日期', '交的', '退的', '没退', '应退', '提醒', '排序')):
        head(h, f'{X[k]}4', t)
    for i in range(1, M + 1):
        r = 4 + i; x = {k: f'${c}{r}' for k, c in X.items()}; old = i <= N_BZ; J = lambda k: f'INDEX(资_{k},{m1(x["j"])})'; O = lambda k: f'INDEX(保_{k},{i})'; on = lambda f, no='0': f'=IF({x["key"]}=0,{no},{f})'; q = i - N_BZ
        F = dict(i=i, j=0 if old else f'=IF({q}>$C$2,0,LARGE(资_bj,{q}))', key=f'=IF(OR({O("号")}="",MATCH({O("号")}&"",保_号,0)<>{i}),0,{90000 + i})' if old else f'=IF({x["j"]}=0,0,{x["j"]}+1)', lx=on(O('类') if old else f'IF({J("lb")}=0,"",INDEX(类别表,{m1(J("lb"))}))', '""'), no=on(O('号') if old else J('bt'), '""'), ob=on(O('目') if old else f'IF({J("ox")}=0,{J("zy")},INDEX(对象表,{m1(J("ox"))}))', '""'), dw=on(O('位') if old else J('dw'), '""'), rq=on(O('日') if old else J('rq')),
                 jf=on(f'ROUND({O("额") + "+" if old else ""}SUMIFS(资_zc,资_bx,{x["key"]},{END("资")}),2)'), tf=on(f'ROUND(SUMIFS(资_sr,资_bx,{x["key"]},{END("资")}),2)'), yu=f'=ROUND({x["jf"]}-{x["tf"]},2)', dq=on(f'MAX({O("到") + "," if old else ""}_xlfn.MAXIFS(资_dq,资_bx,{x["key"]},{END("资")}))'),
                 st=f'=IF({x["yu"]}<-0.004,4,IF({x["yu"]}<=0.004,0,IF({x["dq"]}=0,3,IF({x["dq"]}<=月末,1,IF({x["dq"]}<=月末+参_提前,2,5)))))', px=f'=IF(OR({x["key"]}=0,AND({x["jf"]}=0,{x["tf"]}=0),AND(保证金!$C$3<>"全部",ABS({x["yu"]})<0.005)),"",IF(ABS({x["yu"]})<0.005,2*10^5-{x["rq"]},IF({x["dq"]}=0,99999,{x["dq"]}))+{i}/10^4)')       # 1 到期 2 快到期 3 没填日期 4 退多了 5 还早
        for k, f in F.items():
            h[f'{X[k]}{r}'].value = f
    H_ = lambda k: f'_保证金!${X[k]}$5:${X[k]}${4 + M}'; ws = sheet(bk.wb, '保证金', '保证金 · 交出去的退回来没有', '投标、履约、农民工工资保证金录在【资金流水】，交、退填同一个编号，这里自动对起来。到期没退的在最上面。业主扣的质保金一个项目一个项目看【应收工程款】。', [6, 20, 15, 28, 26, 12.5, 15, 15, 15, 12.5, 27], '806000'); lab(ws, 'A3', '看'); ws.merge_cells('A3:B3'); choose(ws, 'C3', '没退的', ['没退的', '全部']); cnt = f'COUNT({H_("px")})'
    say(ws, 'D3', f'=年度&"年"&看月&"月底止　单位：元　列出 "&{cnt}&" 笔"&IF({cnt}>{n},"　※ 只列得下 {n} 笔（合计是全部的）","")&IF(_保证金!$C$2>{M - N_BZ},"　※ 编号超过 {M - N_BZ} 个，太早的没列","")', color='806000'); bar(ws, 4, 'A', 'K', '一、每一种一共交了多少、退了多少', GOLD)
    for i, t in enumerate(['序', '哪一种', None, '交出去（累计）', '退回来（累计）', '几笔没退', '还没退', '其中到期了', '快到期', None, None], 1):
        head(ws, (5, i), t, GOLD)
    ws.merge_cells('B5:C5'); ws.merge_cells('J5:K5'); ck = CL(20); K = 8; hide(ws, 'T')                          # 归到「存出保证金」的类别，前 8 个
    for i in range(1, N_LB + 1):
        ws[f'{ck}{4 + i}'].value = f'={f"N({ck}{3 + i})+" if i > 1 else ""}IF(AND(INDEX(类别表,{i})<>"",INDEX(类别码,{i})={BZJ}),1,0)'
    rg = f'${ck}$5:${ck}${4 + N_LB}'; S = lambda k, r, more='': f'SUMIFS({H_(k)},{H_("lx")},$B{r}{more})'
    for k in range(1, K + 1):
        r = 5 + k; put(ws, f'A{r}', f'=IF(B{r}="","",{k})', h='center'); put(ws, f'B{r}', f'=IF({k}>MAX({rg}),"",INDEX(类别表,MATCH({k},{rg},0)))'); join(ws, f'B{r}', f'C{r}'); z = lambda f: f'=IF($B{r}="",0,{f})'
        num(ws, f'D{r}', z(S('jf', r))); num(ws, f'E{r}', z(S('tf', r))); num(ws, f'F{r}', z(f'COUNTIFS({H_("lx")},$B{r},{H_("st")},">0")'), CNT); num(ws, f'G{r}', z(S('yu', r)), bold=True); num(ws, f'H{r}', z(S('yu', r, f',{H_("st")},1'))); num(ws, f'I{r}', z(S('yu', r, f',{H_("st")},2'))); put(ws, f'J{r}', None); join(ws, f'J{r}', f'K{r}')
    r = 6 + K; put(ws, f'A{r}', None); put(ws, f'B{r}', '没编号的、其他分录记的'); join(ws, f'B{r}', f'C{r}'); [num(ws, f'{c}{r}', None) for c in 'DEFHI']; num(ws, f'G{r}', f'=ROUND({gd(bk, BZJ, "R")}-SUM(G6:G{r - 1}),2)', bold=True); put(ws, f'J{r}', f'=IF(G{r}=0,"","※ 有没填编号的，到【资金流水】补上")'); join(ws, f'J{r}', f'K{r}'); marks(ws, f'J{r}')
    r += 1; lab(ws, f'A{r}', '合'); lab(ws, f'B{r}', '合计（存出保证金）'); join(ws, f'B{r}', f'C{r}'); [num(ws, f'{c}{r}', f'=ROUND(SUM({c}6:{c}{r - 1}),2)', CNT if c == 'F' else MON, True, SUB, CUR) for c in 'DEFGHI']; say(ws, f'J{r}', f'=IF(ABS(G{r}-_资负!$C${bk.bs["存出保证金"]})<0.01,"✔ 跟资产负债表一致","※ 跟资产负债表不一致")', color='30561E'); tot = r
    for t, a, b, c in (('业主扣我们的质保金', 'SUM(目_kz)', 'SUM(目_sz)', gd(bk, ZB_R, 'R')), ('我们扣分包的质保金', f'SUMIFS(机_zb,{END("机")})+SUM(期_应付质保金)', f'SUMIFS(资_jj,资_gm,{ZB_P},{END("资")})', '-' + gd(bk, ZB_P, 'R'))):
        r += 1; put(ws, f'A{r}', None, bg=AUTO); put(ws, f'B{r}', t, bold=True, bg=AUTO); join(ws, f'B{r}', f'C{r}'); num(ws, f'D{r}', f'=ROUND({a},2)', bg=AUTO); num(ws, f'E{r}', f'=ROUND({b},2)', bg=AUTO); put(ws, f'F{r}', None, bg=AUTO); num(ws, f'G{r}', f'=ROUND({c},2)', bold=True, bg=AUTO); own = '业主' in t
        num(ws, f'H{r}', '=ROUND(SUMIFS(目_yz,目_zx,1),2)' if own else None, bg=AUTO); num(ws, f'I{r}', '=ROUND(SUMIFS(目_yz,目_zx,2),2)' if own else None, bg=AUTO); put(ws, f'J{r}', '每个项目看【应收工程款】' if own else '每个队伍看【分包结算】', bg=AUTO, size=9); join(ws, f'J{r}', f'K{r}')
    r += 2; bar(ws, r, 'A', 'K', '二、一笔一笔看（到期的在前面）', GOLD); r += 1
    for i, t in enumerate(['序', '哪一种', '编号', '工程', '交给谁', '交的日期', '交的金额', '已经退的', '还没退', '应退日期', '提醒'], 1):
        head(ws, (r, i), t, GOLD)
    r0 = r + 1; J = 'V'; hide(ws, J)
    for k in range(1, n + 1):
        ws[f'{J}{r0 + k - 1}'].value = f'=IF({k}>{cnt},0,MATCH(SMALL({H_("px")},{k}),{H_("px")},0))'
    v = lambda k: lambda j: f'INDEX({H_(k)},{j})'; tx = lambda j: (lambda s_: f'IF({s_}=1,"※ 到期了，该退回来",IF({s_}=2,"△ 快到期",IF({s_}=3,"△ 没填应退日期",IF({s_}=4,"※ 退的比交的多",IF({s_}=0,"已退清","还没到期")))))')(v('st')(j))
    table(ws, r0, n, J, [('A', lambda j: 'ROW()-' + str(r0 - 1), '0', 'center'), ('B', v('lx'), None, 'left'), ('C', v('no'), None, 'center'), ('D', v('ob'), None, 'left'), ('E', v('dw'), None, 'left'), ('F', v('rq'), DATE, 'center'), ('G', v('jf'), MON, 'right'), ('H', v('tf'), MON, 'right'), ('I', v('yu'), MON, 'right'), ('J', v('dq'), DATE, 'center'), ('K', tx, None, 'left')], bold=('I',))
    dim(ws, f'G{r0}:I{r0 + n - 1}', f'$B{r0}'); dim(ws, f'D6:I{5 + K}', '$B6'); marks(ws, f'K{r0}:K{r0 + n - 1}'); ws.freeze_panes = 'A4'; print_to(bk, ws, 'K', f'{r0}+MIN({n},{cnt})'); bk.dep = dict(tot=tot, a=r0, n=n, late=f'保证金!$H${tot}', lost=f'保证金!$G${tot - 1}', pick='C3')


def v_cash(bk):
    """项目垫资：累计付的－累计收的。上面选一个（空着＝全部项目），下面每个项目 12 个月底"""
    n = N_OB; ws = sheet(bk.wb, '项目垫资', '项目垫资 · 每个月底我们自己垫了多少钱', '累计付出去的－累计收回来的，正数＝我们垫的钱，负数＝用业主的钱在做。只算选了项目的收付款（工资、管理费没选项目的不算）；借款、账户之间转钱不算。', [26, 15] + [14.5] * 13, '806000'); lab(ws, 'A3', '选项目 →'); choose(ws, 'B3', None, '选对象'); join(ws, 'B3', 'D3'); s, oc = aux(ws, 'Q', [('第几个', PICK('$B$3', '对象表')), ('条件', None)]); ws[oc.replace('$', '')].value = f'=IF({s}=0,">0",{s})'
    say(ws, 'E3', f'=IF($B$3="","全部项目加起来",IF({s}=0,"※ 项目没登记","只看这个项目"))&"　单位：元　没选项目的付款（本年）"&TEXT({CASHP("付", 0, lambda p: IN_(p, "(年零+1)"))},"#,##0")&" 元"', color='806000'); bar(ws, 4, 'A', 'O', '="一、"&年度&"年每个月收多少、付多少、垫多少"', GOLD)
    for i, t in enumerate(['', '去年底以前'] + [f'{m}月' for m in range(1, 13)] + ['本年合计'], 1):
        head(ws, (5, i), t or '收付款', GOLD)
    op = lambda k: f'IF({s}=0,SUM(目_{k}),INDEX(目_{k},{m1(s)}))'; bad = f'AND($B$3<>"",{s}=0)'; bef = lambda p: BE(p, '(年零+1)')
    for r, t, k, o in ((6, '收回来的', '收', 's0'), (7, '付出去的', '付', 'f0')):
        put(ws, f'A{r}', t); num(ws, f'B{r}', f'=IF({bad},0,ROUND({op(o)}+{CASHP(k, oc, bef)},2))')
        for m in range(1, 13):
            num(ws, f'{CL(2 + m)}{r}', f'=IF(OR({bad},{m}>看月),0,ROUND({CASHP(k, oc, lambda p: AT(p, m))},2))')
        num(ws, f'O{r}', f'=ROUND(SUM(C{r}:N{r}),2)', bold=True, bg=SUB)
    for r, t, q in ((8, '累计收回来的', 6), (9, '累计付出去的', 7)):
        put(ws, f'A{r}', t, bold=True); num(ws, f'B{r}', f'=B{q}', bold=True)
        for m in range(1, 13):
            c = CL(2 + m); num(ws, f'{c}{r}', f'=IF({m}>看月,0,ROUND({CL(1 + m)}{r}+{c}{q},2))', bold=True)
        num(ws, f'O{r}', f'=INDEX(C{r}:N{r},看月)', bold=True, bg=SUB)
    put(ws, 'A10', '月底垫资（付的－收的）', bold=True, bg=SUB)
    for i in range(2, 16):
        c = CL(i); num(ws, f'{c}10', f'=ROUND({c}9-{c}8,2)', bold=True, bg=SUB, color=CUR)
    chart(ws, 'A12', '每个月收多少、付多少，月底垫了多少（元）', '项目垫资!$C$5:$N$5', [('收回来的', '项目垫资!$C$6:$N$6'), ('付出去的', '项目垫资!$C$7:$N$7')], [('月底垫资', '项目垫资!$C$10:$N$10')], w=48, h=7.8, colors=('30561E', 'C55A11', 'C00000'))
    bar(ws, 28, 'A', 'O', '="二、每个项目每个月底垫了多少（"&年度&"年）"', GOLD); a, e = 31, 30 + n
    for i, t in enumerate(['项目', '去年底'] + [f'{m}月底' for m in range(1, 13)] + ['最高的时候'], 1):
        head(ws, (29, i), t, GOLD)
    J, cnt = nth(ws, n, a, n, 'T', lambda i: f'AND(INDEX(目_mc,{i})<>"",OR(INDEX(目_zs,{i})<>0,INDEX(目_zf,{i})<>0))'); st = Stamp(ws)
    for r in range(a, e + 1):
        j = f'${J}{r}'; st(r, 1, f'=IF({j}=0,"",INDEX(目_mc,{j}))', 'n'); q = m1(j); st(r, 2, f'=IF({j}=0,0,ROUND(INDEX(目_f0,{q})-INDEX(目_s0,{q})+{CASHP("付", j, bef)}-{CASHP("收", j, bef)},2))', 'm', fmt=MON, h='right')
        for m in range(1, 13):
            cd = lambda p: AT(p, m); st(r, 2 + m, f'=IF(OR({j}=0,{m}>看月),0,ROUND({CL(1 + m)}{r}+{CASHP("付", j, cd)}-{CASHP("收", j, cd)},2))', 'm')
        st(r, 15, f'=MAX(0,B{r}:N{r})', 'mb', fmt=MON, h='right', bold=True)
    lab(ws, 'A30', '合计'); total(ws, 30, [CL(i) for i in range(2, 15)], a, e); num(ws, 'O30', '=MAX(0,B30:N30)', MON, True, SUB, CUR); dim(ws, f'B{a}:O{e}', f'$A{a}'); ws.freeze_panes = 'B4'; print_to(bk, ws, 'O', f'{a}+MIN({n},{cnt})'); bk.cash_ = dict(a=a, pick='B3')


def views(bk):
    Z = proj(bk); v_all(bk); one = v_cost(bk); v_due(bk); v_sub(bk); v_dep(bk); v_cash(bk); S = lambda k, *cd: f'SUMIFS(目_{k}' + ''.join(f',目_{a},{b}' for a, b in cd) + ')'; C = lambda k, v: f'COUNTIF(目_{k},{v})'; mon = lambda ks, m: '+'.join(f'SUMIFS(资_je,资_gk,{k},资_sx,"<=1",{m("资")})' for k in ks); per = [lambda p: f'{p}_ym,看年月', lambda p: IN_(p, '(年零+1)')]
    last = lambda p: f'{p}_ym,IF(看月=1,看年月-89,看年月-1)'; d = bk.dep; money = lambda ks, sg='': [f'{sg}({mon(ks, m)})' for m in (per[0], last, per[1])]
    def extra(ws, r):
        """首页中间：没结算的项目，产值大的 8 个"""
        bk.wb['记账凭证'].column_dimensions['F'].width = 42             # 材料名＋项目名，标准的宽度放不下
        K = 8; bar(ws, r, 'B', 'L', '="三、在做的项目（累计到"&看月&"月底，产值大的 8 个，全部看【项目一览】）"')
        for i, t in enumerate(['项目', None, '合同总额', '累计产值', '完成率', '应收工程款', '累计成本', '毛利', '毛利率', '垫资', '预计利润'], 2):
            head(ws, (r + 1, i), t)
        ws.merge_cells(f'B{r + 1}:C{r + 1}'); ws.row_dimensions[r + 1].height = 24; h = bk.wb['_项目']; c = CL(len(Z) + 4); J, _, cnt = ranked(h, K, T0, N_OB, c, [lambda i, r, V: f'IF(INDEX(目_js,{i})=1,0,INDEX(目_cz,{i})+0.001)'], lambda v: v[0], lambda i: f'INDEX(目_mc,{i})=""')
        for k in range(K):
            q = r + 2 + k; j = f'_项目!${J}${T0 + k}'; g = lambda n_: f'INDEX(目_{n_},{j})'; put(ws, f'B{q}', f'=IF({j}=0,"",{g("mc")})', bold=True); join(ws, f'B{q}', f'C{q}')
            for a, f, fm in (('D', g('ht'), MON), ('E', g('cz'), MON), ('F', g('wc'), RATE), ('G', g('ys'), MON), ('H', g('cb'), MON), ('I', f'{g("cz")}-{g("cb")}', MON), ('J', f'IF({g("cz")}=0,0,({g("cz")}-{g("cb")})/{g("cz")})', RATE), ('K', f'{g("zf")}-{g("zs")}', MON), ('L', g('yl'), MON)):
                num(ws, f'{a}{q}', f'=IF({j}=0,0,{f})', fm)
        dim(ws, f'D{r + 2}:L{r + 1 + K}', f'$B{r + 2}'); ws.conditional_formatting.add(f'I{r + 2}:I{r + 1 + K}', FormulaRule(formula=[f'I{r + 2}<-0.004'], font=RED)); bk.home8 = r + 2; return r + K + 3
    kpi = [('收到工程款\n(含质保金)', *money((AR, ZB_R)), MON), ('付材料、分包\n机械款', *money((AP, ZB_P), '-'), MON)]
    cards = [('业主扣的\n质保金', f'_资负!$C${bk.bs["应收质保金"]}', f'_资负!$B${bk.bs["应收质保金"]}', MON), ('交出去的\n保证金', f'_资负!$C${bk.bs["存出保证金"]}', f'_资负!$B${bk.bs["存出保证金"]}', MON), ('扣分包的\n质保金', f'_资负!$C${bk.bs["应付质保金"]}', f'_资负!$B${bk.bs["应付质保金"]}', MON), ('项目垫资\n(全部项目)', 'SUM(目_zf)-SUM(目_zs)', None, MON)]
    nopj = f'SUMIFS(资_je,资_gk,{AR},资_ox,0,{END("资")})+SUMIFS(资_je,资_gk,{ZB_R},资_ox,0,{END("资")})'
    checks = [('有没有收了工程款没选项目', f'=IF(ABS({nopj})<0.005,"✔ 都选了","※ 有 "&TEXT({nopj},"#,##0.00")&" 元没选项目")', '到录入本【资金流水】补上项目，不然【应收工程款】算不到是哪个项目收的。'),
              ('项目成本有没有超过目标', f'=IF({C("tx", 1)}=0,"✔ 没有","※ 有 "&{C("tx", 1)}&" 个项目超了")', '到【项目一览】看提醒，再到【项目成本】选那个项目，看是哪一类超了。'),
              ('质保金到期了没收回来', f'=IF({C("zx", 1)}=0,IF({C("zx", 2)}=0,"✔ 没有","△ 有 "&{C("zx", 2)}&" 个快到期"),"※ 有 "&{C("zx", 1)}&" 个项目到期了")', '到【应收工程款】看最右边的提醒，该去要了。收回来在【资金流水】选「收回质保金」。'),
              ('保证金到期了没退', f'=IF({d["late"]}=0,"✔ 没有","※ 有 "&TEXT({d["late"]},"#,##0.00")&" 元到期了")', '到【保证金】看是哪几笔。已经退了的，看【资金流水】有没有录、编号对不对。'),
              ('保证金有没有编号', f'=IF(ABS({d["lost"]})<0.005,"✔ 都有","※ 有 "&TEXT({d["lost"]},"#,##0.00")&" 元对不上编号")', '【资金流水】里保证金那几行，交、退要填同一个编号。')]
    seen = [('项目一览', '看哪一种状态', '每个项目的合同额、累计产值、完成率、已收、应收、质保金、成本、毛利、垫资、预计利润。'), ('项目成本', '选一个项目', '五大类的目标成本跟实际比，超支标红；这一年每个月花多少；用了哪些材料；费用明细。'), ('应收工程款', '', '每个项目业主还欠多少，哪些到付款节点了、哪些结算以后才付，质保金到期提醒。催款用。'), ('分包结算', '项目（空＝全部）', '每个队伍累计结算、扣款、扣质保金、已付、还欠。跟队伍对账用。'), ('保证金', '没退的 / 全部', '投标、履约、农民工工资保证金每一笔退了没有，到期没退的在最上面。'), ('项目垫资', '项目（空＝全部）', '每个月底累计付的减累计收的，看垫资最高到多少。')]
    how = [('产值、收入', '业主批的计量金额，全额算收入', '含税。质保金单独挂「应收质保金」，其他挂「应收账款」。结算审减录负数。'), ('项目成本', '人工、材料、机械、专业分包、措施和其他', '【分包机械】＋【进货领用】直接用到项目、领用＋选了项目的费用、工资、折旧。发生多少算多少。'), ('到期该收', '进度款比例', '累计应付进度款－已收。项目状态是「已结算」「已关闭」的，除了质保金全部算到期。'), ('预计利润', '合同总额－预计总成本', '预计总成本＝已经花的＋没做完那部分（1－完成率）照目标成本算。已结算的就用实际数。没填目标成本的不算。'), ('公司管理费', '产值×比例', '只是给老板看每个项目该上交多少，不进总账。'), ('垫资', '累计付款－累计收款', '只算选了项目的收付款，保证金也算；借款、账户之间转钱不算。启用前的用【基础资料】填的数。')]
    return dict(kpi=kpi, cards=cards, checks=checks, seen=seen, how=how, extra=extra, areas={'项目成本': one})
