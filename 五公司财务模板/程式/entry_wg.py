"""录入本。公式的范围都从表头那行开始，在第一行上面插行也不会漏；余额、重复检查用「从表头到这一行」的范围，插行、删行、复制都接得上。"""
import datetime as dt
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string as CI
from openpyxl.workbook.defined_name import DefinedName
from lay_wg import *
from sty import *

M2, QT = '#,##0.00', '#,##0.####'
HEADS = {
    ZJ: ['序号', '日期 ★', '账户 ★', '公司\n(自动)', '收/支类别 ★', '摘要', '收入', '支出', '账户余额', '往来单位\n(客户/供应商/个人)', '对方账户\n(内部转账才填)', '单号', '备注', '核对'],
    CG: ['序号', '日期 ★', '公司 ★', '供应商 ★', '单号', '货品 ★', '数量 ★', '单位', '单价\n(含税)', '实际金额\n(抹零、只有总价才填)', '含税金额', '发票 ★', '税率\n(空＝默认)', '入库成本', '可抵扣\n进项税', '备注', '核对'],
    XS: ['序号', '日期 ★', '公司 ★', '客户 ★', '单号', '货品 ★', '数量 ★', '单位', '单价\n(含税)', '实际金额\n(抹零、只有总价才填)', '含税金额', '内销/出口\n(空＝内销)', '发票 ★', '税率\n(空＝默认)', '不含税收入', '销项税', '外币金额\n(备查，不算账)', '备注', '核对'],
    JG: ['序号', '日期 ★', '公司 ★', '加工单号 ★', '类型 ★', '领用货品', '领用数量', '单位', '产出货品', '产出数量', '单位', '分摊系数\n(空＝1)', '计入成本的\n加工费（元）', '备注', '核对'],
    GZ: ['序号', '工资月份 ★\n(如 202701)', '公司 ★', '姓名 ★', '用途 ★', '基本工资', '加班/计件', '补贴奖金', '扣款', '应发工资', '个人社保\n公积金', '个税', '实发工资', '公司承担\n社保公积金', '公司总成本', '备注', '核对'],
    GD: ['序号', '公司 ★', '资产名称 ★', '购入日期 ★', '原值 ★\n(不含税)', '可抵扣\n进项税', '供应商\n(启用后买的要选)', '残值率', '折旧月数 ★', '启用前\n已提折旧', '用途 ★', '停用/处置\n日期', '备注', '月折旧', '核对'],
    FL: ['序号', '日期 ★', '公司 ★', '摘要', '借方科目 ★', '贷方科目 ★', '金额 ★', '往来单位\n(应收、应付必选)', '备注', '核对'],
}
WIDE = {
    ZJ: [6.5, 12, 17, 11, 20, 28, 13.5, 13.5, 14.5, 22, 17, 12, 16, 42], CG: [6.5, 12, 11, 22, 13, 16, 11, 7, 11, 14, 14, 9, 9, 13.5, 12, 16, 42], XS: [6.5, 12, 11, 22, 13, 16, 11, 7, 11, 14, 14, 10, 9, 9, 13.5, 12, 12, 16, 42],
    JG: [6.5, 12, 11, 15, 11, 17, 11.5, 7, 17, 11.5, 7, 10, 13, 20, 46], GZ: [6.5, 12, 11, 13, 9, 12, 12, 12, 11, 12.5, 12, 10, 12.5, 12.5, 13, 16, 40], GD: [6.5, 11, 22, 12.5, 14, 12, 20, 9, 10, 13, 9, 12.5, 16, 12, 42],
    FL: [6.5, 12, 11, 34, 22, 22, 14, 22, 18, 42]}
TITLE = {
    ZJ: ('资金流水 · 五家公司所有账户混在一张录', '选账户，公司自动带出来。收入、支出只填一个。收客户的钱、付供应商的钱要选往来单位。账户之间转钱录两行（转出、转入），类别都选「内部转账」，对方账户选另一头；转给另一家公司也一样录。'),
    CG: ('采购入库 · 买废品、食材、辅料都录这里', '填数量和单价，金额自动算；只知道总价就填「实际金额」。发票选专票、普票或无票：专票会拆出进项税，普票、无票整笔进成本。※ 从自己五家公司买的不用录，对方录了【销售出库】就自动入库。'),
    XS: ('销售出库 · 内销、出口、卖给自己公司都录这里', '客户选自己五家公司里的一家，就是内部销售：买方自动入库、自动挂应付，合并利润表自动抵销。出口按人民币金额录，税率自动按 0。食堂的餐费选「餐费收入」。退货填负数。'),
    JG: ('拆解加工 · 左边领用、右边产出，同一张单写同一个加工单号', '例：领「废旧家电」10 吨，拆出铁、铜、铝、塑料，写 4 行，领用只写第一行。领用的成本按「产出数量×分摊系数」分给产出（铜比铁贵，系数就填大一点）。食堂用掉食材、盘亏选「领用耗用／盘点」，只填领用。'),
    GZ: ('工资表 · 五家公司都录这里', '一人一个月一行，应发、实发自动算。用途选生产（车间、厨房）进营业成本，销售进销售费用，管理进管理费用。发工资、缴社保时在【资金流水】录付款。下个月整块复制上个月的，改月份就行。'),
    GD: ('固定资产 · 每月自动提折旧', '启用日期以前就有的资产，填原值和「启用前已提折旧」。以后新买的要选供应商，自动挂应付；付钱时在【资金流水】选「买设备付款」。购入的下个月开始提折旧。'),
    FL: ('其他分录 · 前面几张表录不到的才用', '例：补贴批下来还没到账 → 借 其他应收款、贷 其他收益（政府补贴）；计提所得税 → 借 所得税费用、贷 应交税费。资金、存货、固定资产、折旧都是自动的，不在这里录。')}


def span(sheet, col, top=4):
    return f'{sheet}!${col}${top}:${col}${EDGE}'


def jc(k, n=None, a=T0):
    n = n or {'序': NC, '简称': NC, '全称': NC, '纳税': NC, '税率': NC}.get(k) or {'账': N_ACC, '类': N_LB, '归': N_LB, '属': N_LB, '单': N_DW, '票': N_DW, '货': N_HP, '管': N_HP}[k[0]]
    return f'{JC}!${B[k]}${a}:${B[k]}${a + n - 1}'


pm = lambda k: f'{JC}!$C${P_[k]}'
mt = lambda x, rng: f'IF({x}="",0,IFERROR(MATCH({x},{rng},0),0))'


def f_row(sh, r):
    """一行的公式"""
    c = {k: f'${v}{r}' for k, v in C[sh].items()}
    up = lambda k: f'${C[sh][k]}$4:{c[k]}'
    n = lambda k: f'N({c[k]})'
    on = lambda f, z='""': f'=IF({c["有"]}=0,{z},{f})'
    cnt = lambda *a: f'=IF(COUNTA({",".join(a)})>0,1,0)'
    F, Z = {}, []
    F['序'] = on(f'SUM({up("有")})')
    day = [(f'{c["日期"]}=""', '"※没填日期"'), (f'NOT(ISNUMBER({c["日期"]}))', '"※日期是文字，请按 2027-1-5 这样填"')] if sh != GZ else []
    start = [(f'{c["日期"]}<{pm("启用")}', '"※早于启用日期，不会算进报表"'), (f'{c["日期"]}>55153', '"※日期的年份不对"')]
    comp = [(f'{c["公司"]}=""', '"※没选公司"'), (f'{c["co"]}=0', '"※公司名称不在【基础资料】里"')] if sh != ZJ else []
    if sh == ZJ:
        F['有'] = cnt(f'$B{r}:$C{r}', f'$E{r}:$H{r}', f'$J{r}:$M{r}')
        F['zx'] = '=' + mt(c['账户'], jc('账户')); F['公司'] = f'=IF({c["zx"]}=0,"",INDEX({jc("账公司")},{c["zx"]})&"")'; F['co'] = '=' + mt(c['公司'], jc('简称'))
        F['gm'] = f'=IF({c["类别"]}="",0,IFERROR(MATCH(INDEX({jc("归到")},MATCH({c["类别"]},{jc("类别")},0)),{LK}!$K$5:$K${4 + len(KM)},0),0))'
        F['sx'] = f'=IF({c["类别"]}="",0,IFERROR(MATCH(INDEX({jc("属性")},MATCH({c["类别"]},{jc("类别")},0)),{LK}!$L$5:$L$7,0),0))'
        F['dx'] = '=' + mt(c['单位'], jc('单位')); F['dc'] = f'=IF(OR({c["gm"]}<>22,{c["对方"]}=""),0,IFERROR(MATCH(INDEX({jc("账公司")},MATCH({c["对方"]},{jc("账户")},0)),{jc("简称")},0),0))'
        F['余额'] = f'=IF({c["zx"]}=0,"",ROUND(N(INDEX({jc("账期初")},{c["zx"]}))+SUMIF({up("zx")},{c["zx"]},{up("收入")})-SUMIF({up("zx")},{c["zx"]},{up("支出")}),2))'
        Z = [(f'{c["账户"]}=""', '"※没选账户"'), (f'{c["zx"]}=0', '"※账户不在【基础资料】里"'), (f'{c["co"]}=0', '"※这个账户在【基础资料】没选公司"')] + day + start + [
            (f'AND({n("收入")}<>0,{n("支出")}<>0)', '"※收入和支出不能同时填"'), (f'AND({n("收入")}=0,{n("支出")}=0)', '"※收入、支出都没填"'), (f'OR({n("收入")}<0,{n("支出")}<0)', '"△金额是负数，退款请填在另一栏"'),
            (f'{c["类别"]}=""', '"※没选收支类别（先挂在其他应付款）"'), (f'OR({c["gm"]}=0,{c["sx"]}=0)', '"※类别不在【基础资料】，或没选属性、归到哪里"'),
            (f'AND({c["gm"]}=22,{c["对方"]}="")', '"※内部转账要选对方账户"'), (f'AND({c["gm"]}=22,{c["dc"]}=0)', '"※对方账户不在【基础资料】里"'), (f'AND({c["gm"]}=22,{c["对方"]}={c["账户"]})', '"※对方账户跟本账户是同一个"'), (f'AND({c["gm"]}<>22,{c["对方"]}<>"")', '"△填了对方账户，类别却不是内部转账"'),
            (f'AND({c["gm"]}<=2,{c["单位"]}="")', '"※收货款、付货款要选往来单位"'), (f'AND({c["单位"]}<>"",{c["dx"]}=0)', f'IF({c["gm"]}<=2,"※往来单位没登记，请加到【基础资料】","△往来单位没登记")'), (f'{n("余额")}<0', '"△账户余额变成负数"')]
    elif sh in (CG, XS):
        dw = '供应商' if sh == CG else '客户'
        F['有'] = cnt(f'$B{r}:$G{r}', f'$I{r}:$J{r}', *([f'$L{r}:$M{r}', f'$P{r}'] if sh == CG else [f'$L{r}:$N{r}', f'$Q{r}:$R{r}']))
        F['co'] = '=' + mt(c['公司'], jc('简称')); F['dx'] = '=' + mt(c[dw], jc('单位')); F['hx'] = '=' + mt(c['货品'], jc('货品'))
        F['kc'] = f'=IF({c["hx"]}=0,0,IF(INDEX({jc("管")},{c["hx"]})="否",0,1))'; F['单位'] = f'=IF({c["hx"]}=0,"",INDEX({jc("货单")},{c["hx"]})&"")'
        F['含税'] = on(f'ROUND(IF({c["实额"]}<>"",{n("实额")},{n("数量")}*{n("单价")}),2)')
        if sh == CG:
            F['进项'] = on(f'IF(OR({c["发票"]}<>"专票",{c["co"]}=0),0,IF(INDEX({jc("纳税")},MAX(1,{c["co"]}))<>"一般",0,ROUND({c["含税"]}/(1+IF({c["税率"]}<>"",{n("税率")},{pm("专率")}))*IF({c["税率"]}<>"",{n("税率")},{pm("专率")}),2)))')
            F['成本'] = on(f'ROUND({c["含税"]}-{c["进项"]},2)')
        else:
            rt = f'IF({c["税率"]}<>"",{n("税率")},IF(OR({c["内外"]}="出口",{c["co"]}=0,AND({c["发票"]}="无票",{pm("无票")}="否")),0,N(INDEX({jc("税率")},MAX(1,{c["co"]})))))'
            F['销项'] = on(f'ROUND({c["含税"]}-{c["含税"]}/(1+{rt}),2)'); F['收入'] = on(f'ROUND({c["含税"]}-{c["销项"]},2)')
            F['bk'] = f'=IF(AND({c["dx"]}>=1,{c["dx"]}<={NC},{c["发票"]}="专票"),IF(INDEX({jc("纳税")},MAX(1,MIN({NC},{c["dx"]})))="一般",{c["销项"]},0),0)'
        Z = day + start + comp + [(f'{c[dw]}=""', f'"※没选{dw}"'), (f'{c["dx"]}=0', f'"※{dw}没登记，请加到【基础资料】往来单位"')]
        Z += [(f'{c["dx"]}<={NC}', '"※自己公司之间的买卖不用录采购，对方录销售就会自动入库"')] if sh == CG else [(f'{c["dx"]}={c["co"]}', '"※客户就是自己"')]
        Z += [(f'{c["货品"]}=""', '"※没选货品"'), (f'{c["hx"]}=0', '"※货品没登记，请加到【基础资料】存货档案"'), (f'AND({c["kc"]}=1,{n("数量")}=0)', '"※没填数量"'), (f'AND({c["含税"]}=0,{c["实额"]}="")', '"△金额是 0，单价填了吗"'),
              (f'{n("数量")}*{c["含税"]}<0', '"※数量和金额一正一负"'), (f'AND({c["发票"]}<>"专票",{c["发票"]}<>"普票",{c["发票"]}<>"无票")', '"※发票没选专票、普票或无票"')]
        if sh == CG:
            Z += [(f'AND({c["发票"]}="专票",INDEX({jc("纳税")},MAX(1,{c["co"]}))<>"一般")', '"△小规模公司拿专票不能抵扣，整笔进成本"')]
        else:
            Z += [(f'AND({c["内外"]}<>"",{c["内外"]}<>"内销",{c["内外"]}<>"出口")', '"※内销、出口只能选一个"'), (f'AND({c["内外"]}="出口",{c["销项"]}<>0)', '"△出口一般税率是 0，这行算了税"')]
    elif sh == JG:
        F['有'] = cnt(f'$B{r}:$G{r}', f'$I{r}:$J{r}', f'$L{r}:$N{r}'); F['co'] = '=' + mt(c['公司'], jc('简称'))
        for a, b, u in (('ax', '领货', '领单'), ('bx', '产货', '产单')):
            F[a] = '=' + mt(c[b], jc('货品')); F[u] = f'=IF({c[a]}=0,"",INDEX({jc("货单")},{c[a]})&"")'
        first = f'MATCH({c["单号"]},{up("单号")},0)'
        fst = lambda k: f'INDEX({up(k)},{first})'
        Z = day + start + comp + [(f'{c["单号"]}=""', '"※没写加工单号"'), (f'{c["类型"]}=""', '"※没选类型"'), (f'OR({fst("公司")}<>{c["公司"]},{fst("日期")}<>{c["日期"]})', '"※同一个加工单号，公司和日期要一样"'), (f'ROWS({up("单号")})-{first}>99', '"※同一张加工单要写在一起，不要隔开"'),
                                  (f'AND({c["领货"]}="",{c["产货"]}="",{n("加工费")}=0)', '"※领用、产出都没填"'), (f'OR(AND({c["领货"]}<>"",{c["ax"]}=0),AND({c["产货"]}<>"",{c["bx"]}=0))', '"※货品没登记，请加到【基础资料】存货档案"'),
                                  (f'OR(IF({c["ax"]}=0,FALSE,INDEX({jc("管")},MAX(1,{c["ax"]}))="否"),IF({c["bx"]}=0,FALSE,INDEX({jc("管")},MAX(1,{c["bx"]}))="否"))', '"※这个货品在存货档案选了不管库存"'),
                                  (f'OR(AND({c["领货"]}<>"",{n("领数")}=0),AND({c["领货"]}="",{n("领数")}<>0))', '"※领用的货品和数量要一起填"'), (f'OR(AND({c["产货"]}<>"",{n("产数")}<=0),AND({c["产货"]}="",{n("产数")}<>0))', '"※产出的货品和数量要一起填，数量要大于 0"'),
                                  (f'AND({c["产货"]}<>"",{c["系数"]}<>"",{n("系数")}<=0)', '"※分摊系数要大于 0"'), (f'AND({c["产货"]}<>"",{c["类型"]}="领用耗用")', '"△领用耗用一般没有产出"')]
    elif sh == GZ:
        F['有'] = cnt(f'$B{r}:$I{r}', f'$K{r}:$L{r}', f'$N{r}', f'$P{r}'); F['co'] = '=' + mt(c['公司'], jc('简称'))
        F['yt'] = f'=IF({c["用途"]}="生产",15,IF({c["用途"]}="销售",16,IF({c["用途"]}="管理",17,0)))'
        F['日期'] = f'=IF(AND({n("月份")}>=202001,{n("月份")}<=209912,MOD({n("月份")},100)>=1,MOD({n("月份")},100)<=12),DATE(INT({n("月份")}/100),MOD({n("月份")},100)+1,0),0)'
        F['应发'] = on(f'ROUND({n("基本")}+{n("加班")}+{n("补贴")}-{n("扣款")},2)'); F['实发'] = on(f'ROUND({c["应发"]}-{n("个社")}-{n("个税")},2)'); F['总额'] = on(f'ROUND({c["应发"]}+{n("公社")},2)')
        Z = [(f'{c["月份"]}=""', '"※没填工资月份"'), (f'{c["日期"]}=0', '"※工资月份要写成 202701 这样"')] + start + comp + [(f'{c["姓名"]}=""', '"※没写姓名"'), (f'{c["yt"]}=0', '"※用途没选生产、销售或管理（先算管理费用）"'), (f'COUNTIFS({up("月份")},{c["月份"]},{up("公司")},{c["公司"]},{up("姓名")},{c["姓名"]})>1', '"△同一个月这个人录了两行"'),
                                                                                            (f'{c["实发"]}<0', '"△实发是负数"')]
    elif sh == GD:
        F['有'] = cnt(f'$B{r}:$M{r}'); F['co'] = '=' + mt(c['公司'], jc('简称')); F['dx'] = '=' + mt(c['供应商'], jc('单位'))
        F['yt'] = f'=IF({c["用途"]}="生产",15,IF({c["用途"]}="销售",16,17))'
        F['月折'] = on(f'IF({n("月数")}<=0,0,ROUND({n("原值")}*(1-{n("残值")})/{n("月数")},2))')
        old = f'{c["日期"]}<{pm("启用")}'
        Z = comp + [(f'{c["名称"]}=""', '"※没写资产名称"')] + day + [(f'{n("原值")}<=0', '"※没填原值"'), (f'AND(NOT({old}),{c["供应商"]}="")', '"※启用后买的要选供应商，才能挂应付"'), (f'AND({c["供应商"]}<>"",{c["dx"]}=0)', '"※供应商没登记，请加到【基础资料】往来单位"'),
                                                                   (f'AND({c["dx"]}>=1,{c["dx"]}<={NC})', '"※从自己公司买的资产请用【其他分录】处理"'),
                                                                   (f'AND({old},{c["已提"]}="")', '"△启用前买的，已提折旧没填（没有就填 0）"'), (f'AND(NOT({old}),{n("已提")}<>0)', '"※启用后买的，不能有启用前已提折旧"'), (f'{n("月数")}<=0', '"△没填折旧月数，不提折旧"'), (f'{c["用途"]}=""', '"△没选用途，折旧先算管理费用"'),
                                                                   (f'AND({c["处置"]}<>"",{n("处置")}<{c["日期"]})', '"※处置日期早于购入日期"'), (f'AND({c["处置"]}<>"",{n("处置")}<{pm("启用")})', '"※启用前就处置掉的不用录"')]
    elif sh == FL:
        F['有'] = cnt(f'$B{r}:$I{r}'); F['co'] = '=' + mt(c['公司'], jc('简称')); F['dx'] = '=' + mt(c['单位'], jc('单位'))
        F['jm'] = '=' + mt(c['借方'], f'{LK}!$K$5:$K${3 + len(KM)}'); F['dm'] = '=' + mt(c['贷方'], f'{LK}!$K$5:$K${3 + len(KM)}')
        Z = day + start + comp + [(f'OR({c["借方"]}="",{c["贷方"]}="")', '"※借方、贷方科目都要选，不选不进报表"'), (f'OR({c["jm"]}=0,{c["dm"]}=0)', '"※科目不在下拉名单里，不进报表"'), (f'{c["jm"]}={c["dm"]}', '"△借方、贷方是同一个科目"'), (f'{n("金额")}=0', '"※没填金额"'),
                                  (f'AND(OR({c["jm"]}<=2,{c["dm"]}<=2),{c["dx"]}=0)', '"※科目是应收、应付，要选登记过的往来单位"')]
    F['核对'] = '=' + chain([(f'{c["有"]}=0', '""')] + Z)
    return F


FMT = {'日期': DAYIN, '处置': DAYIN, '税率': '0.##%', '残值': '0.##%', '数量': QT, '领数': QT, '产数': QT, '系数': QT, '单价': '#,##0.00##', '月份': '0', '月数': '0', '序': '0', '余额': '#,##0.00;[Red]-#,##0.00'}
MONEY = {'收入', '支出', '实额', '含税', '成本', '进项', '销项', '外币', '加工费', '基本', '加班', '补贴', '扣款', '应发', '个社', '个税', '实发', '公社', '总额', '原值', '已提', '月折', '金额'}
LEFT = {'摘要', '备注', '核对', '名称', '供应商', '客户'}


def left_note(sh, what=''):
    k = 5 + LEDGERS.index(sh)
    return (f'="已用 "&{LK}!$C${k}&" 行，带公式的还剩 "&MAX(0,{LK}!$F${k}-{LK}!$B${k})&" 行。"&IF({LK}!$G${k}>0,"※有 "&{LK}!$G${k}&" 行没有公式：把上面一整行复制下来再填。",'
            f'IF({LK}!$F${k}-{LK}!$B${k}<=30,"△快用完了：选最后一整行（空白的）复制，往下多选几百行粘贴。",IF({LK}!$D${k}>0,"※有 "&{LK}!$D${k}&" 行要改，看「核对」栏。","{what}")))')


def ledger(wb, sh, laid):
    vis = [k for k in C[sh] if CI(C[sh][k]) <= CI(C[sh]['核对'])]
    ws = sheet(wb, sh, *TITLE[sh], WIDE[sh], '1F4E79', note_h=34)
    ws['A2'].alignment = al('left', True); ws.merge_cells(f'A2:{C[sh]["核对"]}2')
    for i, h in enumerate(HEADS[sh], 1):
        head(ws, (4, i), h)
    for k, col in C[sh].items():
        if k not in vis:
            head(ws, f'{col}4', k); hide(ws, col)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 46
    put(ws, 'A3', left_note(sh), size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    for r in range(T0, T0 + laid):
        F = f_row(sh, r)
        for k, col in C[sh].items():
            v = F.get(k); mon = k in MONEY
            st(r, CI(col), v, k, fmt=FMT.get(k) or (M2 if mon else None), h='left' if k in LEFT or (k == '单位' and sh in (ZJ, FL)) else ('right' if mon or k == '余额' or FMT.get(k) == QT or k == '单价' else 'center'), bg=AUTO if v else IN, color='7F7F7F' if v and k not in ('核对', '含税', '应发', '实发', '余额') else None)
    e, c = EDGE, C[sh]
    D = lambda k, src, show=True: dv(ws, f'{c[k]}{T0}:{c[k]}{e}', src, show)
    if sh != ZJ:
        D('公司', '录_公司')
    if sh == ZJ:
        D('账户', '录_账户'); D('类别', '录_类别'); D('单位', '录_单位', False); D('对方', '录_账户')
    elif sh in (CG, XS):
        D('供应商' if sh == CG else '客户', '录_单位', False); D('货品', '录_货品', False); D('发票', '"专票,普票,无票"')
        if sh == XS:
            D('内外', '"内销,出口"')
    elif sh == JG:
        D('类型', '"' + ','.join(JGLX) + '"'); D('领货', '录_货品', False); D('产货', '录_货品', False)
    elif sh == GZ:
        D('用途', '"生产,销售,管理"')
    elif sh == GD:
        D('供应商', '录_单位', False); D('用途', '"生产,销售,管理"')
    else:
        D('借方', '录_科目'); D('贷方', '录_科目'); D('单位', '录_单位', False)
    marks(ws, f'{c["核对"]}{T0}:{c["核对"]}{e}'); marks(ws, 'A3')
    ws.freeze_panes = {ZJ: 'E5', CG: 'E5', XS: 'E5', JG: 'E5', GZ: 'E5', GD: 'D5', FL: 'D5'}[sh]; ws.print_title_rows = '4:4'


def pos(sh, name):
    """这个表头在贴进来的第几栏（_联动里算好）"""
    return f'{LK}!${CL(15 + FIND.index(name))}${5 if sh == JX else 6}'


def f_fp(sh, r):
    c = {k: f'${v}{r}' for k, v in FP.items()}
    a, z = CL(PASTE), CL(PASTE + PASTE_N - 1)
    raw = lambda n: f'INDEX(${a}{r}:${z}{r},MAX(1,{pos(sh, n)}))'
    get = lambda n: f'IF({pos(sh, n)}=0,"",{raw(n)}&"")'
    num = lambda n: f'IF({pos(sh, n)}=0,0,IFERROR(IF(ISNUMBER({raw(n)}),{raw(n)},VALUE(SUBSTITUTE({raw(n)}&"",",",""))),0))'
    me, he = ('购买方名称', '销方名称') if sh == JX else ('销方名称', '购买方名称')
    F = {}
    # 有：0 空行或再贴一次的表头；1 计入；2 作废；3 重复
    F['键'] = f'=IF(OR({get("开票日期")}="",{get("开票日期")}="开票日期"),"",IF({get("数电发票号码")}<>"",{get("数电发票号码")},{get("发票号码")})&"|"&{get("货物或应税劳务名称")}&"|"&{get("数量")}&"|"&{get("金额")}&"|"&{get("价税合计")})'
    F['有'] = f'=IF({c["键"]}="",0,IF(ISNUMBER(SEARCH("作废",{get("发票状态")})),2,IF(MATCH({c["键"]},${FP["键"]}$4:{c["键"]},0)<ROWS(${FP["键"]}$4:{c["键"]}),3,1)))'
    F['co'] = f'=IF({c["有"]}=0,0,IFERROR(MATCH(TRIM({get(me)}),{jc("全称")},0),0))'
    F['dx'] = f'=IF({c["有"]}=0,0,IFERROR(MATCH(TRIM({get(he)}),{jc("票名")},0),IFERROR(MATCH(TRIM({get(he)}),{jc("单位")},0),0)))'
    F['日期'] = f'=IF({c["有"]}=0,0,IFERROR(IF(ISNUMBER({raw("开票日期")}),INT({raw("开票日期")}),DATEVALUE(LEFT({raw("开票日期")},10))),0))'
    F['kd'] = f'=IF({c["有"]}=0,0,IF(ISNUMBER(SEARCH("专用",{get("发票票种")})),1,2))'
    F['公司'] = f'=IF({c["co"]}=0,"",INDEX({jc("简称")},{c["co"]})&"")'; F['单位'] = f'=IF({c["有"]}=0,"",IF({c["dx"]}=0,{get(he)},INDEX({jc("单位")},{c["dx"]})&""))'
    F['金额'] = f'=IF({c["有"]}=0,"",IF({c["有"]}=1,{num("价税合计")},0))'; F['税额'] = f'=IF({c["有"]}=0,"",IF({c["有"]}=1,{num("税额")},0))'
    F['票种'] = f'=IF({c["有"]}=0,"",IF({c["kd"]}=1,"专票","普票"))'
    F['核对'] = '=' + chain([(f'{c["有"]}=0', '""'), (f'{c["有"]}=2', '"△作废的，不算"'), (f'{c["有"]}=3', '"△前面贴过了，这行不算"'), (f'{c["co"]}=0', '"※' + ('购买方' if sh == JX else '销方') + '不是这五家公司，看【基础资料】公司全称"'),
                               (f'{c["日期"]}=0', '"※开票日期看不懂"'), (f'{c["dx"]}=0', '"※对方没登记，请加到【基础资料】往来单位（或填发票上的全称）"'), (f'{num("价税合计")}=0', '"△价税合计是 0，看看是不是贴歪了"')])
    return F


def invoice(wb, sh, laid):
    n = '进项（别人开给我们的）' if sh == JX else '销项（我们开出去的）'
    ws = sheet(wb, sh, f'{sh} · {n}，电子税务局导出来整张贴', '电子税务局 → 税务数字账户 → 发票查询统计 → 全量发票查询 → ' + ('取得发票' if sh == JX else '开具发票') + f' → 导出。打开导出的表，从表头「序号」开始整块复制，点这里的 {CL(PASTE)}4 粘贴。下个月再导出，只复制数据行，接着往下贴。五家公司的可以混着贴。',
               [30, 11, 24, 14, 12, 8, 1.5] + [7, 10, 10, 23, 20, 26, 20, 26, 19, 13, 12, 13, 15, 22, 9, 10, 10, 9, 18] + [9] * 11, '806000', note_h=34)
    ws['A2'].alignment = al('left', True); ws.merge_cells('A2:O2')
    for i, h in enumerate(['核对', '公司', '对方单位', '价税合计', '税额', '票种'], 1):
        head(ws, (4, i), h)
    for i in range(PASTE_N):
        head(ws, (4, PASTE + i), BASIC[i] if i < len(BASIC) else None, GOLD, 9)
    for k in ('有', 'co', 'dx', '日期', 'kd', '键'):
        head(ws, f'{FP[k]}4', k); hide(ws, FP[k])
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 30
    k = 5 + LEDGERS.index(sh)
    put(ws, 'A3', f'=IF(OR({pos(sh, "开票日期")}=0,{pos(sh, "价税合计")}=0,{pos(sh, "销方名称")}=0,{pos(sh, "购买方名称")}=0),"※第 4 行的表头找不到「开票日期、价税合计、销方名称、购买方名称」，请连表头一起贴到 {CL(PASTE)}4。",{left_note(sh)[1:]})', size=9, color='8B5E00', box=False)
    st = Stamp(ws)
    for r in range(T0, T0 + laid):
        F = f_fp(sh, r)
        for k2, col in FP.items():
            st(r, CI(col), F[k2], k2, fmt=M2 if k2 in ('金额', '税额') else None, h='left' if k2 in ('核对', '单位') else ('right' if k2 in ('金额', '税额') else 'center'), bg=AUTO, color=None if k2 == '核对' else '7F7F7F')
        for i in range(len(BASIC)):
            st(r, PASTE + i, None, 'p', bg=IN, size=9)
    marks(ws, f'A{T0}:A{EDGE}'); marks(ws, 'A3'); ws.freeze_panes = 'D5'; ws.print_title_rows = '4:4'


def base(wb):
    W = {'A': 6, 'B': 16, 'C': 30, 'D': 46, 'E': 10, 'F': 10, 'G': 2.5, 'H': 6, 'I': 12, 'J': 22, 'K': 10, 'L': 15, 'M': 28, 'N': 2.5, 'O': 25, 'P': 11, 'Q': 22, 'R': 26, 'S': 2.5, 'T': 26, 'U': 32, 'V': 14, 'W': 24, 'X': 2.5, 'Y': 18, 'Z': 13, 'AA': 8, 'AB': 9, 'AC': 22}
    ws = sheet(wb, JC, '基础资料 · 公司、账户、收支类别、往来单位、货品都在这里维护', '淡黄色要填，灰色是公式。名称不能重复；中间可以留空行，不要在这张表插行、删行。名称改了，已经录过的行也要一起改。', list(W.values()), '7030A0', home=False)
    st = Stamp(ws)
    for a, b, t, bg in (('A', 'F', '一、五家公司', BLUE), ('H', 'M', f'二、资金账户（每家公司最多 20 个，一共 {N_ACC} 行）', BLUE), ('O', 'R', f'三、收支类别（{N_LB} 行）', PURPLE), ('T', 'W', f'四、往来单位：客户、供应商、个人（{N_DW - NC} 行）', PURPLE), ('Y', 'AC', f'五、存货档案（{N_HP} 行）', PURPLE)):
        for i in range(CI(a), CI(b) + 1):
            head(ws, (3, i), None, bg)
        ws.merge_cells(f'{a}3:{b}3'); head(ws, f'{a}3', t, bg, 11)
    for k, t in dict(序='序号', 简称='简称 ★\n(各表下拉用)', 全称='公司全称 ★\n(跟发票上一模一样)', 行业='做什么', 纳税='纳税人 ★', 税率='销售默认\n税率', 账序='序号', 账公司='公司 ★', 账户='账户名称 ★\n(不能重复)', 账型='类型', 账期初='启用日\n期初余额', 账核='核对', 类别='收/支类别 ★', 属性='属性 ★', 归到='归到哪里 ★', 类核='核对', 单位='单位名称 ★',
                     票名='发票上的全称\n(跟左边不一样才填)', 单备='备注', 单核='核对', 货品='货品名称 ★', 货类='类别', 货单='单位', 管='管库存', 货核='核对').items():
        head(ws, f'{B[k]}4', t, BLUE if CI(B[k]) < 14 else PURPLE)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 32
    def inp(r, k, v=None, fmt=None, h='center'):
        st(r, CI(B.get(k, k)), v, ('i', k, fmt), fmt=fmt, h=h, bg=IN)
    def aut(r, k, v, fmt=None, h='center'):
        st(r, CI(B.get(k, k)), v, ('a', k, fmt), fmt=fmt, h=h, bg=AUTO, color='7F7F7F' if '核' not in k else None)
    for i, (a, b, c, d, e) in enumerate(COMPANIES):
        r = T0 + i
        aut(r, '序', i + 1); inp(r, '简称', a); inp(r, '全称', b, h='left'); inp(r, '行业', c, h='left'); inp(r, '纳税', d); inp(r, '税率', e, '0.##%')
    for c in range(1, 7):
        head(ws, (11, c), None, BLUE)
    ws.merge_cells('A11:F11'); head(ws, 'A11', '参数', BLUE, 11)
    for k, t, v, f, d in (('启用', '启用日期', dt.datetime(2027, 1, 1), DAYIN, '期初余额就是这一天开始时的数；早于这一天的行不算'), ('无票', '无票收入算不算销项税', '是', None, '「是」＝没开票的销售也按默认税率拆税'), ('专率', '专票默认税率', 0.13, '0.##%', '采购选专票、税率空着时用这个'), ('天数', '超过几天提醒', 60, '0', '【发票跟进】缺发票超过这个天数标红')):
        r = P_[k]
        put(ws, f'A{r}', t, bold=True, bg=AUTO); ws.merge_cells(f'A{r}:B{r}'); ws[f'B{r}'].border = BOX; put(ws, f'C{r}', v, f, 'center', True, IN, 'C00000'); put(ws, f'D{r}', d, size=9, color='8B5E00', box=False)
    for r, t in ((17, '「归到哪里」怎么选（报表按这个取数）：'), (18, '应收账款＝收客户的钱；应付账款＝付供应商的钱。这两种都要选往来单位'), (19, '加工费用（生产）＝车间、厨房的水电燃气辅料，算营业成本；销售、管理、财务费用照字面选'), (20, '其他收益（政府补贴）＝食堂等收到的补贴；其他应收款／其他应付款＝押金、借支、个人借款'),
                 (21, '属性：经营＝日常收支；投融资＝借款、股东投入、买卖设备；内部转账＝自己账户之间（包括五家公司之间）转钱'), (22, '前 5 个往来单位是五家公司自己（灰色），互相买卖时直接选，合并利润表会自动抵销')):
        put(ws, f'A{r}', t, size=9, color='8B5E00', box=False)
    for i in range(N_ACC):
        r = T0 + i
        x = {k: f'${B[k]}{r}' for k in B}
        aut(r, '账序', i + 1); inp(r, '账公司'); inp(r, '账户'); inp(r, '账型'); inp(r, '账期初', fmt=M2, h='right')
        aut(r, '账核', f'=IF({x["账户"]}="",IF(N({x["账期初"]})<>0,"※没写账户名称",""),IF(COUNTIF({jc("账户").split("!")[1]},{x["账户"]})>1,"※账户名称重复了",IF({x["账公司"]}="","※没选公司",IF(COUNTIF({jc("账公司").split("!")[1]},{x["账公司"]})>20,"※这家公司超过 20 个账户",IF({x["账期初"]}="","△期初没填（没有就填 0）","")))))', h='left')
    q = T0
    for i, (co, *_) in enumerate(COMPANIES):
        for n, t in (('现金', '现金'), ('基本户', '银行'), ('微信', '微信')):
            ws[f'{B["账公司"]}{q}'].value = f'=$B${T0 + i}'; ws[f'{B["账户"]}{q}'].value = f'{co}-{n}'; ws[f'{B["账型"]}{q}'].value = t; q += 1
    for i in range(N_LB):
        r = T0 + i; x = {k: f'${B[k]}{r}' for k in B}; v = CATS[i] if i < len(CATS) else (None,) * 3
        inp(r, '类别', v[0], h='left'); inp(r, '属性', v[1]); inp(r, '归到', v[2])
        aut(r, '类核', f'=IF({x["类别"]}="","",IF(COUNTIF({jc("类别").split("!")[1]},{x["类别"]})>1,"※类别重复了",IF(OR({x["属性"]}="",{x["归到"]}=""),"※属性、归到哪里都要选",IF(({x["属性"]}="内部转账")<>({x["归到"]}="内部转账"),"※内部转账的两栏要一致",""))))', h='left')
    for i in range(N_DW):
        r = T0 + i; x = {k: f'${B[k]}{r}' for k in B}
        if i < NC:
            aut(r, '单位', f'=$B${T0 + i}&""', h='left'); aut(r, '票名', f'=$C${T0 + i}&""', h='left'); aut(r, '单备', '集团公司')
        else:
            inp(r, '单位', h='left'); inp(r, '票名', h='left'); inp(r, '单备')
        aut(r, '单核', f'=IF({x["单位"]}="","",IF(COUNTIF({jc("单位").split("!")[1]},{x["单位"]})>1,"※名称重复了",""))', h='left')
    for i in range(N_HP):
        r = T0 + i; x = {k: f'${B[k]}{r}' for k in B}; v = GOODS[i] if i < len(GOODS) else (None,) * 4
        inp(r, '货品', v[0], h='left'); inp(r, '货类', v[1]); inp(r, '货单', v[2]); inp(r, '管', v[3])
        aut(r, '货核', f'=IF({x["货品"]}="","",IF(COUNTIF({jc("货品").split("!")[1]},{x["货品"]})>1,"※货品重复了",""))', h='left')
    E1 = lambda k, n: f'{B[k]}{T0}:{B[k]}{T0 + n - 1}'
    dv(ws, f'E{T0}:E{T0 + NC - 1}', '"一般,小规模"', True); dv(ws, f'C{P_["无票"]}', '"是,否"', True); dv(ws, E1('账公司', N_ACC), '录_公司', True); dv(ws, E1('账型', N_ACC), '"现金,银行,微信,支付宝,其他"')
    dv(ws, E1('属性', N_LB), '"' + ','.join(SXS) + '"', True); dv(ws, E1('归到', N_LB), f'{LK}!$K$5:$K${4 + len(KM)}', True); dv(ws, E1('货类', N_HP), '"' + ','.join(GTYPE) + '"'); dv(ws, E1('管', N_HP), '"是,否"', True)
    for k, n in (('账核', N_ACC), ('类核', N_LB), ('单核', N_DW), ('货核', N_HP)):
        marks(ws, E1(k, n))
    ws.freeze_panes = 'A5'
    nm = lambda n, ref: wb.defined_names.__setitem__(n, DefinedName(n, attr_text=ref))
    for n, k, m in (('录_账户', '账户', N_ACC), ('录_类别', '类别', N_LB), ('录_单位', '单位', N_DW), ('录_货品', '货品', N_HP)):
        rg = f'{JC}!${B[k]}${T0}:${B[k]}${T0 + m - 1}'
        nm(n, f'{JC}!${B[k]}${T0}:INDEX({rg},IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-{T0 - 1},1))')
    nm('录_公司', jc('简称')); nm('录_科目', f'{LK}!$K$5:$K${3 + len(KM)}')


def opening(wb):
    W = [18, 14, 14, 14, 14, 14, 42, 2.5, 12, 24, 14, 14, 14, 14, 28, 2.5, 12, 18, 12, 15, 26]
    ws = sheet(wb, QC, '期初数据 · 启用日期那天开始时的数，只填一次', '黄色要填，灰色自动。现金银行的期初在【基础资料】账户那里填；固定资产在【固定资产】填。没有旧账的公司可以全部空着，从 0 开始。', W, '7030A0')
    st = Stamp(ws)
    for a, b, t in (('A', 'G', '一、科目期初'), ('I', 'O', f'二、往来期初（{N_WQ} 行）：应收填正数，预收填负数；应付填正数，预付填负数'), ('Q', 'U', f'三、存货期初（{N_HQ} 行，金额是不含税成本）')):
        for i in range(CI(a), CI(b) + 1):
            head(ws, (3, i), None)
        ws.merge_cells(f'{a}3:{b}3'); head(ws, f'{a}3', t, BLUE, 11)
    head(ws, 'A4', '科目'); head(ws, 'G4', '说明')
    for i in range(NC):
        head(ws, (4, 2 + i), f'={JC}!$B${T0 + i}&""')
    for k, t in dict(往公司='公司 ★', 往单位='往来单位 ★', 应收='应收期初', 应付='应付期初', 没开='其中还没\n开票给客户', 没到='其中供应商\n还没开票', 往核='核对', 存公司='公司 ★', 存货品='货品 ★', 存数='数量 ★', 存额='金额 ★', 存核='核对', 往序='公司序', 单序='单位序', 存序='公司序', 货序='货品序').items():
        head(ws, f'{Q_[k]}4', t)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 32
    rg = lambda k, n: f'${Q_[k]}${T0}:${Q_[k]}${T0 + n - 1}'
    g = lambda k: f'{GD}!${C[GD][k]}$4:${C[GD][k]}${EDGE}'
    for k, kind, note in QKM:
        r = QR[k]
        put(ws, f'A{r}', k, bold=kind == 'sum', bg=SUB if kind == 'sum' else AUTO); put(ws, f'G{r}', note, size=9, color='8B5E00', box=False)
        for i in range(NC):
            L_ = CL(2 + i); a = f'{L_}{r}'; z = lambda x: f'{L_}{QR[x]}'
            old = f'{g("co")},{i + 1},{g("日期")},"<"&{pm("启用")}'
            f = {'货币资金': f'=ROUND(SUMIF({jc("账公司")},{JC}!$B${T0 + i},{jc("账期初")}),2)',
                 '应收账款': f'=ROUND(SUMIFS({rg("应收", N_WQ)},{rg("往序", N_WQ)},{i + 1},{rg("应收", N_WQ)},">0"),2)', '预收账款': f'=ROUND(-SUMIFS({rg("应收", N_WQ)},{rg("往序", N_WQ)},{i + 1},{rg("应收", N_WQ)},"<0"),2)',
                 '应付账款': f'=ROUND(SUMIFS({rg("应付", N_WQ)},{rg("往序", N_WQ)},{i + 1},{rg("应付", N_WQ)},">0"),2)', '预付账款': f'=ROUND(-SUMIFS({rg("应付", N_WQ)},{rg("往序", N_WQ)},{i + 1},{rg("应付", N_WQ)},"<0"),2)',
                 '存货': f'=ROUND(SUMIFS({rg("存额", N_HQ)},{rg("存序", N_HQ)},{i + 1},{rg("货序", N_HQ)},">0",{rg("存数", N_HQ)},">0"),2)', '固定资产原价': f'=ROUND(SUMIFS({g("原值")},{old}),2)', '减：累计折旧': f'=ROUND(SUMIFS({g("已提")},{old}),2)',
                 '资产总计': f'=ROUND(SUM({z("货币资金")}:{z("长期待摊费用")})-2*{z("减：累计折旧")},2)', '负债合计': f'=ROUND(SUM({z("短期借款")}:{z("长期借款")}),2)', '未分配利润': f'=ROUND({z("资产总计")}-{z("负债合计")}-{z("实收资本")},2)'}.get(k)
            put(ws, a, f, '#,##0.00;[Red]-#,##0.00', 'right', kind == 'sum', {'in': IN, 'auto': AUTO, 'sum': SUB}[kind], None if kind != 'auto' else '7F7F7F')
    for i in range(N_WQ):
        r = T0 + i; x = {k: f'${v}{r}' for k, v in Q_.items()}
        for k in ('往公司', '往单位'):
            st(r, CI(Q_[k]), None, k, bg=IN, h='center' if k == '往公司' else 'left')
        for k in ('应收', '应付', '没开', '没到'):
            st(r, CI(Q_[k]), None, 'm', bg=IN, h='right', fmt='#,##0.00;[Red]-#,##0.00')
        st(r, CI(Q_['往序']), '=' + mt(x['往公司'], jc('简称')), 's'); st(r, CI(Q_['单序']), '=' + mt(x['往单位'], jc('单位')), 's')
        st(r, CI(Q_['往核']), f'=IF(COUNTA(${Q_["往公司"]}{r}:${Q_["没到"]}{r})=0,"",IF({x["往序"]}=0,"※没选公司，不会算",IF({x["单序"]}=0,"※单位没登记，请加到【基础资料】",IF(COUNTIFS({rg("往序", N_WQ)},{x["往序"]},{rg("单序", N_WQ)},{x["单序"]})>1,"△这个单位有两行",""))))', 'k', bg=AUTO, h='left')
    for i in range(N_HQ):
        r = T0 + i; x = {k: f'${v}{r}' for k, v in Q_.items()}
        st(r, CI(Q_['存公司']), None, 'c', bg=IN, h='center'); st(r, CI(Q_['存货品']), None, 'h', bg=IN, h='left'); st(r, CI(Q_['存数']), None, 'q', bg=IN, h='right', fmt=QT); st(r, CI(Q_['存额']), None, 'm', bg=IN, h='right', fmt='#,##0.00;[Red]-#,##0.00')
        st(r, CI(Q_['存序']), '=' + mt(x['存公司'], jc('简称')), 's'); st(r, CI(Q_['货序']), f'=IF({x["存序"]}=0,0,{mt(x["存货品"], jc("货品"))})', 's')
        st(r, CI(Q_['存核']), f'=IF(COUNTA(${Q_["存公司"]}{r}:${Q_["存额"]}{r})=0,"",IF({x["存序"]}=0,"※没选公司，不会算",IF({x["货序"]}=0,"※货品没登记，不会算",IF(N({x["存数"]})<=0,"※没填数量，金额不会算",""))))', 'k', bg=AUTO, h='left')
    dv(ws, f'I{T0}:I{T0 + N_WQ - 1}', '录_公司', True); dv(ws, f'J{T0}:J{T0 + N_WQ - 1}', '录_单位'); dv(ws, f'Q{T0}:Q{T0 + N_HQ - 1}', '录_公司', True); dv(ws, f'R{T0}:R{T0 + N_HQ - 1}', '录_货品')
    marks(ws, f'O{T0}:O{T0 + N_WQ - 1}'); marks(ws, f'U{T0}:U{T0 + N_HQ - 1}')
    hide(ws, 'W', 'X', 'Y', 'Z'); ws.freeze_panes = 'B5'


def links(wb):
    ws = wb.create_sheet(LK); ws.sheet_state = 'hidden'
    ws['A1'].value = '报表本来这里看录入本用到第几行；归到哪里、属性的名单也在这里。不要改。'
    for i, t in enumerate(['表', '用到第几行', '有资料的行', '※ 行', '△ 行', '铺了公式的行', '没有公式的行', '报表取数上限'], 1):
        ws.cell(4, i).value = t
    key = {ZJ: '账户', CG: '供应商', XS: '客户', JG: '单号', GZ: '姓名', GD: '名称', FL: '金额', JX: None, XX: None}
    for i, sh in enumerate(LEDGERS):
        r = 5 + i
        h, k = span(sh, HAS[sh]), span(sh, C[sh]['核对'])
        c = span(sh, C[sh][key[sh]]) if key[sh] else span(sh, CL(PASTE + BASIC.index('开票日期')))
        ws[f'A{r}'].value = sh
        ws[f'B{r}'].value = f'=IFERROR(LOOKUP(1,0/({h}>0),ROW({h}))-4,0)'.replace(f'({h}>0)', f'(ISNUMBER({h})*({h}<>0))')
        ws[f'C{r}'].value = f'=COUNTIF({h},">0")'
        ws[f'D{r}'].value = f'=COUNTIF({k},"※*")'; ws[f'E{r}'].value = f'=COUNTIF({k},"△*")'
        ws[f'F{r}'].value = f'=MAX(0,IFERROR(MATCH(9E+15,{h}),1)-1)'
        ws[f'G{r}'].value = f'=MAX(0,SUMPRODUCT(({c}<>"")*NOT(ISNUMBER({h})))-1)'
        ws[f'H{r}'].value = CAP[sh]
    ws['K4'].value, ws['L4'].value = '归到哪里', '属性'
    for i, g in enumerate(KM):
        ws.cell(5 + i, 11).value = g
    for i, g in enumerate(SXS):
        ws.cell(5 + i, 12).value = g
    ws['N4'].value, ws['N5'].value, ws['N6'].value = '发票表头在第几栏', JX, XX
    for i, n in enumerate(FIND):
        L_ = CL(15 + i); ws[f'{L_}4'].value = n
        for r, sh in ((5, JX), (6, XX)):
            ws[f'{L_}{r}'].value = f'=IFERROR(MATCH({L_}$4,{sh}!${CL(PASTE)}$4:${CL(PASTE + PASTE_N - 1)}$4,0),0)'
    ws['A15'].value, ws['B15'].value = '基础资料、期初 ※', '=' + '+'.join(f'COUNTIF({jc(k)},"※*")' for k in ('账核', '类核', '单核', '货核')) + f'+COUNTIF({QC}!$O${T0}:$O${T0 + N_WQ - 1},"※*")+COUNTIF({QC}!$U${T0}:$U${T0 + N_HQ - 1},"※*")'


def guide(wb):
    ws = sheet(wb, SM, '五公司财务模板 · 录入本使用说明', '两本放在同一个文件夹，档名不要改。这一本只管录；报表都在【五公司财务-2_报表本】。', [17, 24, 74, 13, 13, 13, 13], '1F3864', home=False)
    r = [3]; ws.row_dimensions[3].height = 6
    def sec(t):
        r[0] += 1
        for c in range(1, 8):
            ws.cell(r[0], c).fill = BLUE
        put(ws, f'A{r[0]}', t, bold=True, size=11, color='FFFFFF', bg=BLUE, box=False); ws.row_dimensions[r[0]].height = 22; r[0] += 1
    def row(a, b, c):
        put(ws, f'A{r[0]}', a, bold=True, wrap=True); put(ws, f'B{r[0]}', b, wrap=True); put(ws, f'C{r[0]}', c, wrap=True)
        for x in 'DEFG':
            ws[f'{x}{r[0]}'].border = BOX
        ws.merge_cells(f'C{r[0]}:G{r[0]}')
        ws.row_dimensions[r[0]].height = 17 * max(1, -(-len(c) * 2 // 112), -(-len(b) * 2 // 23), -(-len(a) * 2 // 16)) + 5; r[0] += 1
    sec('一、第一次用（只做一次）')
    row('1 基础资料', '公司、账户、名单', '填五家公司的简称、全称（跟发票上一模一样）、纳税人类型、启用日期。登记账户、往来单位、货品。类别已经放好 40 个，可以改。')
    row('2 期初数据', '启用那天的数', '填往来欠款、存货、借款、实收资本。未分配利润自动倒算，跟旧账对一下。没有旧账就空着。')
    sec('二、每天录什么')
    row('采购入库', '买东西', '废品、食材、辅料。选专票、普票或无票。运费、加工费这类「不管库存」的货品，直接算当月营业成本。')
    row('拆解加工', '领料、产出', '回收站、广东厂的拆解，综合利用的清洗、破碎、研磨、热熔胶，都录这里：左边领用、右边产出，同一张单用同一个加工单号。一步接一步的，每一步开一张单，按先后往下写。')
    row('', '食堂用食材', '类型选「领用耗用」，只填领用，成本自动算营业成本。每天录或月底盘点后一次录都可以。盘亏选「盘点」填领用；盘盈填产出（按 0 元入库）。')
    row('', '计入成本的加工费', '想把人工、水电摊进产品成本，就在这张单第一行填金额。不填也可以，那些费用直接算当月营业成本。')
    row('销售出库', '卖东西', '出口选「出口」，按人民币金额录，美元金额可以记在「外币金额」备查。餐费选货品「餐费收入」。')
    row('', '卖给自己公司', '例：回收站卖给广东厂：公司选回收站，客户选广东厂。广东厂自动入库、自动欠款，不要再录采购。广东厂付款时，两家都在【资金流水】录：一边「付供应商货款」，一边「销售收款」，往来单位选对方。')
    row('资金流水', '收钱、付钱', '收货款、付货款要选往来单位，应收应付自动冲。账户互转、公司之间借钱都选「内部转账」，录两行。')
    row('工资表', '每月一次', '五家公司都可以录。发工资时在【资金流水】选「发放工资」。')
    row('进项发票、销项发票', '每月导一次', '从电子税务局导出，连表头整张贴进来。系统按公司全称和对方名称自动认，报表本【发票跟进】列出谁还没开票。')
    row('其他分录', '很少用', '计提税金、补贴还没到账这类才用。')
    sec('三、颜色和符号')
    row('淡黄色', '要填', '灰色是公式，不要在里面打字。')
    row('※ 红字', '错了，要改', '没选公司、日期不对、名称没登记……不改，这一行可能不进报表。')
    row('△ 黄字', '提醒', '看一下，没问题就不用管。')
    sec('四、行数、上限')
    for i, t in enumerate(['录入界面', '说明', '', '铺了公式', '已经用到', '报表取数上限', '还能录'], 1):
        head(ws, (r[0], i), t)
    ws.merge_cells(f'B{r[0]}:C{r[0]}'); r[0] += 1
    for i, sh in enumerate(LEDGERS):
        k = 5 + i
        put(ws, f'A{r[0]}', sh, bold=True); put(ws, f'B{r[0]}', {GD: '固定资产不分月，够用就好', GZ: '约两个月（一个月 100 人）；上限一年以上', JX: '约两个月；从电子税务局导出来贴', XX: '约两个月；从电子税务局导出来贴'}.get(sh, '铺的公式约两个月，上限一年以上')); put(ws, f'C{r[0]}', None); ws.merge_cells(f'B{r[0]}:C{r[0]}')
        for a, f in (('D', f'={LK}!$F${k}'), ('E', f'={LK}!$B${k}'), ('F', f'={LK}!$H${k}'), ('G', f'={LK}!$H${k}-{LK}!$B${k}')):
            put(ws, f'{a}{r[0]}', f, '#,##0;[Red]-#,##0;0', 'right')
        ws.conditional_formatting.add(f'G{r[0]}', FormulaRule(formula=[f'G{r[0]}<{max(30, CAP[sh] // 10)}'], font=Font(color='FFC00000', bold=True), fill=PatternFill(bgColor='FFFFD7D7')))
        r[0] += 1
    sec('五、怎么扩展、插行、删行')
    row('公式快用完', '复制最后一行', '选最后一整行（空白的那行），复制，往下选几百行，粘贴。公式、格式、下拉、隐藏的辅助栏都会带下去。最后留一行空白，下次再复制。')
    row('中间插行', '插入复制的单元格', '复制旁边一整行 → 右键「插入复制的单元格」→ 改内容。只插空白行会没有公式，第 3 行会提醒。')
    row('删行', '整行删', '右键整行删除就行，余额、序号自动接上。')
    row('※ 插行、删行之前', '先关掉报表本', '两本同时开着的时候插行、删行，Excel 会把报表本的取数位置一起挪走，数就错位。首页「取数对不对得上」会变红；碰到了就关掉报表本不要存，再重新打开。')
    row('快到上限', '在报表本扩', '报表本首页会提醒。右键任意表名 → 取消隐藏「取_资金」（或对应的取_表；库存流水是「_库存」）→ 选最后一整行复制，往下粘贴几千行 → 再隐藏。然后把这一本隐藏的「_联动」H 栏的上限改成新的行数。')
    row('换年度', '不用重新建', '接着往下录。报表本首页选年份、月份就能看任何一个月。录了好几年觉得慢，就把两本一起复制存档，再把旧年份的行删掉，期初改成新的。')
    sec('六、注意')
    row('档名和位置', '不要改', '两本要在同一个文件夹。整个文件夹可以搬到别的电脑、U 盘。改了档名：在报表本点「数据 → 编辑链接 → 更改源」重新选。')
    row('不要做', '', '不要在表头上面插行、不要插删整列、不要改工作表名称。要排序，只排黄色的栏；拆解加工不要排序。')
    row('库存成本', '移动加权平均', '每家公司每个货品分开算，按日期先后。同一天的次序：先采购，再拆解加工，最后销售。先卖后入库的，等货入库时自动补成本，首页会提醒。')
    return ws


def build_entry(wb, laid=None):
    laid = {**LAID, **(laid or {})}
    guide(wb); base(wb); opening(wb)
    for sh in LEDGERS[:7]:
        ledger(wb, sh, laid[sh])
    invoice(wb, JX, laid[JX]); invoice(wb, XX, laid[XX]); links(wb)
    return wb
