"""Build A100-1_录入本.xlsx (entry book) for an elevator company (销售安装、维修保养、配件):
基础资料 (settings, 3 invoicing companies + tax rates, 20 fund accounts, 人员, 收支类别 with 报表项目), 客户, 供应商, 资金台帐 (every
account mixed, running balance, 经手人, 发票收到日期, 承兑汇票), 销售安装合同 / 维保合同 / 采购合同 (each row follows its own 应收应付,
收付款, 发票, 质保金 as of 截止日期; five milestones; projects recognised when the whole project is accepted), 电梯台账, 收费单 (维修、
配件 with 维保提成), 配件单, 检验检测费 (代付检测费、向客户收), 应收应付调整, and the two invoice sheets that take the 电子税务局 export
pasted as it is. Every P&L item also gets its 利润表 line (lc), recognition day (rd) and amount (pa) in hidden columns: the report book
(A100-2) adds them up for the dates picked on its 首页."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase100 import *
from ebase100 import ENTRY_PRINT, MSGS
from presets100 import *
from calc100 import (esc, tr, key_of, idx, mod_index, mod_name, rate_of, ms_own, ms_gross, wb_months, wb_cnt, wb_y, wb_n, wb_amt)
import entry100b


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _jc(s[JC])
    _pt(s[KH], 'kh')
    _pt(s[GY], 'gy')
    _zj(s[ZJ])
    _xa(s[XA])
    _wb(s[WB])
    entry100b.dt(s[DT])
    _ca(s[CA])
    entry100b.sf(s[SF])
    entry100b.pj(s[PJ])
    entry100b.jy(s[JY])
    entry100b.tz(s[TZ])
    entry100b.fp(s[XX], '销项')
    entry100b.fp(s[JX], '进项')
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$500"}
    for i, nm_ in enumerate(HELPER_NAMES):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({'公司': rng(JC, COc['name'], CO0, CO1), '公司全称': rng(JC, COc['full'], CO0, CO1),
                  '公司税1': rng(JC, COc['r1'], CO0, CO1), '公司税2': rng(JC, COc['r2'], CO0, CO1), '公司税3': rng(JC, COc['r3'], CO0, CO1),
                  '公司配件税费率': rng(JC, COc['pr'], CO0, CO1),
                  '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
                  '账户公司序': rng(JC, JH['acc_co'], ACC0, ACC1), '账户类型码': rng(JC, JH['acc_type'], ACC0, ACC1),
                  '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JH['cat_type'], CAT0, CAT1),
                  '类别模块码': rng(JC, JH['cat_mod'], CAT0, CAT1), '类别模块': rng(JC, CATc['mod'], CAT0, CAT1),
                  '类别报表项目码': rng(JC, JH['cat_item'], CAT0, CAT1),
                  '人员': rng(JC, RYc['name'], RY0, RY1), '人员提成': rng(JC, JH['ry_tc'], RY0, RY1)})
    for sh, p, r1 in ((KH, '客户', KH1), (GY, '供应商', GY1)):
        names[p] = rng(sh, PTc['name'], R0, r1)
        for k, n_ in (('nm_u', '开票名'), ('need_u', '要票'), ('term_u', '账期'), ('ncon', '合同数'), ('con1', '唯一合同'),
                      ('nwb', '维保合同数'), ('wb1', '唯一维保合同')):
            names[p + n_] = rng(sh, PTc[k], R0, r1)
    for sh, C, r1, p, cols in (
            (XA, XAc, XA1, '销售合同', [('key', '键'), ('cus_i', '客户'), ('co_i', '公司'), ('need_u', '要票'), ('term_u', '账期'), ('ok', '有效'),
                                       ('no', '号'), ('cus', '客户名'), ('pf', '项目首行'), ('pc', '项目确认日'), ('pkv', '项目键'),
                                       ('e', '确认日')]),
            (WB, WBc, WB1, '维保合同', [('key', '键'), ('cus_i', '客户'), ('co_i', '公司'), ('need_u', '要票'), ('term_u', '账期'), ('ok', '有效'),
                                       ('no', '号'), ('cus', '客户名'), ('S', '起'), ('E', '止'), ('wr', '维保人')]),
            (CA, CAc, CA1, '采购合同', [('key', '键'), ('sup_i', '供应商'), ('co_i', '公司'), ('mod_i', '模块'), ('need_u', '要票'),
                                       ('term_u', '账期'), ('ok', '有效'), ('no', '号'), ('lkt', '关联类'), ('lkp', '关联行'), ('slot', '槽'),
                                       ('pc', '项目确认日'), ('dfr', '递延'), ('lc', '成本行')]),
            (SF, SFc, SF1, '收费单', [('key', '键'), ('own', '归属键'), ('cus_i', '客户'), ('mod_i', '模块'), ('co_i', '公司'), ('lt', '挂合同'),
                                     ('need_u', '要票'), ('term_u', '账期'), ('lp', '合同行'), ('cslot', '合同槽'), ('slot', '槽'),
                                     ('dfr', '递延'), ('pc', '项目确认日'), ('lc', '利润表行'), ('ok', '有效')]),
            (PJ, PJc, PJ1, '配件单', [('key', '键'), ('own', '归属键'), ('sup_i', '供应商'), ('mod_i', '模块'), ('co_i', '公司'), ('lt', '挂合同'),
                                     ('need_u', '要票'), ('term_u', '账期'), ('cslot', '合同槽'), ('slot', '槽'), ('dfr', '递延'),
                                     ('pc', '项目确认日'), ('lc', '利润表行'), ('ok', '有效')]),
            (JY, JYc, JY1, '检验', [('key', '键'), ('cus_i', '客户'), ('sup_i', '供应商'), ('slot', '槽'), ('ok', '有效')]),
            (DT, DTc, DT1, '电梯', [('no', '编号')])):
        for k, n_ in cols:
            names[p + n_] = rng(sh, C[k], R0, r1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1), 'L_类别': dyn(JC, CATc['name'], CAT0, CAT1),
                  'L_公司': dyn(JC, COc['name'], CO0, CO1), 'L_客户': dyn(KH, PTc['name'], R0, KH1),
                  'L_供应商': dyn(GY, PTc['name'], R0, GY1), 'L_人员': dyn(JC, RYc['name'], RY0, RY1),
                  'L_所属': f"{q(JC)}${JH['own']}$5:${JH['own']}$10"})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', CATc['tip'])
    note(ws, '淡黄格手填、灰格自动。先填开账日期（从这一天开始用这套帐）；截止日期空着＝今天（合同表右边的应收、已收、逾期、质保金都算到这一天，'
             '要看月底的可以填月底那天，看完清空）。开票公司：三家公司的简称、发票上的全称、纳税人类型、三个模块的默认税率（合同、收费单的税率按这里带出来，'
             '可以改）和配件税费率（收费单算维保提成时扣的税费）。资金账户最多 20 个，期初余额＝开账那天的余额（她的日记账「上年结转」），资金台帐「账户」空着＝第一个账户；'
             '类型选承兑汇票的是电子承兑汇票账户（资产负债表的应收票据）。人员＝维保人、经手人（下拉用）。收支类别的「类型」决定资金台帐怎么算：'
             '收客户款、付供应商款冲应收应付，费用、其他收入按「报表项目」进利润表，内部转账只在账户之间倒，往来款（股东、借款、押金、往来）进资产负债表，'
             '付提成冲应付维保提成。', CATc['tip'], height=92)
    ws.freeze_panes = 'A4'
    widths(ws, {'A': 44, 'B': 14, 'C': 2, 'D': 15, 'E': 30, 'F': 12, 'G': 13, 'H': 14, 'I': 13, 'J': 14, 'K': 30, 'L': 30, 'M': 2,
                'N': 15, 'O': 11, 'P': 10, 'Q': 12, 'R': 13, 'S': 30, 'T': 30})
    section(ws, 3, '设置', 'A')
    section(ws, 3, '开票公司（最多 5 家）', 'D')
    section(ws, 11, '资金账户（最多 20 个）', 'D')
    section(ws, RY0 - 2, '人员（维保人、经手人；最多 50 人）', 'D')
    section(ws, 3, '收支类别（资金台帐分类用）', 'N')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        c = inp(ws, row, 'B', SET_DEFAULTS.get(k))
        if k in ('open', 'asof'):
            c.number_format = DATE_CN
        elif k in PCT_KEYS:
            c.number_format = PCT1
        ws.row_dimensions[row].height = 30 if len(SET_LABELS[k]) > 24 else 16
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(CYC), f'B{SET["cyc"]}')
    dv(ws, '期初,期末', f'B{SET["tm"]}')
    b = lambda k: f'$B${SET[k]}'
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('截止', f'=IF(ISNUMBER({b("asof")}),INT({b("asof")}),TODAY())', DATE),
               ('默认账期', f'=IF(ISNUMBER({b("term")}),{b("term")},3)', INT),
               ('默认质保期', f'=IF(ISNUMBER({b("wy")}),{b("wy")},12)', INT)]
    for k in RATIO_KEYS:
        helpers.append((k, f'={pct(b(k))}', PCT1))
    t = tr(b('cyc'))
    helpers += [('默认周期', f'=IF({t}="月付",1,IF({t}="半年付",6,IF({t}="年付",12,3)))', INT),
                ('默认期初', f'=IF({tr(b("tm"))}="期初",1,0)', INT),
                ('提醒天数', f'=IF(N({b("warn")})>0,{b("warn")},30)', INT),
                ('默认提成', f'=IF(ISNUMBER({b("tc")}),{pct(b("tc"))},0.5)', PCT1)]
    assert len(helpers) == len(HELPER_NAMES)
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # 开票公司
    heads(ws, 4, COc['name'], ['简称★', '全称（发票上的名称）', '纳税人类型', '销售安装税率', '维保税率', '配件税率', '配件税费率\n（算提成扣的）',
                               '备注', '提示'], height=36)
    for i in range(CO0, CO1 + 1):
        p = COMPANIES[i - CO0] if i - CO0 < len(COMPANIES) else (None,) * 8
        for k, v in zip(['name', 'full', 'ttype', 'r1', 'r2', 'r3', 'pr', 'note'], p):
            c = inp(ws, i, COc[k], v, RATE if k in ('r1', 'r2', 'r3', 'pr') else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{COc["name"]}{i}'
        rates = [f'{COc[k]}{i}' for k in ('r1', 'r2', 'r3', 'pr')]
        auto(ws, i, COc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${COc["name"]}${CO0}:${COc["name"]}${CO1},{esc(a)})>1', '简称重复'),
            (f'{tr(COc["ttype"] + str(i))}=""', '注意：纳税人类型没选'),
            (f'OR({",".join(f"AND({x}<>{chr(34)}{chr(34)},NOT(ISNUMBER({x})))" for x in rates)})', '税率要填数字（13% 这样）'),
            (f'OR({",".join(f"AND(ISNUMBER({x}),{x}>=1)" for x in rates)})', '税率填 13% 这样（填了 13 会当成 1300%）'),
            (f'AND({tr(COc["ttype"] + str(i))}<>"待确认",OR({",".join(f"{x}={chr(34)}{chr(34)}" for x in rates[:3])}))',
             '注意：有税率没填（合同、收费单要自己填税率）'),
            (f'{tr(COc["full"] + str(i))}=""', '注意：全称没填（贴发票时认不出是哪家公司开的、收的）'),
        ], empty_if=f'{a}=""'))
        ws.row_dimensions[i].height = 30
    dv(ws, ','.join(TAX_TYPES), f'{COc["ttype"]}{CO0}:{COc["ttype"]}{CO1}')
    dv(ws, RATE_TXT, f'{COc["r1"]}{CO0}:{COc["r3"]}{CO1}', stop=False)
    dv(ws, '15%,10%', f'{COc["pr"]}{CO0}:{COc["pr"]}{CO1}', stop=False)
    tip_rules(ws, COc['tip'], CO0, CO1)
    own = JH['own']
    for i in range(CO0, CO1 + 1):             # 所属公司 dropdown list (companies + 个人)
        helper(ws, i, own, f'=IF({COc["name"]}{i}="","",{COc["name"]}{i})', None)
    helper(ws, 10, own, '个人')
    # 资金账户
    heads(ws, 12, ACCc['name'], ['账户名称', '所属公司\n（开票公司或个人）', '类型', '期初余额（开账那天）', '账号', '备注', '当前余额\n（到截止日）', '提示'],
          height=36)
    zj = lambda k: rng(ZJ, ZJc[k], R0, ZJ1)
    for i in range(ACC0, ACC1 + 1):
        p = ACCOUNTS[i - ACC0] if i - ACC0 < len(ACCOUNTS) else (None,) * 6
        for k, v in zip(['name', 'co', 'type', 'open', 'no', 'note'], p):
            c = inp(ws, i, ACCc[k], v, MONEY if k == 'open' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND(N({ACCc["open"]}{i})+SUMIFS({zj("net")},{zj("acct_i")},{j},{zj("date_u")},"<="&截止)'
                                f'-SUMIFS({zj("net")},{zj("peer_i")},{j},{zj("date_u")},"<="&截止),2))', MONEY)
        coc = f'{ACCc["co"]}{i}'
        ac = JH['acc_co']
        helper(ws, i, ac, f'=IF(OR({a}="",{tr(coc)}="个人"),0,IFERROR(MATCH({esc(tr(coc))},公司,0),0))', INT)
        t_ = tr(f'{ACCc["type"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(ACC_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        helper(ws, i, JH['acc_type'], f'=IF({a}="",0,{chain})', INT)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:${ACCc["name"]}${ACC1},{esc(a)})>1', '账户名称重复（台帐只算在第一个）'),
            (f'AND({tr(coc)}<>"",{tr(coc)}<>"个人",{ac}{i}=0)', '所属公司不在开票公司表（选开票公司的简称，或者「个人」）'),
            (f'{t_}=""', '注意：类型没选（算货币资金）'),
            (f'{JH["acc_type"]}{i}=0', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'{tr(coc)}=""', '注意：所属公司没选（资金汇总分不到公司）'),
            (f'AND({ACCc["open"]}{i}<>"",NOT(ISNUMBER({ACCc["open"]}{i})))', '期初余额要填数字'),
        ], empty_if=f'{a}=""'))
    helper(ws, 12, JH['acc_co'], '公司序')
    helper(ws, 12, JH['acc_type'], '类型码')
    dv(ws, '=L_所属', f'{ACCc["co"]}{ACC0}:{ACCc["co"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # 人员
    heads(ws, RY0 - 1, RYc['name'], ['姓名', '岗位', '提成比例\n（空＝默认）', '电话', '备注', '提示'], height=36)
    helper(ws, RY0 - 1, JH['ry_tc'], '提成比例(用)')
    for i in range(RY0, RY1 + 1):
        p = PEOPLE[i - RY0] if i - RY0 < len(PEOPLE) else (None,) * 5
        for k, v in zip(['name', 'role', 'tc', 'phone', 'note'], p):
            c = inp(ws, i, RYc[k], v, PCT1 if k == 'tc' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{RYc["name"]}{i}'
        tcc = f'{RYc["tc"]}{i}'
        helper(ws, i, JH['ry_tc'], f'=IF(ISNUMBER({tcc}),{pct(tcc)},默认提成)', PCT1)
        auto(ws, i, RYc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${RYc["name"]}${RY0}:${RYc["name"]}${RY1},{esc(a)})>1', '姓名重复（只认第一个）'),
            (f'AND({tr(tcc)}<>"",NOT(ISNUMBER({tcc})))', '提成比例要填数字（50% 这样）'),
            (f'AND({tr(RYc["role"] + str(i))}<>"",ISERROR(FIND({tr(RYc["role"] + str(i))},"{",".join(ROLES)}")))', '注意：岗位不是常用的那几种'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(ROLES), f'{RYc["role"]}{RY0}:{RYc["role"]}{RY1}', stop=False)
    tip_rules(ws, RYc['tip'], RY0, RY1)
    # 收支类别
    heads(ws, 4, CATc['name'], ['收支类别', '类型', '默认业务模块', '报表项目\n（进利润表、资产负债表哪一行）', '期初余额\n（往来款开账时的，填正数）',
                                '说明', '提示'], height=48)
    for k_, h_ in (('cat_type', '类型码'), ('cat_mod', '模块码'), ('cat_item', '报表项目码'), ('cat_sign', '期初方向')):
        helper(ws, 4, JH[k_], h_)
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 6
        for k, v in zip(['name', 'type', 'mod', 'item', 'open', 'note'], p):
            c = inp(ws, i, CATc[k], v, MONEY if k == 'open' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        t_ = tr(f'{CATc["type"]}{i}')
        chain = '0'
        for n_, tname in reversed(list(enumerate(CAT_TYPES, 1))):
            chain = f'IF({t_}="{tname}",{n_},{chain})'
        tc_ = f'{JH["cat_type"]}{i}'
        helper(ws, i, JH['cat_type'], f'=IF({a}="",0,{chain})', INT)
        helper(ws, i, JH['cat_mod'], f'={mod_index(CATc["mod"] + str(i))}', INT)
        it = tr(f'{CATc["item"]}{i}')
        chain = '0'
        for nm_, cd_ in reversed(list(ITEMS.items())):
            chain = f'IF({it}="{nm_}",{cd_},{chain})'
        ok3 = '+'.join(f'({chain}={x})' for x in ITEM_OK[3])
        ok4 = '+'.join(f'({chain}={x})' for x in ITEM_OK[4])
        ok6 = '+'.join(f'({chain}={x})' for x in ITEM_OK[6])
        ic = f'{JH["cat_item"]}{i}'
        helper(ws, i, JH['cat_item'], (f'=IF({a}="",0,IF({tc_}=3,IF({ok3}>0,{chain},0),IF({tc_}=4,IF({ok4}>0,{chain},0),'
                                       f'IF({tc_}=6,IF({ok6}>0,{chain},0),0))))'), INT)
        helper(ws, i, JH['cat_sign'], f'=IF({ic}=21,1,IF({ic}=0,1,-1))', INT)
        oc = f'{CATc["open"]}{i}'
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:${CATc["name"]}${CAT1},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{tc_}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({tr(CATc["mod"] + str(i))}<>"",{JH["cat_mod"]}{i}=0)', '默认业务模块只选 销售安装、维修保养、配件、公共'),
            (f'AND({tc_}=3,{ic}=0)', '费用要选报表项目（' + ITEM_TXT[3].replace(',', '、') + '）'),
            (f'AND({tc_}=4,{ic}=0)', '其他收入要选报表项目（' + ITEM_TXT[4].replace(',', '、') + '）'),
            (f'AND({tc_}=6,{ic}=0)', '往来款要选报表项目（' + ITEM_TXT[6].replace(',', '、') + '）'),
            (f'AND({tr(oc)}<>"",NOT(ISNUMBER({oc})))', '期初余额要填数字'),
            (f'AND(N({oc})<>0,{tc_}<>6)', '注意：只有往来款类别才填期初余额（这个不算）'),
            (f'AND({it}<>"",OR({tc_}=1,{tc_}=2,{tc_}=5,{tc_}=7))', '注意：这个类型不用报表项目'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(MODS), f'{CATc["mod"]}{CAT0}:{CATc["mod"]}{CAT1}')
    dv(ws, ITEM_ALL, f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for c in [HC] + list(JH.values()):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 客户、供应商
def _pt(ws, kind):
    kh = kind == 'kh'
    C = PTc
    r1 = KH1 if kh else GY1
    who = '客户' if kh else '供应商'
    heads_ = dict(PT_SPEC)
    heads_.update({'name': f'{who}名称（简称）★',
                   'open': '期初应收\n（开账时欠我们的）' if kh else '期初应付\n（开账时我们欠他的）',
                   'inv0': '期初未开票\n（开账前的、票还没开）' if kh else '期初未收票\n（开账前的、票还没来）',
                   'bal': '当前应收\n（到截止日）' if kh else '当前应付\n（到截止日）',
                   'od': '其中逾期\n（过了账期没收）' if kh else '其中到期没付\n（过了账期）',
                   'ret': '质保金未收' if kh else '质保金未付',
                   'ninv': '未开票\n（负数＝多开了）' if kh else '未收票\n（负数＝多收了）'})
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · {who}（录入本）', C['tip'])
    note(ws, (f'一个{who}一行，名称用平常记账的简称（合同、收费单、{"检验检测费、" if kh else ""}资金台帐都用它）。开票名称＝发票上的全称：贴进来的'
              f'{"销项" if kh else "进项"}发票按{"购方" if kh else "销方"}名称对{who}，先对开票名称、再对简称、再看全称里有没有简称。'
              f'要发票：要{"开票" if kh else "票"}的空着或选「是」，不要的选「否」——合同、{"收费单" if kh else "配件单"}的「要发票」空着就按这里，'
              f'不要发票的不进发票跟踪、发票汇总。账期（月）空着＝【基础资料】的默认账期（3 个月）。'
              f'期初{"应收" if kh else "应付"}、期初{"未开票" if kh else "未收票"}＝开账那天的数。右边灰格是到截止日期的'
              f'{"应收" if kh else "应付"}（含{"向客户收" if kh else "付检测单位"}的检验检测费）、逾期、质保金、{"未开票" if kh else "未收票"}（自动）。'),
         C['tip'], height=64)
    ws.freeze_panes = 'B4'
    for k, h in PT_SPEC:
        head(ws, 3, C[k], heads_[k], helper=k in PT_HIDDEN)
    ws.row_dimensions[3].height = 44
    widths(ws, {'A': 16, 'B': 30, 'C': 10, 'D': 9, 'E': 14, 'F': 14, 'G': 10, 'H': 13, 'I': 18, 'J': 14, 'K': 14, 'L': 13, 'M': 14,
                'N': 34})
    for r in range(R0, r1 + 1):
        for k in PT_INPUT:
            inp(ws, r, C[k], None, MONEY if k in ('open', 'inv0') else None)
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    if kh:
        cons = [(XA, XAc, XA1), (WB, WBc, WB1)]
        T, Tc, T1, pk, money = SF, SFc, SF1, 'cus_i', 'recv'
        stand = lambda: f'{S(SF, SFc, "lt", SF1)},0'
        F, Fc, F1 = XX, FPc, XX1
        jamt, jdue = 'rec_u', 'cdue'
    else:
        cons = [(CA, CAc, CA1)]
        T, Tc, T1, pk, money = PJ, PJc, PJ1, 'sup_i', 'paid'
        stand = lambda: f'{S(PJ, PJc, "lk", PJ1)},""'
        F, Fc, F1 = JX, FPc, JX1
        jamt, jdue = 'pay_u', 'sdue'
    sd = 1 if kh else 2
    tz = lambda k: S(TZ, TZc, k, TZ1)
    zj = lambda k: S(ZJ, ZJc, k, ZJ1)
    jy = lambda k: S(JY, JYc, k, JY1)
    for r in range(R0, r1 + 1):
        n, i = f'{C["name"]}{r}', r - R0 + 1
        c = lambda k: f'{C[k]}{r}'
        con_sum = lambda col_, extra='': '+'.join(f'SUMIFS({S(sh, CC, col_, R1)},{S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1{extra})'
                                                  for sh, CC, R1 in cons)
        con_need = lambda col_: '+'.join(f'SUMIFS({S(sh, CC, col_, R1)},{S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1,'
                                         f'{S(sh, CC, "need_u", R1)},1)' for sh, CC, R1 in cons)
        tsum = f'{S(T, Tc, "amt_u", T1)},{S(T, Tc, pk, T1)},{i},{S(T, Tc, "ok", T1)},1'
        tzsum = f'{tz("amt_u")},{tz("pi")},{i},{tz("sd")},{sd},{tz("ok")},1'
        jsum = f'{jy(jamt)},{jy(pk)},{i},{jy("ok")},1'
        recv = f'SUMIFS({zj(money)},{zj(pk)},{i},{zj("date_u")},"<="&截止)'
        bal = (f'N({c("open")})+{con_sum("billed")}-({con_sum("ocu")})+SUMIFS({tsum},{stand()},{S(T, Tc, "date_u", T1)},"<="&截止)'
               f'+SUMIFS({tzsum},{tz("ink")},0,{tz("date_u")},"<="&截止)+SUMIFS({jsum},{jy("date_u")},"<="&截止)-{recv}')
        due = (f'IF(EDATE(开账日-1,{c("term_u")})<=截止,N({c("open")}),0)+{con_sum("ownd")}+SUMIFS({tsum},{S(T, Tc, "due", T1)},"<="&截止)'
               f'+SUMIFS({tzsum},{tz("due")},"<="&截止)+SUMIFS({jsum},{jy(jdue)},"<="&截止)-{recv}')
        ninv = (f'N({c("inv0")})+{con_need("billed")}-({con_need("ocu")})+SUMIFS({tsum},{stand()},{S(T, Tc, "need_u", T1)},1,'
                f'{S(T, Tc, "date_u", T1)},"<="&截止)'
                f'+SUMIFS({tzsum},{tz("ink")},0,{tz("need_u")},1,{tz("date_u")},"<="&截止)'
                f'-SUMIFS({S(F, Fc, "total", F1)},{S(F, Fc, "party_i", F1)},{i},{S(F, Fc, "use", F1)},1,{S(F, Fc, "date_u", F1)},"<="&截止)')
        auto(ws, r, C['bal'], f'=IF({n}="","",ROUND({bal},2))', MONEY)
        auto(ws, r, C['od'], f'=IF({n}="","",ROUND(MAX(0,{due}),2))', MONEY)
        sh0, CC0, R10 = cons[0]                    # 质保金 only on 销售安装 / 采购 contracts
        auto(ws, r, C['ret'], f'=IF({n}="","",SUMIFS({S(sh0, CC0, "retl", R10)},{S(sh0, CC0, pk, R10)},{i},{S(sh0, CC0, "ok", R10)},1))', MONEY)
        auto(ws, r, C['ninv'], f'=IF({n}="","",ROUND({ninv},2))', MONEY)
        helper(ws, r, C['nm_u'], f'=IF({n}="","",IF({tr(c("inv_name"))}="",{tr(n)},{tr(c("inv_name"))}))', None)
        helper(ws, r, C['need_u'], f'=IF({tr(c("need"))}="否",0,1)', INT)
        helper(ws, r, C['term_u'], f'=IF(ISNUMBER({c("term")}),{c("term")},默认账期)', INT)
        helper(ws, r, C['len'], f'=LEN({tr(n)})', INT)
        ncon = '+'.join(f'COUNTIFS({S(sh, CC, pk, R1)},{i},{S(sh, CC, "ok", R1)},1)' for sh, CC, R1 in cons)
        helper(ws, r, C['ncon'], f'=IF({n}="",0,{ncon})', INT)
        one = ''
        for sh, CC, R1 in reversed(cons):
            hit = f'LOOKUP(2,1/(({S(sh, CC, pk, R1)}={i})*({S(sh, CC, "ok", R1)}=1)),{S(sh, CC, "no", R1)})'
            one = f'IFERROR({hit}&"",{one or chr(34) + chr(34)})'
        helper(ws, r, C['con1'], f'=IF({c("ncon")}<>1,"",{one})', None)
        if kh:
            helper(ws, r, C['nwb'], f'=IF({n}="",0,COUNTIFS({S(WB, WBc, "cus_i", WB1)},{i},{S(WB, WBc, "ok", WB1)},1))', INT)
            hit = f'LOOKUP(2,1/(({S(WB, WBc, "cus_i", WB1)}={i})*({S(WB, WBc, "ok", WB1)}=1)),{S(WB, WBc, "no", WB1)})'
            helper(ws, r, C['wb1'], f'=IF({c("nwb")}<>1,"",IFERROR({hit}&"",""))', None)
        else:
            helper(ws, r, C['nwb'], 0, INT)
            helper(ws, r, C['wb1'], '', None)
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
        auto(ws, r, C['tip'], codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF({rr("name")},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'AND({c("inv_name")}<>"",COUNTIF({rr("nm_u")},{esc(c("nm_u"))})>1)', f'注意：开票名称跟别的{who}一样（发票只认第一个）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({c("inv_name")}="",LEN({tr(n)})<2)', '注意：名称只有一个字，发票的全称可能对错（填开票名称就不会）'),
            (f'AND(N({c("open")})=0,{con_sum("ocu")}<>0)',
             f'注意：合同填了开账时未{"收" if kh else "付"}，这里的期初{"应收" if kh else "应付"}却是 0（期初要填总数，含合同上的）'),
            (f'ABS({con_sum("ocu")})>ABS(N({c("open")}))+0.005',
             f'注意：合同的开账时未{"收" if kh else "付"}加起来比期初{"应收" if kh else "应付"}还多（期初要填总数，含合同上的）'),
            (f'ABS({con_sum("oiu")})>ABS(N({c("inv0")}))+0.005',
             f'注意：合同的开账时未{"开票" if kh else "收票"}加起来比期初未{"开票" if kh else "收票"}还多'),
        ], empty_if=f'{n}=""'))
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    tip_rules(ws, C['tip'], R0, r1)
    for k in PT_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    ws.auto_filter.ref = f'A3:{C["tip"]}{r1}'
    print_to_last(ws, [C['name']], C['len'], C['tip'], r1)


# ===================================================================== 资金台帐
def _zj(ws):
    C = ZJc
    last = list_sheet(ws, ZJ_SPEC, C, ZJ_INPUT, ZJ_HIDDEN, ZJ1, f'{CO} · 资金台帐（所有账户收支混合登记，一笔一行；她的银行存款日记账、承兑汇票日记账）',
                      '每一笔钱记一行：日期、账户（空着＝【基础资料】第一个账户）、摘要、收入或支出（一行只填一边），余额自动接着算（这个账户记到这一行）。'
                      '收客户的钱填「客户」，付供应商的钱填「供应商」；收支类别（淡绿）自动带：填了客户＝收客户款、填了供应商＝付供应商款、填了对方账户＝'
                      '内部转账，别的（工资、房租、税费、往来款、付维保提成…）从下拉选。关联单号填合同号（或收费单号、配件单号、检验单号）：钱就记在那个合同上；'
                      '这家只有一个合同的自动带（淡绿，可改）；空着＝只冲这家的总欠款。费用填了销售安装或维保合同号＝这笔费用算进那个合同（项目损益），'
                      '营业成本类的项目费用要等项目验收才算成本。经手人、发票收到日期照她的日记账填。承兑汇票：收到客户的承兑记承兑汇票账户的收入，'
                      '填票据号和到期日；背书给供应商记那个账户的支出、填同一个票据号；贴现、到期托收记内部转账到银行（贴现利息另一行记支出）。'
                      '客户退款记支出、供应商退款记收入，照样填客户、供应商。账户之间倒钱：转出的账户记一行支出，「对方账户」选转进去的账户，不用记两行。'
                      '不要在中间插行，在下面空行接着填。',
                      {'date': 16, 'acct': 14, 'memo': 24, 'inc': 13, 'out': 13, 'bal': 14, 'cus': 14, 'sup': 14, 'cat': 13, 'ref': 15,
                       'mod': 10, 'peer': 13, 'hand': 9, 'fdate': 16, 'bill': 14, 'bdue': 16, 'note': 16, 'tip': 44},
                      'D4', TAB_BLUE, note_h=104,
                      fmts={'date': DATE_CN, 'inc': MONEY, 'out': MONEY, 'fdate': DATE_CN, 'bdue': DATE_CN, 'bill': '@'})
    S_ = lambda k: f'${C[k]}${R0}:${C[k]}${ZJ1}'
    for r in range(R0, ZJ1 + 1):
        c = lambda k: f'{C[k]}{r}'
        calc_cell(ws, r, C['cat'], f'=IF({tr(c("peer"))}<>"","内部转账",IF({tr(c("cus"))}<>"","收客户款",IF({tr(c("sup"))}<>"","付供应商款","")))',
                  GEN)
        calc_cell(ws, r, C['ref'], (f'=IF(AND({c("ct")}=1,{c("cus_i")}>0),IF(INDEX(客户合同数,{c("cus_i")})=1,INDEX(客户唯一合同,{c("cus_i")}),""),'
                                    f'IF(AND({c("ct")}=2,{c("sup_i")}>0),IF(INDEX(供应商合同数,{c("sup_i")})=1,'
                                    f'INDEX(供应商唯一合同,{c("sup_i")}),""),""))'), GEN)
        calc_cell(ws, r, C['mod'], (f'=IF({c("imod")}>0,{mod_name(c("imod"))},IF({c("fa")}>0,{mod_name(c("fa"))},'
                                    f'IF({c("cat_i")}>0,INDEX(类别模块,{c("cat_i")})&"","")))'), GEN)
        pi = f'IF({tr(c("peer"))}="",0,IFERROR(MATCH({esc(tr(c("peer")))},账户,0),0))'
        key = c('key')
        ct = c('ct')
        q1 = f'=IF({ct}=1,{pos(key, "销售合同键")},IF({ct}=2,{pos(key, "采购合同键")},0))'
        q2 = f'=IF({ct}=1,{pos(key, "维保合同键")},IF({ct}=2,{pos(key, "配件单键")},0))'
        q3 = f'=IF({ct}=1,{pos(key, "收费单键")},IF({ct}=2,{pos(key, "检验键")},0))'
        q4 = f'=IF({ct}=1,{pos(key, "检验键")},0)'
        qa = (c('q1'), c('q2'), c('q3'), c('q4'))
        att = lambda a: (f'IF({ct}=1,{item_attr(1, qa, a)},IF({ct}=2,{item_attr(2, qa[:3], a)},'
                         f'{chr(34) * 2 if a == "ik" else 0}))')
        p1, p2 = pos(key, '销售合同键'), pos(key, '维保合同键')
        fa = (f'=IF(OR({ct}=3,{ct}=4),IF(AND({p1}>0,INDEX(销售合同有效,MAX(1,{p1}))=1),1,IF(AND({p2}>0,INDEX(维保合同有效,MAX(1,{p2}))=1),2,0)),0)')
        ok, net, peer = c('ok'), c('net'), c('peer_i')
        fa_, fp_, ic, mi = c('fa'), c('fp'), c('ic'), c('mod_i')
        lc_cost = f'IF({fa_}=1,8,IF({mi}=1,8,IF({mi}=2,9,IF({mi}=3,10,13))))'
        lc_exp = 'IF({0}=1,{1},IF({0}=2,15,IF({0}=3,16,IF({0}=4,17,IF({0}=5,18,IF({0}=6,20,IF({0}=7,21,17)))))))'.format(ic, lc_cost)
        f = {
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            'acct_i': f'=IF({tr(c("acct"))}="",IF(INDEX(账户,1)<>"",1,0),IFERROR(MATCH({esc(tr(c("acct")))},账户,0),0))',
            'aco': f'=IF({c("acct_i")}=0,0,INDEX(账户公司序,{c("acct_i")}))',
            'atp': f'=IF({c("acct_i")}=0,0,INDEX(账户类型码,{c("acct_i")}))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'sup_i': '=' + idx(c('sup'), '供应商'),
            'cat_i': '=' + idx(c('cat'), '类别'),
            'ct': f'=IF({c("cat_i")}=0,0,INDEX(类别类型码,{c("cat_i")}))',
            'ic': f'=IF({c("cat_i")}=0,0,INDEX(类别报表项目码,{c("cat_i")}))',
            'peer_i': f'=IF({pi}={c("acct_i")},0,{pi})',
            'key': '=' + key_of(c('ref')),
            'q1': q1, 'q2': q2, 'q3': q3, 'q4': q4,
            'ipi': '=' + att('pi'),
            'ik': f'=IF(AND({c("ipi")}>0,{c("ipi")}=IF({ct}=1,{c("cus_i")},{c("sup_i")})),{att("ik")},"")',
            'imod': f'=IF({c("ik")}="",0,{att("mod")})',
            'isd': f'=IF({c("ik")}="",0,{ct})',
            'islot': f'=IF({c("ik")}="",0,{att("islot")})',
            'fa': fa,
            'fp': f'=IF({fa_}=1,{p1},IF({fa_}=2,{p2},0))',
            'mod_i': '=' + mod_index(c('mod')),
            'ok': f'=IF(AND({c("date_u")}>=开账日,{c("acct_i")}>0,OR(N({c("inc")})<>0,N({c("out")})<>0)),1,0)',
            'net': f'=IF({ok}=1,N({c("inc")})-N({c("out")}),0)',
            'recv': f'=IF(AND({ct}=1,{c("cus_i")}>0,{peer}=0),{net},0)',
            'paid': f'=IF(AND({ct}=2,{c("sup_i")}>0,{peer}=0),-{net},0)',
            'exp': f'=IF(AND({ct}=3,{peer}=0),-{net},0)',
            'slot': (f'=IF(OR({ok}=0,{peer}>0),0,IF({c("ik")}<>"",{att("slot")},IF({fa_}=1,INDEX(销售合同项目首行,{fp_}),'
                     f'IF({fa_}=2,{N_XA}+{fp_},0))))'),
            'pc': f'=IF({fa_}=1,INDEX(销售合同项目确认日,{fp_}),0)',
            'lc': f'=IF(OR({ok}=0,{peer}>0),0,IF({ct}=3,{lc_exp},IF({ct}=4,IF({ic}=11,6,IF({ic}=5,18,19)),0)))',
            'dfr': f'=IF(AND({c("lc")}=8,{fa_}=1),1,0)',
            'pa': f'=IF({c("lc")}=0,0,IF(OR({ct}=3,{c("lc")}=18),-{net},{net}))',
            'rd': f'=IF({c("lc")}=0,0,IF({c("dfr")}=1,IF({c("pc")}=0,0,MAX({c("date_u")},{c("pc")})),{c("date_u")}))',
            'dq': (f'=IF(AND({ok}=1,{peer}=0,OR({ct}=0,{ct}=5,AND({ct}=1,{c("cus_i")}=0),AND({ct}=2,{c("sup_i")}=0))),-{net},0)'),
            'wl': f'=IF(AND({ok}=1,{peer}=0,{ct}=6),-{net},0)',
            'tp': f'=IF(AND({ok}=1,{peer}=0,{ct}=7),-{net},0)',
            'hand_i': '=' + idx(c('hand'), '人员'),
            'bk': '=' + key_of(c('bill')),
            'bf': (f'=IF(AND({ok}=1,{c("atp")}=6,{c("bk")}<>"",{net}>0,{peer}=0),IF(COUNTIFS(${C["bk"]}$3:{C["bk"]}{r - 1},{esc(c("bk"))},'
                   f'${C["bf"]}$3:{C["bf"]}{r - 1},1)=0,1,0),0)'),
            'bkf': f'=IF({c("bf")}=1,{c("bk")},"")',
            'bno': f'=IF({c("bf")}=1,COUNTIF(${C["bf"]}${R0}:{C["bf"]}{r},1),0)',
            'bid': f'=IF(OR({ok}=0,{c("bk")}="",{c("atp")}<>6),0,IFERROR(INDEX({S_("bno")},MATCH({esc(c("bk"))},{S_("bkf")},0)),0))',
            'rn': f'=IF({ok}=1,ROW(),0)',
        }
        g, h, j = tr(c('cus')), tr(c('sup')), tr(c('peer'))
        f['tip'] = codechain(datechk(c('date'), c('date_u'), '没填日期', '（开账以前的，不算：开账那天的余额填在【基础资料】账户的期初余额）') + [
            (f'AND({tr(c("acct"))}<>"",{c("acct_i")}=0)', '账户不在【基础资料】的账户表'),
            (f'{c("acct_i")}=0', '【基础资料】还没有账户'),
            (f'AND(N({c("inc")})<>0,N({c("out")})<>0)', '一行只填收入或支出一边'),
            (f'AND(N({c("inc")})=0,N({c("out")})=0)', '没填金额'),
            (f'AND({j}<>"",{c("peer_i")}=0)', '对方账户不对（不在账户表，或者跟本账户一样）'),
            (f'{tr(c("cat"))}=""', '收支类别没选（工资、房租、税费…从下拉选）'),
            (f'{c("cat_i")}=0', '收支类别不在【基础资料】的收支类别表'),
            (f'AND({ct}=5,{c("peer_i")}=0)', '内部转账要选对方账户'),
            (f'AND({c("peer_i")}>0,{ct}<>5)', '填了对方账户的，收支类别要选内部转账'),
            (f'AND({ct}=5,OR({g}<>"",{h}<>""))', '内部转账不要填客户、供应商'),
            (f'AND({g}<>"",{h}<>"")', '客户、供应商只填一个'),
            (f'AND({ct}=1,{g}="")', '收客户款要填客户'),
            (f'AND({ct}=2,{h}="")', '付供应商款要填供应商'),
            (f'AND({g}<>"",{c("cus_i")}=0)', '客户不在【客户】表（应收没有冲）'),
            (f'AND({h}<>"",{c("sup_i")}=0)', '供应商不在【供应商】表（应付没有冲）'),
            (f'AND({ct}=1,{h}<>"")', '收客户款填了供应商：类别选错了？'),
            (f'AND({ct}=2,{g}<>"")', '付供应商款填了客户：类别选错了？'),
            (f'AND({c("key")}<>"",{c("ipi")}>0,{c("ik")}="")', '关联单号是别的单位的合同（单）：这笔钱没记在合同上'),
            (f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件、公共'),
            (optdate(c('fdate')), '发票收到日期不对'),
            (optdate(c('bdue')), '票据到期日不对'),
            (f'AND({c("key")}<>"",OR({ct}=1,{ct}=2),{c("ik")}="")', '注意：关联单号找不到（这笔钱只冲这家的总欠款，合同上看不到）'),
            (f'AND({c("key")}<>"",OR({ct}=3,{ct}=4),{fa_}=0)', '注意：关联单号找不到销售安装或维保合同（这笔不算进合同）'),
            (f'AND({c("key")}<>"",OR({ct}=5,{ct}=6,{ct}=7))', '注意：内部转账、往来款、付提成不用填关联单号'),
            (f'AND({ct}=1,{c("key")}="",{c("cus_i")}>0,INDEX(客户合同数,MAX(1,{c("cus_i")}))>1)',
             '注意：这个客户有几个合同，关联单号填合同号，合同上才看得到这笔钱'),
            (f'AND({ct}=2,{c("key")}="",{c("sup_i")}>0,INDEX(供应商合同数,MAX(1,{c("sup_i")}))>1)',
             '注意：这个供应商有几个合同，关联单号填合同号，合同上才看得到这笔钱'),
            (f'AND({ct}=3,{c("mod_i")}=0)', '注意：费用没分业务模块（模块汇总算在「没分模块」）'),
            (f'AND(OR({ct}=3,{ct}=4,{ct}=6),{c("cat_i")}>0,{ic}=0)', '注意：这个收支类别没设报表项目（费用算管理费用、收入算营业外收入）'),
            (f'AND({ct}=7,{c("hand_i")}=0)', '注意：付提成的经手人要填维保人（人员表里的），每人的提成才对得上'),
            (f'AND({tr(c("bill"))}<>"",{c("atp")}<>6)', '注意：票据号只有承兑汇票账户才用'),
            (f'AND({ok}=1,{c("atp")}=6,{net}>0,{peer}=0,{c("bk")}="")', '注意：承兑汇票收进来没填票据号（【承兑汇票】表追不到这张票）'),
            (f'AND({ok}=1,{c("atp")}=6,{c("bk")}<>"",{c("bid")}=0)', '注意：这个票据号前面没有收进来过（【承兑汇票】表对不上）'),
        ], empty_if=(f'AND({c("date")}="",{tr(c("acct"))}="",{c("memo")}="",N({c("inc")})=0,N({c("out")})=0,{g}="",{h}="",{j}="",'
                     f'{tr(c("ref"))}="")'))
        f['err'] = err_flag(c('tip'))
        put(ws, r, C, f, ZJ_HIDDEN, {'date_u': DATE, 'net': MONEY, 'recv': MONEY, 'paid': MONEY, 'exp': MONEY, 'key': None, 'ik': None,
                                     'pa': MONEY, 'dq': MONEY, 'wl': MONEY, 'tp': MONEY, 'rd': DATE, 'pc': DATE, 'bk': None, 'bkf': None})
        a = c('acct_i')
        auto(ws, r, C['bal'], (f'=IF({ok}=0,"",ROUND(N(INDEX(账户期初,{a}))+SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["acct_i"]}${R0}:'
                               f'{C["acct_i"]}{r},{a})-SUMIFS(${C["net"]}${R0}:{C["net"]}{r},${C["peer_i"]}${R0}:{C["peer_i"]}{r},{a}),2))'), MONEY)
    finish(ws, C, ZJ_HIDDEN, C['tip'], ZJ1, last)
    print_to_last(ws, [C['date'], C['memo'], C['inc'], C['out']], C['err'], last, ZJ1)
    dv(ws, '=L_账户', f'{C["acct"]}{R0}:{C["acct"]}{ZJ1}')
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{ZJ1}', warn=True)
    dv(ws, '=L_供应商', f'{C["sup"]}{R0}:{C["sup"]}{ZJ1}', warn=True)
    dv(ws, '=L_类别', f'{C["cat"]}{R0}:{C["cat"]}{ZJ1}', warn=True)
    dv(ws, ','.join(MODS), f'{C["mod"]}{R0}:{C["mod"]}{ZJ1}')
    dv(ws, '=L_账户', f'{C["peer"]}{R0}:{C["peer"]}{ZJ1}')
    dv(ws, '=L_人员', f'{C["hand"]}{R0}:{C["hand"]}{ZJ1}', stop=False)


# ===================================================================== 销售安装合同 / 采购合同（五个付款节点）
def _ms_contract(ws, kind):
    xa = kind == 'xa'
    C = XAc if xa else CAc
    spec, inputs, calcs, hidden = (XA_SPEC, XA_INPUT, XA_CALC, XA_HIDDEN) if xa else (CA_SPEC, CA_INPUT, CA_CALC, CA_HIDDEN)
    r1 = XA1 if xa else CA1
    pk, plist, pname = ('cus', '客户', 'cus_i') if xa else ('sup', '供应商', 'sup_i')
    sh_title = (f'{CO} · 销售安装合同（一份合同一行；设备合同、安装合同分开登，同一个项目填一样的项目名称）' if xa else
                f'{CO} · 采购合同（一份合同一行：电梯设备（厂家）、外包安装、配件框架协议…）')
    note_text = ('跟客户签一份合同登一行：合同号、签订日期、客户、开票公司（空着＝第一家）、合同类型（设备＋安装／设备／安装）、项目名称（同一个项目的设备合同、'
                 '安装合同填一样的，项目损益按项目名称合在一起）、合同金额；补充／变更协议的金额填「变更金额」，结算金额空着＝合同金额＋变更金额。'
                 '收款分五个节点：预付款（签订日期）、排产款（排产日期）、到货款（到货日期）、验收款（验收日期）、质保金（验收日期＋质保期）；比例（淡绿）按'
                 '【基础资料】带出来，可以改，验收款＝结算金额－其他四个。到了日期就把日期填上，那个节点的钱就算应收，过了账期（空着按客户，默认 3 个月）没收就算逾期。'
                 '收入确认日期（淡绿）＝验收日期（设备合同没验收日期的＝到货日期），可以改：一个项目的合同都有收入确认日期了，最晚那天整个项目算收入和成本'
                 '（之前收的钱是预收、花的钱是在建项目成本）。右边自动：应收、已收（资金台帐关联单号填这个合同号的）、未收、逾期、已开票、未开票、质保金、'
                 '已确认收入和成本、最近开票和收款日期。开账以前签、开账时还没验收的项目，开账以前已经花了的成本填「开账前已发生成本」。' if xa else
                 '跟供应商签的合同登一行：合同号、签订日期、供应商、签约公司（空着＝第一家）、给哪个合同买的（关联合同号：销售安装合同号＝这个项目的成本，'
                 '等项目验收才算成本；维保合同号＝那个维保合同的成本）、合同金额；变更协议的金额填「变更金额」，结算金额空着＝合同金额＋变更金额。'
                 '付款分五个节点：预付款（定金，签订日期）、排产款（排产日期）、到货款（货款，到货日期）、验收款（验收日期）、质保金（验收＋质保期）；比例（淡绿）'
                 '按【基础资料】（定金 5%、排产 25%、货款 70%），可以改。到了日期填上，那个节点就算应付，过了账期（空着按供应商）没付就算到期没付。'
                 '配件框架协议（按单结算的）：合同金额填 0、比例清空，每次送货在【配件单】填这个采购合同号。'
                 '右边自动：应付、已付（资金台帐关联单号填这个合同号的）、未付、已收票、未收票、质保金、合同余额（合同还没付）、最近付款和收票日期。')
    w = {'no': 14, 'date': 16, pk: 14, 'co': 9, 'amt': 13, 'chg': 12, 'settle': 13, 'rate': 7, 'need': 7, 'term': 8, 'p1': 8, 'p2': 7,
         'p3': 8, 'p4': 7, 'p5': 7, 'plan': 16, 'arr': 16, 'acc': 16, 'wy': 8, 'status': 8, 'note': 16, 'rd': 16, 'billed': 13,
         'bal': 13, 'od': 12, 'inv': 13, 'uninv': 12, 'ret': 11, 'retl': 11, 'left': 13, 'tip': 44, 'oc': 12, 'oi': 12, 'lastinv': 16}
    w.update({'xtype': 10, 'proj': 22, 'addr': 18, 'units': 7, 'recv': 13, 'cost': 13, 'gp': 13, 'conf': 16, 'pcost': 13, 'pcd': 16,
              'rin': 13, 'rcost': 13, 'lastrec': 16} if xa else
             {'mod': 9, 'xa': 14, 'content': 18, 'paid': 13, 'lastpay': 16})
    fm = {'date': DATE_CN, 'amt': MONEY, 'chg': MONEY, 'settle': MONEY, 'plan': DATE_CN, 'arr': DATE_CN, 'acc': DATE_CN, 'units': GEN,
          'term': GEN, 'wy': GEN, 'oc': MONEY, 'oi': MONEY, 'pcost': MONEY}
    last = list_sheet(ws, spec, C, inputs, hidden, r1, sh_title, note_text, w, 'D4', TAB_BLUE, note_h=104, fmts=fm)
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    own_ = lambda k: f'${C[k]}${R0}:${C[k]}${r1}'
    T, Tc, T1 = (SF, SFc, SF1) if xa else (PJ, PJc, PJ1)
    F, F1 = (XX, XX1) if xa else (JX, JX1)
    sd = 1 if xa else 2
    money = 'recv' if xa else 'paid'
    pre = ('销预付', '销排产', '销到货', '销验收', '销质保') if xa else ('采预付', '采排产', '采到货', '采验收', '采质保')
    for r in range(R0, r1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'{tr(c("no"))}<>""'
        if xa:
            calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0),"",IF(INDEX(公司税1,{c("co_i")})&""="","",INDEX(公司税1,{c("co_i")})))', RATE)
            calc_cell(ws, r, C['conf'], (f'=IF(NOT({used}),"",IF(ISNUMBER({c("acc")}),INT({c("acc")}),IF(AND({tr(c("xtype"))}="设备",'
                                         f'ISNUMBER({c("arr")})),INT({c("arr")}),"")))'), DATE_CN)
        else:
            calc_cell(ws, r, C['rate'], f'=IF({used},0.13,"")', RATE)
        for j, p in enumerate(('p1', 'p2', 'p3', 'p4', 'p5')):
            calc_cell(ws, r, C[p], f'=IF({used},{pre[j]},"")', PCT1)
        a = {j: c(f'a{j}') for j in NODES}
        d = {j: c(f'd{j}') for j in NODES}
        due_x = f'EDATE(截止,-{c("term_u")})'
        own = lambda x: f'IF({c("ok")}=0,0,{ms_own(a, d, x, "开账日")})'
        ext = lambda x: (f'IF({c("ok")}=0,0,SUMIFS({S(T, Tc, "amt_u", T1)},{S(T, Tc, "own", T1)},{esc(c("key"))},{S(T, Tc, "ok", T1)},1,'
                         f'{S(T, Tc, "date_u", T1)},"<="&{x})+SUMIFS({rng(TZ, TZc["amt_u"], R0, TZ1)},{rng(TZ, TZc["ik"], R0, TZ1)},'
                         f'{esc(c("key"))},{rng(TZ, TZc["sd"], R0, TZ1)},{sd},{rng(TZ, TZc["date_u"], R0, TZ1)},"<="&{x}))')
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${r1},0)={i},1,0))',
            'date_u': f'=IF(ISNUMBER({c("date")}),INT({c("date")}),0)',
            pname: '=' + idx(c(pk), plist),
            'co_i': f'=IF({tr(c("co"))}="",IF(INDEX(公司,1)<>"",1,0),{idx(c("co"), "公司")})',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': (f'=IF({c(pname)}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX({plist}要票,{c(pname)}))))'),
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},IF({c(pname)}=0,默认账期,INDEX({plist}账期,{c(pname)})))',
            'base': f'=IF(ISNUMBER({c("settle")}),{c("settle")},N({c("amt")})+N({c("chg")}))',
            'a1': f'=ROUND(N({c("amt")})*{pct(c("p1"))},2)',
            'a2': f'=ROUND(N({c("amt")})*{pct(c("p2"))},2)',
            'a3': f'=ROUND(N({c("amt")})*{pct(c("p3"))},2)',
            'a5': f'=ROUND({c("base")}*{pct(c("p5"))},2)',
            'a4': f'=ROUND({c("base")}-{c("a1")}-{c("a2")}-{c("a3")}-{c("a5")},2)',
            'd1': f'={c("date_u")}',
            'd2': f'=IF(ISNUMBER({c("plan")}),INT({c("plan")}),0)',
            'd3': f'=IF(ISNUMBER({c("arr")}),INT({c("arr")}),0)',
            'd4': f'=IF(ISNUMBER({c("acc")}),INT({c("acc")}),0)',
            'd5': f'=IF(OR({c("d4")}=0,{tr(c("status"))}="终止"),0,EDATE({c("d4")},IF(ISNUMBER({c("wy")}),{c("wy")},默认质保期)))',
            'pre': '=' + '+'.join(f'IF(AND({d[j]}>0,{d[j]}<开账日),{a[j]},0)' for j in (1, 2, 3, 4)),
            'ocu': f'=IF(AND({c("date_u")}>0,{c("date_u")}<开账日),N({c("oc")}),0)',
            'oiu': f'=IF(AND({c("date_u")}>0,{c("date_u")}<开账日),N({c("oi")}),0)',
            'own': f'={own("截止")}',
            'ownd': f'={own(due_x)}',
            'ext': f'={ext("截止")}',
            'extd': f'={ext(due_x)}',
        }
        if xa:
            f['dupx'] = f'=IF({c("key")}="",0,IF(ISNUMBER(MATCH({esc(c("key"))},维保合同键,0)),1,0))'
            f['ok'] = f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("dupx")}=0,{c("date_u")}>0,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)'
            ok = c('ok')
            pkc = c('pk')
            f.update({
                'pk': f'=IF({c("key")}="","",IF({tr(c("proj"))}="","C"&{c("key")},"P"&{key_of(c("proj"))}))',
                'pkv': f'=IF({ok}=1,{pkc},"")',
                'pf': f'=IF({ok}=0,0,IFERROR(MATCH({esc(pkc)},{own_("pkv")},0),0))',
                'e': f'=IF(ISNUMBER({c("conf")}),INT({c("conf")}),0)',
                'nmiss': f'=IF({ok}=0,0,COUNTIFS({own_("pkv")},{esc(pkc)},{own_("e")},0))',
                'pc': f'=IF(OR({ok}=0,{c("nmiss")}>0),0,_xlfn.MAXIFS({own_("e")},{own_("pkv")},{esc(pkc)}))',
                'gross': f'=IF({ok}=0,0,{ms_gross(a, d, "截止")})',
                'pcu': f'=IF(AND({ok}=1,{c("date_u")}<开账日,OR({c("pc")}=0,{c("pc")}>=开账日)),N({c("pcost")}),0)',
                'p_lc': f'=IF({c("pcu")}=0,0,8)',
                'p_rd': f'=IF({c("pcu")}=0,0,{c("pc")})',
                'p_slot': f'=IF({c("pcu")}=0,0,{c("pf")})',
                'p_dfr': f'=IF({c("pcu")}=0,0,1)',
            })
        else:
            f['ok'] = f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("date_u")}>0,{c(pname)}>0,ISNUMBER({c("amt")})),1,0)'
            ok = c('ok')
            xk = c('xa_key')
            l1, l2 = pos(xk, '销售合同键'), pos(xk, '维保合同键')
            f.update({
                'xa_key': '=' + key_of(c('xa')),
                'lkt': (f'=IF({xk}="",0,IF(AND({l1}>0,INDEX(销售合同有效,MAX(1,{l1}))=1),1,IF(AND({l2}>0,INDEX(维保合同有效,MAX(1,{l2}))=1),2,0)))'),
                'lkp': f'=IF({c("lkt")}=1,{l1},IF({c("lkt")}=2,{l2},0))',
                'slot': f'=IF({c("lkt")}=1,INDEX(销售合同项目首行,{c("lkp")}),IF({c("lkt")}=2,{N_XA}+{c("lkp")},0))',
                'pc': f'=IF({c("lkt")}=1,INDEX(销售合同项目确认日,{c("lkp")}),0)',
                'dfr': f'=IF({c("lkt")}=1,1,0)',
                'mod_i': f'=IF({tr(c("mod"))}="",IF({c("lkt")}=2,2,1),{mod_index(c("mod"))})',
                'lc': f'=IF(OR({c("lkt")}=1,{c("mod_i")}=1),8,IF({c("mod_i")}=2,9,IF({c("mod_i")}=3,10,13)))',
                'extt': (f'=IF({ok}=0,0,SUMIFS({rng(TZ, TZc["amt_u"], R0, TZ1)},{rng(TZ, TZc["ik"], R0, TZ1)},{esc(c("key"))},'
                         f'{rng(TZ, TZc["sd"], R0, TZ1)},2,{rng(TZ, TZc["date_u"], R0, TZ1)},"<="&截止))'),
                'gap': f'=IF({ok}=0,0,ROUND({ms_gross(a, d, "截止")}+{c("extt")},2))',
            })
        recv = f'SUMIFS({rng(ZJ, ZJc[money], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        inv = (f'SUMIFS({rng(F, FPc["total"], R0, F1)},{rng(F, FPc["ik"], R0, F1)},{esc(c("key"))},{rng(F, FPc["use"], R0, F1)},1,'
               f'{rng(F, FPc["date_u"], R0, F1)},"<="&截止)')
        ret_bad = f'AND({d[5]}>0,{d[5]}<开账日)'
        lastinv = (f'_xlfn.MAXIFS({rng(F, FPc["date_u"], R0, F1)},{rng(F, FPc["ik"], R0, F1)},{esc(c("key"))},{rng(F, FPc["use"], R0, F1)},1,'
                   f'{rng(F, FPc["date_u"], R0, F1)},"<="&截止)')
        lastmoney = (f'_xlfn.MAXIFS({rng(ZJ, ZJc["date_u"], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},'
                     f'{rng(ZJ, ZJc[money], R0, ZJ1)},"<>0",{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)')
        f.update({
            'rd': f'=IF({c("d5")}=0,"",{c("d5")})',
            'billed': f'=IF({ok}=0,"",ROUND({c("own")}+{c("ext")}+{c("ocu")},2))',
            money: f'=IF({ok}=0,"",{recv})',
            'bal': f'=IF({ok}=0,"",ROUND({c("billed")}-{c(money)},2))',
            'od': (f'=IF({ok}=0,"",ROUND(MAX(0,{c("ownd")}+{c("extd")}+IF(EDATE(开账日-1,{c("term_u")})<=截止,{c("ocu")},0)'
                   f'-{c(money)}),2))'),
            'inv': f'=IF({ok}=0,"",{inv})',
            'uninv': f'=IF({ok}=0,"",IF({c("need_u")}=0,"不要票",ROUND({c("own")}+{c("ext")}+{c("oiu")}-{c("inv")},2)))',
            'ret': f'=IF({ok}=0,"",IF(OR({ret_bad},{tr(c("status"))}="终止"),0,{c("a5")}))',
            'retl': (f'=IF({ok}=0,"",IF(N({c("ret")})=0,0,ROUND({c("a5")}-MIN({c("a5")},MAX(0,{c(money)}-({c("ocu")}+{c("a1")}+{c("a2")}'
                     f'+{c("a3")}+{c("a4")}-{c("pre")}+{c("ext")}))),2)))'),
            'left': (f'=IF({ok}=0,"",IF({tr(c("status"))}="终止",ROUND({c("billed")}-{c(money)},2),ROUND({c("base")}-{c("pre")}'
                     f'-IF({ret_bad},{c("a5")},0)+{c("ext")}+{c("ocu")}-{c(money)},2)))'),
            'lastinv': f'=IF({ok}=0,"",{maxdate(lastinv)})',
            ('lastrec' if xa else 'lastpay'): f'=IF({ok}=0,"",{maxdate(lastmoney)})',
        })
        if xa:
            f['cost'] = (f'=IF({ok}=0,"",ROUND(SUMIFS({rng(CA, CAc["base"], R0, CA1)},{rng(CA, CAc["xa_key"], R0, CA1)},{esc(c("key"))},'
                         f'{rng(CA, CAc["ok"], R0, CA1)},1)+SUMIFS({rng(PJ, PJc["amt_u"], R0, PJ1)},{rng(PJ, PJc["use_k"], R0, PJ1)},'
                         f'{esc(c("key"))},{rng(PJ, PJc["ok"], R0, PJ1)},1),2))')
            f['gp'] = f'=IF({ok}=0,"",ROUND({c("base")}+{c("ext")}-{c("cost")},2))'
            pc = c('pc')
            done = f'AND({pc}>0,{pc}<=截止)'
            f['pcd'] = f'=IF(OR({ok}=0,{pc}=0),"",{pc})'
            f['rin'] = f'=IF({ok}=0,"",IF({done},ROUND({c("gross")}+{c("ext")},2),0))'
            costs = (f'SUMIFS({rng(CA, CAc["gap"], R0, CA1)},{rng(CA, CAc["xa_key"], R0, CA1)},{esc(c("key"))},{rng(CA, CAc["ok"], R0, CA1)},1,'
                     f'{rng(CA, CAc["lkt"], R0, CA1)},1)'
                     f'+SUMIFS({rng(PJ, PJc["amt_u"], R0, PJ1)},{rng(PJ, PJc["at"], R0, PJ1)},1,{rng(PJ, PJc["ap"], R0, PJ1)},{i},'
                     f'{rng(PJ, PJc["ok"], R0, PJ1)},1,{rng(PJ, PJc["date_u"], R0, PJ1)},"<="&截止)'
                     f'+SUMIFS({rng(ZJ, ZJc["pa"], R0, ZJ1)},{rng(ZJ, ZJc["fa"], R0, ZJ1)},1,{rng(ZJ, ZJc["fp"], R0, ZJ1)},{i},'
                     f'{rng(ZJ, ZJc["lc"], R0, ZJ1)},8,{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)+{c("pcu")}')
            f['rcost'] = f'=IF({ok}=0,"",IF({done},ROUND({costs},2),0))'
        psum = '+'.join(pct(c(p)) for p in ('p1', 'p2', 'p3', 'p4', 'p5'))
        rate_txt = tr(c('rate'))
        checks = [
            (f'{tr(c("no"))}=""', '没填合同号'),
            (f'{c("first")}=0', '合同号重复（只算第一个）'),
        ]
        if xa:
            checks.append((f'{c("dupx")}=1', '合同号跟【维保合同】重复（收款、发票分不清）'))
        checks += datechk(c('date'), c('date_u'), '没填签订日期') + [
            (f'{tr(c(pk))}=""', f'没填{plist}'),
            (f'{c(pname)}=0', f'{plist}不在【{plist}】表（新{plist}先加进去）'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', ('开票公司' if xa else '签约公司') + '不在【基础资料】的开票公司表'),
            (f'NOT(ISNUMBER({c("amt")}))', '没填合同金额（框架协议填 0）'),
            (f'AND({tr(c("chg"))}<>"",NOT(ISNUMBER({c("chg")})))', '变更金额要填数字'),
            (f'AND({tr(c("settle"))}<>"",NOT(ISNUMBER({c("settle")})))', '结算金额要填数字'),
            (f'AND({tr(c("oc"))}<>"",NOT(ISNUMBER({c("oc")})))', '开账时未收（付）要填数字'),
            (f'AND({tr(c("oi"))}<>"",NOT(ISNUMBER({c("oi")})))', '开账时未开票（收票）要填数字'),
            (f'AND(OR(N({c("oc")})<>0,N({c("oi")})<>0),{c("date_u")}>=开账日)', '开账以后签的合同不用填开账时的数（不算）'),
            (optdate(c('plan')), '排产日期不对'),
            (optdate(c('arr')), '到货日期不对'),
            (optdate(c('acc')), '验收日期不对'),
            (f'AND({tr(c("wy"))}<>"",NOT(ISNUMBER({c("wy")})))', '质保期填月数（例如 12）'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND({tr(c("status"))}<>"",{tr(c("status"))}<>"完成",{tr(c("status"))}<>"终止")', '状态只填 完成 或 终止（空着＝执行中）'),
            (f'AND({rate_txt}<>"",{c("rate_u")}="")', '税率要填数字（13% 这样）'),
            (f'OR({",".join(f"AND({tr(c(p))}<>{chr(34)}{chr(34)},NOT(ISNUMBER({c(p)})))" for p in ("p1", "p2", "p3", "p4", "p5"))})',
             '比例要填数字（30% 这样）'),
            (f'AND({c("a4")}<0,N({c("amt")})>0)', '预付、排产、到货、质保金比例加起来超过 100%（验收款成了负数）'),
        ]
        if xa:
            checks += [
                (f'AND({tr(c("xtype"))}<>"",{tr(c("xtype"))}<>"设备＋安装",{tr(c("xtype"))}<>"设备",{tr(c("xtype"))}<>"安装")',
                 '合同类型只选 设备＋安装、设备、安装'),
                (optdate(c('conf')), '收入确认日期不对'),
                (f'AND({tr(c("pcost"))}<>"",NOT(ISNUMBER({c("pcost")})))', '开账前已发生成本要填数字'),
                (f'AND(N({c("pcost")})<>0,{c("date_u")}>=开账日)', '开账以后签的合同不用填开账前已发生成本（不算）'),
                (f'AND(N({c("pcost")})<>0,{c("pc")}>0,{c("pc")}<开账日)', '项目开账以前就验收了，不用填开账前已发生成本（不算）'),
                (f'AND({tr(c("status"))}="终止",{c("e")}=0)', '终止的合同要填收入确认日期（终止那天），不然这个项目一直算不了收入'),
                (f'AND({c("co_i")}>0,{rate_txt}="")', '注意：没有税率（【基础资料】这家公司的销售安装税率没填）'),
                (f'AND({ok}=1,COUNTIFS({own_("pkv")},{esc(c("pk"))},{own_("cus_i")},"<>"&{c(pname)})>0)', '注意：同一个项目名称有别的客户的合同'),
                (f'AND({c("e")}>0,{c("e")}<{c("date_u")})', '注意：收入确认日期早于签订日期'),
                (f'AND({ok}=1,{c("e")}>0,{c("nmiss")}>0)', '注意：这个项目还有合同没有收入确认日期（整个项目都验收了才算收入）'),
            ]
        else:
            checks.append((f'{rate_txt}=""', '注意：没有税率'))
            checks.append((f'AND({tr(c("mod"))}<>"",{c("mod_i")}=0)', '业务模块只选 销售安装、维修保养、配件'))
            checks.append((f'AND({c("xa_key")}<>"",{c("lkt")}=0)', '注意：关联合同号在【销售安装合同】【维保合同】里找不到（不算进项目）'))
        checks += [
            (f'AND(N({c("amt")})>0,ABS(({psum})-1)>0.0001)', '注意：五个比例加起来不是 100%（验收款按剩下的算）'),
            (f'AND({c("d3")}>0,{c("d4")}>0,{c("d4")}<{c("d3")})', '注意：验收日期早于到货日期'),
            (f'AND({c("d3")}>0,{c("d3")}<{c("date_u")})', '注意：到货日期早于签订日期'),
            (f'AND({c("d2")}>0,{c("d3")}>0,{c("d3")}<{c("d2")})', '注意：到货日期早于排产日期'),
            (f'AND({ok}=1,{c("date_u")}<开账日)', '（开账以前签的：开账以前到的节点不算，已经在期初里）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("no"))}="",{tr(c("date"))}="",{tr(c(pk))}="",{tr(c("amt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {k: MONEY for k in ('a1', 'a2', 'a3', 'a4', 'a5', 'base', 'own', 'ownd', 'ext', 'extd', 'pre', 'ocu', 'oiu', 'gross', 'pcu',
                                  'extt', 'gap')}
        fm2.update({k: DATE for k in ('d1', 'd2', 'd3', 'd4', 'd5', 'date_u', 'e', 'pc', 'p_rd')})
        fm2.update({'key': None, 'xa_key': None, 'pk': None, 'pkv': None, 'rate_u': RATE, 'rd': DATE_CN, 'billed': MONEY, money: MONEY,
                    'bal': MONEY, 'od': MONEY, 'inv': MONEY, 'uninv': MONEY, 'ret': MONEY, 'retl': MONEY, 'left': MONEY, 'cost': MONEY,
                    'gp': MONEY, 'pcd': DATE_CN, 'rin': MONEY, 'rcost': MONEY, 'lastinv': DATE_CN, 'lastrec': DATE_CN, 'lastpay': DATE_CN})
        put(ws, r, C, f, hidden, fm2)
    finish(ws, C, hidden, C['tip'], r1, last)
    print_to_last(ws, [C['no'], C['date'], C[pk]], C['err'], last, r1)
    dv(ws, f'=L_{plist}', f'{C[pk]}{R0}:{C[pk]}{r1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{r1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{r1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{r1}')
    dv(ws, STATUS, f'{C["status"]}{R0}:{C["status"]}{r1}')
    if xa:
        dv(ws, ','.join(XTYPES), f'{C["xtype"]}{R0}:{C["xtype"]}{r1}')
    else:
        dv(ws, ','.join(MODS[:3]), f'{C["mod"]}{R0}:{C["mod"]}{r1}')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{r1}', f'N(${C["od"]}{R0})>0')


def _xa(ws):
    _ms_contract(ws, 'xa')


def _ca(ws):
    _ms_contract(ws, 'ca')


# ===================================================================== 维保合同（按收费周期自动算应收，收入按月确认）
def _wb(ws):
    C = WBc
    last = list_sheet(ws, WB_SPEC, C, WB_INPUT, WB_HIDDEN, WB1, f'{CO} · 维保合同（一份合同一行，应收按收费周期自动算；她的「电梯维保合同分户账」）',
                      '签一份维保合同登一行：合同号、客户（维保单位）、开票公司（空着＝第一家）、维保人、电梯台数，维保金额（合同总额）填了就按它算'
                      '（月费合计淡绿＝维保金额÷合同月数）；没填就按每台月费（月费合计＝台数×每台月费，也可以直接改填）。起始日期、终止日期必填。'
                      '收费周期（月付／季付／半年付／年付）、收费时点（期初＝每期一开始就收，期末＝每期结束才收）空着按【基础资料】。'
                      '到了收费日，那一期的钱就算应收，过了账期（空着按客户，默认 3 个月）没收就算逾期。利润表的维保收入按月确认（每个合同月结束算一个月费），'
                      '不管哪天收费。提前不做了填「提前终止日期」，以后的期不再算（最后一期按月数算）。续签：新合同另登一行（新的合同号），电梯台账改挂新合同。'
                      '挂在这个合同上的收费单（维修、换配件）也算进应收。右边自动：合同总额、每期金额、应收、已收、未收、逾期、开票、下次收费日、状态、台账台数、'
                      '配件成本、已确认收入、最近开票和收款日期。开账以前开始的合同照样登：开账以前的收费期不算（已经在客户的期初应收里）。',
                      {'no': 14, 'date': 16, 'cus': 16, 'co': 9, 'proj': 20, 'wr': 9, 'units': 7, 'ufee': 10, 'wamt': 12, 'fee': 12,
                       'start': 16, 'end': 16, 'cyc': 8, 'tm': 8, 'rate': 7, 'need': 7, 'term': 8, 'stop': 16, 'note': 16, 'months': 7,
                       'total': 13, 'per': 12, 'nb': 8, 'billed': 13, 'recv': 13, 'bal': 13, 'od': 12, 'inv': 13, 'uninv': 12, 'next': 16,
                       'state': 14, 'cnt': 7, 'cost': 12, 'recog': 13, 'lastinv': 16, 'lastrec': 16, 'tip': 44, 'oc': 12, 'oi': 12},
                      'D4', TAB_BLUE, note_h=104, fmts={'date': DATE_CN, 'start': DATE_CN, 'end': DATE_CN, 'stop': DATE_CN, 'units': GEN,
                                                        'ufee': MONEY, 'wamt': MONEY, 'term': GEN, 'oc': MONEY, 'oi': MONEY})
    S = lambda sh, CC, k, R1: rng(sh, CC[k], R0, R1)
    for r in range(R0, WB1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        used = f'{tr(c("no"))}<>""'
        S_, E_, k_, tmu, sym, sd, M_, N_, fee = (c(x) for x in ('S', 'E', 'k', 'tmu', 'sym', 'sd', 'M', 'N', 'fee_u'))
        calc_cell(ws, r, C['fee'], (f'=IF(ISNUMBER({c("wamt")}),IF({M_}>0,{c("wamt")}/{M_},""),IF(AND(ISNUMBER({c("units")}),'
                                    f'ISNUMBER({c("ufee")})),ROUND({c("units")}*{c("ufee")},2),""))'), MONEY)
        calc_cell(ws, r, C['rate'], f'=IF(OR(NOT({used}),{c("co_i")}=0),"",IF(INDEX(公司税2,{c("co_i")})&""="","",INDEX(公司税2,{c("co_i")})))', RATE)
        due_x = f'EDATE(截止,-{c("term_u")})'
        cyc = tr(c('cyc'))
        ext = lambda x: (f'IF({c("ok")}=0,0,SUMIFS({S(SF, SFc, "amt_u", SF1)},{S(SF, SFc, "own", SF1)},{esc(c("key"))},{S(SF, SFc, "ok", SF1)},1,'
                         f'{S(SF, SFc, "date_u", SF1)},"<="&{x})+SUMIFS({S(TZ, TZc, "amt_u", TZ1)},{S(TZ, TZc, "ik", TZ1)},{esc(c("key"))},'
                         f'{S(TZ, TZc, "sd", TZ1)},1,{S(TZ, TZc, "date_u", TZ1)},"<="&{x}))')
        n_at = lambda cc, x: wb_n(cc, x, S_, E_, N_, tmu)
        f = {
            'key': '=' + key_of(c('no')),
            'first': f'=IF({c("key")}="",0,IF(MATCH({esc(c("key"))},${C["key"]}${R0}:${C["key"]}${WB1},0)={i},1,0))',
            'dupx': f'=IF({c("key")}="",0,IF(ISNUMBER(MATCH({esc(c("key"))},销售合同键,0)),1,0))',
            'cus_i': '=' + idx(c('cus'), '客户'),
            'co_i': f'=IF({tr(c("co"))}="",IF(INDEX(公司,1)<>"",1,0),{idx(c("co"), "公司")})',
            'rate_u': '=' + rate_of(c('rate')),
            'need_u': f'=IF({c("cus_i")}=0,0,IF({tr(c("need"))}="否",0,IF({tr(c("need"))}="是",1,INDEX(客户要票,{c("cus_i")}))))',
            'term_u': f'=IF(ISNUMBER({c("term")}),{c("term")},IF({c("cus_i")}=0,默认账期,INDEX(客户账期,{c("cus_i")})))',
            'S': f'=IF(ISNUMBER({c("start")}),INT({c("start")}),0)',
            'E': (f'=IF(OR({S_}=0,NOT(ISNUMBER({c("end")}))),0,IF(AND(ISNUMBER({c("stop")}),{c("stop")}<{c("end")}),'
                  f'MAX(INT({c("stop")}),{S_}),INT({c("end")})))'),
            'k': f'=IF({cyc}="",默认周期,IF({cyc}="月付",1,IF({cyc}="季付",3,IF({cyc}="半年付",6,IF({cyc}="年付",12,默认周期)))))',
            'tmu': f'=IF({tr(c("tm"))}="",默认期初,IF({tr(c("tm"))}="期初",1,0))',
            'sym': f'=IF({S_}=0,0,YEAR({S_})*12+MONTH({S_}))',
            'sd': f'=IF({S_}=0,0,DAY({S_}))',
            'M': f'=IF(OR({S_}=0,{E_}<{S_}),0,{wb_months(S_, E_, sym, sd)})',
            'N': f'=IF({M_}=0,0,INT(({M_}+{k_}-1)/{k_}))',
            'fee_u': f'=IF(ISNUMBER({c("fee")}),{c("fee")},0)',
            'cp': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y("(开账日-1)", tmu))})',
            'pre': f'=IF({c("ok")}=0,0,{wb_amt(fee, n_at(c("cp"), "(开账日-1)"), k_, M_)})',
            'ocu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oc")}),0)',
            'oiu': f'=IF(AND({S_}>0,{S_}<开账日),N({c("oi")}),0)',
            'c0': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y("截止", tmu))})',
            'cd': f'=IF({S_}=0,0,{wb_cnt(S_, k_, sym, sd, wb_y(due_x, tmu))})',
            'own': f'=IF({c("ok")}=0,0,MAX(0,{wb_amt(fee, "N(" + c("nb") + ")", k_, M_)}-{c("pre")}))',
            'ownd': f'=IF({c("ok")}=0,0,MAX(0,{wb_amt(fee, n_at(c("cd"), due_x), k_, M_)}-{c("pre")}))',
            'ext': f'={ext("截止")}',
            'extd': f'={ext(due_x)}',
            'ok': (f'=IF(AND({c("key")}<>"",{c("first")}=1,{c("dupx")}=0,{c("cus_i")}>0,{S_}>0,{E_}>={S_},ISNUMBER({c("fee")})),1,0)'),
            'wr_i': '=' + idx(c('wr'), '人员'),
            'ce': f'=IF({S_}=0,0,{wb_cnt(S_, 1, sym, sd, "(截止+1)")})',
            'co1': f'=IF({S_}=0,0,{wb_cnt(S_, 1, sym, sd, "开账日")})',
        }
        ok = c('ok')
        recv = f'SUMIFS({rng(ZJ, ZJc["recv"], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)'
        inv = (f'SUMIFS({rng(XX, FPc["total"], R0, XX1)},{rng(XX, FPc["ik"], R0, XX1)},{esc(c("key"))},{rng(XX, FPc["use"], R0, XX1)},1,'
               f'{rng(XX, FPc["date_u"], R0, XX1)},"<="&截止)')
        nb = c('nb')
        stopped = f'AND(ISNUMBER({c("stop")}),INT(N({c("stop")}))<=截止,N({c("stop")})<N({c("end")}))'
        rec_at = lambda cnt, x: (f'IF({x}<{S_},0,ROUND({fee}*MIN(MIN({M_}-1,{cnt})+IF({x}>={E_},1,0),{M_}),2))')
        lastinv = (f'_xlfn.MAXIFS({rng(XX, FPc["date_u"], R0, XX1)},{rng(XX, FPc["ik"], R0, XX1)},{esc(c("key"))},{rng(XX, FPc["use"], R0, XX1)},1,'
                   f'{rng(XX, FPc["date_u"], R0, XX1)},"<="&截止)')
        lastrec = (f'_xlfn.MAXIFS({rng(ZJ, ZJc["date_u"], R0, ZJ1)},{rng(ZJ, ZJc["ik"], R0, ZJ1)},{esc(c("key"))},'
                   f'{rng(ZJ, ZJc["recv"], R0, ZJ1)},"<>0",{rng(ZJ, ZJc["date_u"], R0, ZJ1)},"<="&截止)')
        f.update({
            'months': f'=IF({ok}=0,"",{M_})',
            'total': f'=IF({ok}=0,"",ROUND({fee}*{M_},2))',
            'per': f'=IF({ok}=0,"",ROUND({fee}*{k_},2))',
            'nb': f'=IF({ok}=0,"",{n_at(c("c0"), "截止")})',
            'billed': f'=IF({ok}=0,"",ROUND({c("own")}+{c("ext")}+{c("ocu")},2))',
            'recv': f'=IF({ok}=0,"",{recv})',
            'bal': f'=IF({ok}=0,"",ROUND({c("billed")}-{c("recv")},2))',
            'od': (f'=IF({ok}=0,"",ROUND(MAX(0,{c("ownd")}+{c("extd")}+IF(EDATE(开账日-1,{c("term_u")})<=截止,{c("ocu")},0)'
                   f'-{c("recv")}),2))'),
            'inv': f'=IF({ok}=0,"",{inv})',
            'uninv': f'=IF({ok}=0,"",IF({c("need_u")}=0,"不要票",ROUND({c("own")}+{c("ext")}+{c("oiu")}-{c("inv")},2)))',
            'next': (f'=IF({ok}=0,"",IF({nb}>={N_},"",IF({tmu}=1,EDATE({S_},{nb}*{k_}),IF({nb}={N_}-1,{E_},EDATE({S_},({nb}+1)*{k_})-1))))'),
            'state': (f'=IF({ok}=0,"",IF({S_}>截止,"未开始",IF({stopped},"已终止",IF({E_}<截止,"已到期",'
                      f'IF({E_}-截止<=提醒天数,"快到期（"&({E_}-截止)&"天）","执行中")))))'),
            'cnt': f'=IF({ok}=0,"",COUNTIFS({rng(DT, DTc["key"], R0, DT1)},{esc(c("key"))},{rng(DT, DTc["act"], R0, DT1)},1))',
            'cost': (f'=IF({ok}=0,"",SUMIFS({rng(PJ, PJc["amt_u"], R0, PJ1)},{rng(PJ, PJc["use_k"], R0, PJ1)},{esc(c("key"))},'
                     f'{rng(PJ, PJc["ok"], R0, PJ1)},1))'),
            'recog': f'=IF({ok}=0,"",MAX(0,{rec_at(c("ce"), "截止")}-{rec_at(c("co1"), "(开账日-1)")}))',
            'lastinv': f'=IF({ok}=0,"",{maxdate(lastinv)})',
            'lastrec': f'=IF({ok}=0,"",{maxdate(lastrec)})',
        })
        checks = [
            (f'{tr(c("no"))}=""', '没填合同号'),
            (f'{c("first")}=0', '合同号重复（只算第一个）'),
            (f'{c("dupx")}=1', '合同号跟【销售安装合同】重复（收款、发票分不清）'),
            (f'{tr(c("cus"))}=""', '没填客户'),
            (f'{c("cus_i")}=0', '客户不在【客户】表（新客户先加进去）'),
            (f'AND({tr(c("co"))}<>"",{c("co_i")}=0)', '开票公司不在【基础资料】的开票公司表'),
            (optdate(c('date')), '签订日期不对'),
            (f'AND({tr(c("start"))}<>"",NOT(ISNUMBER({c("start")})))', '起始日期不对'),
            (f'{S_}=0', '没填起始日期'),
            (f'AND({tr(c("end"))}<>"",NOT(ISNUMBER({c("end")})))', '终止日期不对'),
            (f'NOT(ISNUMBER({c("end")}))', '没填终止日期'),
            (f'{c("end")}<{S_}', '终止日期早于起始日期'),
            (optdate(c('stop')), '提前终止日期不对'),
            (f'AND({tr(c("wamt"))}<>"",NOT(ISNUMBER({c("wamt")})))', '维保金额要填数字'),
            (f'AND({tr(c("oc"))}<>"",NOT(ISNUMBER({c("oc")})))', '开账时未收要填数字'),
            (f'AND({tr(c("oi"))}<>"",NOT(ISNUMBER({c("oi")})))', '开账时未开票要填数字'),
            (f'AND(OR(N({c("oc")})<>0,N({c("oi")})<>0),{S_}>=开账日)', '开账以后开始的合同不用填开账时的数（不算）'),
            (f'NOT(ISNUMBER({c("fee")}))', '没填月费（填维保金额，或每台月费和台数，或者直接填月费合计）'),
            (f'AND({cyc}<>"",{cyc}<>"月付",{cyc}<>"季付",{cyc}<>"半年付",{cyc}<>"年付")', '收费周期只选 月付、季付、半年付、年付'),
            (f'AND({tr(c("tm"))}<>"",{tr(c("tm"))}<>"期初",{tr(c("tm"))}<>"期末")', '收费时点只选 期初 或 期末'),
            (f'AND({tr(c("rate"))}<>"",{c("rate_u")}="")', '税率要填数字（6% 这样）'),
            (f'AND({tr(c("term"))}<>"",NOT(ISNUMBER({c("term")})))', '账期填月数（例如 3）'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
            (f'AND(ISNUMBER({c("stop")}),{c("stop")}<{S_})', '注意：提前终止日期早于起始日期'),
            (f'AND({c("co_i")}>0,{tr(c("rate"))}="")', '注意：没有税率（【基础资料】这家公司的维保税率没填）'),
            (f'AND(ISNUMBER({c("wamt")}),ISNUMBER({c("ufee")}))', '注意：填了维保金额，按维保金额算（每台月费没用）'),
            (f'AND(NOT(ISNUMBER({c("wamt")})),ISNUMBER({c("units")}),ISNUMBER({c("ufee")}),'
             f'ABS(N({c("fee")})-ROUND({c("units")}*{c("ufee")},2))>0.005)', '注意：月费合计≠台数×每台月费（手改过的）'),
            (f'AND({tr(c("wr"))}<>"",{c("wr_i")}=0)', '注意：维保人不在【基础资料】人员表'),
            (f'AND(ISNUMBER({c("units")}),N({c("cnt")})>0,N({c("cnt")})<>{c("units")})',
             '注意：电梯台账里挂这个合同的台数跟电梯台数不一样'),
            (f'AND({ok}=1,{S_}<开账日)', '（开账以前开始的：开账以前的收费期不算，已经在客户的期初应收里）'),
        ]
        f['tip'] = codechain(checks, empty_if=(f'AND({tr(c("no"))}="",{tr(c("cus"))}="",{tr(c("start"))}="",{tr(c("end"))}="",'
                                               f'{tr(c("ufee"))}="",{tr(c("units"))}="",{tr(c("wamt"))}="")'))
        f['err'] = err_flag(c('tip'))
        fm2 = {k: MONEY for k in ('fee_u', 'pre', 'own', 'ownd', 'ext', 'extd', 'ocu', 'oiu')}
        fm2.update({'S': DATE, 'E': DATE, 'key': None, 'rate_u': RATE, 'months': GEN, 'total': MONEY, 'per': MONEY, 'nb': GEN,
                    'billed': MONEY, 'recv': MONEY, 'bal': MONEY, 'od': MONEY, 'inv': MONEY, 'uninv': MONEY, 'next': DATE_CN,
                    'state': None, 'cnt': GEN, 'cost': MONEY, 'recog': MONEY, 'lastinv': DATE_CN, 'lastrec': DATE_CN})
        put(ws, r, C, f, WB_HIDDEN, fm2)
    finish(ws, C, WB_HIDDEN, C['tip'], WB1, last)
    print_to_last(ws, [C['no'], C['cus'], C['start']], C['err'], last, WB1)
    dv(ws, '=L_客户', f'{C["cus"]}{R0}:{C["cus"]}{WB1}', warn=True)
    dv(ws, '=L_公司', f'{C["co"]}{R0}:{C["co"]}{WB1}')
    dv(ws, '=L_人员', f'{C["wr"]}{R0}:{C["wr"]}{WB1}', stop=False)
    dv(ws, ','.join(CYC), f'{C["cyc"]}{R0}:{C["cyc"]}{WB1}')
    dv(ws, '期初,期末', f'{C["tm"]}{R0}:{C["tm"]}{WB1}')
    dv(ws, RATE_TXT, f'{C["rate"]}{R0}:{C["rate"]}{WB1}', stop=False)
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{WB1}')
    cf_remind(ws, f'{C["state"]}{R0}:{C["state"]}{WB1}', f'OR(LEFT(${C["state"]}{R0},3)="快到期",${C["state"]}{R0}="已到期")')
    cf_remind(ws, f'{C["od"]}{R0}:{C["od"]}{WB1}', f'N(${C["od"]}{R0})>0')
