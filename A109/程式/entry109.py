"""Build A109-1_录入本.xlsx (entry book) for an e-commerce group (5 个主体、18 家店铺，3C 产品及配件约 100 个 SKU; 国内抖音、京东、淘宝、
拼多多、视频号，跨境 TikTok Shop、Shopee、速卖通): 基础资料 (① 设置, ② 主体, ③ 仓库, ④ 平台, ⑤ 币种, ⑥ 资金账户, ⑦ 收支类别, ⑧ 商品类别),
月度汇率, 商品 (SKU), 店铺, 往来单位, 销售汇总, 销售出库 (paste), 平台账单, 账单导入 (paste), 采购入库, 库存调整, 资金台帐, 对账登记,
期初余额, 发票登记, 账单分类. The report book (A109-2) adds everything up for the month picked on its 首页.
Rule of thumb on every list sheet: a row with a red 问题提示 does not count (资金台帐: the money still counts in the account, the
row goes to 待查 until it is fixed)."""
import datetime as _datetime
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from ebase109 import *
from presets109 import *
import guide109
import entry109b
import entry109c


# ===================================================================== workbook
def build_entry():
    MSGS[1:] = []
    ENTRY_PRINT.clear()
    wb = Workbook()
    wb.remove(wb.active)
    s = {n: wb.create_sheet(n) for n in ENTRY_SHEETS}
    _gd(s[GD])
    _jc(s[JC])
    _hl(s[HL])
    _sp(s[SP])
    _dp(s[DP])
    _dw(s[DW])
    entry109b.build_xs(s[XS])
    entry109b.build_ck(s[CK])
    entry109b.build_zd(s[ZD])
    entry109b.build_dr(s[DR])
    entry109c.build_cg(s[CG])
    entry109c.build_kc(s[KC])
    entry109c.build_zj(s[ZJ])
    entry109c.build_dz(s[DZ])
    entry109c.build_qc(s[QC])
    entry109c.build_fp(s[FP])
    _fl(s[FL])
    m = s[MSG]
    m.sheet_state = 'hidden'
    m['A1'] = '问题提示的文字（公式算出编号，再到这里取字；别改顺序）'
    for i, t in enumerate(MSGS):
        m.cell(2 + i, 1, t)
    m['C1'] = '账单导入的项目（代码 1～10）'
    for i, t in enumerate(PJ_NAMES):
        m.cell(2 + i, 3, t)
    m.column_dimensions['A'].width = 90
    names = {'提示': f"{q(MSG)}$A$2:$A$500", '项目名': f"{q(MSG)}$C$2:$C${1 + len(PJ_NAMES)}"}
    for i, nm_ in enumerate(['开账日', '分摊码', '宽限天', '最后记录日', '最后月序', '紧张天数', '滞销月数']):
        names[nm_] = f"{q(JC)}${HC}${5 + i}"
    names.update({
        '主体': rng(JC, COc['name'], CO0, CO1), '仓库': rng(JC, WHc['name'], WH0, WH1), '仓库主体序': rng(JC, JCh['whco'], WH0, WH1),
        '仓库类型码': rng(JC, JCh['whtype'], WH0, WH1),
        '平台': rng(JC, PFc['name'], PF0, PF1), '平台扣点': rng(JC, JCh['pfrate'], PF0, PF1), '平台周期': rng(JC, JCh['pfcyc'], PF0, PF1),
        '平台币种序': rng(JC, JCh['pfcur'], PF0, PF1), '平台区域码': rng(JC, JCh['pfreg'], PF0, PF1),
        '币种代码': rng(JC, CURc['code'], CUR0, CUR1), '币种在用': rng(JC, JCh['curused'], CUR0, CUR1),
        '账户': rng(JC, ACCc['name'], ACC0, ACC1), '账户期初': rng(JC, ACCc['open'], ACC0, ACC1),
        '账户主体序': rng(JC, JCh['accco'], ACC0, ACC1), '账户类型码': rng(JC, JCh['acctype'], ACC0, ACC1),
        '账户币种序': rng(JC, JCh['acccur'], ACC0, ACC1), '账户期初汇率': rng(JC, JCh['accrate'], ACC0, ACC1),
        '账户余额': rng(JC, ACCc['bal'], ACC0, ACC1),
        '类别': rng(JC, CATc['name'], CAT0, CAT1), '类别类型码': rng(JC, JCh['cattype'], CAT0, CAT1),
        '类别项目码': rng(JC, JCh['catitem'], CAT0, CAT1), '商品类别': rng(JC, SCc['name'], SC0, SC1),
        '汇率_记账': f"{q(HL)}${HL_BU[1]}${R0}:${HL_BU[N_CUR]}${HL1}", '汇率_月末': f"{q(HL)}${HL_EU[1]}${R0}:${HL_EU[N_CUR]}${HL1}",
        '店铺': rng(DP, DPc['name'], R0, DP1), '单位': rng(DW, DWc['name'], R0, DW1),
        '商品编码': rng(SP, SPc['code'], R0, SP1), '商品名称': rng(SP, SPc['name'], R0, SP1), '商品键': rng(SP, SPc['key'], R0, SP1),
        '别名键1': rng(SP, SPc['k1'], R0, SP1), '别名键2': rng(SP, SPc['k2'], R0, SP1), '别名键3': rng(SP, SPc['k3'], R0, SP1),
        '商品名键': rng(SP, SPc['nk'], R0, SP1), '商品有效': rng(SP, SPc['ok'], R0, SP1), '商品参考成本': rng(SP, SPc['ref_u'], R0, SP1),
        '分类关键词': rng(FL, FLc['kwu'], R0, FL1), '分类平台序': rng(FL, FLc['pf_i'], R0, FL1), '分类项目码': rng(FL, FLc['pj_i'], R0, FL1)})
    for k, n_ in (('ok', '有效'), ('co_i', '主体序'), ('pl_i', '平台序'), ('acc_i', '钱包序'), ('wh_i', '仓库序'), ('rate_u', '扣点'),
                  ('r0', '期初未结'), ('d0', '期初保证金'), ('unset', '未结算'), ('cur_i', '币种序'), ('orate', '开账汇率')):
        names['店铺' + n_] = rng(DP, DPc[k], R0, DP1)
    for k, n_ in (('ok', '有效'), ('type_i', '类型码'), ('dco_i', '默认主体序'), ('need_u', '要票')):
        names['单位' + n_] = rng(DW, DWc[k], R0, DW1)

    def dyn(sh, c, r0, r1):
        return f'OFFSET({q(sh)}${c}${r0},0,0,MAX(1,COUNTIF({q(sh)}${c}${r0}:${c}${r1},"?*")),1)'
    names.update({'L_主体': dyn(JC, COc['name'], CO0, CO1), 'L_仓库': dyn(JC, WHc['name'], WH0, WH1),
                  'L_平台': dyn(JC, PFc['name'], PF0, PF1), 'L_账户': dyn(JC, ACCc['name'], ACC0, ACC1),
                  'L_类别': dyn(JC, CATc['name'], CAT0, CAT1), 'L_商品类别': dyn(JC, SCc['name'], SC0, SC1),
                  'L_币种': dyn(JC, CURc['code'], CUR0, CUR1), 'L_店铺': dyn(DP, DPc['name'], R0, DP1), 'L_单位': dyn(DW, DWc['name'], R0, DW1),
                  'L_SKU': dyn(SP, SPc['code'], R0, SP1)})
    for k, v in names.items():
        wb.defined_names[k] = DefinedName(k, attr_text=v)
    return wb


# ===================================================================== 填写说明
def _gd(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 填写说明（录入本）', 'B')
    widths(ws, {'A': 4, 'B': 120})
    x = 3
    for head_, body in guide109.ENTRY_GUIDE:
        section(ws, x, head_)
        x += 1
        for line in body:
            c_ = ws.cell(x, 2, line)
            c_.alignment = A_TOPWRAP
            c_.font = F_PLAIN
            ws.row_dimensions[x].height = max(16, 16 * (1 + len(line) // 70))
            x += 1
        x += 1
    ws.print_area = f'A1:B{x}'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _chain_of(ref, items):
    out = '0'
    for n_, t in reversed(list(enumerate(items, 1))):
        out = f'IF({tr(ref)}="{t}",{n_},{out})'
    return out


# ===================================================================== 基础资料
def _jc(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, f'{CO} · 基础资料（录入本）', 'AG')
    note(ws, '淡黄格手填、灰格自动、淡绿格是默认值（可以改）。先填开账日期（从这一天开始用这套帐）。② 主体：每个记账的主体（公司、个体户）一行（店铺、仓库、账户都要选它）。'
             '③ 仓库：库存放在哪、算哪个主体的（海外仓也一样）。④ 平台：默认币种、扣点率、结算周期（天）是估计数，改成你们实际的，店铺没填就按这里。'
             '⑤ 币种：第一个固定 CNY（本位币，报表都折成人民币），外币每个月的汇率在【月度汇率】填。⑥ 资金账户：银行、平台钱包、收款工具（PingPong、连连、万里汇、'
             'Payoneer）、私户、现金都在这里，外币账户选币种，期初余额填原币。⑦ 收支类别的「类型」决定资金台帐怎么记，「费用」要选利润表项目。'
             '⑧ 商品类别：【商品】表选类别用（报表按类别汇总）。', 'AG', height=78)
    ws.freeze_panes = 'A4'
    need = {}

    def want(row, h):
        need[row] = max(need.get(row, 0), h)
    widths(ws, {'A': 44, 'B': 18, 'C': 2, 'D': 13, 'E': 20, 'F': 12, 'G': 20, 'H': 30, 'I': 2, 'J': 13, 'K': 8, 'L': 9, 'M': 11,
                'N': 10, 'O': 26, 'P': 30, 'Q': 2, 'R': 16, 'S': 11, 'T': 9, 'U': 7, 'V': 14, 'W': 11, 'X': 16, 'Y': 18, 'Z': 14, 'AA': 30,
                'AB': 2, 'AC': 20, 'AD': 13, 'AE': 13, 'AF': 46, 'AG': 28})
    section(ws, 3, '① 设置', 'A')
    heads(ws, 4, 'A', ['项目', '内容'])
    for k, row in SET.items():
        plain(ws, row, 'A', SET_LABELS[k], wrap=True)
        inp(ws, row, 'B', SET_DEFAULTS.get(k), DATE_CN if k == 'open' else None)
        want(row, 32)
    ws[f'B{SET["name"]}'] = COMPANY or None
    ws[f'B{SET["open"]}'] = _datetime.date(2026, 1, 1)
    dv(ws, ','.join(ALLOC), f'B{SET["alloc"]}')
    b = lambda k: f'$B${SET[k]}'
    last_dates = ','.join([f'_xlfn.MAXIFS({rr("date_u")},{rr("mi")},">0")' for rr in (xs_, zd_, cg_, kc_, zj_)]
                          + [f'_xlfn.MAXIFS({rr("date")},{rr("mi")},">0")' for rr in (ck_, dr_)])
    helpers = [('开账日', f'=IF(ISNUMBER({b("open")}),INT({b("open")}),DATE(2026,1,1))', DATE),
               ('分摊码', f'=IF({tr(b("alloc"))}="按权重",2,1)', INT),
               ('宽限天', f'=IF(ISNUMBER({b("grace")}),MAX(0,INT({b("grace")})),3)', INT),
               ('最后记录日', f'=MAX(${HC}$5,{last_dates})', DATE),
               ('最后月序', f'=MIN({N_MON},MAX(1,{mon(f"${HC}$8", f"${HC}$5")}))', INT),
               ('紧张天数', f'=IF(ISNUMBER({b("tight")}),MAX(0,{b("tight")}),15)', INT),
               ('滞销月数', f'=IF(ISNUMBER({b("slow")}),MAX(1,INT({b("slow")})),3)', INT)]
    helper(ws, 4, HC, '自动（别改）')
    for i, (lab, f, fm) in enumerate(helpers):
        helper(ws, 5 + i, HC, f, fm)
    # ② 主体
    section(ws, 3, '② 主体（最多 8 个）', 'D')
    heads(ws, 4, 'D', ['主体简称★', '全称', '纳税人类型', '备注', '提示'], height=30)
    for i in range(CO0, CO1 + 1):
        for k in ('name', 'full', 'ttype', 'note'):
            inp(ws, i, COc[k])
        a = f'{COc["name"]}{i}'
        auto(ws, i, COc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${COc["name"]}${CO0}:{COc["name"]}{i},{esc(a)})>1', '主体简称重复（只认第一个）'),
            (f'AND({tr(COc["ttype"] + str(i))}<>"",{_chain_of(COc["ttype"] + str(i), TAX_TYPES)}=0)', '纳税人类型只选 ' + '、'.join(TAX_TYPES)),
            (f'{tr(COc["ttype"] + str(i))}=""', '注意：纳税人类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, ','.join(TAX_TYPES), f'{COc["ttype"]}{CO0}:{COc["ttype"]}{CO1}')
    tip_rules(ws, COc['tip'], CO0, CO1)
    # ③ 仓库
    section(ws, WH0 - 2, '③ 仓库（最多 10 个；海外仓也在这里）', 'D')
    heads(ws, WH0 - 1, 'D', ['仓库名称★', '所属主体★\n（库存算谁的）', '类型\n（空＝国内仓）', '备注', '提示'], height=36)
    for i in range(WH0, WH1 + 1):
        for k in ('name', 'co', 'type', 'note'):
            inp(ws, i, WHc[k])
        a = f'{WHc["name"]}{i}'
        coc, tyc = f'{WHc["co"]}{i}', f'{WHc["type"]}{i}'
        helper(ws, i, JCh['whco'], f'=IF({a}="",0,{idx(coc, "主体")})', INT)
        helper(ws, i, JCh['whtype'], f'=IF({a}="",0,IF({tr(tyc)}="海外仓",2,1))', INT)
        auto(ws, i, WHc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${WHc["name"]}${WH0}:{WHc["name"]}{i},{esc(a)})>1', '仓库名称重复（只认第一个）'),
            (f'{tr(coc)}=""', '所属主体没选（库存算在哪个主体）'),
            (f'{JCh["whco"]}{i}=0', '所属主体不在 ② 主体'),
            (f'AND({tr(tyc)}<>"",{tr(tyc)}<>"国内仓",{tr(tyc)}<>"海外仓")', '类型只选 国内仓、海外仓'),
        ], empty_if=f'{a}=""'))
    dv(ws, '=L_主体', f'{WHc["co"]}{WH0}:{WHc["co"]}{WH1}')
    dv(ws, ','.join(WH_TYPES), f'{WHc["type"]}{WH0}:{WHc["type"]}{WH1}')
    tip_rules(ws, WHc['tip'], WH0, WH1)
    # ⑤ 币种
    section(ws, CUR0 - 2, '⑤ 币种（第一个固定 CNY 人民币＝本位币；外币的汇率在【月度汇率】填）', 'D')
    heads(ws, CUR0 - 1, 'D', ['币种代码★', '名称', '说明', '', '提示'], height=30)
    ws.merge_cells(f'F{CUR0 - 1}:G{CUR0 - 1}')
    for i in range(CUR0, CUR1 + 1):
        k = i - CUR0 + 1
        p = CURRENCIES[k - 1] if k <= len(CURRENCIES) else (None,) * 3
        for key, v in zip(('code', 'name', 'note'), p):
            inp(ws, i, CURc[key], v)
        inp(ws, i, 'G')
        ws.merge_cells(f'F{i}:G{i}')
        a = f'{CURc["code"]}{i}'
        helper(ws, i, JCh['curused'], (f'=IF({k}=1,1,IF({tr(a)}="",0,IF(COUNTIF({rng(DP, DPc["cur_i"], R0, DP1)},{k})'
                                         f'+COUNTIF(${JCh["acccur"]}${ACC0}:${JCh["acccur"]}${ACC1},{k})>0,1,0)))'), INT)
        chain = [(wild(a), WILD_MSG),
                 (f'COUNTIF(${CURc["code"]}${CUR0}:{CURc["code"]}{i},{esc(a)})>1', '币种代码重复（只认第一个）')]
        if k == 1:
            chain = [(f'{tr(a)}<>"CNY"', '第一个币种固定是 CNY（本位币，不要改）')] + chain
        auto(ws, i, CURc['tip'], codechain(chain, empty_if=None if k == 1 else f'{a}=""'))
    tip_rules(ws, CURc['tip'], CUR0, CUR1)
    # ④ 平台
    section(ws, 3, '④ 平台（店铺没填币种、扣点率、结算周期就按这里）', 'J')
    heads(ws, 4, 'J', ['平台★', '区域', '默认币种', '默认扣点率', '结算周期\n（天）', '说明', '提示'], height=36)
    for i in range(PF0, PF1 + 1):
        p = PLATFORMS[i - PF0] if i - PF0 < len(PLATFORMS) else (None,) * 6
        for k, v in zip(('name', 'region', 'cur', 'rate', 'cyc', 'note'), p):
            c = inp(ws, i, PFc[k], v, RATE if k == 'rate' else None)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{PFc["name"]}{i}'
        rt, cy, rg, cu = (f'{PFc[k]}{i}' for k in ('rate', 'cyc', 'region', 'cur'))
        helper(ws, i, JCh['pfrate'], f'=IF({a}="",0,IF({rate_of(rt)}="",0,{rate_of(rt)}))', '0.0000')
        helper(ws, i, JCh['pfcyc'], f'=IF(ISNUMBER({cy}),MAX(0,{cy}),15)', INT)
        helper(ws, i, JCh['pfcur'], f'=IF({a}="",0,{idx(cu, "币种代码")})', INT)
        helper(ws, i, JCh['pfreg'], f'=IF({a}="",0,IF({tr(rg)}="跨境",2,1))', INT)
        auto(ws, i, PFc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${PFc["name"]}${PF0}:{PFc["name"]}{i},{esc(a)})>1', '平台重复（只认第一个）'),
            (f'AND({tr(rg)}<>"",{tr(rg)}<>"国内",{tr(rg)}<>"跨境")', '区域只选 国内、跨境'),
            (f'AND({tr(cu)}<>"",{JCh["pfcur"]}{i}=0)', '默认币种不在 ⑤ 币种'),
            (f'AND({tr(rt)}<>"",{rate_of(rt)}="")', '扣点率要填数字（5% 这样）'),
            (f'AND({tr(cy)}<>"",NOT(ISNUMBER({cy})))', '结算周期填天数（例如 15）'),
            (f'AND({tr(cu)}="",{JCh["pfreg"]}{i}=2)', '（跨境平台没设默认币种：店铺要自己选币种）'),
        ], empty_if=f'{a}=""'))
        want(i, 18 if not p[5] or len(p[5]) <= 12 else 30 if len(p[5]) <= 24 else 44)
    dv(ws, ','.join(REGIONS), f'{PFc["region"]}{PF0}:{PFc["region"]}{PF1}')
    dv(ws, '=L_币种', f'{PFc["cur"]}{PF0}:{PFc["cur"]}{PF1}')
    tip_rules(ws, PFc['tip'], PF0, PF1)
    # ⑧ 商品类别
    section(ws, SC0 - 2, '⑧ 商品类别（【商品】表选；报表按类别汇总）', 'J')
    heads(ws, SC0 - 1, 'J', ['商品类别★', '说明', '', '', '', '', '提示'], height=30)
    ws.merge_cells(f'K{SC0 - 1}:O{SC0 - 1}')
    for i in range(SC0, SC1 + 1):
        p = SKU_CATS[i - SC0] if i - SC0 < len(SKU_CATS) else (None, None)
        inp(ws, i, SCc['name'], p[0])
        inp(ws, i, SCc['note'], p[1])
        for cc in 'LMNO':
            inp(ws, i, cc)
        ws.merge_cells(f'K{i}:O{i}')
        a = f'{SCc["name"]}{i}'
        auto(ws, i, SCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${SCc["name"]}${SC0}:{SCc["name"]}{i},{esc(a)})>1', '类别重复（只认第一个）'),
        ], empty_if=f'{a}=""'))
    tip_rules(ws, SCc['tip'], SC0, SC1)
    # ⑥ 资金账户
    section(ws, 3, '⑥ 资金账户（最多 30 个：银行、平台钱包、收款工具、私户、现金…；外币账户记原币）', 'R')
    heads(ws, 4, 'R', ['账户名称★', '所属主体★', '类型', '币种\n（空＝CNY）', '期初余额\n（开账那天，原币）', '期初汇率\n（淡绿＝开账月）', '账号', '备注',
                       '当前余额\n（原币，记到最后）', '提示'], height=36)
    for i in range(ACC0, ACC1 + 1):
        for k in ('name', 'co', 'type', 'cur', 'open', 'no', 'note'):
            inp(ws, i, ACCc[k], None, MONEY if k == 'open' else None)
        a = f'{ACCc["name"]}{i}'
        j = i - ACC0 + 1
        coc, tyc, opc, cuc, orc = (f'{ACCc[k]}{i}' for k in ('co', 'type', 'open', 'cur', 'orate'))
        cur_i = f'{JCh["acccur"]}{i}'
        helper(ws, i, JCh['accco'], f'=IF({a}="",0,{idx(coc, "主体")})', INT)
        helper(ws, i, JCh['acctype'], f'=IF({a}="",0,{_chain_of(tyc, ACC_TYPES)})', INT)
        helper(ws, i, JCh['acccur'], f'=IF({a}="",0,IF({tr(cuc)}="",1,{idx(cuc, "币种代码")}))', INT)
        calc_cell(ws, i, ACCc['orate'], f'=IF(OR({a}="",{cur_i}<=1),"",{rate_at("1", cur_i)})', FX)
        helper(ws, i, JCh['accrate'], f'=IF({a}="",0,IF({cur_i}=1,1,IF(ISNUMBER({orc}),{orc},0)))', FX)
        auto(ws, i, ACCc['bal'], f'=IF({a}="","",ROUND({acct_bal(j)},2))', MONEY)
        auto(ws, i, ACCc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${ACCc["name"]}${ACC0}:{ACCc["name"]}{i},{esc(a)})>1', '账户名称重复（只认第一个）'),
            (f'{tr(coc)}=""', '所属主体没选（钱算哪个主体的）'),
            (f'{JCh["accco"]}{i}=0', '所属主体不在 ② 主体'),
            (f'AND({tr(tyc)}<>"",{JCh["acctype"]}{i}=0)', '类型只选 ' + '、'.join(ACC_TYPES)),
            (f'{cur_i}=0', '币种不在 ⑤ 币种'),
            (f'AND({tr(opc)}<>"",NOT(ISNUMBER({opc})))', '期初余额要填数字'),
            (f'AND({tr(orc)}<>"",NOT(ISNUMBER({orc})))', '期初汇率要填数字'),
            (f'AND({cur_i}>1,N({opc})<>0,{JCh["accrate"]}{i}=0)', '外币账户有期初余额，要有期初汇率（【月度汇率】开账那个月填，或在这里填）'),
            (f'{tr(tyc)}=""', '注意：类型没选'),
        ], empty_if=f'{a}=""'))
    dv(ws, '=L_主体', f'{ACCc["co"]}{ACC0}:{ACCc["co"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{ACCc["type"]}{ACC0}:{ACCc["type"]}{ACC1}')
    dv(ws, '=L_币种', f'{ACCc["cur"]}{ACC0}:{ACCc["cur"]}{ACC1}')
    tip_rules(ws, ACCc['tip'], ACC0, ACC1)
    # ⑦ 收支类别
    section(ws, 3, '⑦ 收支类别（资金台帐分类用；类型决定怎么记）', 'AC')
    heads(ws, 4, 'AC', ['收支类别★', '类型★', '利润表项目\n（费用才选）', '说明', '提示'], height=36)
    for i in range(CAT0, CAT1 + 1):
        p = CATS[i - CAT0] if i - CAT0 < len(CATS) else (None,) * 4
        for k, v in zip(('name', 'type', 'item', 'note'), p):
            c = inp(ws, i, CATc[k], v)
            if k == 'note':
                c.alignment = A_WRAP
        a = f'{CATc["name"]}{i}'
        it_ = tr(f'{CATc["item"]}{i}')
        helper(ws, i, JCh['cattype'], f'=IF({a}="",0,{_chain_of(CATc["type"] + str(i), CAT_TYPES)})', INT)
        helper(ws, i, JCh['catitem'], f'=IF({JCh["cattype"]}{i}={CT["费用"]},{_chain_of(CATc["item"] + str(i), PL_ITEMS)},0)', INT)
        auto(ws, i, CATc['tip'], codechain([
            (wild(a), WILD_MSG),
            (f'COUNTIF(${CATc["name"]}${CAT0}:{CATc["name"]}{i},{esc(a)})>1', '类别重复（只认第一个）'),
            (f'{JCh["cattype"]}{i}=0', '类型要选（' + '、'.join(CAT_TYPES) + '）'),
            (f'AND({JCh["cattype"]}{i}={CT["费用"]},{JCh["catitem"]}{i}=0)', '「费用」要选利润表项目'),
            (f'AND({JCh["cattype"]}{i}<>{CT["费用"]},{it_}<>"")', '注意：只有「费用」才用利润表项目（这个不算）'),
        ], empty_if=f'{a}=""'))
        want(i, 18 if not p[3] or len(p[3]) <= 23 else 30 if len(p[3]) <= 46 else 44)
    dv(ws, ','.join(CAT_TYPES), f'{CATc["type"]}{CAT0}:{CATc["type"]}{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'{CATc["item"]}{CAT0}:{CATc["item"]}{CAT1}')
    tip_rules(ws, CATc['tip'], CAT0, CAT1)
    for row in (4, WH0 - 1, CUR0 - 1, SC0 - 1):
        want(row, 36)
    for row, h in need.items():
        ws.row_dimensions[row].height = h
    for c in [HC] + list(JCh.values()):
        ws.column_dimensions[c].hidden = True


# ===================================================================== 月度汇率
def _hl(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    last = HL_TIP
    title(ws, f'{CO} · 月度汇率（1 外币＝几元人民币；从开账那个月起 {N_MON} 个月）', last)
    note(ws, '每个外币每个月两个数：记账汇率＝那个月的交易（销售汇总、平台账单、账单导入、资金台帐）都按这个折成人民币；月末汇率＝月底外币账户、外币店铺的'
             '未结算重估用的（空着＝下个月的记账汇率，再空＝本月的记账汇率）。记账汇率空着沿用上面最近一个月填的（橙色提醒）；一直没填过的，用到它的行是红字'
             '「没有汇率」。表头的币种跟着【基础资料】⑤ 币种。人民币＝1，不用填。', last, height=64)
    ws.freeze_panes = 'B4'
    head(ws, 3, 'A', '月份')
    widths(ws, {'A': 12, last: 50})
    for k in range(2, N_CUR + 1):
        cb, ce = HL_IN[k]
        head(ws, 3, cb, f'=IF(INDEX(币种代码,{k})&""="","（第{k}个币种）",INDEX(币种代码,{k})&"\n记账汇率")')
        head(ws, 3, ce, f'=IF(INDEX(币种代码,{k})&""="","",INDEX(币种代码,{k})&"\n月末汇率")')
        widths(ws, {cb: 10, ce: 10})
    head(ws, 3, last, '问题提示')
    for k in range(1, N_CUR + 1):
        head(ws, 3, HL_BU[k], f'记账用{k}', helper=True)
        head(ws, 3, HL_EU[k], f'月末用{k}', helper=True)
    ws.row_dimensions[3].height = 36
    for i in range(1, N_MON + 1):
        r = R0 + i - 1
        auto(ws, r, 'A', f'=EDATE(DATE(YEAR(开账日),MONTH(开账日),1),{i - 1})', 'yyyy"年"m"月"')
        for k in range(1, N_CUR + 1):
            if k == 1:
                helper(ws, r, HL_BU[1], 1, FX)
                helper(ws, r, HL_EU[1], 1, FX)
                continue
            cb, ce = HL_IN[k]
            inp(ws, r, cb, None, FX)
            inp(ws, r, ce, None, FX)
            prev = '0' if i == 1 else f'{HL_BU[k]}{r - 1}'
            helper(ws, r, HL_BU[k], f'=IF(ISNUMBER({cb}{r}),{cb}{r},{prev})', FX)
            nxt = f'IF(ISNUMBER({cb}{r + 1}),{cb}{r + 1},{HL_BU[k]}{r})' if i < N_MON else f'{HL_BU[k]}{r}'
            helper(ws, r, HL_EU[k], f'=IF(ISNUMBER({ce}{r}),{ce}{r},{nxt})', FX)
        ks = range(2, N_CUR + 1)
        bad_num = 'OR(' + ','.join(f'AND({tr(HL_IN[k][j] + str(r))}<>"",NOT(ISNUMBER({HL_IN[k][j]}{r})))' for k in ks for j in (0, 1)) + ')'
        used = lambda k: f'INDEX(币种在用,{k})=1'
        none_ = 'OR(' + ','.join(f'AND({used(k)},{HL_BU[k]}{r}=0)' for k in ks) + ')'
        blank = 'OR(' + ','.join(f'AND({used(k)},NOT(ISNUMBER({HL_IN[k][0]}{r})))' for k in ks) + ')'
        auto(ws, r, last, codechain([
            (bad_num, '汇率要填数字'),
            (f'AND({i}<=最后月序,{none_})', '有在用的外币没有汇率（这个月以前都没填过；用到它的行算不了）'),
            (f'AND({i}<=最后月序,{blank})', '注意：有在用的外币这个月的记账汇率空着（沿用上个月的）'),
        ]))
    tip_rules(ws, last, R0, HL1)
    for k in range(1, N_CUR + 1):
        ws.column_dimensions[HL_BU[k]].hidden = True
        ws.column_dimensions[HL_EU[k]].hidden = True


# ===================================================================== 商品（SKU）
def _sp(ws):
    C = SPc
    last = list_sheet(ws, SP_SPEC, C, SP_INPUT, SP_HIDDEN, SP1, f'{CO} · 商品（一个 SKU 一行，最多 {N_SKU} 个）',
                      'SKU编码＝我们自己的编码（各表都可以填它）；平台、ERP 用的别的编码填在别名编码 1～3，销售出库、采购按编码对的时候也认；编码、别名都对不上的再按'
                      '商品名称（完全一样）对。参考成本：没有库存还出库、第一次进货以前就出库时按这个算成本（空着＝0）。成本按「每个 SKU 每月一次加权平均」算（所有仓库一起），'
                      '仓库只管数量。右边灰格记到最后：当前库存数量、本年出库数量、最近一次进货单价。编码里不要有 * ? ~。',
                      {'code': 14, 'name': 22, 'cat': 11, 'spec': 12, 'unit': 6, 'a1': 13, 'a2': 13, 'a3': 13, 'ref': 10, 'price': 10, 'state': 7,
                       'note': 14, 'qty': 12, 'yout': 11, 'lastp': 11, 'tip': 46},
                      'C4', TAB_GRAY, note_h=64, fmts={'code': '@', 'a1': '@', 'a2': '@', 'a3': '@', 'ref': MONEY, 'price': MONEY})
    for r in range(R0, SP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        j = r - R0 + 1
        rr = lambda k: f'${C[k]}${R0}:${C[k]}${SP1}'
        cd, nm_ = c('code'), c('name')
        alias_bad = []
        for a_, k_ in (('a1', 'k1'), ('a2', 'k2'), ('a3', 'k3')):
            kk = c(k_)
            alias_bad.append(f'AND({kk}<>"",COUNTIF({rr("key")},{kk})-IF({kk}={c("key")},1,0)'
                             f'+COUNTIF({rr("k1")},{kk})+COUNTIF({rr("k2")},{kk})+COUNTIF({rr("k3")},{kk})-1>0)')
        bad = (f'OR({tr(cd)}="",{wild(cd)},COUNTIF(${C["key"]}${R0}:{C["key"]}{r},{c("key")})>1,'
               + ','.join(wild(c(a_)) for a_ in ('a1', 'a2', 'a3')) + ',' + ','.join(alias_bad) + ','
               f'{tr(nm_)}="",AND({tr(c("cat"))}<>"",{c("cat_i")}=0),AND({tr(c("ref"))}<>"",NOT(ISNUMBER({c("ref")}))),'
               f'AND({tr(c("price"))}<>"",NOT(ISNUMBER({c("price")}))),AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停售",{tr(c("state"))}<>"在售"))')
        yr = 'YEAR(最后记录日)'
        lk = f'_xlfn.MAXIFS({cg_("lk")},{cg_("sku_i")},{j})'
        fo = f'_xlfn.MINIFS({ck_("mi")},{ck_("sku")},{j},{ck_("use")},1)'
        fp_ = f'_xlfn.MINIFS({cg_("mi")},{cg_("sku_i")},{j},{cg_("ok")},1,{cg_("qty")},">0")'
        has_open = f'COUNTIFS({kc_("sku_i")},{j},{kc_("typ_i")},1,{kc_("ok")},1)>0'
        f = {
            'key': f'=IF({tr(cd)}="","",{skey(cd)})',
            'k1': f'=IF({tr(c("a1"))}="","",{skey(c("a1"))})',
            'k2': f'=IF({tr(c("a2"))}="","",{skey(c("a2"))})',
            'k3': f'=IF({tr(c("a3"))}="","",{skey(c("a3"))})',
            'nk': f'={tr(nm_)}',
            'cat_i': '=' + idx(c('cat'), '商品类别'),
            'ref_u': f'=IF(ISNUMBER({c("ref")}),{c("ref")},0)',
            'bad': f'=IF({bad},1,0)',
            'ok': f'=IF(AND({tr(cd)}<>"",{c("bad")}=0),1,0)',
            'qty': (f'=IF({c("ok")}=0,"",ROUND(SUMIFS({kc_("sq")},{kc_("sku_i")},{j},{kc_("ok")},1)+SUMIFS({cg_("qty")},{cg_("sku_i")},{j},'
                    f'{cg_("ok")},1)-SUMIFS({ck_("qn")},{ck_("sku")},{j},{ck_("use")},1),4))'),
            'yout': (f'=IF({c("ok")}=0,"",SUMIFS({ck_("qn")},{ck_("sku")},{j},{ck_("use")},1,{ck_("date")},">="&DATE({yr},1,1),'
                     f'{ck_("date")},"<="&DATE({yr},12,31)))'),
            'lastp': (f'=IF({c("ok")}=0,"",IF({lk}=0,"",ROUND(SUMIFS({cg_("amt")},{cg_("lk")},{lk})/SUMIFS({cg_("qty")},{cg_("lk")},{lk}),4)))'),
        }
        f['tip'] = codechain([
            (f'{tr(cd)}=""', '没填 SKU 编码'),
            (wild(cd), '编码里不能有 * ? ~（Excel 当通配符，会对错）'),
            (f'COUNTIF(${C["key"]}${R0}:{C["key"]}{r},{c("key")})>1', 'SKU 编码重复（只认第一个）'),
            ('OR(' + ','.join(wild(c(a_)) for a_ in ('a1', 'a2', 'a3')) + ')', '别名编码里不能有 * ? ~'),
            ('OR(' + ','.join(alias_bad) + ')', '别名编码跟别的 SKU 的编码、别名重复（会对错）'),
            (f'{tr(nm_)}=""', '没填商品名称'),
            (f'AND({tr(c("cat"))}<>"",{c("cat_i")}=0)', '商品类别不在【基础资料】⑧'),
            (f'AND({tr(c("ref"))}<>"",NOT(ISNUMBER({c("ref")})))', '参考成本要填数字'),
            (f'AND({tr(c("price"))}<>"",NOT(ISNUMBER({c("price")})))', '参考售价要填数字'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停售",{tr(c("state"))}<>"在售")', '状态只填 停售（空着＝在售）'),
            (f'COUNTIF(${C["nk"]}${R0}:{C["nk"]}{r},{esc(c("nk"))})>1', '注意：商品名称跟上面的 SKU 一样（按名称对的时候只认第一个）'),
            (f'AND({tr(c("ref"))}="",{fo}>0,NOT({has_open}),OR({fp_}=0,{fo}<{fp_}))',
             '注意：参考成本没填（第一次进货以前就有出库，那时的成本按参考成本算，空着＝0）'),
            (f'N({c("qty")})<-0.000001', '注意：当前库存是负数（出库比进货多：查漏记的采购、期初）'),
        ], empty_if=f'AND({tr(cd)}="",{tr(nm_)}="",{tr(c("a1"))}="",{tr(c("a2"))}="",{tr(c("a3"))}="")')
        put(ws, r, C, f, SP_HIDDEN, {'qty': QTY, 'yout': QTY, 'lastp': '#,##0.00##', 'ref_u': MONEY})
    finish(ws, C, SP_HIDDEN, C['tip'], SP1, last)
    dv(ws, '=L_商品类别', f'{C["cat"]}{R0}:{C["cat"]}{SP1}', warn=True)
    dv(ws, '在售,停售', f'{C["state"]}{R0}:{C["state"]}{SP1}')
    print_to_last(ws, [C['code'], C['name']], C['bad'], last, SP1)


# ===================================================================== 店铺
def _dp(ws):
    C = DPc
    last = list_sheet(ws, DP_SPEC, C, DP_INPUT, DP_HIDDEN, DP1, f'{CO} · 店铺（一家网店一行，最多 {N_DP} 家）',
                      '每家网店一行：店铺名称（各表都用它）、所属主体、平台、币种（淡绿＝平台的默认币种；Shopee 这种按站点不同的要自己选）。结算账户＝这家店的货款进哪个钱包'
                      '（抖店、京东钱包、支付宝、TikTok／Shopee 钱包、PingPong 等收款工具；先在【基础资料】⑥ 加账户，币种要跟店铺一样），平台账单、账单导入记的结算、扣费都进'
                      '这个账户；空着＝平台直接打到银行（资金台帐记「店铺回款」）。发货仓库＝销售出库没填仓库时用的。扣点率、结算周期空着按【基础资料】④ 平台。'
                      '分摊权重：公共费用「按权重」分到店铺才用。期初未结算、期初保证金＝开账那天的（店铺币种的原币）。右边灰格记到最后，都是原币。',
                      {'name': 18, 'co': 10, 'plat': 11, 'cur': 7, 'site': 9, 'region': 6, 'wallet': 16, 'wh': 11, 'rate': 9, 'cyc': 10, 'weight': 9,
                       'opend': 16, 'state': 7, 'r0': 13, 'd0': 12, 'note': 14, 'unset': 14, 'dep': 13, 'wbal': 14, 'curx': 6, 'tip': 48},
                      'B4', TAB_GRAY, note_h=90, fmts={'opend': DATE_CN, 'r0': MONEY, 'd0': MONEY, 'rate': RATE, 'weight': GEN, 'cyc': GEN})
    for r in range(R0, DP1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        calc_cell(ws, r, C['cur'], (f'=IF(OR({n}="",{c("pl_i")}=0),"",IF(INDEX(平台币种序,MAX(1,{c("pl_i")}))>0,'
                                    f'INDEX(币种代码,INDEX(平台币种序,MAX(1,{c("pl_i")})))&"",""))'), GEN)
        f = {
            'co_i': '=' + idx(c('co'), '主体'),
            'pl_i': '=' + idx(c('plat'), '平台'),
            'reg': f'=IF({c("pl_i")}=0,0,INDEX(平台区域码,{c("pl_i")}))',
            'cur_i': f'=IF({tr(c("cur"))}="",IF({c("reg")}=1,1,0),{idx(c("cur"), "币种代码")})',
            'acc_i': '=' + idx(c('wallet'), '账户'),
            'aco_i': f'=IF({c("acc_i")}=0,0,INDEX(账户主体序,{c("acc_i")}))',
            'acur_i': f'=IF({c("acc_i")}=0,0,INDEX(账户币种序,{c("acc_i")}))',
            'wh_i': '=' + idx(c('wh'), '仓库'),
            'rate_u': (f'=IF({tr(c("rate"))}="",IF({c("pl_i")}>0,INDEX(平台扣点,{c("pl_i")}),0),'
                       f'IF({rate_of(c("rate"))}="",0,{rate_of(c("rate"))}))'),
            'cyc_u': f'=IF(ISNUMBER({c("cyc")}),MAX(0,{c("cyc")}),IF({c("pl_i")}>0,INDEX(平台周期,{c("pl_i")}),15))',
            'w_u': f'=IF(ISNUMBER({c("weight")}),MAX(0,{c("weight")}),0)',
            'orate': f'=IF({c("cur_i")}<=1,1,{rate_at("1", c("cur_i"))})',
            'nocur': f'=IF(AND({n}<>"",{c("pl_i")}>0,{c("cur_i")}=0),1,0)',
            'ok': f'=IF(AND({n}<>"",OR({c("tip")}="",LEFT({c("tip")},2)="注意",LEFT({c("tip")},1)="（")),1,0)',
            'region': f'=IF({c("reg")}=0,"",CHOOSE({c("reg")},"国内","跨境"))',
            'unset': f'=IF({c("ok")}=0,"",ROUND({store_unset(i)},2))',
            'dep': (f'=IF({c("ok")}=0,"",ROUND(N({c("d0")})+SUMIFS({zd_("dep")},{zd_("s_i")},{i},{zd_("mi")},">0")'
                    f'+SUMIFS({dr_("dp")},{dr_("st")},{i})-SUMIFS({zj_("samt")},{zj_("s_i")},{i},{zj_("eff")},{CT["保证金"]}),2))'),
            'wbal': f'=IF(OR({c("ok")}=0,{c("acc_i")}=0),"",INDEX(账户余额,{c("acc_i")}))',
            'curx': f'=IF(OR({c("ok")}=0,{c("cur_i")}=0),"",INDEX(币种代码,{c("cur_i")})&"")',
        }
        wtype = f'INDEX(账户类型码,MAX(1,{c("acc_i")}))'
        whco = f'INDEX(仓库主体序,MAX(1,{c("wh_i")}))'
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{n},{esc(n)})>1', '店铺名称重复（只认第一个）'),
            (f'{tr(c("co"))}=""', '所属主体没选'),
            (f'{c("co_i")}=0', '所属主体不在【基础资料】② 主体'),
            (f'{tr(c("plat"))}=""', '平台没选'),
            (f'{c("pl_i")}=0', '平台不在【基础资料】④ 平台'),
            (f'AND({tr(c("cur"))}="",{c("cur_i")}=0)', '币种没选（跨境平台要选店铺的币种：USD、MYR、PHP…）'),
            (f'{c("cur_i")}=0', '币种不在【基础资料】⑤ 币种'),
            (f'AND({tr(c("wallet"))}<>"",{c("acc_i")}=0)', '结算账户不在【基础资料】⑥ 资金账户'),
            (f'AND({c("acc_i")}>0,{c("aco_i")}=0)', '结算账户在【基础资料】⑥ 没设所属主体'),
            (f'AND({c("acc_i")}>0,{c("acur_i")}<>{c("cur_i")})', '结算账户（钱包）的币种跟店铺不一样（要一样）'),
            (f'AND({tr(c("wh"))}<>"",{c("wh_i")}=0)', '发货仓库不在【基础资料】③ 仓库'),
            (f'AND({tr(c("rate"))}<>"",{rate_of(c("rate"))}="")', '扣点率要填数字（5% 这样）'),
            (f'AND({tr(c("cyc"))}<>"",NOT(ISNUMBER({c("cyc")})))', '结算周期填天数（例如 15）'),
            (f'AND({tr(c("weight"))}<>"",NOT(ISNUMBER({c("weight")})))', '分摊权重要填数字'),
            (optdate(c('opend')), '开店日期不对'),
            (f'AND({tr(c("state"))}<>"",{tr(c("state"))}<>"停用",{tr(c("state"))}<>"在用")', '状态只填 停用（空着＝在用）'),
            (f'AND({tr(c("r0"))}<>"",NOT(ISNUMBER({c("r0")})))', '期初未结算要填数字'),
            (f'AND({tr(c("d0"))}<>"",NOT(ISNUMBER({c("d0")})))', '期初保证金要填数字'),
            (f'AND({c("cur_i")}>1,N({c("r0")})+N({c("d0")})<>0,{c("orate")}=0)', '外币店铺有期初，【月度汇率】开账那个月要有这个币种的汇率'),
            (f'AND({c("acc_i")}>0,{c("aco_i")}<>{c("co_i")})', '注意：结算账户是别的主体的（结算的钱自动记两个主体的内部往来）'),
            (f'AND({c("acc_i")}>0,{wtype}<>3,{wtype}<>4,{wtype}<>5)', '注意：结算账户的类型不是平台钱包、收款工具或支付宝'),
            (f'AND({c("wh_i")}>0,{whco}<>{c("co_i")})', '注意：发货仓库是别的主体的（成本自动记两个主体的内部往来）'),
            (f'{tr(c("wh"))}=""', '注意：没设发货仓库（销售出库没填仓库的按第一个仓库）'),
            (f'{c("acc_i")}=0', '（没有结算账户：平台直接打到银行，资金台帐记「店铺回款」）'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, DP_HIDDEN, {'unset': MONEY, 'dep': MONEY, 'wbal': MONEY, 'rate_u': '0.0000', 'orate': FX, 'region': None, 'curx': None})
    finish(ws, C, DP_HIDDEN, C['tip'], DP1, last)
    dv(ws, '=L_主体', f'{C["co"]}{R0}:{C["co"]}{DP1}')
    dv(ws, '=L_平台', f'{C["plat"]}{R0}:{C["plat"]}{DP1}')
    dv(ws, '=L_币种', f'{C["cur"]}{R0}:{C["cur"]}{DP1}')
    dv(ws, '=L_账户', f'{C["wallet"]}{R0}:{C["wallet"]}{DP1}')
    dv(ws, '=L_仓库', f'{C["wh"]}{R0}:{C["wh"]}{DP1}')
    dv(ws, '在用,停用', f'{C["state"]}{R0}:{C["state"]}{DP1}')
    print_to_last(ws, [C['name']], C['w_u'], last, DP1)


# ===================================================================== 往来单位
def _dw(ws):
    C = DWc
    last = list_sheet(ws, DW_SPEC, C, DW_INPUT, DW_HIDDEN, DW1, f'{CO} · 往来单位（供应商、快递物流和货代、股东、员工、借款方…）',
                      '一个单位一行，名称用平常记账的简称（采购入库、资金台帐、对账登记都用它）。类型决定资金台帐默认的收支类别：供应商＝付货款，快递物流（含货代、'
                      '头程物流）＝店铺费用结算，股东、借款方、员工、其他＝股东、借款、往来。默认主体：这个单位只跟一个主体往来的填上（资金台帐用别的主体的账户付它，'
                      '自动记内部往来）。要发票：要票的空着或选「是」，不要的选「否」。期初应付、其他往来在【期初余额】填（人民币）。右边灰格记到最后（人民币）。',
                      {'name': 18, 'type': 9, 'dco': 12, 'need': 8, 'contact': 10, 'phone': 13, 'note': 18, 'ap': 15, 'o': 15, 'ninv': 15,
                       'tip': 36},
                      'B4', TAB_GRAY, note_h=64)
    for r in range(R0, DW1 + 1):
        c = lambda k: f'{C[k]}{r}'
        i = r - R0 + 1
        n = c('name')
        f = {
            'type_i': f'=IF({n}="",0,{_chain_of(c("type"), DW_TYPES)})',
            'dco_i': '=' + idx(c('dco'), '主体'),
            'need_u': f'=IF({tr(c("need"))}="否",0,1)',
            'ok': f'=IF(AND({n}<>"",OR({c("tip")}="",LEFT({c("tip")},2)="注意",LEFT({c("tip")},1)="（")),1,0)',
            'ap': f'=IF({c("ok")}=0,"",ROUND({party_ap(i)},2))',
            'o': (f'=IF({c("ok")}=0,"",ROUND(SUMIFS({qc_("amt")},{qc_("it")},2,{qc_("p_i")},{i},{qc_("ok")},1)'
                  f'-SUMIFS({zj_("cnet")},{zj_("p_i")},{i},{zj_("eff")},{CT["往来"]}),2))'),
            'ninv': (f'=IF({c("ok")}=0,"",IF(AND({c("need_u")}=0,COUNTIFS({fp_("p_i")},{i},{fp_("d_i")},2,{fp_("ok")},1)=0),"不要票",'
                     f'ROUND(SUMIFS({cg_("amt")},{cg_("sup_i")},{i},{cg_("mi")},">0",{cg_("need_u")},1)'
                     f'-SUMIFS({fp_("tot")},{fp_("p_i")},{i},{fp_("d_i")},2,{fp_("ok")},1),2)))'),
        }
        f['tip'] = codechain([
            (wild(n), WILD_MSG),
            (f'COUNTIF(${C["name"]}${R0}:{n},{esc(n)})>1', '名称重复（只认第一个）'),
            (f'{tr(c("type"))}=""', '类型没选'),
            (f'{c("type_i")}=0', '类型只选 ' + '、'.join(DW_TYPES)),
            (f'AND({tr(c("dco"))}<>"",{c("dco_i")}=0)', '默认主体不在【基础资料】② 主体'),
            (f'AND({tr(c("need"))}<>"",{tr(c("need"))}<>"是",{tr(c("need"))}<>"否")', '要发票填 是 或 否'),
        ], empty_if=f'{n}=""')
        put(ws, r, C, f, DW_HIDDEN, {'ap': MONEY, 'o': MONEY, 'ninv': MONEY})
    finish(ws, C, DW_HIDDEN, C['tip'], DW1, last)
    dv(ws, ','.join(DW_TYPES), f'{C["type"]}{R0}:{C["type"]}{DW1}')
    dv(ws, '=L_主体', f'{C["dco"]}{R0}:{C["dco"]}{DW1}')
    dv(ws, '是,否', f'{C["need"]}{R0}:{C["need"]}{DW1}')
    print_to_last(ws, [C['name']], C['need_u'], last, DW1)


# ===================================================================== 账单分类
def _fl(ws):
    C = FLc
    last = list_sheet(ws, FL_SPEC, C, FL_INPUT, FL_HIDDEN, FL1, f'{CO} · 账单分类（【账单导入】按关键词把每一笔钱分到项目；越下面的越优先）',
                      '【账单导入】每一行的「类型＋备注」里有这个关键词（不分大小写）、平台空着或＝这家店的平台，就分到这个项目；几行都对得上的取最下面那一行，所以通用的写在上面、'
                      '具体的写在下面（例如上面「服务费→平台扣费」，下面「提现手续费→其他扣款」）。拿到平台实际的导出后，没分类的（橙色）在这里补关键词，或者在【账单导入】右边'
                      '「项目」手选。项目：结算货款、平台扣费、售后退款（这三个是结算净额，冲应收平台款）、推广物流扣费、其他扣款、其他收入、保证金（都算钱包变动）、'
                      '提现、充值转入（钱包和银行之间倒：资金台帐要记内部转账，这里只拿来核对）、不计（冻结、解冻）。关键词里不要有 * ? ~。',
                      {'plat': 13, 'kw': 22, 'pj': 13, 'note': 40, 'tip': 36}, 'B4', TAB_GRAY, note_h=90)
    for i, (pf, kw, pj, nt) in enumerate(KEYWORDS):
        r = R0 + i
        for k, v in zip(('plat', 'kw', 'pj', 'note'), (pf, kw, pj, nt)):
            if v is not None:
                ws[f'{C[k]}{r}'] = v
    for r in range(R0, FL1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {
            'pf_i': '=' + idx(c('plat'), '平台'),
            'pj_i': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},项目名,0),0))',
            'ok': f'=IF(AND({tr(c("kw"))}<>"",OR({c("tip")}="",LEFT({c("tip")},2)="注意",LEFT({c("tip")},1)="（")),1,0)',
            'kwu': f'=IF({c("ok")}=1,{tr(c("kw"))},"")',
        }
        f['tip'] = codechain([
            (f'{tr(c("kw"))}=""', '没填关键词'),
            (wild(c('kw')), '关键词里不能有 * ? ~'),
            (f'{tr(c("pj"))}=""', '项目没选'),
            (f'{c("pj_i")}=0', '项目只选 ' + '、'.join(PJ_NAMES)),
            (f'AND({tr(c("plat"))}<>"",{c("pf_i")}=0)', '平台不在【基础资料】④ 平台'),
        ], empty_if=f'AND({tr(c("plat"))}="",{tr(c("kw"))}="",{tr(c("pj"))}="")')
        put(ws, r, C, f, FL_HIDDEN, {'kwu': None})
    finish(ws, C, FL_HIDDEN, C['tip'], FL1, last)
    dv(ws, '=L_平台', f'{C["plat"]}{R0}:{C["plat"]}{FL1}')
    dv(ws, ','.join(PJ_NAMES), f'{C["pj"]}{R0}:{C["pj"]}{FL1}')
    print_to_last(ws, [C['kw']], C['pf_i'], last, FL1)
