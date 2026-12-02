"""A097: put 语荟's data (extract97.load) into the books, write the 搬资料说明 sheet (工程合同 book) and check the recalculated books
against her own totals. Only for the 2026-12-02 upload.

apply(wb, D)        writes the data (tdata97.fill) and the source comments
fill_report(wb)     the report book opens on the last month, all companies, 项目明细 = 上海前滩2102
note_sheet(wb, D)   the 搬资料说明 sheet
verify(src, D)      after the LibreOffice recalculation (src = the merged copy, values): prints every check"""
import datetime as dt

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font

from layout97 import *
from common import F_TITLE, FILL_TITLE, F_SECTION, F_PLAIN, F_HEAD, FILL_HEAD, BORDER, A_WRAP
import tdata97
import tmodel97
import extract97 as X

NOTE_SHEET = '搬资料说明'
VIEW = dict(name='最后一个月、全部公司', year=None, month=None, co=None, pj='上海前滩2102', taxmode='实缴')

COMMENT_COL = {FJ: (FJc, FJ0), HT: (HTc, HT0), CZ: (CZc, CZ0), TZ: (TZc, TZ0)}


def apply(wb, D):
    tdata97.fill(wb, D)
    for (sheet, i, key), text in D['comments'].items():
        if sheet not in wb.sheetnames:
            continue
        cmap, r0 = COMMENT_COL[sheet]
        c = wb[sheet][f'{cmap[key]}{r0 + i}']
        c.comment = Comment(text, '搬资料')
    if CS in wb.sheetnames:
        ws = wb[CS]
        for i, c in enumerate(D['companies']):
            ws[f'{COc["note"]}{CO0 + i}'] = X.CO_NOTES.get(c[0])


def fill_report(wb):
    tdata97.fill_view(wb, VIEW)


def model(D):
    return tmodel97.Model(D, VIEW)


def checks(D, M):
    """her totals vs what the books work out (M = the model of the books; verify() reads the books themselves)"""
    S = D['src']
    out = {}
    # accounts
    acc = []
    for i, a in enumerate(M.acc):
        z = M.ZD[i]
        want = S['bank_end'].get(a['name'])
        acc.append((a['name'], round(N0(a['open']), 2), round(z['me'], 2) + 0.0, want))
    out['acc'] = acc
    # categories by month (her 收入汇总表 / 支出汇总表 use the original 明细科目)
    cm = []
    for (sheet, cat), months in S['cat_month'].items():
        side = 'inc' if sheet == '收入汇总表' else 'exp'
        ours = [round(sum(float(x[side] or 0) for x in D['fj'] if x['cat0'] == cat and x['date'].month == m), 2) for m in range(1, 13)]
        cm.append((sheet, cat, round(sum(months), 2), round(sum(ours), 2), [m for m in range(12) if abs(ours[m] - (months[m] or 0)) > 0.005]))
    out['cat'] = cm
    # projects (her 项目收支汇总: 收款总额, 付款总额)
    pj = []
    for name, row in S['proj_sum'].items():
        rows = [x for x in D['fj'] if x['pj'] == name]
        inc = round(sum(float(x['inc'] or 0) for x in rows), 2)
        exp = round(sum(float(x['exp'] or 0) for x in rows), 2)
        pj.append((name, round(row['收款总额'], 2), inc, round(row['付款总额'], 2), exp))
    out['pj'] = pj
    # contracts vs 项目汇总 (rows of the same 项目汇总 row added up)
    by_row = {}
    for spec in X.CONTRACT_SPECS:
        by_row.setdefault(spec['sumrow'], []).append(spec['no'])
    nos = [h['no'] for h in M.ht]
    ct = []
    for r, s in S['summary'].items():
        hs = [M.HD[nos.index(no)] for no in by_row.get(r, [])]
        ours = dict(amt=sum(h['amt'] for h in hs), v=sum(h['v2'] for h in hs), i=sum(h['i2'] for h in hs), c=sum(h['c2'] for h in hs))
        ct.append((r, s['pj'], s['party'], by_row.get(r, []), {k: round(s[k], 2) for k in ('amt', 'v', 'i', 'c')},
                   {k: round(v, 2) for k, v in ours.items()}))
    out['contracts'] = ct
    return out


def N0(v):
    return v if isinstance(v, (int, float)) else 0


def note_sheet(wb, D):
    if CS not in wb.sheetnames:
        return
    M = model(D)
    ck = checks(D, M)
    ws = wb.create_sheet(NOTE_SHEET, 1)
    ws.sheet_properties.tabColor = '00C00000'
    ws.column_dimensions['A'].width = 22
    for c_, w in zip('BCDEFG', (16, 16, 16, 16, 16, 30)):
        ws.column_dimensions[c_].width = w
    t = ws.cell(1, 1, 'A097 搬资料说明（2026-12-02 她传的两本：银行日记账、收款开票及核算产值）')
    t.font, t.fill = F_TITLE, FILL_TITLE
    ws.merge_cells('A1:G1')
    r = 3

    def para(text, bold=False):
        nonlocal r
        c = ws.cell(r, 1, text)
        c.alignment = Alignment(wrap_text=True, vertical='top')
        c.font = F_SECTION if bold else F_PLAIN
        ws.merge_cells(f'A{r}:G{r}')
        ws.row_dimensions[r].height = 16 * max(1, -(-len(text) // 70)) + 2
        r += 1

    def table(head, rows, fmts=None):
        nonlocal r
        for j, h in enumerate(head):
            c = ws.cell(r, 1 + j, h)
            c.font, c.fill, c.border = F_HEAD, FILL_HEAD, BORDER
            c.alignment = Alignment(wrap_text=True, horizontal='center')
        r += 1
        for row in rows:
            for j, v in enumerate(row):
                c = ws.cell(r, 1 + j, v)
                c.border = BORDER
                if isinstance(v, (int, float)):
                    c.number_format = '#,##0.00;[Red]-#,##0.00;"-"'
            r += 1
        r += 1
    S = D['src']
    para('一、搬了什么', True)
    para(f'资金台帐：凭证录入 2026 年 1～11 月 {S["n_journal"]} 行全部搬过来（日期、对方名称、账户名称、项目名称、明细科目、摘要、收入、支出、有无发票、'
         f'备注、申请人照抄；每一行的「备注」格有批注写原来是凭证录入第几行）。收入合计 {S["head_inc"]:,.2f}、支出合计 {S["head_exp"]:,.2f} 跟凭证录入表头一样。')
    para(f'账户设置：参数设置的 {len(D["accounts"])} 个账户和 2026-01-01 的期初余额，都算语荟；保理、银行承兑汇票、商业承兑汇票、支票按票据／保理，'
         '丁总农行、勇峰-肖海静按个人卡，无为农商04 状态写已注销。开账日期 2026-01-01。')
    para(f'工程合同：公司 语荟、罗铝、硕旻（罗铝、硕旻签了她项目汇总里的几个合同；全称都待确认，另外几家公司还没名字）；往来单位 {len(D["units"])} 个'
         f'（凭证录入的对方名称和合同方；安徽语荟、上海罗铝、上海硕旻的对应公司选了我们自己的公司）；项目 {len(D["projects"])} 个（参数设置的项目名称）；'
         f'合同 {len(D["contracts"])} 个：项目汇总 11 行记成 12 个合同（南通-东徽在她的表里是罗铝材料＋硕旻劳务合在一起，拆成两个；南通-巨名也是两家合在一起，'
         '先照项目汇总记成罗铝一个合同），'
         f'另外 {len(S["auto"])} 个是按资金台帐的收款建的（湖北中烟、深圳金控等她的项目汇总没有的项目，收入口径＝收款）。')
    para(f'产值确认 {len(D["cz"])} 行（前滩、先声一标、先声二标有月度产值的 2026 年月份）；销项发票 {len(D["xx"]) - 2} 行（她的项目表里 2026 年开的票，'
         f'发票号码「迁移-xxx」，金额、税额按合同税率倒算）；往来调整 {len(D["tz"])} 行（代付劳务 2 行、罗铝和硕旻的合同 2026 年收到的款记「其他方式收款」：'
         '这套没有罗铝、硕旻的银行流水）。2026 年以前的产值、开票、收款填在合同的「开账前累计」。')
    para('二、怎么搬的（要知道的几件事）', True)
    rec = '；'.join(f'凭证录入第 {row} 行「{memo}」{-amt:,.2f} 改成{new}' for row, old, new, memo, amt in S['reclass'])
    para(f'1. 明细科目「应交税费」里摘要写个税、企业所得税的 {len(S["reclass"])} 行改成「个税」「企业所得税」（报表要分开算）：{rec}。'
         '「25年所得税/增值税及附加26.4」40,116.95 两种合在一起，留在应交税费（增值税及附加）。')
    para('2. 自己账户之间转钱：她记成「公司往来」对方「安徽语荟」的，安徽语荟的对应公司选了语荟，所以算自己账户之间转账（报表的内部转账未达应该是 0）。'
         '跟上海罗铝的公司往来算语荟和罗铝之间的内部往来（这套没有罗铝的帐，所以合计时对不平，首页会列出来）。上海冠洲先当外面的单位（其他应收应付），是不是集团的公司要确认。')
    para('3. 合同的收款：语荟的合同 2026 年的收款就是资金台帐的「销售商品收入」（对方名称跟合同方不一样的，这家公司在这个项目只有一个合同就算它，'
         '例如燕子矶的安徽尚云）；代付劳务记往来调整。罗铝、硕旻的合同 2026 年的收款记往来调整「其他方式收款」，罗铝、硕旻的资产负债表会有待查（钱在他们自己的账户）。')
    para('4. 期初往来、期初余额（借款、固定资产、实收资本）她的表里没有，空着；所以 2026-01-01 的未分配利润＝账户期初＋开账时应收（倒算）。往来余额只算 2026 年的发生。')
    para('三、跟她的表对数', True)
    para('① 账户余额（资金台帐记到 11-30 的余额 vs 银行账户汇总的期末余额）：')
    table(['账户', '期初', '资金台帐期末', '银行账户汇总', '差'],
          [(n, o, me, w, (round(me - w, 2) + 0.0 if isinstance(w, (int, float)) else None)) for n, o, me, w in ck['acc']])
    para('② 项目收支（资金台帐每个项目的收入、支出 vs 项目收支汇总的收款总额、付款总额）：')
    table(['项目', '她的收款总额', '资金台帐收入', '她的付款总额', '资金台帐支出', '差（收－收，付－付）'],
          [(n, a, b, c_, e, f'{round(b - a, 2):,.2f}／{round(e - c_, 2):,.2f}') for n, a, b, c_, e in ck['pj'] if a or b or c_ or e])
    para('③ 收入汇总表、支出汇总表（按原来的明细科目、每个月）：')
    table(['表', '明细科目', '她的合计', '资金台帐', '对不上的月份'],
          [(s_, c_, a, b, '、'.join(str(m + 1) for m in bad) or '一样') for s_, c_, a, b, bad in ck['cat'] if a or b])
    para('④ 项目汇总（每一行：合同总价、已完成产值、已开票、已收款 vs 工程合同算的累计）：')
    rows = []
    for rr, p, party, nos, her, ours in ck['contracts']:
        rows.append((f'{p}／{party}', her['amt'], ours['amt'], her['v'], ours['v']))
        rows.append(('　开票、收款', her['i'], ours['i'], her['c'], ours['c']))
    table(['项目汇总这一行', '她：合同／开票', '我们：合同／开票', '她：产值／收款', '我们：产值／收款'], rows)
    para('燕子矶的收款多 87,330.68：2026 年收的质保金（资金台帐安徽尚云 2026 年的收款），她的项目汇总还没加。东徽的产值差 0.01：材料、劳务结算产值四舍五入。')
    selfm = {}
    for x in M.fj:
        if x['ok'] and x['ui'] > 0 and M.un_oi[x['ui'] - 1] == x['ci'] and x['ty'] == T_WL:
            selfm[x['date'].month] = round(selfm.get(x['date'].month, 0) + x['amt'], 2)
    bad_m = '；'.join(f'{m} 月收入比支出{"多" if v > 0 else "少"} {abs(v):,.2f}' for m, v in sorted(selfm.items()) if abs(v) > 0.005)
    para('⑤ 自己账户之间转账（对方名称＝安徽语荟的公司往来，转出、转入应该一样）：' + (bad_m or '每个月都对平') +
         '。报表的「内部转账未达」就是这个差，请查那几个月是不是少记了一边或金额写错。')
    para('四、搬完的结果（2026 年 1～11 月，报表本首页空着就是 11 月）', True)
    lines = [('营业收入', '营业收入'), ('营业成本', '营业成本合计'), ('毛利', '毛利'), ('利润总额', '利润总额'), ('净利润', '净利润')]
    table(['项目'] + [c[0] for c in D['companies']] + ['合计'],
          [(lab,) + tuple(round(M.YD[(c, ln)][13], 2) for c in range(1, len(D['companies']) + 1)) + (round(M.YD[(N_CO + 1, ln)][13], 2),)
           for lab, ln in lines])
    bl = [('货币资金', '货币资金'), ('应收账款', '应收账款'), ('其他应收款（含待查）', '其他应收款'), ('内部往来（应收）', '内部往来（应收）'),
          ('内部转账未达', '内部转账未达'), ('资产合计', '资产合计'), ('其他应付款', '其他应付款'), ('预收账款', '预收账款'),
          ('未分配利润', '未分配利润'), ('核对（0 才对）', '核对')]
    table(['11 月末'] + [c[0] for c in D['companies']] + ['合计'],
          [(lab,) + tuple(round(M.BD[('2', c, ln)], 2) for c in range(1, len(D['companies']) + 1)) + (round(M.BD[('2', N_CO + 1, ln)], 2),)
           for lab, ln in bl])
    para('罗铝的其他应收款是待查：罗铝的合同 2026 年收的款记「其他方式收款」（钱在罗铝自己的账户，这套没有罗铝的流水）。语荟的内部往来（应收）是跟上海罗铝的公司往来'
         '（语荟付给罗铝的比收回来的多），罗铝那边没有帐，所以合计时没抵掉。其他应收、其他应付是个人往来、上海冠洲等的 2026 年发生（没有期初）。')
    para('五、要确认的', True)
    for i, q in enumerate(QUESTIONS, 1):
        para(f'{i}. {q}')
    return ws


QUESTIONS = [
    '集团 6 家公司的简称和全称（现在只填了语荟、罗铝、硕旻，全称都空着；贴电子税务局的发票要按全称认公司）。',
    '上海冠洲是不是集团的公司（是的话在往来单位选对应公司）；肖海静（无为勇峰）是员工还是供应商。',
    '罗铝、硕旻的银行日记账：它们的合同 2026 年收的款现在记「其他方式收款」（待查），有流水就可以照语荟这样搬。',
    '南通-巨名：她的项目汇总是罗铝材料＋硕旻劳务合在一起（硕旻 2026-02-13 开票 145,000、收款 450,000 也记在罗铝的合同上），要不要拆开；'
    '先声二标的月度产值含劳务，劳务 380,540.66 先放 2026 年 1 月。',
    '产值没有分月的合同（燕子矶、桐乡、南通-中远、闵行映江、南通的卓艺和东徽）：全部放开账前累计产值；2026 年每个月的产值以后在【产值确认】登记。',
    '迁移的销项发票按合同税率倒算金额、税额（语荟、罗铝 13%，硕旻 3%）；电子税务局的真实导出贴进来以前，先删掉「迁移-xxx」那几行。',
    '期初往来（2026-01-01 欠供应商的、上海罗铝、上海冠洲、个人往来的余额）、借款、固定资产、实收资本。',
    '按资金台帐收款建的 5 个合同（湖北中烟、深圳金控自用区、深圳金控氧化板、北京颐提港、南京三山街）的合同金额、签约公司、产值和开票。',
    '质保金到期日（她的表写 2 年，没有日期）、合同的结算日期。',
]


def verify(src, D):
    """the recalculated merged copy vs her totals and the model"""
    M = model(D)
    ck = checks(D, M)
    bad = 0
    ws = src[ZD]
    from tview97 import table_cols, LD0
    C = table_cols(ws, ['name', 'me'])
    print('账户余额（表 vs 银行账户汇总）:')
    for i, (n, o, me, want) in enumerate(ck['acc']):
        got = ws.cell(LD0 + i, C['me']).value
        flag = '' if isinstance(want, (int, float)) and abs((got or 0) - want) < 0.005 else '  ✘'
        bad += bool(flag) and isinstance(want, (int, float))
        print(f'   {n}: 期初 {o:,.2f} 表 {got:,.2f} 她 {want}{flag}')
    print('项目汇总（我们的累计 vs 她的）:')
    for r, p, party, nos, her, ours in ck['contracts']:
        diffs = {k: round(ours[k] - her[k], 2) for k in her if abs(ours[k] - her[k]) > 0.005}
        print(f'   第{r}行 {p}／{party} {nos}: {diffs or "一样"}')
    print('项目收支:', [(n, round(b - a, 2), round(e - c_, 2)) for n, a, b, c_, e in ck['pj'] if abs(b - a) > 0.005 or abs(e - c_) > 0.005])
    print('收支汇总表:', [(s_, c_, a, b, bad_) for s_, c_, a, b, bad_ in ck['cat'] if bad_])
    from tview97 import compare
    res = compare(src, M)
    print(f'books vs model: {res.ok} ok, {len(res.bad)} differ')
    for w in res.bad[:40]:
        print('   ✘', w)
    from ledger97 import BDL, bd_col
    bs = src[BD]
    for c in range(1, 4):
        print(f'资产负债表核对 公司{c}:', bs[f'{bd_col("2", c)}{BDL["核对"]}'].value, '待查', bs[f'{bd_col("2", c)}{BDL["待查"]}'].value)
    return bad + len(res.bad)
