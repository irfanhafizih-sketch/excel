"""A118 正式版（最新版/，第二版 2026-12-17）：
① 她原来的「2026年12月收支出明细表」截图（A118/原版/2026-12-15/codex-clipboard-….jpg）上看得到的：7 个账户和「至11月30日」的余额
   （开账 2026-12-01 的期初；第一版把「备用金 俸」看成「倖」，这版改过来）、收支类别和行（presets118 已经照截图的名称和顺序）、
   12 月 1 日看得到的 5 笔流水（都在交行对公）。截图上 12 月的合计没有明细，不记（只写在【填写说明】要确认的，记完 12 月以后拿来对）。
② 12-17 的结算单样表（A118/原版/2026-12-17/结算单和调整内容(1).xlsx「结算单系统导出」）里出现的客户来源、接车人、单位客户：
   保险公司（客户来源跟往来单位名称一样就直接对上；太保、平安/众安 放在【基础资料】⑤）、接车人（周林、蒋辉、徐玉君、范智伟、董超，
   「系统里的名字」周、蒋、范）、桂林市食品药品检验所。样表的单是 11 月开的（开账以前），不放进正式版（samples118.py 拿它核对导入）。
只适用 2026-12-15、12-17 那两次上传。load() 检查截图、样表在不在，样表的客户来源、接车人跟这里登记的一样。"""
import datetime as dt
import glob
import os
import guide118

D = dt.date
OPEN = D(2026, 12, 1)
# (账户, 类型, 保管人, 至11月30日余额, 今日结余)
ACCOUNTS = [('交行对公', '对公', '交通银行', 196993.49, 201122.43), ('宏讯对公', '对公', None, 11923, 11923),
            ('川金对公', '对公', None, 22925, 22925), ('董总', '个人卡', '董总', 72845.43, 95169.43),
            ('备用金 俸', '备用金', '俸', -6559.55, 10069.77), ('备用金 张', '备用金', '张', 70, 70), ('现金', '现金', None, 90, 5090)]
INS_NOTE = '事故车定损理赔'
# 保险公司：(名称＝结算单的客户来源, 开票名称关键词)；关键词照各家全称里都有的字（中安不知道全称，空着）
INSURERS = [('北部湾', '北部湾财产保险'), ('人保', '中国人民财产保险'), ('平安', '中国平安财产保险'), ('太平洋', '中国太平洋财产保险'),
            ('太平', '太平财产保险'), ('渤海', '渤海财产保险'), ('申能', '申能财产保险'), ('中安', None), ('人寿', '中国人寿财产保险'),
            ('永安', '永安财产保险'), ('紫金', '紫金财产保险'), ('阳光', '阳光财产保险')]
PARTIES = ([dict(name='散客', type='客户', note='零散客户：没挂账、车牌不在挂账车辆、车主也不在这张表的结算单都记这里')] +
           [dict(name=n, type='保险公司', kw=k, note=INS_NOTE) for n, k in INSURERS] +
           [dict(name='桂林市食品药品检验所', type='挂账单位', note='单位客户')])
SOURCES = [dict(src='太保', unit='太平洋'), dict(src='平安/众安', unit='平安', note='平安、众安联合承保')]
EMPLOYEES = [dict(name='周林', alias='周', post='接车'), dict(name='蒋辉', alias='蒋', post='接车'), dict(name='徐玉君', post='接车'),
             dict(name='范智伟', alias='范', post='接车'), dict(name='董超', post='接车')]
# 12 月 1 日看得到的流水：(内容, 收支类别, 收入, 支出, 结余合计, 备注, 往来单位, 车牌)
FLOWS = [('收桂C83E68北部湾 11月 回款', '收-维修回款', 16170, None, 314457.37, '12.1开票返客户500', '北部湾', '桂C83E68'),
         ('收桂C2L677人保', '收-维修收入', 2000, None, 316457.37, None, '人保', '桂C2L677'),
         ('收桂K0J515人保', '收-维修收入', 4600, None, 321057.37, None, '人保', '桂K0J515'),
         ('付12月场地租金', '支-租金', None, 22000, 299057.37, None, None, None),
         ('付长沙', '支-应付配件款', None, 4500, 294557.37, None, None, None)]
# 截图上 12 月的合计（只拿来对，不记）
SUMMARY = {'收-维修收入': 87420.95, '收-维修回款': 88882.66, '收支-其他收支': (75891.05, -109486.66), '收入合计': 142708,
           '收支-营业外收支': -118, '支-采购配件': -9118.48, '支-耗材': -682, '支-运费': -702, '支-交通费': -87, '支-外修费': -1025,
           '支-背车费': -664, '支-员工福利': -720.56, '支-生活补贴': -881, '支-工资社保': -4700.06, '支-租金': -23600, '支-业务费': -27138,
           '支-招待费': -300, '支-办公费用': -267.64, '支-车辆费用': -200, '支-财务费用': -7, '支-应付配件款': -23235,
           '支-应付生活补贴': -1180, '支出合计（含应付）': -94507.74}
SAMPLE = '结算单和调整内容(1).xlsx'


def _f(x):
    return f'{x:,.2f}'.rstrip('0').rstrip('.') if x == int(x) else f'{x:,.2f}'


def confirm_lines():
    total0 = sum(a[3] for a in ACCOUNTS)
    total1 = sum(a[4] for a in ACCOUNTS)
    ins = '、'.join(n for n, _ in INSURERS)
    return [
        f'开账日期先设 {OPEN:%Y-%m-%d}：【基础资料】② 七个账户的期初余额照截图「至11月30日」的（合计 {_f(total0)}）；备用金 俸 是 −6,559.55'
        '（他垫了钱，公司欠他，资产负债表算其他应付）。「董总」当成老板的个人卡，「宏讯对公」「川金对公」当成这家厂的账户（如果是别的公司，要另外开账）。',
        '截图只看得到 12 月 1 日的 5 笔（都在交行对公），已经记进【资金流水】，记完结余合计 294,557.37 跟截图一样。第 5 笔「付长沙……」后面的字看不清'
        '（金额 4,500、类别 支-应付配件款），往来单位空着（红字），请补上付给哪个供应商。',
        '截图上 12 月记到的合计没有明细，没有记：收-维修收入 87,420.95、收-维修回款 88,882.66、收支-其他收支 收入 75,891.05／支出 −109,486.66'
        '（收入块合计 142,708）、收支-营业外收支 −118、支出连应付合计 −94,507.74（其中 支-业务费 −27,138、支-应付配件款 −23,235、支-租金 −23,600…），'
        f'今日结余 {_f(total1)}（交行对公 201,122.43、宏讯对公 11,923、川金对公 22,925、董总 95,169.43、备用金 俸 10,069.77、备用金 张 70、'
        '现金 5,090）。12 月的流水在【资金流水】记完以后，报表本【收支明细表】12 月应该对上这些数。',
        '结算单样表（11 月开单的 106 张）是开账以前的，没有放进来：11 月底各保险公司、单位还欠的修车钱填【往来单位】期初应收（12 月 1 日收的'
        '北部湾 16,170、人保 2,000、4,600 现在都算预收，填了期初就冲掉）。12 月起每个月导出结算单整张贴进【汽修_结算单导入】。',
        f'【往来单位】按样表的客户来源加了保险公司（{ins}），客户来源写的跟名称一样就直接对上；太保、平安/众安 在【基础资料】⑤ 对到太平洋、平安。'
        '北部湾当成北部湾财产保险（截图第 1 笔「北部湾 11月 回款」记收-维修回款）；中安是哪家保险公司（全称）；各家的管理费比例、发票上的全称'
        '（开票名称关键词先照全称填了）请核对。样表 5 张单的客户「桂林市食品药品检验所」当成挂账单位（月结）。',
        '接车人：周林、蒋辉、徐玉君、范智伟、董超已经加进【员工】（岗位 接车，提成 5%），周、蒋、范是周林、蒋辉、范智伟的简称；董超是员工还是老板'
        '（董总）；每个人的基本工资、补贴、社保、入职日期还没填。样表 35 张单没写接车人（不算提成）。',
        '「12.1开票返客户500」是你原来的备注：返给客户的 500 要在资金流水另记一笔「支-业务费」（员工栏填接车人，就从他的提成扣）；开票不用再写在备注里，'
        '贴【销项发票】就能对。',
        '收支-其他收支 截图上收入 75,891.05、支出 109,486.66 是哪些钱：保险公司转来的管理费、洗车、年检、挂靠点位、废旧、往来款、借款都放在这一行的话，'
        '现在可以分别选收-保险管理费、收-洗车、收-代办年检、收-挂靠点位、收-废旧处理、收支-往来款这些类别（报表还是放在这一行）。',
        '账套名称（公司名称）还没填；挂账车辆、供应商（配件商、外修厂）、贷款要在【基础资料】④【往来单位】【贷款台账】补上。',
    ]


def load(folder):
    """folder: A118/原版 (2026-12-15 has the screenshot, 2026-12-17 the sample)"""
    imgs = glob.glob(os.path.join(folder, '*.jpg')) + glob.glob(os.path.join(folder, '2026-12-15', '*.jpg'))
    assert imgs, ('没有截图', folder)
    tot = 298287.37
    assert abs(sum(a[3] for a in ACCOUNTS) - tot) < 0.005
    assert abs(sum(a[4] for a in ACCOUNTS) - 346369.63) < 0.005
    assert abs(tot + 142708 - 118 - 94507.74 - 346369.63) < 0.005
    run = tot
    for f in FLOWS:
        run = round(run + (f[2] or 0) - (f[3] or 0), 2)
        assert abs(run - f[4]) < 0.005, (f, run)
    sp = os.path.join(folder, '2026-12-17', SAMPLE)
    if os.path.exists(sp):
        rows = sample_rows(sp)
        srcs = {r[5] for r in rows if r[5]}
        names = {p['name'] for p in PARTIES} | {s['src'] for s in SOURCES}
        assert srcs <= names, srcs - names
        emps = set()
        for r in rows:
            for part in (r[7] or '').split('/'):
                if part:
                    emps.add(part)
        known = {e['name'] for e in EMPLOYEES} | {e.get('alias') for e in EMPLOYEES}
        assert emps <= known, emps - known
        custs = {r[2] for r in rows if r[2]}
        assert custs <= {p['name'] for p in PARTIES}, custs
    return dict(folder=folder)


def sample_rows(path):
    """the 106 detail rows of the sample (A..Z, as the export wrote them: text)"""
    from openpyxl import load_workbook
    ws = load_workbook(path, data_only=True)['结算单系统导出']
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    from layout118 import JS_HEADERS
    assert rows[0] == JS_HEADERS, rows[0]
    assert len(rows) == 108, len(rows)
    assert all(not rows[107][j] for j in range(10)) and rows[107][10] == '351898.12', rows[107]
    return rows[1:107]


def book():
    return dict(settings=dict(open=OPEN),
                accounts=[dict(name=n, type=t, keeper=k, open=o) for n, t, k, o, _ in ACCOUNTS],
                parties=[dict(p) for p in PARTIES], sources=[dict(s) for s in SOURCES], employees=[dict(e) for e in EMPLOYEES],
                cash=[dict(date=OPEN, memo=m, cat=c, inc=i, out=o, acct='交行对公', note=nt, party=p, ref=r)
                      for m, c, i, o, _, nt, p, r in FLOWS])


def apply(wb, master):
    import fill118
    fill118.fill(wb, book())


def prepare():
    """the extra 要确认的 lines go into 【填写说明】 (call before the entry book is built)"""
    guide118.EXTRA[:] = confirm_lines()


def verify(src):
    """src: the merged recalculated book (data_only)"""
    out = []
    zj = src['资金流水']
    from layout118 import ZJc, R0
    tots = [zj[f'{ZJc["tot"]}{R0 + i}'].value for i in range(len(FLOWS))]
    for f, t in zip(FLOWS, tots):
        out.append(('结余合计 ' + f[0], f[4], t))
    hp = src['首页']
    for r in range(1, 80):
        lab = hp[f'F{r}'].value
        if lab in ('资产负债表核对（0 才对）', '收支明细表核对（0 才对）'):
            out.append((lab, 0, hp[f'H{r}'].value))
    bad = [x for x in out if x[2] is None or abs((x[2] or 0) - x[1]) > 0.005]
    for x in out:
        print('  ok ' if x not in bad else '  BAD', x)
    return bad
