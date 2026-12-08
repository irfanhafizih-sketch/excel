"""Report book, part E: 峰平谷月度分析（照她在 A096 报表本自己加的那张表：栏位、公式、口径一样）, 客户分析（平台集团名称）,
充电枪分析, 微信对账（每天的微信实收、手续费，跟公户第二天的到账对）."""
from rbase115 import *
from report115 import top, lined, table
from order115 import N_B

FPG_T = ['峰（含尖）', '平', '谷（含深谷）']


# ===================================================================== 峰平谷月度分析
def build_fpg(ws, r):
    """her layout: B2 title, 年度累计 (rows 10-15), 月度经营分析 (18-30, helper P:AF), 分时明细 (33-69), 计算口径 (72-77)"""
    last = 'N'
    widths(ws, {'A': 2.8, 'B': 13, 'C': 14, 'D': 15, 'E': 13, 'F': 13, 'G': 15, 'H': 14, 'I': 15, 'J': 13, 'K': 11, 'L': 13, 'M': 17, 'N': 18,
                'O': 3})
    ws.merge_cells('B2:N2')
    c = ws['B2']
    c.value = '=公司名&" · 峰平谷收入成本月度对比"'
    c.font, c.fill, c.alignment = F_TITLE, FILL_TITLE, A_VC
    ws.row_dimensions[2].height = 26
    section(ws, 3, '峰平谷月度分析', 'B')
    plain(ws, 5, 'B', '统计年份')
    auto(ws, 5, 'C', '=选年', '0"年"')
    plain(ws, 5, 'E', '金额：元（含税）')
    plain(ws, 5, 'H', '电量：度')
    plain(ws, 5, 'K', '随首页年份更新')
    for row_, txt in ((6, '峰时含尖峰、谷时含深谷。直接引用报表本已有月度数据；分时收入按售电量占比分配，分时电度成本按购电量占比分配。'),
                      (7, '基本电费、其他营业成本按售电量占比分配。无分时电量的金额列入未分配；毛利未扣期间费用和所得税。')):
        ws.merge_cells(f'B{row_}:N{row_}')
        x = ws[f'B{row_}']
        x.value = txt
        x.font, x.fill, x.alignment = F_NOTE, FILL_NOTE, A_WRAP
        ws.row_dimensions[row_].height = 20
    # ---------------------------------------------------------------- 月度经营分析的辅助栏（P:AF）
    D_ = 19                      # 月度经营分析 1 月那一行
    T_ = 34                      # 分时明细第一行
    hk = ['P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD', 'AE', 'AF']
    hh = ['月序', '月份', '平台电量', '售电总量', '峰（含尖）', '平', '谷（含深谷）', '销售收入', '电度成本', '基本电费', '其他营业成本', '分时售电合计',
          '购电总量', '购电峰', '购电平', '购电谷', '营业成本']
    for col_, h_ in zip(hk, hh):
        head(ws, 18, col_, h_, helper=True)
    for i in range(1, 13):
        x = D_ + i - 1
        P = f'$P{x}'
        g = lambda name: f'=IF(AND({P}>=1,{P}<={N_MON}),INDEX({name},{P}),0)'
        helper(ws, x, 'P', f'=($C$5-YEAR(开账日期))*12+{i}-MONTH(开账日期)+1', INT)
        helper(ws, x, 'Q', f'=DATE($C$5,{i},1)', MONTH_CN)
        helper(ws, x, 'R', g('ydd_kpt'), KWH)
        helper(ws, x, 'S', g('ydd_kout'), KWH)
        helper(ws, x, 'T', f'=MAX(0,R{x}-U{x}-V{x})', KWH)
        helper(ws, x, 'U', g('ydd_kpf'), KWH)
        helper(ws, x, 'V', g('ydd_kpv'), KWH)
        helper(ws, x, 'W', f'=IF(AND({P}>=1,{P}<={N_MON}),INDEX(ydd_re,{P})+INDEX(ydd_rs,{P}),0)', MONEY)
        helper(ws, x, 'X', g('ydd_ce'), MONEY)
        helper(ws, x, 'Y', g('ydd_cb'), MONEY)
        helper(ws, x, 'Z', f'=IF(AND({P}>=1,{P}<={N_MON}),INDEX(ydd_cd,{P})+INDEX(ydd_co,{P}),0)', MONEY)
        helper(ws, x, 'AA', f'=SUM(T{x}:V{x})', KWH)
        helper(ws, x, 'AB', g('ydd_kbuy'), KWH)
        helper(ws, x, 'AC', g('ydd_kbp'), KWH)
        helper(ws, x, 'AD', g('ydd_kbf'), KWH)
        helper(ws, x, 'AE', g('ydd_kbv'), KWH)
        helper(ws, x, 'AF', f'=SUM(X{x}:Z{x})', MONEY)
    for col_ in hk:
        ws.column_dimensions[col_].hidden = True
    # ---------------------------------------------------------------- 年度累计
    section(ws, 9, '年度累计（所选年份已有记录）', 'B')
    heads(ws, 10, 'B', ['时段', '售电量', '销售收入', '销售占比', '电度成本', '基本电费', '其他营业成本', '成本合计', '毛利', '毛利率', '度电毛利', '说明', ''],
          height=24)
    ws.merge_cells('M10:N10')
    t1 = T_ + 35
    for k, lab in enumerate(FPG_T + ['未分配', '合计']):
        x = 11 + k
        fn = total if lab == '合计' else plain
        fn(ws, x, 'B', lab)
        if lab in FPG_T:
            sm = lambda col_: f'=SUMIF($C${T_}:$C${t1},B{x},${col_}${T_}:${col_}${t1})'
            vals = {'C': (sm('D'), KWH), 'D': (sm('E'), MONEY), 'F': (sm('G'), MONEY), 'G': (sm('H'), MONEY), 'H': (sm('I'), MONEY)}
            txt = '按电量占比分配'
        elif lab == '未分配':
            vals = {c_: (f'={c_}15-SUM({c_}11:{c_}13)', KWH if c_ == 'C' else MONEY) for c_ in 'CDFGH'}
            txt = '无分时电量的金额'
        else:
            vals = {'C': (f'=SUM(S{D_}:S{D_ + 11})', KWH), 'D': (f'=SUM(W{D_}:W{D_ + 11})', MONEY), 'F': (f'=SUM(X{D_}:X{D_ + 11})', MONEY),
                    'G': (f'=SUM(Y{D_}:Y{D_ + 11})', MONEY), 'H': (f'=SUM(Z{D_}:Z{D_ + 11})', MONEY)}
            txt = '不含其他业务收入及期间费用'
        vals['E'] = (f'=IFERROR(D{x}/$D$15,"")', RATE)
        vals['I'] = (f'=SUM(F{x}:H{x})', MONEY)
        vals['J'] = (f'=D{x}-I{x}', MONEY)
        vals['K'] = (f'=IFERROR(J{x}/D{x},"")', RATE)
        vals['L'] = (f'=IFERROR(J{x}/C{x},"")', UPRICE)
        afn = total if lab == '合计' else auto
        for c_, (v, fmt) in vals.items():
            afn(ws, x, c_, v, fmt)
        fn(ws, x, 'M', txt)
        ws.merge_cells(f'M{x}:N{x}')
    ROWS['fpg_y'] = 11
    # ---------------------------------------------------------------- 月度经营分析
    section(ws, 17, '月度经营分析', 'B')
    heads(ws, 18, 'B', ['月份', '销售收入', '营业成本', '毛利', '毛利率', '收入环比', '谷时销售占比', '电损率', '经营提示', '', '', '', ''], height=24)
    ws.merge_cells('J18:N18')
    for i in range(1, 13):
        x = D_ + i - 1
        auto(ws, x, 'B', f'=Q{x}', MONTH_CN)
        auto(ws, x, 'C', f'=W{x}', MONEY)
        auto(ws, x, 'D', f'=AF{x}', MONEY)
        auto(ws, x, 'E', f'=C{x}-D{x}', MONEY)
        auto(ws, x, 'F', f'=IFERROR(E{x}/C{x},"")', RATE)
        auto(ws, x, 'G', '=""' if i == 1 else f'=IF(OR(C{x}=0,C{x - 1}=0),"",C{x}/C{x - 1}-1)', RATE)
        auto(ws, x, 'H', f'=F{T_ + 3 * (i - 1) + 2}', RATE)
        auto(ws, x, 'I', f'=IFERROR(1-S{x}/AB{x},"")', RATE)
        auto(ws, x, 'J', (f'=IF(SUM(C{x}:D{x})=0,"无记录",IF(AA{x}=0,"无分时售电量，金额列入未分配",IF(SUM(AC{x}:AE{x})=0,'
                          f'"无分时购电量，电度成本未分配",IF(E{x}<0,"本月毛利为负","按电量占比分配"))))'), None)
        ws.merge_cells(f'J{x}:N{x}')
    ROWS['fpg_m'] = D_
    # ---------------------------------------------------------------- 峰、平、谷分时明细
    section(ws, 32, '峰、平、谷分时明细', 'B')
    heads(ws, 33, 'B', ['月份', '时段', '售电量', '销售收入', '销售占比', '电度成本', '基本电费', '其他营业成本', '毛利', '毛利率', '度电毛利', '收入口径',
                        '电度成本口径'], height=24)
    for i in range(1, 13):
        m = D_ + i - 1
        for k, lab in enumerate(FPG_T):
            x = T_ + 3 * (i - 1) + k
            qcol, bcol = ('T', 'U', 'V')[k], ('AC', 'AD', 'AE')[k]
            auto(ws, x, 'B', f'=Q{m}', MONTH_CN)
            plain(ws, x, 'C', lab)
            auto(ws, x, 'D', f'={qcol}{m}', KWH)
            if k < 2:
                auto(ws, x, 'E', f'=IFERROR(ROUND(W{m}*{qcol}{m}/AA{m},2),0)', MONEY)
                auto(ws, x, 'G', f'=IFERROR(ROUND(X{m}*{bcol}{m}/SUM(AC{m}:AE{m}),2),0)', MONEY)
                auto(ws, x, 'H', f'=IFERROR(ROUND(Y{m}*{qcol}{m}/AA{m},2),0)', MONEY)
                auto(ws, x, 'I', f'=IFERROR(ROUND(Z{m}*{qcol}{m}/AA{m},2),0)', MONEY)
            else:                                    # 尾差计入谷时
                auto(ws, x, 'E', f'=IF(AA{m}=0,0,W{m}-SUM(E{x - 2}:E{x - 1}))', MONEY)
                auto(ws, x, 'G', f'=IF(SUM(AC{m}:AE{m})=0,0,X{m}-SUM(G{x - 2}:G{x - 1}))', MONEY)
                auto(ws, x, 'H', f'=IF(AA{m}=0,0,Y{m}-SUM(H{x - 2}:H{x - 1}))', MONEY)
                auto(ws, x, 'I', f'=IF(AA{m}=0,0,Z{m}-SUM(I{x - 2}:I{x - 1}))', MONEY)
            auto(ws, x, 'F', f'=IFERROR(E{x}/W{m},"")', RATE)
            auto(ws, x, 'J', f'=E{x}-SUM(G{x}:I{x})', MONEY)
            auto(ws, x, 'K', f'=IFERROR(J{x}/E{x},"")', RATE)
            auto(ws, x, 'L', f'=IFERROR(J{x}/D{x},"")', UPRICE)
            auto(ws, x, 'M', f'=IF(W{m}=0,"",IF(AA{m}=0,"无分时电量","售电量占比"))', None)
            auto(ws, x, 'N', f'=IF(X{m}=0,"",IF(SUM(AC{m}:AE{m})=0,"无分时电量","购电量占比"))', None)
    ROWS['fpg_t'] = T_
    # ---------------------------------------------------------------- 计算口径
    section(ws, 72, '计算口径', 'B')
    lines = ['收入：月度电费收入＋服务费收入（平台订单＋售电登记，含税），按峰、平、谷售电量占比分配（售电量＝订单本平台订单的分时电量，尖峰算在峰、深谷算在谷）。',
             '成本：电度成本按峰、平、谷购电量占比分配（购电量按电费账单右边的峰谷比例）；基本电费和其他营业成本按售电量占比分配。',
             '取数位置：本报表的月度底稿。已有数据直接引用，不再查电价表或重复扫描录入明细。',
             '销售占比＝时段收入÷当月总收入。各时段分配尾差计入谷时；无分时电量的余额（例如售电登记的平台以外的售电、没有峰谷比例的电费账单）列入未分配。',
             '营业成本包含折旧摊销和其他营业成本（运维、线路租金、平台软件…），不只是购电成本。']
    for k, txt in enumerate(lines):
        x = 73 + k
        ws.merge_cells(f'B{x}:N{x}')
        y = ws[f'B{x}']
        y.value = txt
        y.font, y.alignment = F_PLAIN, A_WRAP
        ws.row_dimensions[x].height = 18
    cf_bad(ws, f'J{D_}:J{D_ + 11}', f'J{D_}="本月毛利为负"')
    landscape(ws)
    ws.print_area = 'A1:N77'


# ===================================================================== 客户分析
N_KH = N_BIND + 2               # 绑定的集团 + 散客 + 其他（没绑定的集团、别的支付方式）
KH0 = 6                         # 辅助区第一行
KH_KEYS = ['j', 'name', 'unit', 'nm', 'km', 'sxm', 'wxm', 'rvm', 'fsm', 'ny', 'ky', 'rvy', 'fsy', 'f', 'cum']
KHc = cols_of([(k, k) for k in KH_KEYS], start=CI('AA'))


def build_khf(ws, r):
    last = 'N'
    top(ws, '客户分析（平台订单，按集团名称）', last,
        '订单本的平台订单按「集团名称」分（授信订单＋这个集团的微信订单）；没有集团名称的订单算散客（大多是微信）。收入＝授信订单金额－优惠＋微信充电账单实收（含税）；'
        '服务费是平台的原价。「其他」＝没绑定往来单位的集团、别的支付方式（报表记在待查，到订单本【平台基础资料】绑定）。往来单位是银行收款单位（几个集团可以绑定同一个单位，'
        '车队对账按往来单位看预存余额）。下面 ② 选一个客户看每个月。', note_h=58)
    C = KHc
    for k in KH_KEYS:
        head(ws, KH0 - 1, C[k], k, helper=True)
    r1 = KH0 + N_KH - 1
    yc = lambda rng_: f'{rng_},">="&年起序,{rng_},"<="&末序'
    for j in range(1, N_KH + 1):
        x = KH0 + j - 1
        c = lambda k: f'{C[k]}{x}'
        f = {'j': j}
        if j <= N_BIND + 1:
            b = j if j <= N_BIND else N_B
            cm = f'sdd_src,1,sdd_b,{b},sdd_mr,本月序'
            cy = f'sdd_src,1,sdd_b,{b},{yc("sdd_mr")}'
            S = lambda key, cr: f'SUMIFS(sdd_{key},{cr})'
            if j <= N_BIND:
                f['name'] = f'=IF(TRIM(INDEX(obm_bname,{j})&"")="","",TRIM(INDEX(obm_bname,{j})&""))'
                f['unit'] = f'=IF({c("name")}="","",INDEX(obm_bunit,{j})&"")'
                for sfx, cr in (('m', cm), ('y', cy)):
                    f['n' + sfx] = f'={S("n_sx", cr)}+{S("n_wx", cr)}'
                    f['k' + sfx] = f'={S("kwh_sx", cr)}+{S("kwh_wx", cr)}'
                    f['rv' + sfx] = f'={S("order", cr)}+{S("paid_wx", cr)}'
                    f['fs' + sfx] = f'={S("fs_sx", cr)}+{S("fs_wx", cr)}'
                f['sxm'] = f'={S("order", cm)}'
                f['wxm'] = f'={S("paid_wx", cm)}'
            else:                                    # 散客：只有微信（没有集团名称的授信记在其他）
                f['name'] = '="散客（没有集团名称）"'
                f['unit'] = '=IF(obm_wxp>0,obm_wxunit,"")'
                for sfx, cr in (('m', cm), ('y', cy)):
                    f['n' + sfx] = f'={S("n_wx", cr)}'
                    f['k' + sfx] = f'={S("kwh_wx", cr)}'
                    f['rv' + sfx] = f'={S("paid_wx", cr)}'
                    f['fs' + sfx] = f'={S("fs_wx", cr)}'
                f['sxm'] = '=0'
                f['wxm'] = f'={S("paid_wx", cm)}'
        else:                                        # 其他＝平台合计－上面每一行
            f['name'] = '="其他（没绑定的集团、别的支付方式）"'
            f['unit'] = '="待查"'
            above = lambda k: f'SUM({C[k]}{KH0}:{C[k]}{x - 1})'
            tot = {
                'nm': 'SUMIFS(obm_o_nall,obm_mi,本月序,obm_ok,1)', 'ny': f'SUMIFS(obm_o_nall,{yc("obm_mi")},obm_ok,1)',
                'km': 'SUMIFS(obm_kwh,obm_mi,本月序)', 'ky': f'SUMIFS(obm_kwh,{yc("obm_mi")})',
                'rvm': 'SUMIFS(sdd_rv,sdd_src,"<5",sdd_mi,本月序)', 'rvy': f'SUMIFS(sdd_rv,sdd_src,"<5",{yc("sdd_mi")})',
                'fsm': 'SUMIFS(obm_fee_s,obm_mi,本月序)', 'fsy': f'SUMIFS(obm_fee_s,{yc("obm_mi")})'}
            for k, v in tot.items():
                f[k] = f'=ROUND({v}-{above(k)},4)'
            f['sxm'] = f'=SUMIFS(sdd_order,sdd_src,4,sdd_mi,本月序)'
            f['wxm'] = f'={c("rvm")}-{c("sxm")}'
        act = f'OR({c("ny")}<>0,ABS({c("rvy")})>0.005,ABS({c("ky")})>0.0001,{c("nm")}<>0)'
        f['f'] = f'=IF(AND({c("name")}<>"",{act}),1,0)'
        f['cum'] = f'={c("f")}' if j == 1 else f'={C["cum"]}{x - 1}+{c("f")}'
        assert set(f) == set(KH_KEYS), set(KH_KEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, x, C[k], v, None if k in ('name', 'unit') else INT if k in ('j', 'nm', 'ny', 'f', 'cum') else
                   KWH if k in ('km', 'ky') else MONEY)
    for k in KH_KEYS:
        nm(f'khf_{k}', loc(ws.title, C[k], KH0, r1))
    for k in KH_KEYS:
        ws.column_dimensions[C[k]].hidden = True
    H = lambda k: lambda i: f'INDEX(khf_{k},{i})'
    share = lambda k: lambda i: f'IF(ABS(SUM(khf_{k}))<0.005,"",INDEX(khf_{k},{i})/SUM(khf_{k}))'
    cols = [('A', '客户（平台集团名称）', H('name'), None, False), ('B', '往来单位\n（银行收款单位）', H('unit'), None, False),
            ('C', '本月\n订单数', H('nm'), INT, True), ('D', '本月充电量\n（度）', H('km'), KWH, True),
            ('E', '本月授信\n（订单金额\n－优惠）', H('sxm'), MONEY, True), ('F', '本月微信\n实收', H('wxm'), MONEY, True),
            ('G', '本月收入\n合计（含税）', H('rvm'), MONEY, True), ('H', '本月服务费\n（原价）', H('fsm'), MONEY, True),
            ('I', '本月收入\n占比', share('rvm'), RATE, False),
            ('J', '本年\n订单数', H('ny'), INT, True), ('K', '本年充电量\n（度）', H('ky'), KWH, True),
            ('L', '本年收入\n（含税）', H('rvy'), MONEY, True), ('M', '本年收入\n占比', share('rvy'), RATE, False),
            ('N', '本年每度收入\n（元/度）', lambda i: div(f'INDEX(khf_rvy,{i})', f'INDEX(khf_ky,{i})'), UPRICE, False)]
    section(ws, 3, '① 每个客户（选的月份、本年 1 月到选的月份）', 'A')
    first, end = table(ws, 4, cols, N_KH, 'khf_cum', 'P')
    ws.row_dimensions[4].height = 50
    total(ws, first - 1, 'I', f'=IF(SUM(G{first}:G{end})=0,"",1)', RATE)
    total(ws, first - 1, 'M', f'=IF(SUM(L{first}:L{end})=0,"",1)', RATE)
    total(ws, first - 1, 'N', '=' + div(f'L{first - 1}', f'K{first - 1}'), UPRICE)
    ROWS['khf_first'] = first
    # ---------------------------------------------------------------- ② 选一个客户看每个月
    x = end + 2
    section(ws, x, '② 一个客户每个月（黄格选客户；空＝上面第一个）', 'A')
    plain(ws, x + 1, 'A', '客户（平台集团名称）')
    inp(ws, x + 1, 'B', None)
    dv_list(ws, f'=$A${first}:$A${end}', f'B{x + 1}')
    sel = f'$B${x + 1}'
    jj = f'$C${x + 1}'
    helper(ws, x + 1, 'C', (f'=IF({tr(sel)}="",INDEX($P${first}:$P${end},1),IFERROR(MATCH({esc(tr(sel))},khf_name,0),0))'), INT)
    auto(ws, x + 1, 'D', f'=IF({jj}=0,"（没有这个客户）",IF({jj}>{N_BIND + 1},"「其他」没有按月的明细",INDEX(khf_name,{jj})&"："&INDEX(khf_unit,{jj})))', None)
    ws.merge_cells(f'D{x + 1}:H{x + 1}')
    heads(ws, x + 2, 'A', ['月份', '订单数', '充电量（度）', '授信（订单金额－优惠）', '微信实收', '收入合计（含税）', '服务费（原价）', '每度收入（元/度）'],
          height=30)
    bsel = f'IF({jj}<={N_BIND},{jj},{N_B})'
    for i in range(1, 13):
        y = x + 3 + i - 1
        cr = f'sdd_src,1,sdd_b,{bsel},sdd_mr,{ym(i)}'
        ok_ = f'AND({jj}>0,{jj}<={N_BIND + 1})'
        sx = f'IF({jj}>{N_BIND},0,SUMIFS(sdd_order,{cr}))'
        g = lambda body: f'=IF({ok_},{body},0)'
        plain(ws, y, 'A', f'{i}月')
        auto(ws, y, 'B', g(f'IF({jj}>{N_BIND},0,SUMIFS(sdd_n_sx,{cr}))+SUMIFS(sdd_n_wx,{cr})'), INT)
        auto(ws, y, 'C', g(f'IF({jj}>{N_BIND},0,SUMIFS(sdd_kwh_sx,{cr}))+SUMIFS(sdd_kwh_wx,{cr})'), KWH)
        auto(ws, y, 'D', g(sx), MONEY)
        auto(ws, y, 'E', g(f'SUMIFS(sdd_paid_wx,{cr})'), MONEY)
        auto(ws, y, 'F', f'=D{y}+E{y}', MONEY)
        auto(ws, y, 'G', g(f'IF({jj}>{N_BIND},0,SUMIFS(sdd_fs_sx,{cr}))+SUMIFS(sdd_fs_wx,{cr})'), MONEY)
        auto(ws, y, 'H', '=' + div(f'F{y}', f'C{y}'), UPRICE)
    y = x + 15
    total(ws, y, 'A', '全年')
    for c_ in 'BCDEFG':
        total(ws, y, c_, f'=SUM({c_}{x + 3}:{c_}{x + 14})', INT if c_ == 'B' else KWH if c_ == 'C' else MONEY)
    total(ws, y, 'H', '=' + div(f'F{y}', f'C{y}'), UPRICE)
    ROWS['khf_sel'] = x + 1
    ws.column_dimensions['C'].width = 12
    widths(ws, {'A': 30, 'B': 30, 'D': 14, 'E': 15, 'F': 14, 'G': 15, 'H': 14, 'I': 10, 'J': 10, 'K': 14, 'L': 15, 'M': 10, 'N': 13})
    ws.column_dimensions['P'].hidden = True
    ws.freeze_panes = f'C{first}'
    landscape(ws)
    ws.print_area = f'A1:{last}{y}'


# ===================================================================== 充电枪分析
N_QG = N_GUN + 1                 # 充电枪 + 没登记的枪
QG_KEYS = ['g', 'no', 'name', 'type', 'kw', 'ok', 'nm', 'km', 'am', 'fm', 'ny', 'ky', 'ay', 'fy', 'f', 'cum']
QGc = cols_of([(k, k) for k in QG_KEYS], start=CI('AA'))
QG_TYPES = list(GUN_TYPES) + ['没填类型', '没登记的枪']


def build_qgf(ws, r):
    last = 'O'
    top(ws, '充电枪分析（平台订单，按充电枪编号）', last,
        '订单本的平台订单按「充电枪编号」分（只算订单状态＝完成的）；充电枪的桩号、类型、功率在订单本【平台基础资料】③。订单金额、服务费是平台的原价（没扣优惠）。'
        '利用率＝充电量÷（功率×24 小时×天数）：本月按当月天数，本年按 1 月 1 日（开账那年从开账日）到月底的天数。没登记的枪单独一行（到平台基础资料加上）。', note_h=58)
    C = QGc
    for k in QG_KEYS:
        head(ws, 5, C[k], k, helper=True)
    r0 = 6
    r1 = r0 + N_QG - 1
    yc = lambda rng_: f'{rng_},">="&年起序,{rng_},"<="&末序'
    for g in range(1, N_QG + 1):
        x = r0 + g - 1
        c = lambda k: f'{C[k]}{x}'
        f = {'g': g}
        if g <= N_GUN:
            f['no'] = f'=TRIM(INDEX(obm_gno,{g})&"")'
            f['name'] = f'=INDEX(obm_gname,{g})&""'
            f['type'] = f'=IF({c("no")}="","",IF(TRIM(INDEX(obm_gtype,{g})&"")="","没填类型",TRIM(INDEX(obm_gtype,{g})&"")))'
            f['kw'] = f'=N(INDEX(obm_gkw,{g}))'
            f['ok'] = f'=N(INDEX(obm_gok,{g}))'
            for sfx, cr in (('m', f'obm_l_gi,{g},obm_l_mi,本月序'), ('y', f'obm_l_gi,{g},{yc("obm_l_mi")}')):
                for k, src in (('n', 'n'), ('k', 'kwh'), ('a', 'amt'), ('f', 'fs')):
                    f[k + sfx] = f'=IF({c("ok")}=0,0,SUMIFS(obm_l_{src},{cr}))'
        else:
            f['no'] = '="（没登记的枪）"'
            f['name'] = '=""'
            f['type'] = '="没登记的枪"'
            f['kw'] = '=0'
            f['ok'] = '=1'
            above = lambda k: f'SUM({C[k]}{r0}:{C[k]}{x - 1})'
            for sfx, cr in (('m', 'obm_mi,本月序'), ('y', yc('obm_mi'))):
                for k, src in (('n', 'o_nall'), ('k', 'kwh'), ('a', 'o_amt'), ('f', 'o_fs')):
                    f[k + sfx] = f'=ROUND(SUMIFS(obm_{src},{cr},obm_ok,1)-{above(k + sfx)},4)'
        if g <= N_GUN:
            f['f'] = f'=IF(AND({c("ok")}=1,{c("no")}<>""),1,0)'
        else:
            f['f'] = f'=IF(OR({c("ny")}<>0,ABS({c("ky")})>0.0001),1,0)'
        f['cum'] = f'={c("f")}' if g == 1 else f'={C["cum"]}{x - 1}+{c("f")}'
        assert set(f) == set(QG_KEYS), set(QG_KEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, x, C[k], v, None if k in ('no', 'name', 'type') else INT if k in ('g', 'kw', 'ok', 'nm', 'ny', 'f', 'cum') else
                   KWH if k in ('km', 'ky') else MONEY)
    for k in QG_KEYS:
        nm(f'qgf_{k}', loc(ws.title, C[k], r0, r1))
        ws.column_dimensions[C[k]].hidden = True
    hidden_names(ws, [('qgf_days_y', '=MAX(1,月末-MAX(年初,开账日期)+1)', INT)], 'Y', 'Z', row0=2)
    H = lambda k: lambda i: f'INDEX(qgf_{k},{i})'
    util = lambda k, days: lambda i: f'IF(INDEX(qgf_kw,{i})<=0,"",INDEX(qgf_{k},{i})/(INDEX(qgf_kw,{i})*24*{days}))'
    cols = [('A', '充电枪编号', H('no'), None, False), ('B', '桩号／名称', H('name'), None, False), ('C', '类型', H('type'), None, False),
            ('D', '功率\n（kW）', lambda i: f'IF(INDEX(qgf_kw,{i})=0,"",INDEX(qgf_kw,{i}))', INT, True),
            ('E', '本月\n订单数', H('nm'), INT, True), ('F', '本月充电量\n（度）', H('km'), KWH, True),
            ('G', '本月订单金额\n（原价）', H('am'), MONEY, True), ('H', '本月服务费\n（原价）', H('fm'), MONEY, True),
            ('I', '本月\n利用率', util('km', '当月天数'), RATE, False),
            ('J', '本年\n订单数', H('ny'), INT, True), ('K', '本年充电量\n（度）', H('ky'), KWH, True),
            ('L', '本年订单金额\n（原价）', H('ay'), MONEY, True), ('M', '本年服务费\n（原价）', H('fy'), MONEY, True),
            ('N', '本年\n利用率', util('ky', 'qgf_days_y'), RATE, False),
            ('O', '本年电量\n占比', lambda i: f'IF(ABS(SUM(qgf_ky))<0.0001,"",INDEX(qgf_ky,{i})/SUM(qgf_ky))', RATE, False)]
    section(ws, 3, '① 每把充电枪（选的月份、本年 1 月到选的月份）', 'A')
    first, end = table(ws, 4, cols, N_QG, 'qgf_cum', 'Q')
    ws.row_dimensions[4].height = 44
    for c_, k, days in (('I', 'F', '当月天数'), ('N', 'K', 'qgf_days_y')):
        total(ws, first - 1, c_, f'=IF(N(D{first - 1})<=0,"",{k}{first - 1}/(D{first - 1}*24*{days}))', RATE)
    total(ws, first - 1, 'O', f'=IF(SUM(K{first}:K{end})=0,"",1)', RATE)
    ROWS['qgf_first'] = first
    # ---------------------------------------------------------------- ② 按类型
    x = end + 2
    section(ws, x, '② 按类型', 'A')
    heads(ws, x + 1, 'A', ['类型', '枪数', '功率合计\n（kW）', '本月订单数', '本月充电量\n（度）', '本月订单金额\n（原价）', '本月服务费\n（原价）', '本月\n利用率',
                           '本年订单数', '本年充电量\n（度）', '本年订单金额\n（原价）', '本年服务费\n（原价）', '本年\n利用率', '本年电量\n占比'], height=44)
    for k, t in enumerate(QG_TYPES):
        y = x + 2 + k
        cr = f'qgf_type,"{t}",qgf_f,1'
        plain(ws, y, 'A', t)
        auto(ws, y, 'B', f'=COUNTIFS({cr})' if t != '没登记的枪' else '=""', INT)
        auto(ws, y, 'C', f'=SUMIFS(qgf_kw,{cr})', INT)
        for c_, key in zip('DEFG', ('nm', 'km', 'am', 'fm')):
            auto(ws, y, c_, f'=SUMIFS(qgf_{key},{cr})', INT if key == 'nm' else KWH if key == 'km' else MONEY)
        auto(ws, y, 'H', f'=IF(C{y}<=0,"",E{y}/(C{y}*24*当月天数))', RATE)
        for c_, key in zip('IJKL', ('ny', 'ky', 'ay', 'fy')):
            auto(ws, y, c_, f'=SUMIFS(qgf_{key},{cr})', INT if key == 'ny' else KWH if key == 'ky' else MONEY)
        auto(ws, y, 'M', f'=IF(C{y}<=0,"",J{y}/(C{y}*24*qgf_days_y))', RATE)
        auto(ws, y, 'N', f'=IF(ABS(SUM(qgf_ky))<0.0001,"",J{y}/SUM(qgf_ky))', RATE)
    y = x + 2 + len(QG_TYPES)
    total(ws, y, 'A', '合计')
    for c_ in 'BCDEFGIJKL':
        total(ws, y, c_, f'=SUM({c_}{x + 2}:{c_}{y - 1})', INT if c_ in 'BCDI' else KWH if c_ in 'EJ' else MONEY)
    total(ws, y, 'H', f'=IF(C{y}<=0,"",E{y}/(C{y}*24*当月天数))', RATE)
    total(ws, y, 'M', f'=IF(C{y}<=0,"",J{y}/(C{y}*24*qgf_days_y))', RATE)
    total(ws, y, 'N', f'=IF(J{y}=0,"",1)', RATE)
    ROWS['qgf_type'] = x + 2
    widths(ws, {'A': 24, 'B': 14, 'C': 10, 'D': 9, 'E': 10, 'F': 13, 'G': 14, 'H': 13, 'I': 9, 'J': 10, 'K': 14, 'L': 15, 'M': 14, 'N': 9, 'O': 9})
    ws.column_dimensions['Q'].hidden = True
    ws.freeze_panes = f'B{first}'
    landscape(ws)
    ws.print_area = f'A1:{last}{y}'


# ===================================================================== 微信对账
WX_GAP = 500          # ③ 月末没到的跟最后一天的应到账差多少才提醒（订单跨零点、跨月的零星差额常在几百块以内）


def build_wxd(ws, r):
    last = 'J'
    top(ws, '微信对账（平台微信实收 → 财付通第二天到公户）', last,
        '散客用微信付的钱先到财付通，第二天一早扣了手续费转到公户。① 这个月：月初还没到公户的＋本月微信实收－手续费－公户到账＝月末还没到的（跟往来单位'
        '「微信小程序（财付通）」的余额一样）。② 每天：平台这一天的微信实收（订单本，按结算时间）、手续费（按订单本的费率，每天四舍五入到分）、应到账，'
        '跟资金台帐第二天记的到账（往来单位选微信小程序、收支类别收款）比；差额多半是订单的结算时间跨了零点（前一天少、后一天多，累计会回到 0）、'
        '到账没记或记错日期（差额不到 1 元的是手续费四舍五入，不提示）。③ 本年每个月：月末还没到公户的一般就是最后一天的微信（下个月 1 号才到），'
        f'跟最后一天的应到账差 {WX_GAP} 元以上的有提醒（多半是哪一天的钱公户没收到或到账没记，看 ② 每天）。', note_h=86)
    widths(ws, {'A': 34, 'B': 15, 'C': 15, 'D': 13, 'E': 15, 'F': 13, 'G': 15, 'H': 15, 'I': 16, 'J': 46})
    wx = 'obm_wxp'
    W = lambda k: f'IF({wx}=0,0,INDEX(wlg_{k},{wx}))'
    section(ws, 3, '① 这个月', 'A')
    items = [('往来单位', f'=IF({wx}=0,"没找到「"&obm_wxunit&"」（录入本【往来单位】要有这个名称）",obm_wxunit)', None),
             ('月初还没到公户的', '=' + W('hb'), MONEY),
             ('本月微信实收（订单本）', '=SUMIFS(sdd_order,sdd_src,2,sdd_mi,本月序)', MONEY),
             ('减：手续费（按费率）', '=SUMIFS(sdd_wfee,sdd_src,3,sdd_mi,本月序)', MONEY),
             ('减：公户到账（资金台帐）', '=' + W('rcvm'), MONEY),
             ('月末还没到公户的', '=' + W('he'), MONEY),
             ('核对（应该是 0）', '=ROUND(B5+B6-B7-B8-B9,2)', MONEY),
             ('手续费率（订单本平台基础资料）', '=obm_rate', '0.00%')]
    for k, (lab, f, fmt) in enumerate(items):
        y = 4 + k
        plain(ws, y, 'A', lab)
        auto(ws, y, 'B', f, fmt)
        if k == 0:
            ws.merge_cells(f'B{y}:E{y}')
    cf_bad(ws, 'B10', 'ABS(N(B10))>0.005')
    ROWS['wxd_sum'] = 4
    # ---------------------------------------------------------------- ② 每天
    x = 13
    section(ws, x, '② 每天（选的月份）', 'A')
    heads(ws, x + 1, 'A', ['日期', '微信笔数', '微信实收', '手续费', '应到账\n（实收－手续费）', '到账日期\n（第二天）', '公户到账\n（资金台帐）',
                           '差额\n（到账－应到账）', '累计差额', '说明'], height=36)
    d1 = x + 2
    for k in range(1, 32):
        y = d1 + k - 1
        dd = f'$A{y}'
        auto(ws, y, 'A', f'=IF({k}>当月天数,"",月初+{k - 1})', DATE)
        g = lambda body: f'=IF({dd}="","",{body})'
        auto(ws, y, 'B', g(f'SUMIFS(obm_d_nwx,obm_d_d,{dd})'), INT)
        auto(ws, y, 'C', g(f'SUMIFS(obm_d_wx,obm_d_d,{dd})'), MONEY)
        auto(ws, y, 'D', g(f'SUMIFS(obm_d_fee,obm_d_d,{dd})'), MONEY)
        auto(ws, y, 'E', g(f'ROUND(C{y}-D{y},2)'), MONEY)
        auto(ws, y, 'F', g(f'{dd}+1'), DATE)
        auto(ws, y, 'G', g(f'IF({wx}=0,0,SUMIFS({r.zj("net")},{r.zj("pk")},1000+{wx},{r.zj("date_u")},F{y}))'), MONEY)
        auto(ws, y, 'H', g(f'ROUND(G{y}-E{y},2)'), MONEY)
        auto(ws, y, 'I', g(f'ROUND({"0" if k == 1 else f"N(I{y - 1})"}+H{y},2)'), MONEY)
        auto(ws, y, 'J', g(f'IF(ABS(H{y})<1,"",IF(AND(E{y}>0,G{y}=0),"没到账（或者到账没记、记了别的日期）",'
                           f'IF(AND(E{y}=0,G{y}<>0),"没有微信订单，公户却有到账",IF(ABS(I{y})<0.005,"累计对上了（结算时间跨零点）",'
                           f'"到账跟应到账不一样"))))'), None)
    y = d1 + 31
    total(ws, y, 'A', '合计')
    for c_ in 'BCDEGH':
        total(ws, y, c_, f'=SUM({c_}{d1}:{c_}{y - 1})', INT if c_ == 'B' else MONEY)
    cf_remind(ws, f'J{d1}:J{y - 1}', f'AND(J{d1}<>"",LEFT(J{d1},2)<>"累计")')
    ROWS['wxd_day'] = d1
    # ---------------------------------------------------------------- ③ 本年每个月
    z_ = y + 2
    section(ws, z_, '③ 本年每个月', 'A')
    heads(ws, z_ + 1, 'A', ['月份', '微信笔数', '微信实收', '手续费', '应到账', '公户到账\n（当月记的）', '月末还没到公户的\n（推算）',
                            '最后一天的\n应到账', '差额（月末没到的\n－最后一天的）', '说明'], height=36)
    m1 = z_ + 2
    for i in range(1, 13):
        y = m1 + i - 1
        m = ym(i)
        inb = f'AND({m}>=1,{m}<={N_MON})'
        plain(ws, y, 'A', f'{i}月')
        auto(ws, y, 'B', f'=IF({inb},SUMIFS(obm_o_nwx,obm_mi,{m},obm_ok,1),0)', INT)
        auto(ws, y, 'C', f'=IF({inb},SUMIFS(sdd_order,sdd_src,2,sdd_mi,{m}),0)', MONEY)
        auto(ws, y, 'D', f'=IF({inb},SUMIFS(sdd_wfee,sdd_src,3,sdd_mi,{m}),0)', MONEY)
        auto(ws, y, 'E', f'=ROUND(C{y}-D{y},2)', MONEY)
        auto(ws, y, 'F', f'=IF(OR({wx}=0,NOT({inb})),0,SUMIFS({r.zj("net")},{r.zj("pk")},1000+{wx},{r.zj("mi")},{m}))', MONEY)
        cum = (f'IF({wx}=0,0,INDEX(wlg_h0,{wx})+SUMIFS(sdd_order,sdd_src,2,sdd_mi,">0",sdd_mi,"<="&{m})'
               f'-SUMIFS(sdd_wfee,sdd_src,3,sdd_mi,">0",sdd_mi,"<="&{m})'
               f'-SUMIFS({r.zj("net")},{r.zj("pk")},1000+{wx},{r.zj("mi")},">0",{r.zj("mi")},"<="&{m}))')
        auto(ws, y, 'G', f'=IF(OR({m}<1,{m}>最后月序号),"",ROUND({cum},2))', MONEY)
        dl = f'DATE(选年,{i + 1},0)'                      # 这个月最后一天：它的微信下个月 1 号才到
        auto(ws, y, 'H', f'=IF(G{y}="","",ROUND(SUMIFS(obm_d_wx,obm_d_d,{dl})-SUMIFS(obm_d_fee,obm_d_d,{dl}),2))', MONEY)
        auto(ws, y, 'I', f'=IF(G{y}="","",ROUND(G{y}-H{y},2))', MONEY)
        auto(ws, y, 'J', f'=IF(G{y}="","",IF(ABS(I{y})>{WX_GAP},IF(I{y}>0,"注意：月末没到的多 ","注意：月末没到的少 ")&TEXT(ABS(I{y}),"#,##0.00")'
                         f'&"（看 ② 每天）",IF(N(H{y})>0,"最后一天的钱下个月 1 号才到","")))', None)
    y = m1 + 12
    total(ws, y, 'A', '全年')
    for c_ in 'BCDEF':
        total(ws, y, c_, f'=SUM({c_}{m1}:{c_}{y - 1})', INT if c_ == 'B' else MONEY)
    cf_remind(ws, f'J{m1}:J{y - 1}', f'LEFT(J{m1},2)="注意"')
    ROWS['wxd_mon'] = m1
    ws.freeze_panes = 'A4'
    landscape(ws)
    ws.print_area = f'A1:{last}{y}'
