"""泓溢鞋业 test data (fake, not the client's): 开账 2025-10-01, half a year (2025-10 … 2026-03) of a small shoe exporter —
three customers (美元), four factories, a forwarder, a customs broker, a landlord, the legal representative; every kind of row the
entry book knows, plus a few wrong rows (bad=True; `--clean` leaves them out, that is the 示范 pair).
fill(wb, data) writes the data into a freshly built entry book; the same data feeds tmodelhy.py."""
import copy
import datetime as dt
from openpyxl.utils import column_index_from_string as CI
from layouthy import *

D = dt.date
COMPANY = '示范鞋业外贸（假资料）'


def base_data():
    d = {}
    d['settings'] = {'name': COMPANY, 'open': D(2025, 10, 1), 'asof': D(2026, 3, 31)}
    # accounts: 名称, 币种, 类型, 期初, 期初汇率, 账号, 备注
    d['accounts'] = [
        dict(name='公账-8159', cur='人民币', type='公户', open=500000, note='人民币基本户'),
        dict(name='美元账户', cur='美元', type='公户', open=20000, note='美元账户（期初汇率空着＝开账月）'),
        dict(name='私账', cur='人民币', type='私户', open=5000),
        dict(name='现金', cur='人民币', type='现金', open=2000),
        dict(name='中行美元', cur='美元', type='公户', open=5000, orate=7.15, no='6217000000001234'),
    ]
    d['cats_extra'] = [dict(name='快递费', type='费用', subj='管理费用—快递费', note='快递公司月结')]
    d['subjects_extra'] = [dict(code='560209', gl='管理费用', det='快递费', item='管理费用')]
    d['parties'] = [
        dict(name='ABC Shoes', kind='客户', full='ABC Shoes Trading LLC', open_ar=15000),
        dict(name='Moda Ltd', kind='客户', full='Moda Limited'),
        dict(name='Lux Group', kind='客户', open_ar=3000, open_rate=7.2, note='开账前的老客户'),
        dict(name='丰足', kind='工厂', full='丰足鞋厂', frt='柜运费我们垫，退私账', cbm=75, open_ap=120000, open_ni=50000, open_adv=1500),
        dict(name='欣楷', kind='工厂', full='欣楷楷', cbm=75),
        dict(name='展辉', kind='工厂', full='展辉鞋业', open_ap=30000, open_ni=30000),
        dict(name='盛裕发', kind='工厂', cbm=80),
        dict(name='顺航货代', kind='货代'),
        dict(name='报关行', kind='货代', cat='报关费'),
        dict(name='张房东', kind='房东'),
        dict(name='杨琦琦', kind='个人', note='法人'),
        dict(name='税务局', kind='其他'),
        dict(name='小王', kind='员工'),
        dict(name='快递公司', kind='其他', cat='快递费'),
        dict(name='展辉', kind='工厂', bad=True, tip='名称重复（只认第一个）'),
        dict(name='A*B', kind='其他', bad=True, tip='名称里不能有 * ? ~（Excel 当通配符，会算错；可以用 × 代替 *）'),
    ]
    d['employees'] = [
        dict(name='小王', pos='业务', idno='440300199001011234', base=6000, join=D(2024, 3, 1)),
        dict(name='小李', pos='跟单', base=5000, join=D(2025, 2, 10)),
        dict(name='小张', pos='文员', base=4500, join=D(2025, 6, 1), leave=D(2026, 1, 31)),
    ]
    # 月度汇率 (from the 开账 month): ym -> (记账汇率, 月末汇率, 备注)
    d['rates'] = {202510: (7.12, None, None), 202511: (7.10, None, None), 202512: (7.08, 7.07, '月末汇率按 12 月 31 日'),
                  202601: (7.05, None, None), 202602: (7.02, None, '待确认'), 202603: (7.00, None, None)}
    d['qc'] = [
        dict(subj='其他应付款—法人借款', party='杨琦琦', cr=100000),
        dict(subj='其他应收款—押金保证金', party='张房东', dr=5000),
        dict(subj='应付职工薪酬', cr=12000, note='9 月工资 10 月发'),
        dict(subj='固定资产', dr=30000),
        dict(subj='累计折旧', cr=6000),
        dict(subj='实收资本', cr=500000),
        dict(subj='主营业务收入', dr=100, bad=True, tip='损益类科目没有期初（开账以前的利润在未分配利润里）'),
    ]
    # ---------------------------------------------------------------- 出口明细 (one dict per row; typed cells only)
    ck = []
    ck.append(dict(ord='X-1', qty=10, bad=True, tip='前面还没有报关单号（每张报关单第一行要填报关单号）'))
    # D0: 开账以前入账的 (rate typed: 9 月没有月度汇率)
    ck += [dict(load=D(2025, 9, 20), dno='531620250000001', sup='丰足', rate=7.13, ord='MIKE-25-100丰足', item='ELSA-1', prod='女装凉鞋',
                spec='PU面', qty=3000, price=5.2, bprice=30, tip='（开账以前入账的：不再记收入、应付，钱在往来单位的期初里）'),
           dict(ord='MIKE-25-100丰足', item='ELSA-1', prod='女装凉鞋', spec='布面', qty=1000, price=5.2, bprice=30, tip='（开账以前入账的：不再记收入、应付，钱在往来单位的期初里）')]
    # D1 HY2502: two factories, a 柜号
    ck += [dict(load=D(2025, 10, 8), dno='531620250000002', box='CNTU1234567', sup='丰足', ord='MIKE-25-201丰足', item='ELSA-47',
                prod='女装凉鞋', spec='PU面', qty=7992, price=5.45, bprice=32.35, note='5月份开始含税价减0.5元/对，作为运费'),
           dict(ord='MIKE-25-201丰足', item='ELSA-47', prod='女装凉鞋', spec='布面', qty=2640, price=5.45, bprice=32.35),
           dict(sup='欣楷', ord='MIKE-25-202欣楷', item='TUESDAY-1', prod='女装凉鞋', spec='PU面', qty=5148, price=4.95, bprice=31.2)]
    # D2 HY2503: 报关和实际不一样 (数量、单价、不是我们的货)
    ck += [dict(load=D(2025, 10, 20), dno='531620250000003', sup='展辉', ord='SP-25-136展辉', item='ELSA 61', prod='女装凉鞋', spec='布面',
                qty=6000, price=6.1, aqty=5900, iqty=6000, bprice=36, note='实际少装 100 双，工厂按 6000 双开票、多开的退私账',
                tip='（报关和实际不一样：应收、收入按实际算，看【报关差异】）'),
           dict(ord='SP-25-136展辉', item='ELSA 61', prod='女装凉鞋', spec='PU面', qty=2000, price=6.1, aprice=6.0, bprice=36, tip='（报关和实际不一样：应收、收入按实际算，看【报关差异】）'),
           dict(ord='SP-25-137展辉', item='ELSA 62', prod='女装凉鞋', spec='PU面', qty=500, price=6.1, aqty=0, bprice=36,
                note='报关了不是我们的货', tip='（实际数量 0：报关了但不是我们的货，不算应收、应付）')]
    # D3 HY2504: same 装柜日期 as D2 (运杂费 by 装柜日期 split over both)
    ck += [dict(load=D(2025, 10, 20), dno='531620250000004', sup='盛裕发', ord='MAGGIE-25-425盛裕发', item='MUSE-1', prod='女装凉鞋',
                spec='PU面', qty=4000, price=5.8, bprice=34.5),
           dict(ord='MAGGIE-25-425盛裕发', item='MUSE-1', prod='女装凉鞋', spec='布面', qty=1200, price=5.8, bprice=34.5, note='加急')]
    # D4: 出口合同号 typed, 内销合同号 typed on the second factory
    ck += [dict(load=D(2025, 11, 5), dno='531620250000005', cno='HY2505A', sup='丰足', ord='MIKE-25-350丰足', item='MUSE-1',
                prod='女装凉鞋', spec='PU面', qty=5000, price=5.3, bprice=31.25),
           dict(sup='展辉', sno='ZH-2511', ord='MIKE-25-351展辉', item='ELSA-22', prod='女装凉鞋', spec='布面', qty=3000, price=6.0,
                bprice=35.8)]
    # D5 HY2506: another customer, rate typed, 退税率 typed on one line
    ck += [dict(load=D(2025, 11, 20), dno='531620250000006', cus='Moda Ltd', box='MSKU7654321', rate=7.15, sup='欣楷',
                ord='MODA-25-01欣楷', item='TUESDAY-2', prod='女装拖鞋', spec='EVA', qty=4000, price=5.0, bprice=30),
           dict(ord='MODA-25-01欣楷', item='TUESDAY-2', prod='女装拖鞋', spec='EVA', qty=800, price=5.0, bprice=30, trate=9)]
    # D6 HY2507: 付款批次 typed (16 日以后的批次)
    ck += [dict(load=D(2025, 12, 10), dno='531620250000007', sup='丰足', batch='2025-12下', ord='MIKE-25-384丰足', item='ELSA-67',
                prod='女装凉鞋', spec='PU面', qty=2400, price=5.6, bprice=31.2, tip='注意：付款批次改过（跟装柜日期的批次不一样）'),
           dict(batch='2025-12下', ord='MIKE-25-384丰足', item='ELSA-67', prod='女装凉鞋', spec='布面', qty=1710, price=5.6, bprice=31.25,
                tip='注意：付款批次改过（跟装柜日期的批次不一样）'),
           dict(batch='2025-12下', ord='MIKE-25-385丰足', item='ELSA-68', prod='女装凉鞋', spec='PU面', qty=324, price=5.6, bprice=31.2,
                tip='注意：付款批次改过（跟装柜日期的批次不一样）')]
    # D7 HY2601
    ck += [dict(load=D(2026, 1, 12), dno='531620260000001', sup='丰足', ord='MIKE-26-200丰足', item='ELSA-22', prod='女装凉鞋',
                spec='布面', qty=6000, price=5.5, bprice=31.25),
           dict(sup='盛裕发', ord='MIKE-26-201盛裕发', item='MUSE-2', prod='女装凉鞋', spec='PU面', qty=3000, price=5.9, bprice=34.8)]
    # D8 HY2602: 入账日期 typed later (next month)
    ck += [dict(load=D(2026, 2, 18), dno='531620260000002', post=D(2026, 3, 2), sup='展辉', ord='SP-26-10展辉', item='ELSA 70',
                prod='女装凉鞋', spec='PU面', qty=5000, price=6.2, bprice=36.5),
           dict(sup='欣楷', ord='SP-26-11欣楷', item='TUESDAY-3', prod='女装凉鞋', spec='PU面', qty=2600, price=5.1, aqty=2500, iqty=2600,
                bprice=30.8, tip='注意：开票数量跟实际数量不一样，这家这张报关单多开（少开）票的差额还没在【扣款登记】记「多开票差额」')]
    # D9 HY2603 (+ a text 数量)
    ck += [dict(load=D(2026, 3, 16), dno='531620260000003', sup='丰足', ord='MIKE-26-350丰足', item='MUSE-1', prod='女装凉鞋',
                spec='PU面', qty=4000, price=5.5, bprice=31.25),
           dict(ord='MIKE-26-350丰足', item='MUSE-1', prod='女装凉鞋', spec='布面', qty=1000, price=5.5, bprice=31.25),
           dict(ord='MIKE-26-351丰足', item='MUSE-3', prod='女装凉鞋', spec='布面', qty='一千', price=5.5, bprice=31.25, bad=True,
                tip='数量、单价要填数字')]
    # D10: 出口合同号 typed = HY2601 (repeated) → the whole declaration does not count
    ck += [dict(load=D(2026, 3, 28), dno='531620260000004', cno='HY2601', sup='丰足', ord='T-1', item='T-1', prod='女装凉鞋', qty=100,
                price=5, bprice=30, bad=True, tip='出口合同号重复（跟上面的报关单一样，这张不算）')]
    # D11 HY2605 (D10 counts in the numbering)
    ck += [dict(load=D(2026, 3, 30), dno='531620260000005', sup='盛裕发', ord='MIKE-26-400盛裕发', item='MUSE-4', prod='女装凉鞋',
                spec='PU面', qty=200, price=5.8, bprice=34.5)]
    # D12: the first line without a factory
    ck += [dict(load=D(2026, 3, 31), dno='531620260000006', ord='T-2', item='T-2', prod='女装凉鞋', qty=50, price=5.8, bprice=34.5,
                bad=True, tip='没填供应商')]
    d['ck'] = ck
    # ---------------------------------------------------------------- 资金台帐
    zj = [
        dict(date=D(2025, 10, 5), acct='公账-8159', memo='发 9 月工资', out=12000, cat='发工资'),
        dict(date=D(2025, 10, 10), acct='美元账户', memo='ABC 收汇（期初的）', inc=14900, fee=100, party='ABC Shoes'),
        dict(date=D(2025, 10, 15), memo='付丰足货款（期初的）', out=50000, party='丰足'),
        dict(date=D(2025, 10, 18), acct='私账', memo='丰足退回柜运费', inc=2164.5, party='丰足'),
        dict(date=D(2025, 10, 20), memo='海运费 HY2502', out=8000, party='顺航货代', cno='HY2502'),
        dict(date=D(2025, 10, 22), memo='海运费 10/20 两个柜', out=3000, party='顺航货代', load=D(2025, 10, 20)),
        dict(date=D(2025, 10, 25), memo='11 月房租', out=6000, party='张房东', am=D(2025, 11, 1),
             tip='（归属月份在后：先记预付，到那个月转费用）'),
        dict(date=D(2025, 10, 28), acct='美元账户', memo='结汇', out=10000, peer='公账-8159', xamt=71500),
        dict(date=D(2025, 10, 31), memo='10 月报关费', out=1500, party='报关行', bm='2025-10'),
        dict(date=D(2025, 11, 3), memo='10 月国内运费', out=2000, party='顺航货代', cat='国内运费', bm='2025-10',
             tip='（归属月份在前：那个月预提，付款冲预提费用）'),
        dict(date=D(2025, 11, 5), memo='发 10 月工资', out=14577.69, party='小王', note='三个人合计'),
        dict(date=D(2025, 11, 10), acct='美元账户', memo='ABC 收汇两张单', inc=39950, fee=50, party='ABC Shoes', ref='SH-01'),
        dict(date=D(2025, 11, 12), acct='美元账户', memo='结汇', out=39000, peer='公账-8159', xamt=276900),
        dict(date=D(2025, 11, 15), memo='付丰足 10 月上', out=80000, party='丰足', batch='2025-10上'),
        dict(date=D(2025, 11, 20), memo='付展辉（期初的）', out=20000, party='展辉'),
        dict(date=D(2025, 11, 25), memo='还法人借款', out=5000, party='杨琦琦', cat='归还借款'),
        dict(date=D(2025, 11, 28), acct='现金', memo='买文具', out=800, cat='办公费'),
        dict(date=D(2025, 11, 30), memo='11 月社保（公司）', out=3500, cat='社保（公司部分）'),
        dict(date=D(2025, 11, 30), memo='利息', inc=12.5, cat='利息收入'),
        dict(date=D(2025, 11, 30), memo='付欣楷 10 月上', out=100000, party='欣楷', batch='2025-10上'),
        dict(date=D(2025, 12, 5), memo='发 11 月工资', out=14500, cat='发工资'),
        dict(date=D(2025, 12, 10), acct='美元账户', memo='Moda 收汇', inc=20000, party='Moda Ltd', cno='HY2506'),
        dict(date=D(2025, 12, 15), memo='付丰足', out=150000, party='丰足'),
        dict(date=D(2025, 12, 16), memo='付展辉 10 月下', out=150000, party='展辉', batch='2025-10下'),
        dict(date=D(2025, 12, 18), memo='付盛裕发 10 月下', out=100000, party='盛裕发', batch='2025-10下'),
        dict(date=D(2025, 12, 20), acct='中行美元', memo='ABC 收汇 HY2502', inc=30000, party='ABC Shoes', cno='HY2502'),
        dict(date=D(2025, 12, 20), memo='海运费 MSKU 柜', out=4000, party='顺航货代', box='MSKU7654321'),
        dict(date=D(2025, 12, 22), acct='中行美元', memo='结汇', out=30000, peer='公账-8159', xamt=213000),
        dict(date=D(2025, 12, 20), acct='私账', memo='展辉退回多开票差额 HY2503', inc=3600, party='展辉', cat='收回供应商退款'),
        dict(date=D(2025, 12, 28), memo='印花税', out=1234, party='税务局', cat='印花税'),
        dict(date=D(2025, 12, 31), memo='交个税', out=2000, cat='个人所得税'),
        dict(date=D(2025, 12, 31), acct='私账', memo='请客户吃饭', out=500, cat='业务招待费'),
        dict(date=D(2026, 1, 5), memo='发 12 月工资', out=15000, cat='发工资'),
        dict(date=D(2026, 1, 10), memo='法人借给公司', inc=50000, party='杨琦琦'),
        dict(date=D(2026, 1, 15), memo='付丰足', out=120000, party='丰足'),
        dict(date=D(2026, 1, 18), memo='付欣楷 10 月上（完）', out=60617.6, party='欣楷', batch='2025-10上'),
        dict(date=D(2026, 1, 20), acct='美元账户', memo='ABC 收汇', inc=25000, fee=50, party='ABC Shoes'),
        dict(date=D(2026, 1, 22), acct='美元账户', memo='结汇', out=25000, peer='公账-8159', xamt=176500),
        dict(date=D(2026, 1, 25), memo='1 月报关费', out=2000, party='报关行'),
        dict(date=D(2026, 1, 25), memo='付盛裕发', out=79400, party='盛裕发'),
        dict(date=D(2026, 1, 28), memo='快递费', out=120, party='快递公司'),
        dict(date=D(2026, 1, 31), memo='不明来款', inc=300, bad=True, tip='收支类别没选（选了往来单位会自动带；现在记到待查）'),
        dict(date=D(2026, 2, 5), memo='出口退税到账', inc=15000, party='税务局', cat='收出口退税'),
        dict(date=D(2026, 2, 8), memo='发 1 月工资', out=14000, cat='发工资'),
        dict(date=D(2026, 2, 10), memo='付展辉', out=100000, party='展辉'),
        dict(date=D(2026, 2, 12), memo='1 月印花税（2 月才交）', out=320, party='税务局', cat='印花税', am=D(2026, 1, 1),
             tip='（归属月份在前：那个月预提，付款冲预提费用）'),
        dict(date=D(2026, 2, 14), memo='物业水电', out=1200, cat='物业水电费'),
        dict(date=D(2026, 2, 15), memo='付欣楷 11 月下', out=144000, party='欣楷', batch='2025-11下'),
        dict(date=D(2026, 2, 20), acct='私账', memo='展辉退回扣款', inc=1200, party='展辉', cat='收回供应商退款'),
        dict(date=D(2026, 2, 25), acct='现金', memo='公账取现', inc=1000, peer='公账-8159'),
        dict(date=D(2026, 2, 27), memo='填错的', inc=100, out=100, bad=True, tip='一行只填收入或支出一边'),
        dict(date=D(2026, 2, 28), acct='美元账户', memo='ABC 收汇', inc=30000, party='ABC Shoes', ref='SH-02'),
        dict(date=D(2026, 3, 1), acct='美元账户', memo='结汇', out=35000, peer='公账-8159', xamt=245350),
        dict(date=D(2026, 3, 2), memo='3 月房租', out=5000, party='张房东'),
        dict(date=D(2026, 3, 5), memo='付丰足 11 月上', out=100000, party='丰足', batch='2025-11上'),
        dict(date=D(2026, 3, 8), memo='发 2 月工资', out=13500, cat='发工资'),
        dict(date=D(2026, 3, 10), memo='海运费两张单', out=2500, party='顺航货代', ref='YF-01'),
        dict(date=D(2026, 3, 12), memo='付盛裕发 1 月上', out=50000, party='盛裕发', batch='2026-01上'),
        dict(date=D(2026, 3, 15), acct='美元账户', memo='ABC 收汇', inc=9970, fee=30, party='ABC Shoes'),
        dict(date=D(2026, 3, 18), memo='展辉退多付的货款', inc=500, party='展辉', cat='付货款'),
        dict(date=D(2026, 3, 20), memo='ABC 付人民币', inc=70000, party='ABC Shoes',
             tip='注意：人民币账户收美元客户的钱，按当月记账汇率折成美元冲应收'),
        dict(date=D(2026, 3, 25), acct='美元账户', memo='Moda 收汇', inc=5000, party='Moda Ltd'),
        dict(date=D(2026, 3, 25), memo='4 月国内运费（先付）', out=1800, party='顺航货代', cat='国内运费', bm='2026-04',
             tip='注意：运杂费分不到报关单（合同号、柜号、装柜日期、归属月份都对不上报关单）'),
        dict(date=D(2026, 3, 26), acct='美元账户', memo='美元手续费', out=200, cat='银行手续费'),
        dict(date=D(2026, 3, 28), memo='付盛裕发 3 月下（付清，当月收齐票）', out=6900, party='盛裕发', batch='2026-03下'),
        dict(date=D(2026, 3, 29), acct='中行美元', memo='转公账没填对方金额', out=1000, peer='公账-8159', bad=True,
             tip='转到别的币种的账户（结汇），要填对方金额（实际收到多少）'),
        dict(date=D(2026, 3, 30), memo='法人借支', out=2000, party='杨琦琦', cat='往来款'),
        dict(date=D(2026, 3, 31), memo='手续费', out=50, cat='银行手续费'),
    ]
    d['zj'] = zj
    d['fp'] = [dict(ref='SH-01', cno='HY2502', amt=25000), dict(ref='SH-01', cno='HY2503', amt=15000),
               dict(ref='SH-02', cno='HY2505A', amt=12000), dict(ref='SH-02', cno='HY2507', amt=8000, note='剩下的按先后冲'),
               dict(ref='YF-01', cno='HY2602', amt=1500), dict(ref='YF-01', cno='HY2603', amt=1000),
               dict(ref='XX-99', cno='HY2502', amt=100, bad=True, tip='单号在【资金台帐】找不到')]
    d['kk'] = [dict(date=D(2025, 11, 15), type='质量扣款', cno='HY2502', cusd=500, sup='丰足', scny=3000, note='客户扣、我们扣工厂'),
               dict(date=D(2025, 12, 5), type='退货', cno='HY2503', sup='展辉', scny=1200, mode='退私账'),
               dict(date=D(2025, 12, 6), type='多开票差额', cno='HY2503', sup='展辉', scny=3600, note='按 6000 双开票，实际 5900 双'),
               dict(date=D(2026, 1, 20), type='客户机票等费用', cus='ABC Shoes', cusd=300, note='客户来看厂的机票',
                    tip='注意：客户扣款没填出口合同号（按先后冲最早没收的报关单）'),
               dict(date=D(2026, 2, 10), type='补柜费用', sup='盛裕发', scny=400, mode='退私账'),
               dict(date=D(2026, 3, 5), type='折扣', cno='HY2601', cusd=200),
               dict(date=D(2026, 3, 6), type='质量扣款', cno='HY2601', sup='丰足', scny=1500),
               dict(date=D(2026, 3, 8), type='多开票差额', sup='欣楷', scny=500, tip='注意：多开票差额最好填出口合同号（算进那张报关单的成本）'),
               dict(date=D(2026, 3, 9), type='多开票差额', cno='HY2601', cusd=50, sup='丰足', scny=300, bad=True,
                    tip='多开票差额只填供应商这一边（人民币）'),
               dict(date=D(2026, 3, 10), type='多开票差额', cno='HY2601', sup='丰足', scny=200, mode='抵货款',
                    tip='注意：多开票差额一般是退私账（公账按发票付全额，差额退回私账）'),
               dict(date=D(2026, 3, 7), type='罚款', sup='丰足', scny=100, bad=True,
                    tip='类型只选 ' + '、'.join(KK_TYPES))]
    d['fj'] = [dict(date=D(2025, 10, 30), sup='丰足', ino='0001', amt=50000, note='期初没开的'),
               dict(date=D(2025, 11, 10), sup='丰足', batch='2025-10上', ino='0002', amt=343945.2),
               dict(date=D(2025, 11, 12), sup='欣楷', sno='HY250703', ino='0101', amt=160617.6),
               dict(date=D(2025, 12, 1), sup='展辉', ino='0201', amt=30000),
               dict(date=D(2025, 12, 10), sup='展辉', batch='2025-10下', ino='0202', amt=200000),
               dict(date=D(2025, 12, 12), sup='盛裕发', batch='2025-10下', ino='0301', amt=179400),
               dict(sup='欣楷', batch='2025-11下', ino='0102', amt=144000, tip='注意：收票日期没填（算已经收到）'),
               dict(date=D(2026, 1, 10), sup='丰足', batch='2025-11上', ino='0003', amt=156250),
               dict(date=D(2026, 2, 20), sup='展辉', sno='ZH-2511', ino='0203', amt=107400),
               dict(date=D(2026, 3, 1), sup='丰足', batch='2026-01上', ino='0004', amt=187500, tip='注意：发票号重复（同一家供应商）',
                    tip_clean=''),
               dict(date=D(2026, 3, 5), sup='盛裕发', ino='0302', amt=50000),
               dict(date=D(2026, 3, 8), sup='丰足', batch='2026-05上', ino='0005', amt=1000, tip='注意：这一批没有这家的货（按先后冲）'),
               dict(date=D(2026, 3, 28), sup='盛裕发', batch='2026-03下', ino='0303', amt=6900, note='3 月的货当月付清、收齐票'),
               dict(date=D(2026, 3, 9), sup='丰足', ino='0004', amt=1000, bad=True, tip='注意：发票号重复（同一家供应商）'),
               dict(date=D(2026, 3, 10), sup='丰足', batch='abc', amt=500, bad=True,
                    tip='付款批次要写成 2026-05上（1～15 日装柜）或 2026-05下（16 日～月底）')]
    d['dd'] = [dict(date=D(2025, 10, 8), sup='丰足', cbm=28.86, note='10/8 柜'),
               dict(date=D(2025, 10, 8), sup='欣楷', cno='HY2502', cbm=10),
               dict(date=D(2025, 10, 20), sup='展辉', cbm=20, price=80),
               dict(date=D(2025, 11, 5), sup='盛裕发', cno='HY2505A', cbm=5, tip='注意：那张报关单上没有这家供应商（按整张报关单的采购分）'),
               dict(date=D(2026, 1, 12), sup='丰足', cbm=24),
               dict(date=D(2026, 2, 1), sup='丰足', cbm=10,
                    tip='注意：对不上报关单（这天没有这家供应商的货）：只记其他应收，报关单利润里没有'),
               dict(date=D(2026, 3, 16), sup='丰足', amt=2000)]
    gz = []
    months = [D(2025, 10, 1), D(2025, 11, 1), D(2025, 12, 1), D(2026, 1, 1), D(2026, 2, 1), D(2026, 3, 1)]
    for m in months:
        gz.append(dict(month=m, name='小王', due=26, att=26, other=500, social=450, iit=30))
        row = dict(month=m, name='小李', due=26, att=25, social=400)
        if m == D(2025, 12, 1):
            row['oded'] = 100
        if m == D(2026, 2, 1):
            row['gross'] = 5200
        gz.append(row)
        if m <= D(2026, 1, 1):
            gz.append(dict(month=m, name='小张', due=26, att=26, social=350))
    gz.append(dict(month=D(2025, 12, 1), name='小王', due=26, att=20, bad=True, tip='这个人这个月上面已经有一行（只算上面那行）'))
    d['gz'] = gz
    d['sg'] = [dict(date=D(2025, 12, 31), no='Z1', memo='计提折旧', subj='管理费用—其他', dr=500),
               dict(date=D(2025, 12, 31), no='Z1', memo='计提折旧', subj='累计折旧', cr=500),
               dict(date=D(2026, 2, 28), no='Z2', memo='丰足让价', subj='应付账款', party='丰足', cno='HY2601', dr=100),
               dict(date=D(2026, 2, 28), no='Z2', memo='丰足让价', subj='主营业务成本', cno='HY2601', cr=100),
               dict(date=D(2026, 3, 31), no='Z3', memo='借贷不平', subj='管理费用—其他', dr=100, bad=True,
                    tip='这张凭证借贷不平（同一个凭证号的几行借方合计≠贷方合计），整张不算'),
               dict(date=D(2026, 3, 31), no='Z3', memo='借贷不平', subj='其他应付款—其他', cr=90, bad=True,
                    tip='这张凭证借贷不平（同一个凭证号的几行借方合计≠贷方合计），整张不算')]
    return d


def data(clean=False):
    d = base_data()
    if clean:
        for k, v in d.items():
            if isinstance(v, list):
                d[k] = [x for x in v if not x.get('bad')]
    return d


SHEET_ROWS = [('ck', CK, CKc), ('zj', ZJ, ZJc), ('fp', FP, FPc), ('kk', KK, KKc), ('fj', FPJ, FJc), ('dd', DD, DDc), ('gz', GZ, GZc),
              ('sg', SG, SGc), ('qc', QC, QCc), ('parties', WL, WLc), ('employees', YG, YGc)]
META = ('bad', 'tip', 'tip_clean')


def put(ws, row, col, v):
    ws.cell(row, CI(col)).value = v


def fill(wb, d):
    from presetshy import ACCOUNTS, CATEGORIES, SUBJECTS
    jc = wb[JC]
    for k, v in d['settings'].items():
        put(jc, SET[k], 'B', v)
    for j, a in enumerate(d['accounts']):
        for k in ('name', 'cur', 'type', 'open', 'orate', 'no', 'note'):
            put(jc, ACC0 + j, ACCc[k], a.get(k))
    for j in range(len(d['accounts']), N_ACC):
        for k in ('name', 'cur', 'type', 'open', 'orate', 'no', 'note'):
            put(jc, ACC0 + j, ACCc[k], None)
    for j, c in enumerate(d['cats_extra']):
        for k in ('name', 'type', 'subj', 'note'):
            put(jc, CAT0 + len(CATEGORIES) + j, CATc[k], c.get(k))
    km = wb[KM]
    for j, s in enumerate(d['subjects_extra']):
        for k in ('code', 'gl', 'det', 'item', 'frt', 'note'):
            put(km, KM0 + len(SUBJECTS) + j, KMc[k], s.get(k))
    hl = wb[HL]
    oy, om = d['settings']['open'].year, d['settings']['open'].month
    for ym, (rate, eom, nt) in d['rates'].items():
        k = (ym // 100 - oy) * 12 + ym % 100 - om
        put(hl, HL0 + k, HLc['rate'], rate)
        put(hl, HL0 + k, HLc['eom'], eom)
        put(hl, HL0 + k, HLc['note'], nt)
    for key, sheet, cmap in SHEET_ROWS:
        ws = wb[sheet]
        for i, row in enumerate(d.get(key, [])):
            for k, v in row.items():
                if k in META:
                    continue
                put(ws, R0 + i, cmap[k], v)


def fill_report_view(wb, view):
    """the selectors of one test view (a dict sheet -> {cell: value})"""
    for sheet, cells in view.get('cells', {}).items():
        ws = wb[sheet]
        for ref, v in cells.items():
            ws[ref] = v


VIEWS = [
    dict(name='2025-12', cells={'首页': {'B4': 2025, 'D4': 12}, '供应商对账单': {'B3': '丰足', 'D3': '2025-10上'},
                                 '供应商明细': {'B3': '展辉'}, '付款计划': {'B3': D(2025, 12, 31)}, '单张报关单': {'B3': 'HY2503'},
                                 '明细账': {'B3': '应付账款', 'D3': '丰足'}, '应付跟踪': {'D4': '丰足'}, '应收月表': {'D4': 'ABC Shoes'}}),
    dict(name='2026-03', cells={'首页': {'B4': 2026, 'D4': 3}, '供应商对账单': {'B3': '欣楷', 'F3': D(2026, 2, 1), 'H3': D(2026, 2, 28)},
                                 '供应商明细': {'B3': '丰足', 'D3': D(2026, 1, 1), 'F3': D(2026, 3, 31)}, '付款计划': {'B3': D(2026, 3, 15)},
                                 '单张报关单': {'B3': 'HY2602'}, '明细账': {'B3': '销售费用—海运费', 'H3': D(2026, 1, 1)},
                                 '应收账款': {'D4': 'ABC Shoes'}, '应付月表': {'D4': '欣楷'}, '应收月表': {'D4': '没有这个客户'},
                                 '应付跟踪': {'D4': '没有这家'}}),
    dict(name='空着（实收、营业外收入、按数量）', settings={'rmode': '实收', 'rto': '营业外收入', 'basis': '数量'}, cells={}),
]


def with_settings(d, view):
    d = copy.deepcopy(d)
    d['settings'].update(view.get('settings', {}))
    return d


def fill_report_demo(wb):
    """the 示范 pair: 首页 empty (= the last month, 2026-03); 供应商对账单 丰足 2026-01上 (goods, 代垫运费, 扣款)"""
    sel = {'供应商对账单': {'B3': '丰足', 'D3': '2026-01上'}, '供应商明细': {'B3': '丰足'}, '明细账': {'B3': '应付账款', 'D3': '丰足'}}
    for sh, cells in sel.items():
        for ref, v in cells.items():
            wb[sh][ref] = v
