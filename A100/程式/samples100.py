"""A100: a few rows of her 2026-11-13 daily tables typed into the empty template, recalculated, and checked against her numbers:
配件费用清单（刘发全）第 1 行 (采购 300、开票 1,200 → 减税费 15% 180、利润 720、维保提成 360), 迅达（中国）电梯 与厂家 (2,206,000、变更 23,500:
定金 5% 110,300、排产款 25% 551,500、货款 70% 1,544,200、结算 2,229,500), 浙江检测科技 检验费用表 (1,040、648、688 付了也收了),
电梯维保合同分户账 2025 年 1 月的 4 份合同 (10 台、39,200), 巨鑫建设 安装合同 860,000 (开票 215,000＋473,000、收款 688,000 转账) 和
设备合同 2,340,000 (开票 1,872,000、收款 960,000 转账＋912,000 承兑汇票) 的合同对账单.
usage: samples100.py <recalc.py> <输出资料夹>"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
from openpyxl import load_workbook
from layout100 import *
from rbase100 import ROWS, DZS, WFS, TCS, HOME
import build100

D = dt.date
JIA = '某电梯工程有限公司（样本）'
CUS = ['巨鑫建设集团有限公司', '浙江弘盛纺织科技有限公司', '海宁市高屹达数控机电有限公司', '嘉兴韩澳服饰有限公司', '嘉兴鸵鸟服饰有限公司',
       '五金交电化工有限公司', '张玉文', '张月芬', '吕家群']
SUP = ['迅达（中国）电梯有限公司', '浙江检测科技有限公司']
BASIC = ['序号', '发票代码', '发票号码', '数电发票号码', '销方识别号', '销方名称', '购方识别号', '购买方名称', '开票日期', '金额', '税额', '价税合计',
         '发票来源', '发票票种', '发票状态', '是否正数发票', '发票风险等级', '开票人', '备注']


def b_row(n, no, sell, buy, date, total, rate):
    amt = round(total / (1 + rate), 2)
    return [n, None, None, no, '9100', sell, '9200', buy, date, amt, round(total - amt, 2), total, '电子发票服务平台',
            '数电发票（增值税专用发票）', '正常', '是', '正常', '开票人', None]


def fill(wb):
    jc = wb[JC]
    jc[f'B{SET["name"]}'] = '样本'
    jc[f'B{SET["open"]}'] = D(2025, 1, 1)
    jc[f'B{SET["asof"]}'] = D(2026, 10, 31)
    jc[f'{COc["full"]}{CO0}'] = JIA
    for sh, names in ((KH, CUS), (GY, SUP)):
        for i, n in enumerate(names):
            wb[sh][f'{PTc["name"]}{R0 + i}'] = n
    rows = {
        XA: [dict(no='XA-JX-01', date=D(2026, 9, 7), cus=CUS[0], xtype='安装', proj='乌镇世界互联网产业园', units=5, amt=860000),
             dict(no='XA-JX-02', date=D(2026, 9, 7), cus=CUS[0], xtype='设备', proj='乌镇世界互联网产业园', units=11, amt=2340000)],
        WB: [dict(no='WB-H01', cus=CUS[1], wr='沈元', units=6, wamt=24000, start=D(2025, 1, 1), end=D(2025, 12, 31), note='不做了'),
             dict(no='WB-H02', cus=CUS[2], wr='茅玉清', units=2, wamt=8000, start=D(2025, 1, 20), end=D(2026, 3, 13), note='茅玉清收款'),
             dict(no='WB-H03', cus=CUS[3], wr='刘发全', units=1, wamt=3600, start=D(2025, 1, 1), end=D(2025, 12, 31)),
             dict(no='WB-H04', cus=CUS[4], wr='黄佳宾', units=1, wamt=3600, start=D(2025, 1, 1), end=D(2025, 12, 31))],
        CA: [dict(no='CA-XD-01', date=D(2026, 3, 23), sup=SUP[0], content='电梯设备', amt=2206000, chg=23500, plan=D(2026, 4, 15),
                  arr=D(2026, 9, 30), note='5%定金25%排产款70%货款；设备变更协议（一）（二）')],
        SF: [dict(no='SF-001', date=D(2026, 3, 12), cus=CUS[5], item='125试验', amt=1200, wr='刘发全', cost=300)],
        JY: [dict(date=D(2026, 5, 7), sup=SUP[1], cus=CUS[6], item='检验费', pay=1040, fdate=D(2026, 5, 7), hand='沈琪'),
             dict(date=D(2026, 5, 18), sup=SUP[1], cus=CUS[7], item='检验费', pay=648, fdate=D(2026, 5, 18), hand='沈琪'),
             dict(date=D(2026, 6, 18), sup=SUP[1], cus=CUS[8], item='检验费', pay=688, fdate=D(2026, 6, 22), hand='王军平')],
        ZJ: [dict(date=D(2025, 12, 27), acct='银行8112', memo='鸵鸟维保费', inc=3600, cus=CUS[4], ref='WB-H04'),
             dict(date=D(2026, 1, 19), acct='银行8112', memo='韩澳维保费', inc=3600, cus=CUS[3], ref='WB-H03'),
             dict(date=D(2026, 3, 13), acct='银行8112', memo='125试验', inc=1200, cus=CUS[5], ref='SF-001', hand='刘发全'),
             dict(date=D(2026, 3, 24), acct='银行8112', memo='迅达定金', out=110300, sup=SUP[0], ref='CA-XD-01'),
             dict(date=D(2026, 5, 7), acct='银行8112', memo='检验费', out=1040, sup=SUP[1], ref='检1', hand='沈琪'),
             dict(date=D(2026, 5, 7), acct='银行8112', memo='检验费', inc=1040, cus=CUS[6], ref='检1'),
             dict(date=D(2026, 5, 17), acct='银行8112', memo='检验费', inc=648, cus=CUS[7], ref='检2'),
             dict(date=D(2026, 5, 18), acct='银行8112', memo='检验费', out=648, sup=SUP[1], ref='检2', hand='沈琪'),
             dict(date=D(2026, 6, 6), acct='银行8112', memo='检验费', inc=688, cus=CUS[8], ref='检3'),
             dict(date=D(2026, 6, 18), acct='银行8112', memo='检验费', out=688, sup=SUP[1], ref='检3', hand='王军平'),
             dict(date=D(2026, 10, 21), acct='银行8112', memo='巨鑫设备款', inc=960000, cus=CUS[0], ref='XA-JX-02'),
             dict(date=D(2026, 10, 23), acct='银行8112', memo='巨鑫安装款', inc=688000, cus=CUS[0], ref='XA-JX-01'),
             dict(date=D(2026, 10, 23), acct='承兑汇票8112', memo='巨鑫设备款（承兑）', inc=912000, cus=CUS[0], ref='XA-JX-02',
                  bill='CD-0001', bdue=D(2027, 4, 23)),
             dict(date=D(2026, 10, 23), acct='银行8112', memo='迅达排产款', out=844550, sup=SUP[0], ref='CA-XD-01'),
             dict(date=D(2026, 10, 23), acct='银行8112', memo='迅达货款', out=531625, sup=SUP[0], ref='CA-XD-01')],
    }
    specs = {XA: (XAc, XA_INPUT), WB: (WBc, WB_INPUT), CA: (CAc, CA_INPUT), SF: (SFc, SF_INPUT + ['amt', 'cost']), JY: (JYc, JY_INPUT),
             ZJ: (ZJc, ZJ_INPUT + ['ref'])}
    for sh, lst in rows.items():
        C, keys = specs[sh]
        for i, r in enumerate(lst):
            for k in keys:
                if k in r:
                    wb[sh][f'{C[k]}{R0 + i}'] = r[k]
    xx = [BASIC, b_row(1, '26330000000000000001', JIA, CUS[0], '2026-10-09', 215000, 0.09),
          b_row(2, '26330000000000000002', JIA, CUS[0], '2026-10-16', 473000, 0.09),
          b_row(3, '26330000000000000003', JIA, CUS[0], '2026-10-09', 1872000, 0.13),
          b_row(4, '26330000000000000004', JIA, CUS[3], '2026-01-19', 3600, 0.06),
          b_row(5, '26330000000000000005', JIA, CUS[4], '2025-12-15', 3600, 0.06)]
    refs = [None, 'XA-JX-01', 'XA-JX-01', 'XA-JX-02', 'WB-H03', 'WB-H04']
    for i, (cells, ref) in enumerate(zip(xx, refs)):
        for j, v in enumerate(cells):
            wb[XX].cell(R0 + i, 1 + j, v)
        if ref:
            wb[XX][f'{FPc["ref"]}{R0 + i}'] = ref
    jx = [BASIC, b_row(1, '26330000000000000101', SUP[0], JIA, '2026-10-23', 1447800, 0.13)]
    for i, cells in enumerate(jx):
        for j, v in enumerate(cells):
            wb[JX].cell(R0 + i, 1 + j, v)


def fill_report(wb):
    wb[HOME]['B4'] = D(2026, 1, 1)
    wb[HOME]['D4'] = D(2026, 10, 31)
    wb[DZS]['B3'] = CUS[0]
    wb[WFS]['B4'] = 2025
    wb[TCS]['B4'] = '刘发全'


def main():
    recalc, outdir = sys.argv[1], sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, 'samples100.xlsx')
    info = build100.recalc_merged(path, recalc, fill, fill_report)
    print({k: info.get(k) for k in ('status', 'total_errors', 'total_formulas')}, info.get('error_summary') or '')
    wb = load_workbook(path, data_only=True, read_only=True)
    n_ok, bad = 0, []

    def v(sh, ref):
        x = wb[sh][ref].value
        return x.date() if isinstance(x, dt.datetime) else x

    def eq(what, got, want):
        nonlocal n_ok
        if isinstance(want, (int, float)) and isinstance(got, (int, float)) and abs(got - want) < 0.006 or got == want:
            n_ok += 1
        else:
            bad.append(f'{what}: got {got!r}, want {want!r}')
    eq('公式错误', info.get('total_errors'), 0)
    r = R0
    for k, want in (('tax', 180), ('profit', 720), ('tc', 360)):
        eq(f'收费单 {k}', v(SF, f'{SFc[k]}{r}'), want)
    T2 = ROWS['tc2']['list0']
    for col, want in (('B', CUS[5]), ('C', '125试验'), ('D', 300), ('E', D(2026, 3, 12)), ('F', 1200), ('H', '刘发全'), ('I', D(2026, 3, 13)),
                      ('J', 180), ('L', 720), ('M', 360)):
        eq(f'维保人提成② {col}', v(TCS, f'{col}{T2}'), want)
    for k, want in (('a1', 110300), ('a2', 551500), ('a3', 1544200), ('a4', 23500), ('a5', 0), ('base', 2229500), ('billed', 2206000),
                    ('paid', 1486475), ('bal', 719525), ('inv', 1447800)):
        eq(f'迅达 {k}', v(CA, f'{CAc[k]}{r}'), want)
    for i in range(3):
        for k, want in (('upaid', 0), ('ugot', 0), ('state', '已结清')):
            eq(f'检验费 第{i + 1}行 {k}', v(JY, f'{JYc[k]}{R0 + i}'), want)
    W = ROWS['wf']['list0']
    eq('分户账 1月合同', v(WFS, f'A{W}'), '1 月 合 同')
    for col, want in (('B', '4 份'), ('D', 10), ('E', 39200)):
        eq(f'分户账 1月小计 {col}', v(WFS, f'{col}{W}'), want)
    want_rows = [(CUS[1], '沈元', 6, 24000, '25.1.1-25.12.31', None, 0, None, 0),
                 (CUS[3], '刘发全', 1, 3600, '25.1.1-25.12.31', D(2026, 1, 19), 3600, D(2026, 1, 19), 3600),
                 (CUS[4], '黄佳宾', 1, 3600, '25.1.1-25.12.31', D(2025, 12, 15), 3600, D(2025, 12, 27), 3600)]
    got = {v(WFS, f'B{W + k}'): W + k for k in range(1, 5)}
    for name, wr, units, amt, se, gd, gv, rd, rv in want_rows:
        x = got.get(name)
        if not x:
            bad.append(f'分户账 没有 {name}')
            continue
        for col, want in (('C', wr), ('D', units), ('E', amt), ('F', se), ('G', gd), ('H', gv), ('I', rd), ('J', rv)):
            eq(f'分户账 {name} {col}', v(WFS, f'{col}{x}') or (0 if isinstance(want, (int, float)) else None), want)
    eq('分户账 高屹达 合同起止', v(WFS, f'F{got.get(CUS[2], W)}'), '25.1.20-26.3.13')
    Z = ROWS['dz']['list0']
    want_dz = [dict(A=1, C='XA-JX-01　安装　乌镇世界互联网产业园', D=860000, E=D(2026, 10, 9), F=215000, G=D(2026, 10, 23), H=688000, I='转账',
                    J=172000),
               dict(E=D(2026, 10, 16), F=473000),
               dict(A=2, C='XA-JX-02　设备　乌镇世界互联网产业园', D=2340000, E=D(2026, 10, 9), F=1872000, G=D(2026, 10, 21), H=960000, I='转账',
                    J=468000),
               dict(G=D(2026, 10, 23), H=912000, I='承兑汇票'),
               dict(A='合计', D=3200000, F=2560000, H=2560000, J=640000)]
    for k, row in enumerate(want_dz):
        for col, want in row.items():
            eq(f'合同对账单 第{k + 1}行 {col}', v(DZS, f'{col}{Z + k}'), want)
    wb.close()
    print(f'samples100: {n_ok}/{n_ok + len(bad)} ok')
    for b in bad:
        print('  ✘', b)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
