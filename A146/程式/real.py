"""她给的真实资料：11 月维修单、4～11 月采购。只读原档，不改。"""
import datetime as dt, os, re, sys, openpyxl, warnings; warnings.filterwarnings('ignore')
from dat import *
U = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '原版', '2027-01-01', '')
WO = U + '维修工单明细导出_2026年11月.xlsx'; PO = U + '鑫明进货明细.xlsx'
D = dt.date


def sheet_rows(ws, h):
    """从第 h 行（表头）开始，到最后一行有东西的"""
    R = [[(x.strip() if isinstance(x, str) and not x.strip() else x) for x in r] for r in ws.iter_rows(min_row=h, values_only=True)]; R = [[None if x == '' else x for x in r] for r in R]
    while R and not any(x is not None for x in R[-1]):
        R.pop()
    n = max(i for r in R for i, x in enumerate(r, 1) if x is not None); return [r[:n] for r in R if any(x is not None for x in r)]


def orders():
    return sheet_rows(openpyxl.load_workbook(WO).active, 1)


def buys(only=None):
    wb = openpyxl.load_workbook(PO, data_only=True); out = {}
    for ws in wb:
        h = next(r[0].row for r in ws.iter_rows(max_row=12) if any(str(c.value or '').strip() in ('配件名称', '商品名称', '供应商') for c in r)); out[ws.title] = sheet_rows(ws, h)
    return out


CO = ['个体户', '公司', '共用']
CUS = [('散户', '散户', None), ('鸿盛物流', '物流', '鸿盛'), ('醉马物流', '物流', '醉马'), ('晨祥物流', '物流', '晨祥'), ('康军', '散户', '康军'), ('新源', '散户', '新源'), ('陈明', '散户', '陈明')]
SUP = [(n, '供应商', k) for n, k in (('昌盛挂车之家', '昌盛挂车'), ('鑫恒达五金', '鑫恒达'), ('宏盛汽车钣喷材料', '宏盛汽车'), ('恒越兴汽配', '恒越'), ('新大陆汽配', '大陆'), ('句容汽配', '句容'), ('老朱烤漆', '老朱'), ('天鹅汽配', '天鹅'), ('实比特焊机', '比特'), ('三特皮带', '三特'), ('徐工重卡', '徐工'), ('三一重卡', '三一重卡'), ('临海管业', '临海'), ('宏福瑞临汽配', '宏福'), ('中利宏业', '中利'), ('双霖篷布', '双霖'), ('伟星管', '伟星'), ('恒业汽配', '恒业汽配'), ('铭威液压', '铭威'), ('360汽配', '360'), ('新日汽车零件', '新日'), ('泰华源汽配', '泰华源'), ('鑫辉速达', '鑫辉速达'),
       ('卓越焊割', '卓越'), ('地虎刹车泵阀', '地虎'), ('汇鑫源汽配', '汇鑫'), ('创辉伟业', '创辉伟业'), ('南豫汽保工具', '南豫'), ('盛世腾飞', '盛世腾飞'), ('易能恒业', '易能'), ('伟航矿山设备', '伟航'), ('泰飞线缆', '泰飞'), ('正泰电气', '正泰'), ('雨柴油品', '雨柴'), ('广祥全车配件', '广祥'), ('鑫皖安商贸', '鑫皖安'), ('恒辉机电', '恒辉'), ('建立巨风', '巨风'), ('新恒鑫汽配', '新恒鑫'), ('华明汽配', '华明'), ('永鹏五金', '永鹏'), ('明威', '明威'), ('句荣汽配', '句荣'))]


def base(start, **kw):
    """基础资料：她的真实客户、供应商、配件对照；账户余额没给，都空着"""
    ac = [(CO[0], f'{CO[0]}-{t}', y, None) for t, y in (('公户', '银行'), ('私户', '私户'), ('微信', '微信'), ('现金', '现金'))] + [(CO[1], f'{CO[1]}-{t}', y, None) for t, y in (('公户1', '银行'), ('公户2', '银行'), ('私户', '私户'), ('微信', '微信'), ('现金', '现金'))]
    return dict(启用=start, 估率=.65, 分法=FFA[0], 固比=.5, 挂家=CO[0], 满勤=26, 公司=[('个体户', '鑫明汽修', CBF[0], '（填营业执照上的全称）1'), ('公司', None, CBF[0], '（填营业执照上的全称）2'), ('共用', None, None, '（两家共用的选这个，月底自动分；这一行不要改成别的单位）')],
                账户=ac, 单位=CUS + SUP, 结算=[(CO[i], k, f'{CO[i]}-{k}') for i in (0, 1) for k in ('现金', '微信')], 员工=[], 剩余=[], 科目期初={}, 往来期初=[], 表={k: [] for k in LEDGERS}, **kw)


def make(start=D(2026, 11, 1), old=True):
    """11 月试算：启用 11/1；以前的采购也贴进去，只拿来查进价（「新AF0580」那张跟 9 月重复，没贴）"""
    import duizhao
    d = base(start); d['表'][WX] = pasted(orders(), 公司=CO[0]); d['表'][DZ] = duizhao.rows(); b = buys()
    d['表'][CG] = [x for k in b if k != '新AF0580' and (old or k == '11月份') for x in pasted(b[k], 公司=CO[0])]; return d
