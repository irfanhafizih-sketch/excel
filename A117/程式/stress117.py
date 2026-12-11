"""stress117.py <输出.xlsx> <xlsx skill 的 recalc.py> [份数=40]：一年的量（拿来量速度，不是给她的）。
示范的资料（tdata117.make_demo：32 笔流水、35 笔业务）复制好几份，每一份日期往后挪 9 天（40 份≈一年，数据录入、业务明细各 1,300 行左右），
往来单位、账户不变，用 build117 产生。"""
import copy
import datetime
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build117
import tdata117


def main():
    out, recalc_py = sys.argv[1:3]
    n = int(sys.argv[3]) if len(sys.argv) > 3 else 40
    base = tdata117.make_demo()
    flows, biz = [], []
    for k in range(n):
        dt = datetime.timedelta(days=9 * k)
        for f in base['flows']:
            g = copy.deepcopy(f)
            g['date'] = f['date'] + dt
            flows.append(g)
        for b in base['biz']:
            g = copy.deepcopy(b)
            g['date'] = b['date'] + dt
            biz.append(g)
    flows.sort(key=lambda x: x['date'])
    biz.sort(key=lambda x: x['date'])
    data = dict(base, flows=flows, biz=biz, views={})
    last = max(x['date'] for x in flows + biz)
    data['report_dates'] = (datetime.datetime(last.year, last.month, 1), last, last, last.year)
    print(f'数据录入 {len(flows)} 行、业务明细 {len(biz)} 行', flush=True)
    build117.build(data, out, recalc_py, keep=False, work=os.path.join(os.path.dirname(os.path.abspath(out)), 'stress_work'))


if __name__ == '__main__':
    main()
