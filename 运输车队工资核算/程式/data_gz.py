"""读她 2026-12-24 传来的 9 月、10 月工资表、油卡、10 月单价（只适用这次上传；写成文字的格一格一格对应，没列到就停）。"""
from openpyxl import load_workbook
from lay_gz import PROJ

F9, F10, FP, F6 = '9月工资表.xlsx', '10月工资表.xlsx', '项目单价.xlsx', '6月工资表.xlsx'      # 原版/2026-12-24 里的档名
G1, G2, G3, G4, G5, G6, G7, G8, G9 = ('9.6单桥驾驶员', '9.6飞翼单桥', '16.5大飞驾驶员', '9.6三桥', '桂华9.6单桥', '杨一碗9.6单桥', '周齐龙车队9.6三桥', '周齐龙车队9.6单桥', '加油车牌')
JM, RQ, JN, WS = '金美加返器具(没分地点)', '瑞琪(没分路线)', '济南比亚迪(市中)', '往返(不分项目)'
C9 = {'H': '福莱克斯合肥往返', 'I': '福莱克斯南京法雷奥', 'J': '杰峰南京江宁', 'O': JM, 'P': '金美-西安', 'Q': RQ, 'R': '合肥汇通', 'S': JN, 'T': '济南章丘', 'U': '顺威', 'V': '高普', 'W': '乐普',
      'X': '禾瑞', 'Y': '禾瑞(淮南瑞峰)', 'Z': '常熟'}
C10 = {'E': '一体化', 'F': '成飞', 'G': '福莱克斯', 'H': '安庆福莱克斯器具', 'I': '马鞍山奥特佳', 'J': '福莱克斯合肥往返', 'K': '福莱克斯南京法雷奥', 'L': '杰峰南京江宁', 'M': '杰峰-安庆', 'R': JM, 'S': '金美-西安',
       'T': RQ, 'U': '合肥汇通', 'V': JN, 'W': '济南章丘', 'X': '顺威', 'Y': '高普', 'Z': '乐普', 'AA': '禾瑞', 'AB': '禾瑞(淮南瑞峰)', 'AC': '常熟'}
SW, SWA, RC, QT = '顺威', '顺威-安庆', '瑞昌', '其他短驳'
# 写成文字的格：{格: ([(栏, 值)...])}；原文都放进备注
T9 = {'F11': ('瑞昌器具单1', [(RC, '1单程')]), 'F27': ('福莱克斯器具1', [('安庆福莱克斯器具', '1单程')]), 'U15': ('顺威到安庆往返1趟顺威短驳1趟', [(SWA, 1), (SW, 1)]), 'U16': ('顺威到安庆往返1趟', [(SWA, 1)]),
      'O19': ('1超二', [(JM, 1)]), 'M19': ('发动机100', [('其他加', 100)]), 'U21': ('顺威到安庆往返2趟', [(SWA, 2)]), 'U35': ('顺威到安庆往返1趟顺威短驳1趟(华丽-繁昌）', [(SWA, 1), (SW, 1)]),
      'I75': ('南京法雷奥1趟单程', [('福莱克斯南京法雷奥', '1单程')]), 'U77': ('顺威到安庆往返1趟', [(SWA, 1)]), 'U79': ('顺威短驳2趟', [(SW, 2)]), 'U81': ('顺威短驳1趟', [(SW, 1)]), 'U82': ('顺威短驳4趟', [(SW, 4)]),
      'AA4': ('福来三发短驳2', [(QT, 2)]), 'AA11': ('湾沚雪诺瑞往返6单程1', [('湾沚雪诺瑞', '6往返1单程')]), 'AA25': ('4趟五冲短驳到凯翼库', [(QT, 4)]), 'AA33': ('三发短驳张正来仓库9趟', [(QT, 9)]),
      'AA35': ('三发短驳张正来仓库一趟', [(QT, 1)]), 'AA40': ('三发福莱克斯短驳1趟', [(QT, 1)]), 'AA59': ('总22趟其实一趟车坏了换成皖B55768拉', [])}
T10 = {'M6': ('3往返2单程', [('杰峰-安庆', '3往返2单程')]), 'X6': ('顺威安庆往返1趟短驳一趟', [(SWA, 1), (SW, 1)]), 'H8': ('2单程', [('安庆福莱克斯器具', '2单程')]), 'I8': ('1单程', [('马鞍山奥特佳', '1单程')]),
       'Q12': ('1020+强震200', [('拼货', 1020), ('其他加', 200)]), 'Y15': ('6其中一趟单程', [('高普', '5往返1单程')]), 'E18': ('1瑞昌', [(RC, 1)]), 'G18': ('1单程3往返', [('福莱克斯', '3往返1单程')]),
       'I18': ('1单程', [('马鞍山奥特佳', '1单程')]), 'M18': ('1单程', [('杰峰-安庆', '1单程')]), 'Q18': ('240+凯翼200', [('拼货', 240), ('其他加', 200)]), 'E20': ('2往返1单瑞昌', [('一体化', 2), (RC, '1单程')]),
       'G20': ('6往返1单程', [('福莱克斯', '6往返1单程')]), 'I20': ('1单程', [('马鞍山奥特佳', '1单程')]), 'M20': ('1单程', [('杰峰-安庆', '1单程')]), 'Q20': ('720+凯翼100', [('拼货', 720), ('其他加', 100)]),
       'E22': ('1瑞昌', [(RC, 1)]), 'E25': ('1瑞昌', [(RC, 1)]), 'G25': ('2往返3单程', [('福莱克斯', '2往返3单程')]), 'I25': ('南京宏佳+马鞍山奥特佳1单程', [('马鞍山奥特佳', '1单程')]),
       'Q26': ('凯翼100', [('其他加', 100)]), 'X26': ('顺威安庆往返1', [(SWA, 1)]), 'E27': ('禾瑞1', [('禾瑞', 1)]), 'G27': ('3往返1单程', [('福莱克斯', '3往返1单程')]), 'Q27': ('120+凯翼200', [('拼货', 120), ('其他加', 200)]),
       'Q32': ('120+凯翼100', [('拼货', 120), ('其他加', 100)]), 'E81': ('1瑞昌', [(RC, 1)]), 'AD23': ('油价有差异/15069.6', []), 'AD30': ('油价有差异/11700.858', []), 'AD87': ('有压单不予结算', [('不结', '是')])}
PLAIN = {'2单程', '1单程', '3往返2单程', '1单程3往返', '6往返1单程', '2往返3单程', '3往返1单程'}      # 模板直接认得的写法，备注不用再写


def clean(v):
    return str(v).strip().replace(' ', '') if v is not None else ''


def grid(ws, month, cols, texts, blocks, note, fuel_cols, extra):
    out, used = [], set()
    for r0, r1, grp in blocks:
        last = ''
        for r in range(r0, r1 + 1):
            name, plate = clean(ws.cell(r, 2).value), clean(ws.cell(r, 3).value)
            if not name and not plate:
                continue
            name = name or last
            last = name
            row = dict(月=month, 组=grp, 名=name, 牌=plate, 身份='', p={}, 源行=r, 油表=[ws.cell(r, x).value for x in fuel_cols])
            notes = []

            def put(k, v):
                if k in PROJ:
                    assert k not in row['p'], (r, k)
                    row['p'][k] = v
                else:
                    row[k] = v if k == '不结' else row.get(k, 0) + v
            for co, k in {**cols, **extra}.items():
                ref = f'{co}{r}'
                v = ws[ref].value
                if v in (None, ''):
                    continue
                if isinstance(v, (int, float)):
                    if k and v:
                        put(k, v)
                    continue
                txt, items = texts[ref]
                assert clean(v) == clean(txt), (ref, v)
                used.add(ref)
                for kk, vv in items:
                    put(kk, vv)
                if txt not in PLAIN and k != '备注':
                    notes.append(txt)
            v = ws[f'{note}{r}'].value
            if v:
                ref = f'{note}{r}'
                if not (month == 202609 and grp in (G7, G8)):
                    assert clean(v) == clean(texts[ref][0]), (ref, v)
                    used.add(ref)
                    for kk, vv in texts[ref][1]:
                        put(kk, vv)
                notes.append(str(v).strip())
            row['备注'] = '；'.join(notes)
            out.append(row)
    assert used == set(texts), set(texts) - used
    return out


def sept(U):
    ws = load_workbook(f'{U}/{F9}', data_only=True)['9月工资']
    rows = grid(ws, 202609, C9, T9, [(4, 13, G1), (15, 54, G2), (56, 62, G3), (64, 67, G4), (69, 73, G5), (75, 82, G6), (87, 88, G7), (90, 96, G8)], 'AA', [11], {'L': '高速', 'M': '拼货', 'F': None, 'I': C9['I']})
    for x in rows:
        r, g = x['源行'], x['组']
        e, f, gg = ws[f'E{r}'].value, ws[f'F{r}'].value, ws[f'G{r}'].value
        if g in (G7, G8):                                   # 周齐龙车队：I＝焊退、K＝结算（错的，不要）、备注里是油卡
            x['p'].pop('福莱克斯南京法雷奥')
            x['焊退'] = ws[f'I{r}'].value
            t = ws[f'AA{r}'].value
            assert t.startswith('油卡')
            x['预支'] = int(t[2:]); x['油表'] = [None]
        x['价'] = gg if g == G2 else (f if g in (G4, G5, G6, G7, G8) else None)
        if e:
            x['p'][WS] = e if not (g == G2 and isinstance(f, (int, float))) else f'{e}往返{f}单程'
        if x['名'] == '杜二刚':
            assert x['牌'] == '皖GK6910'
            x['牌'] = '沪GK6910'
        if x['名'] == '丰久青':
            x['牌'] = '皖B00098'
    return rows


def octo(U):
    ws = load_workbook(f'{U}/{F10}', data_only=True)['10月工资']
    rows = grid(ws, 202610, C10, T10, [(4, 9, G1), (11, 64, G2), (66, 70, G3), (72, 74, G4), (76, 78, G5), (80, 84, G6), (87, 87, G8), (89, 94, G9)], 'AD', [14, 15], {'P': '高速', 'Q': '拼货'})
    for x in rows:
        if x['组'] == G9 and x['名'] == '朱峰':              # 统计员放在「加油车牌」，可是有 9 趟济南章丘
            x['组'] = G1
            x['备注'] = '原表放在「加油车牌」，有章丘9趟，移到9.6单桥驾驶员'
            assert x['p'] == {'济南章丘': 9}
    rows = [x for x in rows if x['名'] not in ('陶其东', '胡正龙')]
    order = [G1, G2, G3, G4, G5, G6, G7, G8, G9]
    rows.sort(key=lambda x: (order.index(x['组']), 0))
    return rows


def cards(U, f, month):
    ws = load_workbook(f'{U}/{f}', data_only=True)['油卡']
    out = []
    for r in range(2, ws.max_row + 1):
        g = lambda c: ws.cell(r, c).value
        if g(6) is None:
            continue
        assert g(2).year * 100 + g(2).month == month, r
        two = month == 202610
        n = str(g(3)).strip()
        row = dict(日期=g(2), 姓名=n, 牌=clean(g(4)), 标识=g(5), 升=g(6), 单价=g(7), 单价2=g(9) if two else None, 备注=g(11) if two else g(9), 改归='')
        if month == 202609 and n == '夏洪波':
            row['改归'] = '刘卓'
        out.append(row)
    return out


def prices(U):
    """10 月单价表 → {车组: {项目: 价}}，跟 10 月的短驳、瑞琪价"""
    ws = load_workbook(f'{U}/{FP}', data_only=True)['10月工资']
    m = dict(zip('CDEFGHIJK', PROJ[:9])); m.update(zip('MNOPQRSTUVWX', PROJ[9:21]))
    out = {}
    import re
    for r in range(3, 12):
        g = clean(ws[f'A{r}'].value)
        d = {}
        for co, k in m.items():
            v = ws[f'{co}{r}'].value
            if v is None:
                continue
            d[k] = v if isinstance(v, (int, float)) else int(re.match(r'\d+', str(v)).group())
        assert g not in out or out[g] == d
        out[g] = d
        assert ws[f'L{r}'].value == '补60'
    loc = {'短驳': '金美-短驳', '城南': '金美-城南', '江北': '金美-江北', '城东': '金美-城东', '超三': '金美-超三'}
    role = {x: {} for x in ('车辆', '驾驶员', '支援')}
    for r in range(15, 20):
        k = loc[clean(ws[f'A{r}'].value)]
        for co, x in zip('CDE', role):
            role[x][k] = ws[f'{co}{r}'].value
    rq = {'瑞琪-三方库': 350, '瑞琪-超三': 350, '瑞琪-四期': 320, '三方库-超三': 70, '三方库-四期': 170}
    got = {(ws[f'I{r}'].value, ws[f'K{r}'].value): ws[f'J{r}'].value for r in range(15, 21)}
    assert got == {('瑞琪-三方库', '往返'): 350, ('瑞琪-超三', '往返'): 350, ('瑞琪-四期', '往返'): 320, ('三方库-超三', '往返'): 70, ('三方库-四期单程', '单程'): 70, ('三方库-四期往返', '往返'): 170}, got
    for x in role:
        role[x].update(rq)
    return out, role


def price_rows(U):
    """单价表的行：(月, 对象, 方式, {项目: 价}, 借用的项目集合, 备注)"""
    g, role = prices(U)
    out = []
    main9 = {G1: 1060, G2: 1400, G3: 1940, G4: 1550, G5: 1360, G6: 1400, G7: 1470, G8: 1380}
    given = {G2, G4, G5, G6, G7, G8}
    grp = [x for x in (G1, G2, G3, G4, G5, G6, G7, G8)]
    for m in (202609, 202610):
        for x in grp:
            d = dict(g[x]); lend = set()
            if m == 202609:
                lend = set(d)
                for k in ('一体化', '成飞', '福莱克斯'):          # 9 月没有分这三个项目
                    d.pop(k, None); lend.discard(k)
                d[WS] = main9[x]
                if x not in given:
                    lend.add(WS)
            out.append((m, x, '往返', d, lend, '往返单价是9月工资表上的；其他项目9月没给价，先借用10月价（斜体）' if m == 202609 and x in given else ('9月没给单价，全部先借用10月价（斜体）' if m == 202609 else '')))
        if m == 202609:
            for o, p, t in (('苏AN9442', 1350, '汪勇，9月工资表上单独1350'), ('陈金亚', 1350, '9月工资表上单独1350'), ('陈国全', 1420, '9月工资表上单独1420'), ('周齐龙', 1420, '9月工资表上单独1420')):
                out.append((m, o, '往返', {WS: p}, set(), t))
        for x in role:
            out.append((m, x, '往返', role[x], set(role[x]) if m == 202609 else set(), '金美、瑞琪短驳：按「身份」找价' + ('；借用10月价（斜体）' if m == 202609 else '')))
        for x in grp:
            out.append((m, x, '单程', {}, set(), '单程价没给，填在这一行'))
        for x in role:
            out.append((m, x, '单程', {'三方库-四期': 70}, {'三方库-四期'} if m == 202609 else set(), ''))
    return out


if __name__ == '__main__':
    import sys
    U = sys.argv[1]
    for x in sept(U) + octo(U):
        print(x['月'], x['组'], x['名'], x['牌'], x['p'], {k: x[k] for k in ('拼货', '高速', '其他加', '焊退', '预支', '不结', '价') if x.get(k)}, x['油表'], x['备注'])
