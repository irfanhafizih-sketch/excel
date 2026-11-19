"""A013 门窗业 2026-11-19 revision: her two books (saved in WPS, uploaded 2026-11-19) → the bigger lists and the fixes asked for.
The books are generated again by the program (基础资料 项目 300 rows, 收支类别 100, 往来单位 500: every name, drop-down list and
formula reaches the new last row; the last-row helpers that WPS worked out as #VALUE! are written with LOOKUP), and every value she
typed (inputs, and the light-green defaults she typed over) is copied cell by cell from her entry book, by column key, with the
comments. Then the corrections:
  ① 资金台帐 待查 18,500: r486 收支类别「陈文富」(the name typed into the category column) → 现款销售; r1385 收李发银尾款 2,000 and
     r1389 收刘远刚尾款 1,200: 往来单位 filled in (李发银、刘远刚) and 收客户款 → 现款销售 (no 赊销 in 销售登记; their other receipts
     are 现款销售);
  ② the names she corrected in 资金台帐 but not everywhere: 销售登记 customers (8 rows, with 项目 and 内容), 往来单位 rows still
     spelt the old way (9 renamed), 往来单位 duplicates after her renames (7 merged), the 项目 column of 往来单位, the 项目 list
     (duplicates out, the ones used added), the 资金台帐 rows whose 往来单位／项目 were not in the lists;
  ③ 基础资料: 保管人 of the two accounts (管钱人、代垫报销人, added to 人员 with 出资方待分配 of 投资登记).
Only for that upload: the rows, values and texts touched are asserted first.
usage: python3 -I rev1119mc.py <her 录入本> <her 报表本> <输出资料夹> <recalc.py> [--merged <合并验算档>]
       python3 -I rev1119mc.py <her 录入本> <her 报表本> --plan   (only the checks and the list of changes)"""
import datetime as dt
import os
import sys

here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, here)
sys.dont_write_bytecode = True
import openpyxl
from openpyxl.comments import Comment
from openpyxl.utils import column_index_from_string as CI
from layoutmc import *

AUTHOR = '2026-11-19 修改'


# ===================================================================================== reading her book
def _tables():
    """(id, sheet, column map, keys copied, first row, last row) — the columns did not change, only the capacities"""
    return [
        ('acc', JC, ACCc, ['name', 'type', 'holder', 'open', 'note'], ACC0, ACC1),
        ('cat', JC, CATc, ['name', 'type', 'item', 'db', 'note'], CAT0, CAT1),
        ('ry', JC, RYc, ['name', 'role', 'phone', 'note'], RY0, RY1),
        ('xm', JC, XMc, ['name', 'note'], XM0, XM1),
        ('wl', WL, WLc, WL_INPUT, R0, WL1),
        ('inv', TZ, INVc, ['name', 'w', 'state', 'note'], INV0, INV1),
        ('tz', TZ, TZc, TZ_INPUT, TZ0, TZ1),
        ('xs', XS, XSc, XS_INPUT + XS_CALC, R0, XS1),
        ('jh', JH, JHc, JH_INPUT, R0, JH1),
        ('zj', ZJ, ZJc, ZJ_INPUT + ZJ_CALC, R0, ZJ1),
        ('gd', GZ, GDc, GD_INPUT + GD_CALC, R0, GZ1),
        ('kc', KC, KCc, KC_INPUT, R0, KC1),
        ('qc', QC, QCc, QC_INPUT, R0, QC1),
    ]


LISTS = ('acc', 'cat', 'ry', 'xm', 'wl', 'inv')          # master lists: cleared in the new book, then written from hers
DATE_KEYS = {'date', 'ddate'}
CALC = {'xs': XS_CALC, 'zj': ZJ_CALC, 'gd': GD_CALC}


def as_date(v):
    """WPS saved the yyyy年m月d日 format as a built-in number format that openpyxl reads as General: serials come back as numbers"""
    if isinstance(v, dt.datetime):
        return v.date() if (v.hour, v.minute, v.second) == (0, 0, 0) else v
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 80000 and v == int(v):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return v


class Her:
    """her typed values {(table, row, key): value} and comments {(table, row, key): (text, author)}; formulas are left out
    (only the light-green default columns hold formulas in her book: asserted)"""

    def __init__(self, entry_path, report_path):
        wb = openpyxl.load_workbook(entry_path, data_only=False)
        self.vals, self.comments = {}, {}
        for tid, sheet, cm, keys, r0, r1 in _tables():
            ws = wb[sheet]
            for k in keys:
                for r in range(r0, r1 + 1):
                    cell = ws[f'{cm[k]}{r}']
                    v = cell.value
                    if cell.comment is not None:
                        self.comments[(tid, r, k)] = (cell.comment.text, cell.comment.author)
                    if v is None or v == '':
                        continue
                    if isinstance(v, str) and v.startswith('='):
                        assert k in CALC.get(tid, []), (tid, r, k, v)
                        continue
                    assert isinstance(v, (str, int, float, dt.date, dt.datetime)), (tid, r, k, type(v))
                    self.vals[(tid, r, k)] = as_date(v) if k in DATE_KEYS else v
        ws = wb[JC]
        self.settings = {}
        for k in SET_KEYS:
            v = ws[f'B{SET[k]}'].value
            if v is not None and not (isinstance(v, str) and v.startswith('=')):
                self.settings[k] = as_date(v) if k in ('open', 'asof') else v
        self.sheets = wb.sheetnames
        wv = openpyxl.load_workbook(entry_path, data_only=True, read_only=True)[WL]
        nc, hc = CI(WLc['name']) - 1, CI(WLc['h']) - 1
        self.h_cached = {str(row[nc]).strip(): row[hc] for row in wv.iter_rows(min_row=R0, max_row=WL1, values_only=True)
                         if row[nc] is not None and str(row[nc]).strip()}
        rb = openpyxl.load_workbook(report_path)
        sel = {'首页': ['B4', 'D4'], '客户对账单': ['B3', 'E3', 'G3'], '供应商对账单': ['B3', 'E3', 'G3']}
        self.report_sel = {sh: {ref: rb[sh][ref].value for ref in refs if rb[sh][ref].value is not None} for sh, refs in sel.items()}

    def get(self, tid, r, k):
        return self.vals.get((tid, r, k))

    def rows(self, tid):
        return sorted({r for (t, r, _k) in self.vals if t == tid})


# ===================================================================================== the corrections of 2026-11-19
def s_(v):
    return str(v).strip() if v is not None else ''


# 资金台帐 / 销售登记: (row, key, old, new, why)
ZJ_FIX = [
    (486, 'cat', '陈文富', '现款销售', '往来单位的名字打进了收支类别（原来是现款销售），类别对不上就记到待查'),
    (1385, 'party', None, '李发银', '收客户款没填往来单位，记到待查；补上客户'),
    (1385, 'cat', '收客户款', '现款销售', '销售登记没有李发银的赊销，他以前的收款（4/10 收李发银防盗门）是现款销售；记收客户款会变成预收、收入少算'),
    (1389, 'party', None, '刘远刚', '收客户款没填往来单位，记到待查；补上客户'),
    (1389, 'cat', '收客户款', '现款销售', '销售登记没有刘远刚的赊销，他以前的收款（9/24 订金、10/18）是现款销售；记收客户款会变成预收、收入少算'),
    (254, 'party', '惠旺铝材', '忠旺铝材', '往来单位已经改名忠旺铝材，这一行没跟着改'),
    (300, 'party', '付鑫创客铝材', '鑫创客铝材', '「支付鑫创客铝材」拆成了「支｜付鑫创客铝材」；往来单位的鑫创安铝材改名鑫创客铝材'),
    (300, 'proj', '付鑫创客铝材', '鑫创客铝材', '同上（项目表里也改了）'),
    (1152, 'party', '胡洪松', '胡兴连', '摘要是收胡兴连尾款（胡洪松已经改名胡清松，这一行对不上）'),
    (1168, 'party', '香谢', '香榭豪庭', '香榭豪庭（往来单位的岳新改名香榭豪庭）'),
    (1168, 'proj', '香谢', '香榭豪庭', '项目表加了香榭豪庭'),
    (1214, 'proj', '香谢', '香榭豪庭', '项目表加了香榭豪庭'),
    (302, 'proj', '化学', '化觉', '项目已经改名化觉，这一行没跟着改'),
    (626, 'proj', '吴学书', '吴许书', '项目表里他是吴许书（往来单位是吴学书）'),
    (1273, 'proj', '将向名门', '将相名门', '摘要是将相名门；项目表加了将相名门'),
]
XS_FIX = [
    (4, 'cus', '黎世斌', '彭世威', '资金台帐 4/17 收彭世威订金（XS001）已经改成彭世威'),
    (4, 'item', '收黎世斌订金', '收彭世威订金', None),
    (6, 'cus', '陈科坛', '陈科远', '资金台帐 5/3 收华荣城陈科远订金（XS003）已经改成陈科远'),
    (6, 'proj', '华萃城', '华荣城', None),
    (6, 'item', '收华萃城陈科坛订金', '收华荣城陈科远订金', None),
    (7, 'cus', '关沛书', '吴学书', '资金台帐 5/9 收吴许书（XS004）已经改成吴学书'),
    (7, 'item', '收黄许收姜仲书', '收吴许书', None),
    (8, 'cus', '张森', '张娇', '资金台帐 5/30 收张娇（XS005）已经改成张娇；原来客户不在往来单位（红字，这笔赊销没算进收入）'),
    (8, 'item', '收张森', '收张娇', None),
    (9, 'cus', '潘国', '肖遥', '资金台帐 6/1 收肖遥订金、7/9 收肖遥尾款（XS006）已经改成肖遥'),
    (9, 'item', '收潘国订金', '收肖遥订金', None),
    (10, 'cus', '关沛书', '吴学书', '资金台帐 6/1 收吴许书订金（XS007）已经改成吴学书'),
    (10, 'item', '收吴沛书订金', '收吴许书订金', None),
    (12, 'cus', '张学辉', '张景辉', '资金台帐 6/2 收丽景名城张景辉订金（XS009）已经改成张景辉；原来客户不在往来单位（红字，这笔赊销没算进收入）'),
    (12, 'proj', '雨果名城', '丽景名城', None),
    (12, 'item', '收雨果名城张学辉订金', '收丽景名城张景辉订金', None),
    (15, 'cus', '陈白龙', '陈向龙', '资金台帐 11/2 收金欣悦府陈向龙（XS012）已经改成陈向龙'),
    (15, 'proj', '金瑞悦府', '金欣悦府', None),
    (15, 'item', '收金瑞悦府陈白龙', '收金欣悦府陈向龙', None),
]
# 往来单位: names still spelt the old way (used nowhere) → the new name her 资金台帐 uses
WL_RENAME = [(34, '鑫创安铝材', '鑫创客铝材'), (95, '化学', '化觉'), (149, '知联城', '妇联'), (96, '吴双儿', '岩孔'),
             (100, '川贵窗', '川嘉'), (61, '黔河广场', '箐河广场'), (141, '滨河', '逸府'), (161, '长城', '长坝'),
             (68, '岳新', '香榭豪庭')]
# 往来单位 duplicates after her renames: (row dropped, row kept); every transaction already went to the first one (只认第一个)
WL_MERGE = [(19, 54, '张亚飞'), (175, 49, '王若宇'), (102, 56, '张继才'), (121, 120, '李勇'), (134, 133, '杨守全'),
            (153, 151, '胡兴连'), (156, 155, '花海')]
# 往来单位 项目 column: the project names she changed in the 项目 list and in 资金台帐
WL_PROJ = [(99, '仁大城', '鸿泰城'), (5, '仁山阑', '后山'), (66, '石川', '万川'), (124, '石川', '万川'), (75, '长城', '长坝'),
           (47, '金瑞悦府', '金欣悦府'), (137, '御景', '柳塘')]
# 项目 list: renames, and names used in 资金台帐 that are not in the list
XM_RENAME = [(30, '御景', '柳塘'), (41, '付鑫创客铝材', '鑫创客铝材')]
XM_ADD = ['岩孔', '杨守全', '香榭豪庭', '将相名门']
RY_ADD = [('出资方待分配', '出资人', '投资登记的出资人（待分配）'), ('管钱人', '管钱人', '名字待确认（资金账户的保管人）'),
          ('代垫报销人', '代垫报销人', '名字待确认（资金账户的保管人）')]
ACC_HOLDER = [(5, '管钱人（资金保管）', '管钱人'), (6, '代垫报销人', '代垫报销人')]


def plan(h):
    """the new master lists, the cells to change {(table, row, key): value} with a note each, and a log"""
    put, notes, log = {}, {}, []
    # ---- 资金台帐、销售登记 (in place)
    for tid, fixes in (('zj', ZJ_FIX), ('xs', XS_FIX)):
        for r, k, old, new, why in fixes:
            got = h.get(tid, r, k)
            assert s_(got) == s_(old), (tid, r, k, got, old)
            put[(tid, r, k)] = new
            if why:
                notes[(tid, r, k)] = f'{AUTHOR}：原来是「{s_(old) or "空着"}」→「{new}」。{why}'
            log.append(f'{ {"zj": ZJ, "xs": XS}[tid]}第 {r} 行 {k}：{s_(old) or "空"} → {new}')
    # ---- 往来单位 (a list: renames, merges, the 项目 column, then compacted)
    wl_rows = h.rows('wl')
    wl = {r: {k: h.get('wl', r, k) for k in WL_INPUT} for r in wl_rows}
    wl_note = {}
    for r, old, new in WL_RENAME:
        assert s_(wl[r]['name']) == old, (r, wl[r]['name'], old)
        assert not any(s_(x['name']) == new for x in wl.values()), new
        wl[r]['name'] = new
        wl_note[r] = f'{AUTHOR}：原来是「{old}」，资金台帐里已经改成{new}'
        log.append(f'往来单位第 {r} 行 {old} → {new}')
    for r, old, new in WL_PROJ:
        assert s_(wl[r]['proj']) == old, (r, wl[r]['proj'], old)
        wl[r]['proj'] = new
        log.append(f'往来单位第 {r} 行（{s_(wl[r]["name"])}）项目 {old} → {new}')
    for drop, keep, name in WL_MERGE:
        assert s_(wl[drop]['name']) == name and s_(wl[keep]['name']) == name, (drop, keep, name)
        moved = []
        for k in WL_INPUT:
            if k in ('name', 'type'):
                continue
            if wl[drop].get(k) is not None and wl[keep].get(k) is None:
                wl[keep][k] = wl[drop][k]
                moved.append(f'{k}={wl[drop][k]}')
            else:
                assert wl[drop].get(k) is None or wl[drop].get(k) == wl[keep].get(k), (drop, k, wl[drop][k], wl[keep][k])
        if s_(wl[drop]['type']) != s_(wl[keep]['type']):
            moved.append(f'第 {drop} 行的类型是{s_(wl[drop]["type"])}')
        wl_note[keep] = (wl_note.get(keep, '') + '\n' if keep in wl_note else '') + \
            f'{AUTHOR}：合并了重名的第 {drop} 行（{name}，改名以后重名了）' + (f'；{"，".join(moved)}' if moved else '')
        log.append(f'往来单位 {name}：第 {drop} 行并进第 {keep} 行' + (f'（{"，".join(moved)}）' if moved else ''))
        del wl[drop]
    names = [s_(x['name']) for x in wl.values()]
    assert len(names) == len(set(names)), [n for n in names if names.count(n) > 1]
    wl_list = [(r, wl[r], wl_note.get(r)) for r in sorted(wl)]
    # ---- 项目 (a list: renames, duplicates out, the missing ones added)
    xm_rows = h.rows('xm')
    xm = {r: {k: h.get('xm', r, k) for k in ('name', 'note')} for r in xm_rows}
    for r, old, new in XM_RENAME:
        assert s_(xm[r]['name']) == old, (r, xm[r]['name'], old)
        xm[r]['name'] = new
        log.append(f'项目第 {r} 行 {old} → {new}')
    xm_list, seen = [], set()
    for r in sorted(xm):
        n = s_(xm[r]['name'])
        if not n:
            continue
        if n in seen:
            assert xm[r]['note'] is None, (r, xm[r])
            log.append(f'项目第 {r} 行 {n} 重复（前面已经有），拿掉')
            continue
        seen.add(n)
        xm_list.append((xm[r], None))
    for n in XM_ADD:
        assert n not in seen, n
        xm_list.append(({'name': n, 'note': None}, f'{AUTHOR}：资金台帐用到的项目，补进项目表'))
        log.append(f'项目表加 {n}')
    assert len(xm_list) <= XM1 - XM0 + 1
    # ---- 人员、资金账户的保管人
    ry = [{k: h.get('ry', r, k) for k in ('name', 'role', 'phone', 'note')} for r in h.rows('ry')]
    for n, role, note in RY_ADD:
        assert n not in [s_(x['name']) for x in ry], n
        ry.append({'name': n, 'role': role, 'phone': None, 'note': note})
        log.append(f'人员加 {n}（{role}）')
    for r, acc, holder in ACC_HOLDER:
        assert s_(h.get('acc', r, 'name')) == acc and h.get('acc', r, 'holder') is None, (r, acc)
        put[('acc', r, 'holder')] = holder
        notes[('acc', r, 'holder')] = f'{AUTHOR}：保管人原来空着（注意：往来跟进看不到是谁的钱），先填{holder}（人员表也加了），名字可以改成真名'
        log.append(f'资金账户 {acc} 保管人 → {holder}')
    inv = [s_(h.get('inv', r, 'name')) for r in h.rows('inv')]
    assert '出资方待分配' in inv, inv
    return dict(put=put, notes=notes, wl=wl_list, xm=xm_list, ry=ry, log=log)


# ===================================================================================== writing the new entry book
def comment(cell, text, author=AUTHOR):
    lines = text.count('\n') + 1 + len(text) // 28
    c = Comment(text, author)
    c.width, c.height = 260, min(400, 20 + 16 * lines)
    cell.comment = c


def apply(wb, h, P):
    put, notes = P['put'], P['notes']
    tabs = {t[0]: t for t in _tables()}
    # master lists: clear the generated presets, then hers
    for tid in LISTS:
        _tid, sheet, cm, keys, r0, r1 = tabs[tid]
        ws = wb[sheet]
        for k in keys:
            for r in range(r0, r1 + 1):
                ws[f'{cm[k]}{r}'] = None
    ws = wb[JC]
    for tid in ('acc', 'cat'):
        _tid, _sh, cm, keys, r0, r1 = tabs[tid]
        for r in range(r0, r1 + 1):
            for k in keys:
                v = put.get((tid, r, k), h.get(tid, r, k))
                if v is not None:
                    ws[f'{cm[k]}{r}'] = v
    for n, x in enumerate(P['ry']):
        for k, v in x.items():
            if v is not None:
                ws[f'{RYc[k]}{RY0 + n}'] = v
    for n, (x, why) in enumerate(P['xm']):
        for k, v in x.items():
            if v is not None:
                ws[f'{XMc[k]}{XM0 + n}'] = v
        if why:
            comment(ws[f'{XMc["name"]}{XM0 + n}'], why)
    for k, v in h.settings.items():
        ws[f'B{SET[k]}'] = v
    ws = wb[WL]
    for n, (_r, x, why) in enumerate(P['wl']):
        for k, v in x.items():
            if v is not None:
                ws[f'{WLc[k]}{R0 + n}'] = v
        if why:
            comment(ws[f'{WLc["name"]}{R0 + n}'], why)
    ws = wb[TZ]
    for r in range(INV0, INV1 + 1):
        for k in ('name', 'w', 'state', 'note'):
            v = h.get('inv', r, k)
            if v is not None:
                ws[f'{INVc[k]}{r}'] = v
    # the tables kept row for row
    for tid in ('tz', 'xs', 'jh', 'zj', 'gd', 'kc', 'qc'):
        _tid, sheet, cm, keys, r0, r1 = tabs[tid]
        ws = wb[sheet]
        for k in keys:
            for r in range(r0, r1 + 1):
                key = (tid, r, k)
                v = put[key] if key in put else h.get(tid, r, k)
                if v is not None:                 # None: the generated cell stays (empty input, or the default formula)
                    ws[f'{cm[k]}{r}'] = v
                cmt = h.comments.get(key)
                if cmt:
                    comment(ws[f'{cm[k]}{r}'], cmt[0], cmt[1] or '搬资料')
    for (tid, r, k), text in notes.items():
        cm, sheet = tabs[tid][2], tabs[tid][1]
        cell = wb[sheet][f'{cm[k]}{r}']
        comment(cell, (cell.comment.text + '\n' if cell.comment else '') + text)
    return wb


def fill_report(h):
    def f(wb):
        for sh, cells in h.report_sel.items():
            for ref, v in cells.items():
                wb[sh][ref] = v
    return f


# ===================================================================================== checks after the recalculation
def verify(src, h, P):
    """src = the recalculated merged copy (values)"""
    from openpyxl.utils import column_index_from_string as CI
    bad = []

    def chk(name, got, exp, tol=0.006):
        ok = (abs((got or 0) - exp) <= tol) if isinstance(exp, (int, float)) else got == exp
        print(('  ✓ ' if ok else '  ✗ ') + f'{name}: {got!r}（应为 {exp!r}）')
        if not ok:
            bad.append(name)

    def col(sheet, letter, r0, r1):
        ws = src[sheet]
        return [ws[f'{letter}{r}'].value for r in range(r0, r1 + 1)]

    print('== 提示（红字＝要改，注意＝看一下）')
    for name, sheet, letter, r0, r1 in [('基础资料·账户', JC, ACCc['tip'], ACC0, ACC1), ('基础资料·收支类别', JC, CATc['tip'], CAT0, CAT1),
                                        ('基础资料·人员', JC, RYc['tip'], RY0, RY1), ('基础资料·项目', JC, XMc['tip'], XM0, XM1),
                                        ('往来单位', WL, WLc['tip'], R0, WL1), ('投资登记·出资人', TZ, INVc['tip'], INV0, INV1),
                                        ('投资登记', TZ, TZc['tip'], TZ0, TZ1), ('销售登记', XS, XSc['tip'], R0, XS1),
                                        ('进货登记', JH, JHc['tip'], R0, JH1), ('资金台帐', ZJ, ZJc['tip'], R0, ZJ1),
                                        ('固定资产', GZ, GDc['tip'], R0, GZ1), ('月末库存', KC, KCc['tip'], R0, KC1),
                                        ('期初余额', QC, QCc['tip'], R0, QC1)]:
        tips = [(r0 + i, s_(v)) for i, v in enumerate(col(sheet, letter, r0, r1)) if s_(v)]
        red = [t for t in tips if not t[1].startswith('注意') and not t[1].startswith('（')]
        orange = [t for t in tips if t[1].startswith('注意')]
        print(f'   {name}: 红字 {len(red)}，注意 {len(orange)}' + (f'，例如 {red[:3]}' if red else '') + (f'，{orange[:3]}' if orange else ''))
        if red:
            bad.append(f'{name} 红字')
    ws = src[ZJ]
    pend = sum((ws[f'{ZJc["pend"]}{r}'].value or 0) for r in range(R0, ZJ1 + 1) if isinstance(ws[f'{ZJc["pend"]}{r}'].value, (int, float)))
    print('== 资金台帐')
    chk('待查合计', pend, 0)
    for r in (486, 1385, 1389):
        print(f'   第 {r} 行', [ws[f'{ZJc[k]}{r}'].value for k in ('memo', 'inc', 'cat', 'party', 'cls', 'pend', 'tip')])
    print('== 往来单位（货款余额：正＝他欠我们，负＝预收）')
    ws = src[WL]
    hbal = {s_(ws[f'{WLc["name"]}{r}'].value): ws[f'{WLc["h"]}{r}'].value for r in range(R0, WL1 + 1) if s_(ws[f'{WLc["name"]}{r}'].value)}
    for n, exp in [('彭世威', 4000), ('陈科远', 3083), ('吴学书', 7383), ('张娇', 2000), ('肖遥', 0), ('张景辉', 0), ('陈向龙', 2000),
                   ('杨守金', -6353)] + [(n, h.h_cached.get(n)) for n in ('赵鹏', '潘凤', '张总', '李发银', '刘远刚', '陈文富')]:
        chk(f'{n} 货款余额', hbal.get(n), exp)
    for n in ('黎世斌', '陈科坛', '关沛书', '潘国', '陈白龙'):
        chk(f'{n}（旧名字）货款余额', hbal.get(n), 0)
    print('== 报表')
    ws = src['利润表']
    labels = {s_(ws[f'A{r}'].value): r for r in range(1, 80)}
    rv, npf = labels['一、营业收入'], labels['五、净利润']
    chk('2026 本年营业收入（她的 1,071,601＋待查改现款销售 18,500＋两笔赊销不再是红字 18,995）', ws[f'C{rv}'].value, 1071601 + 18500 + 18995)
    chk('2026 本年净利润（她的 −355,264.87＋37,495）', ws[f'C{npf}'].value, -355264.87 + 37495)
    ws = src['资产负债表']
    rows = {s_(ws[f'A{r}'].value): r for r in range(1, 80)}
    chk('其他应付款—待查', ws[f'B{rows["待查（钱进来了，类别、单位没对上）"]}'].value, 0)
    chk('其他应收款—待查', ws[f'B{rows["待查（钱出去了，类别、单位没对上）"]}'].value, 0)
    ck = [r for t, r in rows.items() if t.startswith('核对')][0]
    for c_ in 'BCD':
        chk(f'资产负债表核对 {c_}', ws[f'{c_}{ck}'].value, 0)
    print('   应收账款', ws[f'B{rows["应收账款（客户欠的）"]}'].value, '预收账款', ws[f'B{rows["预收账款（预收订金）"]}'].value,
          '未分配利润', ws[f'B{rows["未分配利润"]}'].value)
    print('verify ok' if not bad else f'verify: {len(bad)} 项不对 {bad}')
    return not bad


def main():
    args = sys.argv[1:]
    merged = None
    if '--merged' in args:
        k = args.index('--merged')
        merged = args[k + 1]
        del args[k:k + 2]
    dry = '--plan' in args
    args = [a for a in args if a != '--plan']
    entry_path, report_path = args[:2]
    h = Her(entry_path, report_path)
    print('her book:', len(h.vals), 'values,', len(h.comments), 'comments; sheets', h.sheets, 'report picks', h.report_sel)
    P = plan(h)
    for line in P['log']:
        print('·', line)
    print('往来单位', len(P['wl']), '个，项目', len(P['xm']), '个，人员', len(P['ry']), '个')
    if dry:
        return
    outdir, recalc = args[2:4]
    import buildmc
    info = buildmc.main(outdir, recalc, fill=lambda wb: apply(wb, h, P), fill_report=fill_report(h), merged_path=merged)
    ok = verify(info['src'], h, P)
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
