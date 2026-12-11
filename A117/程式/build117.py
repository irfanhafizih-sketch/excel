"""build117.py：在她传的「资金台帐报表」上做 A117 投资公司资金台帐（一本 Excel）。

  python3 -B build117.py <输出.xlsx> <xlsx skill 的 recalc.py> [--data 最新版|空白] [--keep]
  （--data 最新版：搬她 2026-12-11 传的资料（migrate117）；空白：只有预填的；示范用 test117.py --pair）

步骤：
  1. 读她的檔（原版/2026-12-11/资金台帐报表.xlsx），改原来的表（base117），加新表（biz117、day117、wl117、rpt117），
     重写使用说明（guide117），写资料和各表的选择（fill），存一份。
  2. 复制一份、所有栏取消隐藏，LibreOffice 验算；查公式错误（【账户明细】第 5 行以下是 FILTER 的结果，这里的 LibreOffice 24.2
     没有 FILTER，不算）。
  3. 【账户明细】FILTER 的结果用 Python 照公式算，写进去当缓存；存檔、补回动态数组标记（cm="1"＋metadata.xml）、
     写回算好的值（inject）、整栏公式改共用公式（shared）。
  4. 输出檔再验算一次：值跟第 2 步一样、0 个公式错误。
"""
import datetime
import os
import re
import shutil
import subprocess
import sys
import zipfile

from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import base117
import biz117
import day117
import f117
import guide117
import rpt117
import wl117
from layout117 import (ORDER, JC, LR, WD, YW, ZM, SY, RZ, LS, WL, MX, LB, LR1, LR2, ACC1, CAT1, CUS1, PRJ1, PI1, WD1,
                       YW1, PARAM_ROWS as P)
from inject import inject
from shared import share
from unhide import unhide

BASE = os.path.join(HERE, '..', '原版', '2026-12-11', '资金台帐报表.xlsx')
ERRORS = ('#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!', 'Err:')
NOT_FOUND = '这个账户还没有流水'
META_REL = ('<Relationship Id="rIdMeta1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'sheetMetadata" Target="metadata.xml"/>')
META_CT = ('<Override PartName="/xl/metadata.xml" '
           'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>')

GENERIC_CONFIRM = [
    '公司名称、账簿启用日期（第一笔业务那天）。',
    '各账户开账那天的余额（【基础资料】账户档案的期初余额），开账以前就借出、借入还没清的（【往来单位】的期初应收、期初应付）。',
    '被投资方分给我们的利润比例（默认 80%），垫款、每月发的工资是不是都记借出、对方有利润时怎么扣。',
    '利息怎么算（不固定的话，每次收、付时手填在【业务明细】的「利息」栏）。',
]


# ---------------------------------------------------------------- 资料写进去
def fill(wb, data):
    jc = wb[JC]
    jc[f'R{P["company"]}'] = data.get('company') or None
    jc[f'R{P["start"]}'] = data['start']
    jc[f'R{P["share"]}'] = data.get('share', 0.8)
    for i, a in enumerate(data.get('accounts', [])):
        r = ACC1 + i
        name, typ, opening, enable = a
        jc[f'B{r}'], jc[f'C{r}'], jc[f'D{r}'], jc[f'E{r}'] = name, typ, opening, enable
    for i, (name, attr) in enumerate(data.get('flow_cats', [])):
        jc[f'H{CAT1 + i}'], jc[f'I{CAT1 + i}'] = name, attr
    for i, v in enumerate(data.get('customers', [])):
        jc[f'K{CUS1 + i}'] = v
    for i, v in enumerate(data.get('suppliers', [])):
        jc[f'M{CUS1 + i}'] = v
    for i, v in enumerate(data.get('projects', [])):
        jc[f'O{PRJ1 + i}'] = v
    for i, (name, d) in enumerate(data.get('profit_items', [])):
        jc[f'U{PI1 + i}'], jc[f'V{PI1 + i}'] = name, d
    wd = wb[WD]
    for i, p in enumerate(data.get('parties', [])):
        r = WD1 + i
        for c, k in zip('BCDEFGH', ('name', 'type', 'ar0', 'ap0', 'agreed', 'share', 'note')):
            if p.get(k) not in (None, ''):
                wd[f'{c}{r}'] = p[k]
    lr = wb[LR]
    for i, f in enumerate(data.get('flows', [])):
        r = LR1 + i
        for c, k in zip('BCDEFGIJMNO', ('date', 'account', 'cat', 'memo', 'inc', 'exp', 'customer', 'supplier',
                                         'other', 'project', 'note')):
            if f.get(k) not in (None, ''):
                lr[f'{c}{r}'] = f[k]
    yw = wb[YW]
    for i, b in enumerate(data.get('biz', [])):
        r = YW1 + i
        for c, k in zip('BCDEFGHIJ', ('date', 'type', 'party', 'item', 'amount', 'interest', 'their', 'memo', 'note')):
            v = b.get(k)
            if v not in (None, ''):
                yw[f'{c}{r}'] = v
    v = data.get('views', {})
    for sheet, cell, key in ((SY, 'B3', 'home_day'), (RZ, 'B3', 'rz_month'), (LS, 'B3', 'ls_month'),
                             (WL, 'B3', 'wl_day'), (MX, 'B3', 'mx_party'), (MX, 'D3', 'mx_from'), (MX, 'F3', 'mx_to'),
                             (LB, 'B3', 'lb_year')):
        wb[sheet][cell] = v.get(key)
    ms, me, last, year = data['report_dates']
    base117.dates(wb, ms, me, last, year)
    wb[ZM]['B2'] = v.get('zm_account') or (data['accounts'][0][0] if data.get('accounts') else None)


def make(data, confirm=None):
    wb = load_workbook(BASE, rich_text=True)
    base117.apply(wb)
    f117.add_names(wb)
    biz117.wanglai(wb)
    biz117.yewu(wb)
    day117.meiri(wb)
    day117.liushui(wb)
    wl117.taizhang(wb)
    wl117.mingxi(wb)
    rpt117.lirun(wb)
    rpt117.home(wb)
    base117.zhanghu(wb, None)
    guide117.write(wb, confirm or GENERIC_CONFIRM)
    wb._sheets = [wb[n] for n in ORDER]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == ORDER[0]
    fill(wb, data)
    return wb


# ---------------------------------------------------------------- 验算
def recalc(src, dst, recalc_py, timeout=900):
    unhide(src, dst)
    r = subprocess.run([sys.executable, recalc_py, os.path.abspath(dst), str(timeout)], cwd=os.path.dirname(recalc_py),
                       capture_output=True, text=True, timeout=timeout + 300)
    if r.returncode != 0 and 'total_formulas' not in r.stdout:
        raise SystemExit(f'recalc failed: {r.stdout[-2000:]} {r.stderr[-2000:]}')
    return load_workbook(dst, data_only=True)


def is_err(v):
    return isinstance(v, str) and v.startswith(ERRORS)


def scan_errors(R):
    bad = []
    for ws in R.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if ws.title == ZM and c.row >= 5:
                    continue
                if is_err(c.value):
                    bad.append(f'{ws.title}!{c.coordinate}={c.value}')
    return bad


def filter_rows(R, account):
    """照 FILTER(IF(数据录入!A5:P5004="","",…),数据录入!C5:C5004=账户,"这个账户还没有流水") 算出来的每一行。"""
    ws = R[LR]
    out = []
    if account in (None, ''):
        return out
    for r in range(LR1, LR2 + 1):
        if ws.cell(r, 3).value == account:
            out.append(['' if ws.cell(r, c).value is None else ws.cell(r, c).value for c in range(1, 17)])
    return out


def put_spill(wb, R):
    ws, rs = wb[ZM], R[ZM]
    af = ws['A5'].value
    assert isinstance(af, ArrayFormula), af
    rows = filter_rows(R, rs['B2'].value)
    vals = rows if rows else [[NOT_FOUND]]
    old_last = int(re.match(r'A5:[A-Z]+(\d+)', af.ref).group(1))
    last = 4 + len(vals)
    for r in range(5, max(old_last, last) + 1):
        for c in range(1, 17):
            if (r, c) != (5, 1) and ws.cell(r, c).value is not None:
                ws.cell(r, c).value = None
    for i, row in enumerate(vals):
        for j, v in enumerate(row):
            if (i, j) != (0, 0):
                ws.cell(5 + i, 1 + j).value = v
    af.ref = f'A5:{"P" if rows else "A"}{last}'
    return {ZM: (af.ref, vals[0][0], rows)}


def xml_value(v):
    if isinstance(v, bool):
        return ' t="b"', '1' if v else '0'
    if isinstance(v, (int, float)):
        return '', repr(v) if isinstance(v, float) else str(v)
    if isinstance(v, datetime.datetime):
        from openpyxl.utils.datetime import to_excel
        return '', repr(float(to_excel(v)))
    from xml.sax.saxutils import escape
    return ' t="str"', escape(str(v))


def patch_dynamic(path, spills, meta_bytes):
    """openpyxl 存的檔：FILTER 那格加 cm="1"、补 metadata.xml（Excel / WPS 才认得是动态数组），第一格的缓存值。"""
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as zin:
        wbx = zin.read('xl/workbook.xml').decode('utf-8')
        rels = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid_t = {rid: t for t, rid in re.findall(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)}
        rid_t.update({rid: t for rid, t in re.findall(r'<Relationship[^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels)})
        files = {}
        for nm, rid in re.findall(r'<sheet[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx):
            t = rid_t[rid].lstrip('/')
            files['xl/' + t if not t.startswith('xl/') else t] = nm
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            names = set()
            for it in zin.infolist():
                data = zin.read(it.filename)
                names.add(it.filename)
                if it.filename in files and files[it.filename] in spills:
                    ref, first, _ = spills[files[it.filename]]
                    text = data.decode('utf-8')
                    pat = re.compile(r'<c r="A5"([^>]*)><f t="array" ref="[^"]*">(.*?)</f><v\s*/?>(?:</v>)?</c>', re.S)
                    m = pat.search(text)
                    assert m, files[it.filename]
                    attrs = re.sub(r' t="[^"]*"', '', m.group(1))
                    t, v = xml_value(first)
                    new = f'<c r="A5"{attrs}{t} cm="1"><f t="array" ref="{ref}">{m.group(2)}</f><v>{v}</v></c>'
                    text = text[:m.start()] + new + text[m.end():]
                    data = text.encode('utf-8')
                elif it.filename == 'xl/_rels/workbook.xml.rels':
                    t = data.decode('utf-8')
                    if 'sheetMetadata' not in t:
                        t = t.replace('</Relationships>', META_REL + '</Relationships>')
                    data = t.encode('utf-8')
                elif it.filename == '[Content_Types].xml':
                    t = data.decode('utf-8')
                    if '/xl/metadata.xml' not in t:
                        t = t.replace('</Types>', META_CT + '</Types>')
                    data = t.encode('utf-8')
                zout.writestr(it, data)
            if 'xl/metadata.xml' not in names:
                zout.writestr('xl/metadata.xml', meta_bytes)
    shutil.move(tmp, path)


def build(data, out, recalc_py, confirm=None, keep=False, final_check=True, work=None):
    """返回第一次验算的 data_only 工作簿（测试拿来比）。"""
    out = os.path.abspath(out)
    work = work or os.path.splitext(out)[0]
    with zipfile.ZipFile(BASE) as z:
        meta = z.read('xl/metadata.xml')
    wb = make(data, confirm)
    b1 = work + '_build1.xlsx'
    wb.save(b1)
    rc1 = work + '_build1_rc.xlsx'
    R = recalc(b1, rc1, recalc_py)
    bad = scan_errors(R)
    print(f'验算：{len(bad)} 个公式错误', bad[:20], flush=True)
    spills = put_spill(wb, R)
    wb.save(out)
    patch_dynamic(out, spills, meta)
    inject(out, R, [ws.title for ws in R.worksheets])
    share(out)
    if final_check:
        R2 = recalc(out, work + '_final_rc.xlsx', recalc_py)
        bad2 = scan_errors(R2)
        diff = []
        for ws in R.worksheets:
            w2 = R2[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if ws.title == ZM and c.row >= 5:
                        continue
                    v2 = w2[c.coordinate].value
                    if c.value != v2 and not (isinstance(c.value, float) and isinstance(v2, (int, float))
                                              and abs(c.value - v2) < 1e-9):
                        diff.append(f'{ws.title}!{c.coordinate}: {c.value!r} / {v2!r}')
        print(f'输出檔再验算：{len(bad2)} 个公式错误，跟第一次不一样的 {len(diff)} 格', bad2[:10], diff[:10], flush=True)
        if not keep:
            os.remove(work + '_final_rc.xlsx')
    if not keep:
        for f in (b1, rc1):
            os.remove(f)
    print('输出：', out, os.path.getsize(out), flush=True)
    return R, bad


def blank_data():
    import presets117
    return presets117.blank()


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    out, recalc_py = args[:2]
    kind = '空白'
    if '--data' in sys.argv:
        kind = sys.argv[sys.argv.index('--data') + 1]
    if kind == '最新版':
        import migrate117
        data, confirm = migrate117.load(os.path.join(HERE, '..', '原版', '2026-12-11'))
    else:
        data, confirm = blank_data(), None
    R, bad = build(data, out, recalc_py, confirm=confirm, keep='--keep' in sys.argv)
    if kind == '最新版':
        import migrate117
        migrate117.verify(R)


if __name__ == '__main__':
    main()
