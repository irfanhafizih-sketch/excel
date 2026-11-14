"""buildzj.py <她传的檔> <输出.xlsx> <xlsx skill 的 recalc.py> [--no-extra] [--keep]

把她的资金日报表改成集团多公司版：
  1. 套用 revzj.apply（openpyxl + xlmod），存一份 _build1.xlsx。
  2. 复制一份、所有欄取消隐藏（unhide.py），用 LibreOffice 验算（_build1_rc.xlsx）。
  3. 检查：0 个公式错误（账户子表下面那块 FILTER 除外：这里的 LibreOffice 24.2 没有 FILTER 函数）。
  4. 账户子表的 FILTER 结果用 Python 照 FILTER 的规则算（从验算好的【数据录入】取），写进子表当缓存值；
     子表 O3 的「核对」也用 Python 算（LibreOffice 算的是「明细没算出来」）。
  5. 存檔、补回 FILTER 的动态数组标记（cm="1" + xl/metadata.xml，openpyxl 会弄丢），
     把 LibreOffice 算好的值写回（inject.py），整欄往下填的公式改成共用公式（shared.py）。
  6. 输出檔再验算一次：值跟第 2 步一样、0 个公式错误。
--no-extra：示范资料不加两行跨公司划转（拿来跟原檔的数比）。--keep：留下中间檔。"""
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
import revzj  # noqa: E402
from inject import inject  # noqa: E402
from shared import share  # noqa: E402
from unhide import unhide  # noqa: E402

ERRORS = ('#N/A', '#VALUE!', '#REF!', '#DIV/0!', '#NAME?', '#NUM!', '#NULL!', 'Err:')
NOT_FOUND = '这个账户还没有流水'
META_REL = ('<Relationship Id="rIdMeta1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'sheetMetadata" Target="metadata.xml"/>')
META_CT = ('<Override PartName="/xl/metadata.xml" '
           'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>')


def recalc(src, dst, recalc_py):
    unhide(src, dst)
    r = subprocess.run([sys.executable, recalc_py, os.path.abspath(dst), '300'], cwd=os.path.dirname(recalc_py),
                       capture_output=True, text=True, timeout=900)
    if r.returncode != 0 and 'total_formulas' not in r.stdout:
        raise SystemExit(f'recalc failed: {r.stdout[-2000:]} {r.stderr[-2000:]}')
    return load_workbook(dst, data_only=True)


def is_err(v):
    return isinstance(v, str) and v.startswith(ERRORS)


def scan_errors(R):
    """公式错误：账户子表第 5 行以下（FILTER 的结果，LibreOffice 24.2 算不了）不算。"""
    bad = []
    for ws in R.worksheets:
        sub = ws.title in revzj.SUBS
        for row in ws.iter_rows():
            for c in row:
                if sub and c.row >= 5:
                    continue
                if is_err(c.value):
                    bad.append(f'{ws.title}!{c.coordinate}={c.value}')
    return bad


def filter_rows(R, account):
    """照 FILTER(IF(数据录入!A5:Q5004="","",…),数据录入!D5:D5004=账户,"这个账户还没有流水") 算出来的每一行。"""
    ws = R['数据录入']
    out = []
    for r in range(revzj.R1, revzj.R2 + 1):
        if ws.cell(r, 4).value == account and account not in (None, ''):
            row = []
            for c in range(1, 18):
                v = ws.cell(r, c).value
                row.append('' if v is None else v)
            out.append(row)
    return out


def sub_check(R, name, rows):
    """账户子表 O3「核对」（Python 照公式算，因为明细是 FILTER 的结果）。"""
    ws = R[name]
    acc, co = ws['B2'].value, ws['D2'].value
    if acc in (None, ''):
        return ''
    if co in (None, ''):
        return '※这个账户在【基础资料】没选所属公司'
    d = R['数据录入']
    n = sum(1 for r in range(revzj.R1, revzj.R2 + 1)
            if d.cell(r, 4).value == acc and (d.cell(r, 3).value or '') != co)
    if n:
        return f'※有 {n} 笔流水的「公司」跟所属公司不一样'
    num = lambda v: v if isinstance(v, (int, float)) else 0
    s_in = round(sum(num(x[6]) for x in rows), 2)
    s_out = round(sum(num(x[7]) for x in rows), 2)
    if round(s_in - num(ws['E3'].value) - num(ws['I3'].value), 2) != 0 or \
            round(s_out - num(ws['G3'].value) - num(ws['K3'].value), 2) != 0:
        return '※下面明细的合计跟上面汇总对不上（明细里打了字？）'
    return '✓ 公司一致，明细合计＝汇总'


def put_spill(wb, R):
    """把 FILTER 的结果写进各账户子表（缓存值），返回 {子表: (ref, 第一个值)}。"""
    out = {}
    for name in revzj.SUBS:
        ws, rs = wb[name], R[name]
        af = ws['A5'].value
        assert isinstance(af, ArrayFormula)
        acc = rs['B2'].value
        rows = filter_rows(R, acc)
        vals = rows if rows else [[NOT_FOUND]]
        old_last = int(re.match(r'A5:[A-Z]+(\d+)', af.ref).group(1))
        last = 4 + len(vals)
        for r in range(5, max(old_last, last) + 1):
            for c in range(1, 18):
                if (r, c) != (5, 1) and ws.cell(r, c).value is not None:
                    ws.cell(r, c).value = None
        ncol = 17 if rows else 1
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                if (i, j) != (0, 0):
                    ws.cell(5 + i, 1 + j).value = v
        af.ref = f'A5:{"Q" if rows else "A"}{last}'
        out[name] = (af.ref, vals[0][0], rows)
    return out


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


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    src, out, recalc_py = args
    extra = '--no-extra' not in sys.argv
    keep = '--keep' in sys.argv
    out = os.path.abspath(out)
    work = os.path.splitext(out)[0]
    with zipfile.ZipFile(src) as z:
        meta = z.read('xl/metadata.xml')
    wb = load_workbook(src, rich_text=True)
    revzj.apply(wb, sample=True, extra=extra)
    b1 = work + '_build1.xlsx'
    wb.save(b1)
    R = recalc(b1, work + '_build1_rc.xlsx', recalc_py)
    bad = scan_errors(R)
    print(f'验算：{len(bad)} 个公式错误', bad[:20])
    spills = put_spill(wb, R)
    for name, (ref, first, rows) in spills.items():
        R[name]['O3'].value = sub_check(R, name, rows)
        print(f'  {name}: FILTER {ref}，{len(rows)} 笔；核对 {R[name]["O3"].value}')
    wb.save(out)
    patch_dynamic(out, spills, meta)
    stats = inject(out, R, [ws.title for ws in R.worksheets])
    share(out)
    print('写回的值：', {k: v for k, v in stats.items() if v[0]})
    R2 = recalc(out, work + '_final_rc.xlsx', recalc_py)
    bad2 = scan_errors(R2)
    diff = []
    for ws in R.worksheets:
        w2 = R2[ws.title]
        sub = ws.title in revzj.SUBS
        for row in ws.iter_rows():
            for c in row:
                if sub and (c.row >= 5 or c.coordinate == 'O3'):
                    continue
                v2 = w2[c.coordinate].value
                if c.value != v2 and not (isinstance(c.value, float) and isinstance(v2, float) and abs(c.value - v2) < 1e-9):
                    diff.append(f'{ws.title}!{c.coordinate}: {c.value!r} / {v2!r}')
    print(f'输出檔再验算：{len(bad2)} 个公式错误，跟第一次不一样的 {len(diff)} 格', bad2[:10], diff[:10])
    hd = R['核对表']
    print('核对表：', hd['D33'].value, hd['F33'].value)
    for r in range(5, 32):
        print(f'  {hd[f"A{r}"].value:>2} {hd[f"B{r}"].value} {hd[f"C{r}"].value} | {hd[f"D{r}"].value} | {hd[f"E{r}"].value}')
    if not keep:
        for f in (b1, work + '_build1_rc.xlsx'):
            os.remove(f)
    print('输出：', out, os.path.getsize(out))


if __name__ == '__main__':
    main()
