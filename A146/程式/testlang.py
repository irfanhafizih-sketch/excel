"""testlang.py <放两本的资料夹> [语言…]：电脑是别的语言、区域（预设 ru-RU，小数点是逗号、千分位是空格）时，打开、更新链接、整本重算，跟中文系统的结果比。
数字要完全一样，文字只准小数点、千分位的写法不同。写进文字的数字、日期用 FIXED、YEAR／MONTH／DAY，不要用 TEXT(…,"#,##0.00")、TEXT(…,"yyyy年m月d日")。"""
import os, re, subprocess, sys, tempfile, shutil, time
from lay import ENTRY_FILE, REPORT_FILE
from ekit import settle
from linktest import Office

_P = subprocess.Popen


def lang(tag):
    def P(cmd, **k):
        if cmd[0] == 'soffice':
            f = cmd[1].split('file://')[1] + '/user/registrymodifications.xcu'; s = open(f, encoding='utf-8').read()
            open(f, 'w', encoding='utf-8').write(s.replace('</oor:items>', f'<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>{tag}</value></prop></item>\n</oor:items>'))
        return _P(cmd, **k)
    subprocess.Popen = P


def read(src, tag):
    t = time.time(); d = tempfile.mkdtemp(prefix='lang_'); [shutil.copy(os.path.join(src, f), d) for f in (ENTRY_FILE, REPORT_FILE)]
    lang(tag); o = Office(trusted=(d,)); R = {}; bad = 0
    try:
        for f in (ENTRY_FILE, REPORT_FILE):
            doc = o.open(os.path.join(d, f), update=f == REPORT_FILE); settle(o, doc, ('首页', '利润表', '资产负债表')) if f == REPORT_FILE else doc.calculateAll()
            for n in doc.Sheets.ElementNames:
                s = doc.Sheets.getByName(n); bad += sum((a.EndColumn - a.StartColumn + 1) * (a.EndRow - a.StartRow + 1) for a in s.queryFormulaCells(4).RangeAddresses)
                c = s.createCursor(); c.gotoEndOfUsedArea(False); a = c.RangeAddress
                R[f, n] = s.getCellRangeByPosition(0, 0, a.EndColumn, a.EndRow).getDataArray()
            doc.close(True)
    finally:
        o.close(); shutil.rmtree(d, ignore_errors=True); subprocess.Popen = _P
    print(tag, '公式错误', bad, '｜', round(time.time() - t), '秒', flush=True)
    return R, bad


def main(src, *tags):
    A, b0 = read(src, 'zh-CN'); fail = b0
    for tag in tags or ('ru-RU',):
        B, b = read(src, tag); fail += b; n = num = txt = 0; ex = []
        norm = lambda s: re.sub(r'(?<=\d)[\s\u00a0\u202f,.](?=\d)', '', s)
        for k in A:
            for i, (x, y) in enumerate(zip(A[k], B[k])):
                for j, (u, v) in enumerate(zip(x, y)):
                    if u == '' and v == '':
                        continue
                    n += 1
                    if type(u) is not type(v) or (isinstance(u, float) and abs(u - v) > 1e-9 * max(1, abs(u))):
                        num += 1; ex.append((k[1], i + 1, j + 1, u, v))
                    elif isinstance(u, str) and norm(u) != norm(v):
                        txt += 1; ex.append((k[1], i + 1, j + 1, u[:80], v[:80]))
        fail += num + txt; print('✗' if num + txt else '✓', tag, '比了', n, '格，数字不同', num, '文字不同', txt, *[f'\n   {e}' for e in ex[:12]], flush=True)
    sys.exit(1 if fail else 0)


if __name__ == '__main__':
    main(*sys.argv[1:])
