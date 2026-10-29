"""Compare the new report book (merged copy, recalculated) with the numbers her 2026-10-28 file shows (cached values):
same rows and columns except the 押金 column (项目一览表), 费用一级/四级 (成本费用归集) and the 未填部门 row (部门费用).
Cells that were errors in her file (#REF!: the deleted 索赔扣款明细) are listed apart."""
import sys
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def _same(a, b):
    if a in (None, '') and b in (None, ''):
        return True
    na, nb = _num(a), _num(b)
    if na is not None or nb is not None:
        return abs((na or 0.0) - (nb or 0.0)) < 0.006
    if hasattr(a, 'date') and hasattr(b, 'date'):
        return a.date() == b.date()
    return str(a).strip() == str(b).strip()


def _cols(a, b):
    return [CL(i) for i in range(CI(a), CI(b) + 1)]


# sheet -> list of (her rows, her columns, row offset (new-old), column map old->new or None)
PLAN = {
    '经营报表': [(range(5, 78), _cols('D', 'T'), 0, None), (range(5, 12), ['Z'], 0, None)],
    '利润表': [(range(5, 74), ['E', 'F', 'G', 'I'], 0, None)],
    '本月账号汇总': [(range(4, 87), _cols('C', 'P'), 0, None)],
    '本年现金流量表': [(range(5, 34), _cols('B', 'O'), 0, None)],
    '项目一览表': [(range(2, 17), _cols('A', 'O') + _cols('Q', 'AB'), 0,
                {**{c: c for c in _cols('A', 'O')}, **{c: CL(CI(c) - 1) for c in _cols('Q', 'AB')}})],
    '应收账款': [(range(2, 17), _cols('A', 'R'), 0, None)],
    '应付账款': [(range(2, 21), _cols('A', 'L') + _cols('N', 'P'), 0, None)],
    '挂靠项目': [(range(2, 17), _cols('A', 'AA'), 0, None)],
    '项目成本': [(range(11, 19), ['E', 'G', 'J', 'K'], 0, None), (range(21, 36), _cols('C', 'W'), 0, None)],
    '项目税负': [(range(2, 17), _cols('A', 'Y'), 0, None)],
    '部门费用': [(range(6, 19), _cols('A', 'I'), 0, None), (range(19, 20), _cols('B', 'H'), 1, None),
             (range(23, 37), _cols('A', 'F'), 1, None), (range(40, 70), _cols('A', 'E'), 1, None)],
    '收入确认': [(range(3, 21), _cols('A', 'N'), 1, None)],
    '成本费用归集': [(range(1003, 1146), ['B', 'C', 'D', 'F', 'G', 'I', 'J', 'M', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W'], 1,
                 {'B': 'B', 'C': 'C', 'D': 'D', 'F': 'E', 'G': 'F', 'I': 'G', 'J': 'H', 'M': 'K', 'O': 'M', 'P': 'N', 'Q': 'O',
                  'R': 'P', 'S': 'Q', 'T': 'R', 'U': 'S', 'V': 'T', 'W': 'U'})],
}
# known, explained differences (sheet, new cell) -> reason
KNOWN = {('利润表', 'E74'): '净利率改成净利润÷项目收入（原表误用财务费用）',
         ('项目一览表', 'P3'): '拿掉押金，后面的栏号跟着改', ('项目一览表', 'Q3'): '同上', ('项目一览表', 'R3'): '同上',
         ('项目一览表', 'S3'): '同上', ('部门费用', 'B41'): '费用二级改叫报表明细（原费用二级）',
         ('部门费用', 'D45'): '2023 年两笔快递费（234＋42）原来二级记在办公费，现在费用三级「快递费」归到快递费那一行',
         ('部门费用', 'D47'): '同上（快递费 33＋276）',
         ('成本费用归集', 'E1023'): '运费原来二级记在材料费，现在报表明细＝运费（没有报表行用到）',
         ('成本费用归集', 'E1054'): '快递费原来二级记在办公费', ('成本费用归集', 'E1056'): '同上'}
KNOWN.update({('收入确认', f'K{r}'): '履约进度现在默认＝累计确认产值÷结算价（原来空着）' for r in range(4, 22)})
KNOWN.update({('项目一览表', f'W{r}'): '验收时间空着的，原表显示成 1899-12-30（0），现在空着' for r in range(4, 304)})


def compare(new_wb, upload, show=25):
    old = load_workbook(upload, data_only=True)
    total = bad = refs = 0
    lines = []
    for sheet, parts in PLAN.items():
        so, sn = old[sheet], new_wb[sheet]
        n_bad = n_ref = n = 0
        for rows, cols, roff, cmap in parts:
            for r in rows:
                for c in cols:
                    nc = (cmap or {}).get(c, c)
                    a = so[f'{c}{r}'].value
                    b = sn[f'{nc}{r + roff}'].value
                    if isinstance(a, str) and a.startswith('#'):
                        n_ref += 1
                        continue
                    if isinstance(a, str) and a.startswith('='):
                        continue
                    n += 1
                    if not _same(a, b):
                        key = (sheet, f'{nc}{r + roff}')
                        if key in KNOWN:
                            lines.append(f'  [已知] {sheet} {nc}{r + roff}: 原 {a!r} → 新 {b!r}（{KNOWN[key]}）')
                            continue
                        n_bad += 1
                        if n_bad <= show:
                            lines.append(f'  {sheet} 原{c}{r}→新{nc}{r + roff}: 原 {a!r} 新 {b!r}')
        total += n
        bad += n_bad
        refs += n_ref
        print(f'{sheet}: 比了 {n} 格，不一样 {n_bad}，原表错误值（不比） {n_ref}')
    print('\n'.join(lines))
    print(f'合计：比了 {total} 格，不一样 {bad}，原表是错误值的 {refs} 格')
    return bad


if __name__ == '__main__':
    compare(load_workbook(sys.argv[1], data_only=True), sys.argv[2])
