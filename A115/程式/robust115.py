"""robust115.py <三本的资料夹>：让录入本、订单本能插行、删行、复制整行（只换公式的写法，算出来的数一样）
① 写死的行号（151、8001、100000+687…）换成 ROW()±k；② 资金台帐的余额不再找「上一行」，改成 期初＋到这一行为止的收支合计，
凭证号改成「这个月到这一行第几笔」；原来找上一行的三个辅助栏（T、U、AV）不用了，清空；③ 表头标题后面显示已用几行、还剩几行、有没有没公式的行；
④ 填写说明加一段「插行、删行、往下加」。"""
import html, os, re, sys, collections as Co
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xmlbook import Book, CELL, esc, colno

TOK = re.compile(r'''"(?:[^"]|"")*"|'[^']+'!|\$?[A-Z]{1,3}\$?\d+(?![\d(A-Za-z_])|(?<![A-Za-z_0-9.\u4e00-\u9fff])\d+(?:\.\d+)?(?![\d.]*[A-Za-z_\u4e00-\u9fff:!])''')
REF = re.compile(r'(\$?)([A-Z]{1,3})(\$?)(\d+)$')
EXTRA = {'资金台帐': ('AU', 'AX', 'BQ'), '售电登记': ('AC', 'AF'), '购电登记': ('BL', 'BN'), '资产登记': ('W', 'AS', 'AX', 'AY', 'BA', 'BB'),
         '贷款登记': ('N', 'O', 'Q', 'V'), '手工凭证': ('Z', 'AK', 'AL'), '往来单位': ('O',), '会计科目': ('M', 'T', 'Z', 'AB', 'AD', 'AF'), '基础资料': ('H', 'U', 'Y')}


def split(f, r):
    """(形状, [数字…], [片段…])：相对引用换成跟本行差几行，数字抽出来"""
    shape, nums, parts, p = [], [], [], 0
    for m in TOK.finditer(f):
        t = m[0]
        q = REF.match(t)
        if q:
            shape.append(f[p:m.end()] if q[3] else f'{f[p:m.start()]}{q[1]}{q[2]}[{int(q[4]) - r}]')
            p = m.end()
        elif t[0] in '"\'':
            continue
        else:
            shape.append(f[p:m.start()] + '#')
            nums.append(float(t) if '.' in t else int(t))
            parts.append((m.start(), m.end()))
            p = m.end()
    shape.append(f[p:])
    return ''.join(shape), nums, parts


def cells(d, col):
    out = {}
    for r, (_a, x) in d.items():
        for m in CELL.finditer(x):
            if m[1] == col:
                g = re.match(r'<f([^>/]*)>([^<]*)</f>', m[4] or '')
                if g and 't=' not in g[1]:
                    out[r] = html.unescape(g[2])
                elif '<f' in (m[4] or ''):
                    out[r] = None                  # 共用公式（上下完全一样的）
                break
    return out


def put_f(d, col, new):
    """new {row: 新公式 或 None（清空）}：只换 <f>，值留着"""
    for r, f in new.items():
        x = d[r][1]
        for m in CELL.finditer(x):
            if m[1] == col:
                if f is None:
                    st = re.search(r' s="(\d+)"', m[3])
                    c = f'<c r="{col}{r}"' + (f' s="{st[1]}"' if st else '') + '/>'
                else:
                    c = re.sub(r'<f[^>]*/>|<f[^>]*>[^<]*</f>', lambda _: f'<f>{esc(f)}</f>', m[0], count=1)
                d[r][1] = x[:m.start()] + c + x[m.end():]
                break
        else:
            raise KeyError((col, r))


def rowsafe(B, sheet, col):
    """写死的行号换成 ROW()±k；只有「数字－行号」每一行都一样的才换"""
    d = B.sheet(sheet)[1]
    F = cells(d, col)
    assert None not in F.values(), (sheet, col, '共用公式')
    G = Co.defaultdict(list)
    for r, f in F.items():
        G[split(f, r)[0]].append(r)
    new, left = {}, 0
    for shape, rs in G.items():
        N = [split(F[r], r)[1] for r in rs]
        if len(rs) < 2:
            left += 1
            continue
        k = {}
        for i in range(len(N[0])):
            v = [n[i] for n in N]
            if len(set(v)) == 1:
                continue
            off = {a - r for a, r in zip(v, rs)}
            if len(off) != 1:
                raise ValueError(f'{sheet}!{col} 第 {i} 个数字不是跟着行号走：{v[:4]} {F[rs[0]][:120]}')
            k[i] = off.pop()
        if not k:
            continue
        for r in rs:
            f, parts = F[r], split(F[r], r)[2]
            for i in sorted(k, reverse=True):
                a, b = parts[i]
                f = f'{f[:a]}(ROW(){k[i]:+d}){f[b:]}'.replace('(ROW()+0)', 'ROW()')
            new[r] = f
    put_f(d, col, new)
    return len(new), left, next(iter(new.values()), '')


def ledger(B):
    """资金台帐：余额 F、对方账户余额 V、凭证号 AW；T U AV 清空"""
    d = B.sheet('资金台帐')[1]
    rows = sorted(cells(d, 'F'))
    bal = lambda r, k: (f'ROUND(N(INDEX(账户期初,{k}{r}))+SUMIFS($AO$3:$AO{r},$R$3:$R{r},{k}{r})-SUMIFS($AO$3:$AO{r},$S$3:$S{r},{k}{r}),2)')
    put_f(d, 'F', {r: f'IF(R{r}=0,"",{bal(r, "R")})' for r in rows})
    put_f(d, 'V', {r: f'IF(S{r}=0,"",{bal(r, "S")})' for r in rows})
    put_f(d, 'AW', {r: f'IF(Y{r}=0,0,COUNTIF($Y$3:$Y{r},Y{r}))' for r in rows})
    for c in ('T', 'U', 'AV'):
        put_f(d, c, {r: None for r in cells(d, c)})
    return rows[0], rows[-1]


# 标题后面的提示：表 → (看有没有填的栏, 看有没有公式的栏)
TIP = {'资金台帐': ('ADE', 'W'), '往来单位': ('A', 'M'), '售电登记': ('A', 'S'), '购电登记': ('A', 'AU'), '电价表': ('A', 'W'), '资产登记': ('A', 'U'),
       '贷款登记': ('A', 'T'), '手工凭证': ('AD', 'K'), '合同台账': ('C', 'M'), '期初余额': ('A', 'G')}
HELP = ['七、插行、删行、往下加',
        '接着录：直接在最后一笔的下一行填，日期先后没关系，报表按日期算。每张表标题后面会显示已用几行、还剩几行。',
        '中间插一行：选中上面一整行 → 复制 → 在要插的位置点右键「插入复制的单元格」→ 把内容改掉，余额、编号、报表自动跟着对。只插一行空白的话，那一行没有公式、不会算，标题会变红提醒：把上面一整行复制过来再改内容。不要在第一笔的上面插行。',
        '删行：选中整行删除。【会计科目】前面的系统科目不要删。插行、删行以前先关掉报表本，做完存盘，再打开报表本更新链接。',
        '能录多少：资金台帐 6,000 行，手工凭证 2,000 行，往来单位、资产登记、合同台账各 300 行，售电登记、购电登记、期初余额各 200 行，电价表 100 行，贷款登记 50 行，报表本取数的范围也是这么多；订单本一个月一张表，一张最多 19,999 笔。快用完时标题会变橙色提醒，那时录入本和报表本要一起加行，只加一本报表会漏。']


def tips(B):
    """A1 标题改成公式：原来的标题＋已用、还剩、没有公式的行；红、橙用表里原来的提示颜色"""
    out = {}
    for s, (key, fc) in TIP.items():
        h, d, t = B.sheet(s)
        title = B.get(s, 'A1')[0]
        assert title and not B.get(s, 'A1')[1], s
        col = TIP_LAST[s] = max(r for r, (_a, x) in d.items() if any(m[1] == fc and '<f' in (m[4] or '') for m in CELL.finditer(x)))
        k, a = key[0], lambda c: f'${c}$4:${c}${col}'
        flt = '&'.join(a(c) for c in key) + '<>""'
        low = max(10, min(300, (col - 3) // 10))
        nof = f'SUMPRODUCT(({flt})*(1-ISNUMBER({a(fc)})))'
        f = (f'"{title}　已用 "&COUNTA({a(k)})&" 行，还剩 "&COUNTBLANK({a(k)})&" 行"&IF(COUNTBLANK({a(k)})<{low},"　△快用完了，看【填写说明】第七段","")'
             f'&IF({nof}>0,"　※有 "&{nof}&" 行没有公式，不会算：复制上面一整行再改内容","")')
        used = sum(1 for r in range(4, col + 1) if r in d and B.get(s, f'{k}{r}')[0] not in (None, ''))
        v = f'{title}　已用 {used} 行，还剩 {col - 3 - used} 行' + ('　△快用完了，看【填写说明】第七段' if col - 3 - used < low else '')
        x = d[1][1]
        m = next(m for m in CELL.finditer(x) if m[1] == 'A')
        st = re.search(r' s="(\d+)"', m[3])
        d[1][1] = x[:m.start()] + f'<c r="A1" s="{st[1]}" t="str"><f>{esc(f)}</f><v>{esc(v)}</v></c>' + x[m.end():]
        i = t.index('<conditionalFormatting')
        q = '&quot;'
        cf = ''.join(f'<cfRule type="expression" dxfId="{n}" priority="{90 + n}"><formula>ISNUMBER(FIND({q}{c}{q},$A$1))</formula></cfRule>' for n, c in ((0, '※'), (1, '△')))
        B.rows[s][2] = t[:i] + f'<conditionalFormatting sqref="A1">{cf}</conditionalFormatting>' + t[i:]
        out[s] = v[-30:]
    return out


TIP_LAST = {}


def helptext(B):
    """填写说明最后加一段（照第六段的格式）"""
    h, d, t = B.sheet('填写说明')
    st = lambda c: [re.search(r' s="(\d+)"', m[3])[1] for q in sorted(d) for m in CELL.finditer(d[q][1]) if m[1] == c and m[4] and q > 3][-1]
    sa, sb = st('A'), st('B')
    r = max(d) + 2
    for i, x in enumerate(HELP):
        n = -(-sum(2 if ord(c) > 255 else 1 for c in x) // 116)
        if i == 0:
            d[r] = [' ht="15" spans="1:2"', f'<c r="A{r}" s="{sa}" {B.textbody(x)}</c>']
        else:
            d[r] = [f' ht="{max(1, n) * 15 + 7}" customHeight="1" spans="2:2"', f'<c r="B{r}" s="{sb}" {B.textbody(x)}</c>']
        r += 1
    B.rows['填写说明'][0] = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:B{r - 1}"/>', h)
    return r - 1


def main(folder):
    p = os.path.join(folder, 'A115-2_录入本.xlsx')
    B = Book(p)
    for s, cols in EXTRA.items():
        for c in cols:
            n, left, ex = rowsafe(B, s, c)
            print(f'{s}!{c} 换了 {n} 行', f'（{left} 个单独的不动）' if left else '', ex[:130])
    print('资金台帐 余额、凭证号', ledger(B))
    print(tips(B))
    a2, old = B.get('资金台帐', 'A2')[0], '可以在下面接着记，不要在中间插行。'
    assert a2.endswith(old)
    B.put('资金台帐', 'A2', a2[:-len(old)] + '接着往下记就行；中间要插行、删行，照【填写说明】第七段做。', over=True)
    print('填写说明到第', helptext(B), '行')
    B.save(p)
    p = os.path.join(folder, 'A115-1_平台充电订单.xlsx')
    B = Book(p)
    for c in ('G', 'H', 'S'):
        print('平台基础资料!' + c, rowsafe(B, '平台基础资料', c))
    B.save(p)


if __name__ == '__main__':
    main(sys.argv[1])
