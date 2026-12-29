"""Merge row DEL into row KEEP on '1. KH_TH' (sheet3), delete DEL, shift rows up, re-add an empty row at 205.
usage: python -I merge_row.py <unzipped_dir> KEEP DEL
"""
import re, sys, os, html
X = sys.argv[1]; KEEP = int(sys.argv[2]); DEL = int(sys.argv[3]); LAST = 205
sys.argv = [sys.argv[0], X]
def rd(p): return open(os.path.join(X, p), encoding='utf8').read()
def wr(p, s): open(os.path.join(X, p), 'w', encoding='utf8').write(s)

def c2n(c):
    n = 0
    for ch in c: n = n*26 + ord(ch)-64
    return n
def n2c(n):
    s = ''
    while n: n, r = divmod(n-1, 26); s = chr(65+r)+s
    return s
REF = re.compile(r"(?<![A-Za-z0-9_.$'])(?:(?P<sh>'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?"
                 r"(?P<c1>\$?)(?P<col1>[A-Z]{1,3})(?P<r1>\$?)(?P<row1>\d+)"
                 r"(?::(?P<c2>\$?)(?P<col2>[A-Z]{1,3})(?P<r2>\$?)(?P<row2>\d+))?(?![A-Za-z0-9_(])")
def map_refs(f, fn):
    out = []; parts = re.split(r'("(?:[^"]|"")*")', f)
    for i, p in enumerate(parts):
        if i % 2: out.append(p); continue
        def rep(m):
            sh = m.group('sh'); shn = sh.strip("'") if sh else None
            c, r = fn(shn, m.group('c1'), m.group('col1'), m.group('r1'), int(m.group('row1')), 1)
            s = (sh+'!' if sh else '') + m.group('c1')+c+m.group('r1')+str(r)
            if m.group('col2'):
                c, r = fn(shn, m.group('c2'), m.group('col2'), m.group('r2'), int(m.group('row2')), 2)
                s += ':'+m.group('c2')+c+m.group('r2')+str(r)
            return s
        out.append(REF.sub(rep, p))
    return ''.join(out)
def shift(f, dc, dr):
    return map_refs(f, lambda sh, ca, col, ra, row, part: ((col if ca else n2c(c2n(col)+dc)), (row if ra else row+dr)))

s = rd('xl/worksheets/sheet3.xml')
ROWRE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
rows = [(int(m.group(1)), m.group(2), m.group(3) or '', m.group(0)) for m in ROWRE.finditer(s)]
# expand shared formulas
masters = {}
for r, a, inner, _ in rows:
    for cm in CELL.finditer(inner):
        fm = re.search(r'<f([^>]*?)>(.*?)</f>', cm.group(4) or '', re.S)
        if fm and 't="shared"' in fm.group(1):
            masters[re.search(r'si="(\d+)"', fm.group(1)).group(1)] = (c2n(cm.group(1)), r, html.unescape(fm.group(2)))
def rowfn(oldrow):
    def fn(sh, ca, col, ra, row, part):
        if sh not in (None, '1. KH_TH'): return col, row
        if part == 2 and row == LAST and oldrow != LAST: return col, row
        if DEL < row <= LAST: return col, row-1
        return col, row
    return fn
def fix_cell(cm, oldrow, newrow, remap=True):
    col, attrs, inner = cm.group(1), cm.group(3), cm.group(4) or ''
    f = None
    fm = re.search(r'<f([^>]*?)(?:/>|>(.*?)</f>)', inner, re.S)
    if fm:
        fa = fm.group(1)
        if 't="shared"' in fa:
            si = re.search(r'si="(\d+)"', fa).group(1); mc, mr, mf = masters[si]
            f = shift(mf, c2n(col)-mc, oldrow-mr)
        else:
            f = html.unescape(fm.group(2) or '')
        if remap: f = map_refs(f, rowfn(oldrow))
        ca = ' ca="1"' if 'ca="1"' in fa else ''
        inner = inner[:fm.start()] + f'<f{ca}>' + html.escape(f, quote=False) + '</f>' + inner[fm.end():]
        inner = re.sub(r'<v>.*?</v>|<v/>', '', inner)
    return f'<c r="{col}{newrow}"{attrs}>{inner}</c>' if inner else f'<c r="{col}{newrow}"{attrs}/>'

def keep_vals(r, inner):
    d = {m.group(1): m for m in CELL.finditer(inner)}
    return d
# values to merge
byrow = {r: (a, inner) for r, a, inner, _ in rows}
def num(inner, col):
    for m in CELL.finditer(inner):
        if m.group(1) == col:
            v = re.search(r'<v>([^<]*)</v>', m.group(4) or '')
            return float(v.group(1)) if v else 0
    return 0
mergecols = [n2c(i) for i in range(10, 22)] + [n2c(i) for i in range(23, 35)]
add = {c: num(byrow[DEL][1], c) for c in mergecols}
print('adding from row', DEL, {c: v for c, v in add.items() if v})

out = []
for r, a, inner, whole in rows:
    if r == DEL: continue
    nr = r-1 if DEL < r <= LAST else r
    cells = []
    for cm in CELL.finditer(inner):
        x = fix_cell(cm, r, nr)
        if r == KEEP and cm.group(1) in mergecols and add[cm.group(1)]:
            tot = num(inner, cm.group(1)) + add[cm.group(1)]
            st = re.search(r'\ss="\d+"', cm.group(3)); st = st.group(0) if st else ''
            x = f'<c r="{cm.group(1)}{nr}"{st}><v>{int(tot) if tot == int(tot) else tot}</v></c>'
        cells.append(x)
    out.append(f'<row r="{nr}"{a}>' + ''.join(cells) + '</row>')
    if r == LAST:   # re-add empty template row at LAST
        cells = [fix_cell(cm, r, LAST, remap=False) for cm in CELL.finditer(inner)]
        out.append(f'<row r="{LAST}"{a}>' + ''.join(cells) + '</row>')
out.sort(key=lambda x: int(re.match(r'<row r="(\d+)"', x).group(1)))
i = s.find('<sheetData>'); j = s.find('</sheetData>')
post = s[j:]
def mshift(m):
    a, b = m.group(1), m.group(2)
    def sh(ref):
        mm = re.match(r'([A-Z]+)(\d+)', ref); r = int(mm.group(2))
        return mm.group(1) + str(r-1 if DEL < r < LAST else r)
    return f'<mergeCell ref="{sh(a)}:{sh(b)}"/>'
post = re.sub(r'<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"/>', mshift, post)
s = s[:i] + '<sheetData>' + ''.join(out) + post
wr('xl/worksheets/sheet3.xml', s)

# comments + vml on sheet3
c = rd('xl/comments2.xml')
assert not re.search(rf'<comment ref="[A-Z]+{DEL}"', c), 'comment on deleted row'
c = re.sub(r'<comment ref="([A-Z]+)(\d+)"', lambda m: '<comment ref="%s%d"' % (m.group(1), int(m.group(2))-1 if DEL < int(m.group(2)) <= LAST else int(m.group(2))), c)
wr('xl/comments2.xml', c)
v = rd('xl/drawings/vmlDrawing2.vml')
def shp(m):
    b = m.group(0); r = int(re.search(r'<x:Row>(\d+)</x:Row>', b).group(1)) + 1
    if not (DEL < r <= LAST): return b
    b = re.sub(r'<x:Row>\d+</x:Row>', f'<x:Row>{r-2}</x:Row>', b)
    def anc(mm):
        a = [x.strip() for x in mm.group(1).split(',')]; a[2] = str(int(a[2])-1); a[6] = str(int(a[6])-1)
        return '<x:Anchor>' + ', '.join(a) + '</x:Anchor>'
    return re.sub(r'<x:Anchor>\s*([^<]*?)\s*</x:Anchor>', anc, b)
v = re.sub(r'<v:shape [^>]*>.*?</v:shape>', shp, v, flags=re.S)
wr('xl/drawings/vmlDrawing2.vml', v)

# calc chain + full calc
if os.path.exists(os.path.join(X, 'xl/calcChain.xml')):
    os.remove(os.path.join(X, 'xl/calcChain.xml'))
    r = rd('xl/_rels/workbook.xml.rels'); wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', r))
    ct = rd('[Content_Types].xml'); wr('[Content_Types].xml', re.sub(r'<Override [^>]*calcChain[^>]*/>', '', ct))
wb = rd('xl/workbook.xml')
if 'fullCalcOnLoad' not in wb: wb = wb.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" ', 1)
wr('xl/workbook.xml', wb)
print('done')
