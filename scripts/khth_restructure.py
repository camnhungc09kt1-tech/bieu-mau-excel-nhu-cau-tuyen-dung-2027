"""Restructure '1. KH_TH' and '2. KH_TH_CP' by direct XML editing.
usage: python -I khth_restructure.py <unzipped_dir>
"""
import re, sys, os, html

X = sys.argv[1]
def rd(p): return open(os.path.join(X, p), encoding='utf8').read()
def wr(p, s): open(os.path.join(X, p), 'w', encoding='utf8').write(s)

# ---------------------------------------------------------------- helpers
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
    """apply fn(sheet_or_None, cabs, col, rabs, row, part) -> (col,row) to refs outside strings"""
    out = []; parts = re.split(r'("(?:[^"]|"")*")', f)
    for i, p in enumerate(parts):
        if i % 2: out.append(p); continue
        def rep(m):
            sh = m.group('sh')
            shn = sh.strip("'").replace("''", "'") if sh else None
            c, r = fn(shn, m.group('c1'), m.group('col1'), m.group('r1'), int(m.group('row1')), 1)
            s = (sh+'!' if sh else '') + m.group('c1')+c+m.group('r1')+str(r)
            if m.group('col2'):
                c, r = fn(shn, m.group('c2'), m.group('col2'), m.group('r2'), int(m.group('row2')), 2)
                s += ':'+m.group('c2')+c+m.group('r2')+str(r)
            return s
        out.append(REF.sub(rep, p))
    return ''.join(out)

def shift(f, dc, dr):
    def fn(sh, ca, col, ra, row, part):
        return (col if ca else n2c(c2n(col)+dc)), (row if ra else row+dr)
    return map_refs(f, fn)

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROW = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)

def parse_sheet(s):
    """-> dict row -> (rowattrs, list of cell dicts), with shared formulas expanded"""
    rows = {}; masters = {}
    for rm in ROW.finditer(s):
        r = int(rm.group(1)); cells = []
        for cm in CELL.finditer(rm.group(3) or ''):
            col, attrs, inner = cm.group(1), cm.group(3), cm.group(4) or ''
            d = {'col': col, 'row': r, 'attrs': attrs, 'inner': inner, 'f': None}
            fm = re.search(r'<f([^>]*)(?:/>|>(.*?)</f>)', inner, re.S)
            if fm:
                fa, ft = fm.group(1), fm.group(2)
                if 't="shared"' in fa:
                    si = re.search(r'si="(\d+)"', fa).group(1)
                    if ft is not None:
                        masters[si] = (c2n(col), r, html.unescape(ft))
                        d['f'] = html.unescape(ft)
                    else:
                        d['shared'] = si
                else:
                    d['f'] = html.unescape(ft or '')
                d['ca'] = ' ca="1"' if 'ca="1"' in fa else ''
            cells.append(d)
        rows[r] = (rm.group(2), cells)
    for r, (_, cells) in rows.items():
        for d in cells:
            if 'shared' in d:
                mc, mr, mf = masters[d['shared']]
                d['f'] = shift(mf, c2n(d['col'])-mc, r-mr)
    return rows

def esc(t): return html.escape(t, quote=False)
def sattr(attrs):
    m = re.search(r'\ss="(\d+)"', attrs); return m.group(1) if m else None
def tattr(attrs):
    m = re.search(r'\st="(\w+)"', attrs); return m.group(1) if m else None

def cell_xml(ref, s=None, f=None, inner_val=None, t=None, istr=None, ca=''):
    a = f' s="{s}"' if s is not None else ''
    if istr is not None:
        return f'<c r="{ref}"{a} t="inlineStr"><is><t xml:space="preserve">{esc(istr)}</t></is></c>'
    if f is not None:
        tt = ' t="str"' if t == 'str' else ''
        return f'<c r="{ref}"{a}{tt}><f{ca}>{esc(f)}</f></c>'
    if inner_val is not None:
        tt = f' t="{t}"' if t else ''
        return f'<c r="{ref}"{a}{tt}>{inner_val}</c>'
    return f'<c r="{ref}"{a}/>'

def value_inner(d):
    """inner xml without formula (for plain value cells)"""
    return d['inner'] if d['inner'] else None

# ---------------------------------------------------------------- styles
st = rd('xl/styles.xml')
def add_items(tag, items):
    global st
    m = re.search(rf'<{tag}s count="(\d+)"', st); n = int(m.group(1))
    end = st.find(f'</{tag}s>')
    st = st[:end] + ''.join(items) + st[end:]
    st = st.replace(m.group(0), f'<{tag}s count="{n+len(items)}"', 1)
    return list(range(n, n+len(items)))
FONT_W = add_items('font', ['<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Times New Roman"/><family val="1"/></font>'])[0]
F26, F27, FL26, FL27 = add_items('fill', [
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>',
    '<fill><patternFill patternType="solid"><fgColor rgb="FFC55A11"/><bgColor indexed="64"/></patternFill></fill>',
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>',
    '<fill><patternFill patternType="solid"><fgColor rgb="FFFBE5D6"/><bgColor indexed="64"/></patternFill></fill>'])
cx = st[st.find('<cellXfs'):st.find('</cellXfs>')]
XF = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', cx, re.S)
def clone(base, fill=None, font=None, numfmt=None, align=None):
    x = XF[base]
    if fill is not None: x = re.sub(r'fillId="\d+"', f'fillId="{fill}"', x)
    if font is not None: x = re.sub(r'fontId="\d+"', f'fontId="{font}"', x)
    if numfmt is not None: x = re.sub(r'numFmtId="\d+"', f'numFmtId="{numfmt}"', x)
    if align is not None:
        x = re.sub(r'<alignment[^>]*/>', '', x)
        if x.endswith('/>'): x = x[:-2] + ' applyAlignment="1">' + align + '</xf>'
        else: x = x.replace('</xf>', align + '</xf>')
        if 'applyAlignment' not in x.split('>')[0]: x = x.replace('<xf ', '<xf applyAlignment="1" ', 1)
    if 'applyFill' not in x.split('>')[0]: x = x.replace('<xf ', '<xf applyFill="1" ', 1)
    return x
L = '<alignment horizontal="left" vertical="center"/>'
C = '<alignment horizontal="center" vertical="center"/>'
new = [
    clone(309, fill=F26, font=FONT_W, align=L),          # band label 2026
    clone(309, fill=F27, font=FONT_W, align=L),          # band label 2027
    clone(309, fill=F26, font=FONT_W, align=C),          # band number 2026
    clone(309, fill=F27, font=FONT_W, align=C),          # band number 2027
    clone(310, fill=F26, font=FONT_W, align=C),          # band pct 2026
    clone(310, fill=F27, font=FONT_W, align=C),          # band pct 2027
    clone(299, fill=FL26),                               # year cell 2026 (sheet1)
    clone(299, fill=FL27),                               # year cell 2027 (sheet1)
]
ids = add_items('xf', new) if False else None
m = re.search(r'<cellXfs count="(\d+)"', st); n0 = int(m.group(1))
end = st.find('</cellXfs>'); st = st[:end] + ''.join(new) + st[end:]
st = st.replace(m.group(0), f'<cellXfs count="{n0+len(new)}"', 1)
BL = {2026: n0, 2027: n0+1}; BN = {2026: n0+2, 2027: n0+3}; BP = {2026: n0+4, 2027: n0+5}
YR = {2026: n0+6, 2027: n0+7}
# sheet2 year style (base 10)
cx = st[st.find('<cellXfs'):st.find('</cellXfs>')]
XF = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', cx, re.S)
n1 = n0+len(new)
extra = [clone(10, fill=FL26), clone(10, fill=FL27)]
end = st.find('</cellXfs>'); st = st[:end] + ''.join(extra) + st[end:]
st = re.sub(r'<cellXfs count="\d+"', f'<cellXfs count="{n1+2}"', st, count=1)
YR2 = {2026: n1, 2027: n1+1}
wr('xl/styles.xml', st)

# ---------------------------------------------------------------- column maps
def cm1(col):
    n = c2n(col)
    if n <= 3: return n2c(n+1)            # A,B,C -> B,C,D
    if n <= 6: return n2c(n+2)            # D,E,F -> F,G,H
    if 7 <= n <= 18: return n2c(n+3)      # G..R -> J..U
    if n == 19: return 'I'                # S -> I
    if 20 <= n <= 31: return n2c(n+3)     # T..AE -> W..AH
    if n == 32: return 'V'                # AF -> V
    return n2c(n+2)                       # AG.. -> AI..
def cm2(col):
    n = c2n(col)
    if n <= 4: return n2c(n+1)            # A..D -> B..E
    if 5 <= n <= 16: return n2c(n+2)      # E..P -> G..R
    if n == 17: return 'F'                # Q -> F
    return n2c(n+1)                       # R,S,T -> S,T,U
def rm2(r): return r+1 if r >= 4 else r

S1, S2 = '1. KH_TH', '2. KH_TH_CP'
def ext_fn(sh, ca, col, ra, row, part):
    if sh == S1: return cm1(col), row
    if sh == S2: return cm2(col), rm2(row)
    return col, row

# ---------------------------------------------------------------- level ranking
LEVELS = ['1. Giám đốc - Phó GĐ', '2. Trưởng phòng - KS trưởng', '3. Trưởng nhóm - Trưởng ca',
          '4. Trợ lý - Cố vấn', '5. Chuyên viên', '6. Nhân viên', '7. Công nhân']
def level(name):
    u = name.upper().strip()
    if re.match(r'^(GĐ|PGĐ|GIÁM ĐỐC|PHÓ GIÁM ĐỐC|PHÓ GĐ)\b', u): return 0
    if re.match(r'^(TP|TRƯỞNG PHÒNG|KS TRƯỞNG|KỸ SƯ TRƯỞNG)\b', u): return 1
    if re.match(r'^(T\.TEAM|TRƯỞNG TEAM|TRƯỞNG NHÓM|TRƯỞNG CA|TRƯỞNG BP)', u): return 2
    if re.match(r'^(TL|TK/TL|TRỢ LÝ|CỐ VẤN|THƯ KÝ)\b', u): return 3
    if re.match(r'^(CV|CHUYÊN VIÊN|KTTH|KẾ TOÁN TỔNG HỢP|KS)\b', u): return 4
    if re.match(r'^(NV|NHÂN VIÊN|KẾ TOÁN VIÊN|KTV)\b', u): return 5
    if re.match(r'^(CN|CÔNG NHÂN|LĐPT)\b', u): return 6
    return 5

# ---------------------------------------------------------------- sheet 1
ss = rd('xl/sharedStrings.xml')
SST = [html.unescape(re.sub(r'<[^>]+>', '', m)) for m in re.findall(r'<si>(.*?)</si>', ss, re.S)]
def cval(d):
    if d is None or not d['inner']: return None
    v = re.search(r'<v>(.*?)</v>', d['inner'], re.S)
    if tattr(d['attrs']) == 's': return SST[int(v.group(1))]
    if tattr(d['attrs']) == 'inlineStr': return html.unescape(re.sub(r'<[^>]+>', '', d['inner']))
    return v.group(1) if v else None

s3 = rd('xl/worksheets/sheet3.xml')
R3 = parse_sheet(s3)
def cells_of(r): return {d['col']: d for d in R3[r][1]}
tpl = cells_of(6)
TPL = {c: tpl[c]['f'] for c in ['S', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL']}
TPL_S = {c: sattr(tpl[c]['attrs']) for c in TPL}
TPL_CA = {c: tpl[c].get('ca', '') for c in TPL}
def tr1(f): return map_refs(f, lambda sh, ca, col, ra, row, p: (cm1(col), row) if sh in (None, S1) else (col, row))
TPLN = {cm1(c): tr1(f) for c, f in TPL.items()}   # new col -> formula at row 6

data = []
for r in range(6, 206):
    cs = cells_of(r)
    if cval(cs.get('C')):
        data.append((r, cs))
empties = [r for r in range(6, 206) if not cval(cells_of(r).get('C'))]
def skey(item):
    r, cs = item
    return (int(cval(cs['A']) or 0), level(cval(cs['C'])), cval(cs.get('B')) or '', cval(cs['C']), r)
data.sort(key=skey)
years = sorted(set(int(cval(cs['A'])) for _, cs in data))
assert years == [2026, 2027], years

NEWCOLS = [n2c(i) for i in range(1, 41)]   # A..AN
rowmap = {}       # old row -> new row (for comments)
out_rows = []
band_rows = {}
nr = 6
groups = {y: [it for it in data if int(cval(it[1]['A'])) == y] for y in years}
for y in years:
    band_rows[y] = nr; nr += 1
    for r, cs in groups[y]:
        rowmap[r] = nr; out_rows.append(('data', nr, r, cs)); nr += 1
n_empty = 205 - nr + 1
for i in range(n_empty):
    out_rows.append(('empty', nr, empties[i], cells_of(empties[i]))); nr += 1
assert nr == 206
for y in years: out_rows.append(('band', band_rows[y], y, None))
out_rows.sort(key=lambda t: t[1])

NUMCOLS = ['I'] + [n2c(i) for i in range(10, 22)] + ['V'] + [n2c(i) for i in range(23, 35)] + ['AI', 'AJ', 'AK']
def band_sum(col, b, y):
    parts = []
    if b > 6: parts.append(f'SUMIFS({col}$6:{col}${b-1},$B$6:$B${b-1},{y})')
    parts.append(f'SUMIFS({col}${b+1}:{col}$205,$B${b+1}:$B$205,{y})')
    return '+'.join(parts)

def build_row(kind, n, src, cs):
    xs = []
    if kind == 'band':
        y = src; b = n
        xs.append(cell_xml(f'A{n}', BL[y], f=f'"NĂM {y}   •   "&COUNTIFS($B$6:$B$205,{y},$D$6:$D$205,"<>")&" vị trí"', t='str'))
        for c in 'BCDEFGH': xs.append(cell_xml(f'{c}{n}', BL[y]))
        for i in range(9, 40):
            c = n2c(i)
            if c in NUMCOLS: xs.append(cell_xml(f'{c}{n}', BN[y], f=band_sum(c, b, y)))
            elif c == 'AL': xs.append(cell_xml(f'{c}{n}', BP[y], f=f'IF(I{n}=0,"",AJ{n}/I{n})', t='str'))
            else: xs.append(cell_xml(f'{c}{n}', BN[y]))
        return f'<row r="{n}" spans="1:40" ht="21" customHeight="1" x14ac:dyDescent="0.25">' + ''.join(xs) + '</row>'
    y = int(cval(cs['A'])) if kind == 'data' else None
    xs.append(cell_xml(f'A{n}', 299, f=f'IF(D{n}="","",COUNTIFS($B$6:B{n},B{n}))', t='str'))
    for oc in ['A', 'B', 'C', 'D', 'E', 'F'] + [n2c(i) for i in range(7, 19)] + [n2c(i) for i in range(20, 32)]:
        pass
    newcells = {}
    for oc, d in cs.items():
        if oc in TPL: continue
        nc = cm1(oc)
        s = sattr(d['attrs'])
        if oc == 'A' and y: s = str(YR[y])
        t = tattr(d['attrs'])
        newcells[nc] = cell_xml(f'{nc}{n}', s, inner_val=value_inner(d), t=t if value_inner(d) else None)
    if kind == 'data':
        newcells['E'] = cell_xml(f'E{n}', 300, istr=LEVELS[level(cval(cs['C']))])
    else:
        newcells['E'] = cell_xml(f'E{n}', 300)
    for nc, f in TPLN.items():
        oc = [k for k in TPL if cm1(k) == nc][0]
        ff = shift(f, 0, n-6)
        if nc == 'I': ff = f'SUM(J{n}:U{n})'
        if nc == 'V': ff = f'SUM(W{n}:AH{n})'
        t = 'str' if oc in ('AJ', 'AK', 'AL') else None
        newcells[nc] = cell_xml(f'{nc}{n}', TPL_S[oc], f=ff, t=t, ca=TPL_CA[oc])
    for c in NEWCOLS[1:]:
        xs.append(newcells.get(c, ''))
    return f'<row r="{n}" spans="1:40" x14ac:dyDescent="0.25">' + ''.join(xs) + '</row>'

def head_rows():
    o = []
    o.append('<row r="1" spans="1:40" ht="30" customHeight="1" x14ac:dyDescent="0.25">' + cell_xml('A1', 257, inner_val='<v>91</v>', t='s') +
             ''.join(cell_xml(f'{n2c(i)}1', 197) for i in range(2, 40)) + '</row>')
    grp = [(1, 8, 287, 288, 289, 92), (9, 21, 292, 293, 294, 93), (22, 34, 295, 296, 297, 94), (35, 39, 290, 288, 289, 95)]
    xs = []
    for a, b, s1, s2, s3_, sv in grp:
        for i in range(a, b+1):
            if i == a: xs.append(cell_xml(f'{n2c(i)}3', s1, inner_val=f'<v>{sv}</v>', t='s'))
            elif i == b: xs.append(cell_xml(f'{n2c(i)}3', s3_))
            else: xs.append(cell_xml(f'{n2c(i)}3', s2))
    o.append('<row r="3" spans="1:40" ht="20.100000000000001" customHeight="1" x14ac:dyDescent="0.25">' + ''.join(xs) + '</row>')
    h = cells_of(4); xs = [cell_xml('A4', 291, istr='STT')]
    for oc, d in h.items():
        nc = cm1(oc); xs.append((nc, cell_xml(f'{nc}4', sattr(d['attrs']), inner_val=d['inner'], t='s')))
    xs.append(('E', cell_xml('E4', 291, istr='Cấp bậc')))
    first = xs[0]; rest = sorted(xs[1:], key=lambda t: c2n(t[0]))
    o.append('<row r="4" spans="1:40" ht="32.1" customHeight="1" x14ac:dyDescent="0.25">' + first + ''.join(t[1] for t in rest) + '</row>')
    o.append('<row r="5" spans="1:40" ht="6" customHeight="1" x14ac:dyDescent="0.25">' + ''.join(cell_xml(f'{n2c(i)}5', 45) for i in range(1, 40)) + cell_xml('AN5', 46) + '</row>')
    return o

def total_row():
    xs = [cell_xml('A206', 307, inner_val='<v>208</v>', t='s')] + [cell_xml(f'{c}206', 308) for c in 'BCDEFGH']
    for i in range(9, 40):
        c = n2c(i)
        if c in NUMCOLS: xs.append(cell_xml(f'{c}206', 309, f=f'SUMIFS({c}6:{c}205,$B$6:$B$205,"<>")'))
        elif c == 'AL': xs.append(cell_xml('AL206', 310, f='IF(I206=0,"",AJ206/I206)', t='str'))
        elif c == 'AM': xs.append(cell_xml('AM206', 311))
    return '<row r="206" spans="1:40" ht="24" customHeight="1" x14ac:dyDescent="0.25">' + ''.join(xs) + '</row>'

rows_xml = head_rows() + [build_row(*t) for t in out_rows] + [total_row()]
sd_start = s3.find('<sheetData>'); sd_end = s3.find('</sheetData>')
pre, post = s3[:sd_start], s3[sd_end+len('</sheetData>'):]
pre = pre.replace('<dimension ref="A1:AL206"/>', '<dimension ref="A1:AN206"/>')
pre = re.sub(r'<sheetView [^>]*>.*?</sheetView>',
    '<sheetView tabSelected="1" workbookViewId="0"><pane xSplit="4" ySplit="5" topLeftCell="E6" activePane="bottomRight" state="frozen"/>'
    '<selection pane="topRight" activeCell="E1" sqref="E1"/><selection pane="bottomLeft" activeCell="A6" sqref="A6"/>'
    '<selection pane="bottomRight" activeCell="E7" sqref="E7"/></sheetView>', pre, flags=re.S)
widths = [5, 7, 14, 34, 24, 10, 11, 12, 8] + [6]*12 + [8] + [6]*12 + [9, 9, 8, 10, 14]
cols = ''.join(f'<col min="{i+1}" max="{i+1}" width="{w}" style="121" customWidth="1"/>' for i, w in enumerate(widths))
cols += '<col min="40" max="40" width="13.140625" style="121" hidden="1" customWidth="1"/><col min="41" max="16384" width="9.140625" style="121"/>'
pre = re.sub(r'<cols>.*?</cols>', '<cols>' + cols + '</cols>', pre, flags=re.S)
# post: autofilter, merges, CF, DV
post = post.replace('<autoFilter ref="A5:AK206"/>', '<autoFilter ref="A4:AM205"/>')
merges = ['A1:AM1', 'A3:H3', 'I3:U3', 'V3:AH3', 'AI3:AM3', 'A206:H206'] + [f'A{b}:H{b}' for b in band_rows.values()]
post = re.sub(r'<mergeCells count="\d+">.*?</mergeCells>',
              f'<mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>', post, flags=re.S)
post = post.replace('sqref="AK6:AK205"', 'sqref="AM6:AM205"')
post = re.sub(r'(<formula>)(.*?)(</formula>)', lambda m: m.group(1)+esc(tr1(html.unescape(m.group(2))))+m.group(3), post)
lst = '"' + ','.join(LEVELS) + '"'
assert len(lst) < 255
post = re.sub(r'<dataValidations count="\d+">.*?</dataValidations>',
    '<dataValidations count="3"><dataValidation type="date" operator="greaterThan" allowBlank="1" showErrorMessage="1" error="Nhập ngày dd/mm/yyyy" sqref="H6:H205"><formula1>36526</formula1></dataValidation>'
    '<dataValidation type="whole" operator="greaterThanOrEqual" allowBlank="1" showErrorMessage="1" error="Nhập số nguyên ≥ 0" sqref="J6:U205 W6:AH205"><formula1>0</formula1></dataValidation>'
    f'<dataValidation type="list" allowBlank="1" showErrorMessage="1" error="Chọn cấp bậc trong danh sách" sqref="E6:E205"><formula1>{esc(lst)}</formula1></dataValidation></dataValidations>',
    post, flags=re.S)
wr('xl/worksheets/sheet3.xml', pre + '<sheetData>' + ''.join(rows_xml) + '</sheetData>' + post)

# ---------------------------------------------------------------- sheet 2 (KH_TH_CP)
s4 = rd('xl/worksheets/sheet4.xml')
R4 = parse_sheet(s4)
def tr2(f): return map_refs(f, lambda sh, ca, col, ra, row, p: (cm2(col), rm2(row)) if sh in (None, S2) else (col, row))
blocks = {2026: (4, 10, 11), 2027: (13, 19, 20), 2028: (22, 28, 29), 2029: (31, 37, 38), 2030: (40, 46, 47)}
rows4 = []
for r in sorted(R4):
    attrs, cells = R4[r]
    n = rm2(r)
    attrs = re.sub(r'\sspans="[^"]*"', ' spans="1:21"', attrs)
    yr = next((y for y, (a, b, t) in blocks.items() if a <= r <= t), None)
    if yr == 2027 or r == 12: attrs = attrs.replace(' hidden="1"', '')
    xs = {}
    if r == 3:
        xs['A'] = cell_xml('A3', 20, istr='STT')
    for d in cells:
        nc = cm2(d['col']) if r >= 3 else d['col']
        s = sattr(d['attrs'])
        if r == 1 and d['col'] == 'A': xs['A'] = cell_xml('A1', s, inner_val=d['inner'], t='s'); continue
        if r == 3 and d['col'] == 'Q':
            xs[nc] = cell_xml(f'{nc}3', s, istr='TH năm'); continue
        if d['f'] is not None:
            xs[nc] = cell_xml(f'{nc}{n}', s, f=tr2(d['f']), t=tattr(d['attrs']) if tattr(d['attrs']) == 'str' else None, ca=d.get('ca', ''))
        else:
            if d['col'] == 'A' and r >= 4 and yr in YR2 and r != blocks[yr][2]: s = str(YR2[yr])
            xs[nc] = cell_xml(f'{nc}{n}', s, inner_val=value_inner(d), t=tattr(d['attrs']) if value_inner(d) else None)
    if r == 1:
        for i in range(2, 22): xs[n2c(i)] = cell_xml(f'{n2c(i)}1', 197)
    if yr and blocks[yr][0] <= r <= blocks[yr][1]:
        xs['A'] = cell_xml(f'A{n}', 10, inner_val=f'<v>{r-blocks[yr][0]+1}</v>')
    if yr and r == blocks[yr][2]:
        oa = [d for d in cells if d['col'] == 'A'][0]
        xs['A'] = cell_xml(f'A{n}', sattr(oa['attrs']), inner_val=oa['inner'], t=tattr(oa['attrs']))
        xs['B'] = cell_xml(f'B{n}', 197)
    row = ''.join(xs[c] for c in sorted(xs, key=c2n))
    rows4.append((n, f'<row r="{n}"{attrs}>' + row + '</row>' if row else f'<row r="{n}"{attrs}/>'))
# band rows for each year block
for y, (a, b, t) in blocks.items():
    n = rm2(a) - 1
    hid = '' if y in (2026, 2027) else ' hidden="1"'
    sty = BL.get(y, BL[2027] if y % 2 else BL[2026])
    cells = cell_xml(f'A{n}', sty, istr=f'NĂM {y}') + ''.join(cell_xml(f'{n2c(i)}{n}', sty) for i in range(2, 22))
    rows4 = [x for x in rows4 if x[0] != n]
    rows4.append((n, f'<row r="{n}" spans="1:21" ht="21" customHeight="1"{hid} x14ac:dyDescent="0.25">' + cells + '</row>'))
rows4.sort()
sd_start = s4.find('<sheetData>'); sd_end = s4.find('</sheetData>')
pre, post = s4[:sd_start], s4[sd_end+len('</sheetData>'):]
pre = pre.replace('<dimension ref="A1:T48"/>', '<dimension ref="A1:U49"/>')
pre = re.sub(r'<sheetView [^>]*>.*?</sheetView>',
    '<sheetView showGridLines="0" workbookViewId="0"><pane xSplit="4" ySplit="3" topLeftCell="E4" activePane="bottomRight" state="frozen"/>'
    '<selection pane="topRight" activeCell="E1" sqref="E1"/><selection pane="bottomLeft" activeCell="A4" sqref="A4"/>'
    '<selection pane="bottomRight" activeCell="E5" sqref="E5"/></sheetView>', pre, flags=re.S)
w2 = [5, 7, 34, 18, 15, 15] + [12.42578125]*12 + [15, 11, 17]
cols = ''.join(f'<col min="{i+1}" max="{i+1}" width="{w}" style="121" customWidth="1"/>' for i, w in enumerate(w2))
cols += '<col min="22" max="16384" width="9.140625" style="121"/>'
pre = re.sub(r'<cols>.*?</cols>', '<cols>' + cols + '</cols>', pre, flags=re.S)
merges = ['A1:U1'] + [f'A{rm2(t)}:D{rm2(t)}' for (_, _, t) in blocks.values()] + [f'A{rm2(a)-1}:U{rm2(a)-1}' for (a, _, _) in blocks.values()]
post = re.sub(r'<mergeCells count="\d+">.*?</mergeCells>',
              f'<mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>', post, flags=re.S)
def tr_sqref(sq):
    out = []
    for part in sq.split():
        out.append(tr2(part))
    return ' '.join(out)
post = re.sub(r'sqref="([^"]+)"', lambda m: 'sqref="' + tr_sqref(m.group(1)) + '"', post)
post = re.sub(r'(<formula>)(.*?)(</formula>)', lambda m: m.group(1)+esc(tr2(html.unescape(m.group(2))))+m.group(3), post)
# DV: KH năm (E) + months (G..R); translated sqref splits D:P -> E:R which wrongly includes F (TH năm formula)
post = re.sub(r'sqref="(E5:R11[^"]*)"', lambda m: 'sqref="' + ' '.join(
    f'E{rm2(a)}:E{rm2(b)} G{rm2(a)}:R{rm2(b)}' for (a, b, _) in blocks.values()) + '"', post)
wr('xl/worksheets/sheet4.xml', pre + '<sheetData>' + ''.join(x[1] for x in rows4) + '</sheetData>' + post)

# ---------------------------------------------------------------- other sheets
def fix_ext(path):
    s = rd(path); cnt = [0]
    def rep(m):
        ft = html.unescape(m.group(2))
        if S1 not in ft and S2 not in ft: return m.group(0)
        cnt[0] += 1
        return m.group(1) + esc(map_refs(ft, ext_fn)) + m.group(3)
    s = re.sub(r'(<f(?:\s[^>]*)?(?<!/)>)([^<]*)(</f>)', rep, s, flags=re.S)
    s = re.sub(r'(<formula1?>|<formula2>|<xm:f>)(.*?)(</formula1?>|</formula2>|</xm:f>)', rep, s, flags=re.S)
    wr(path, s); return cnt[0]
for p in ['xl/worksheets/sheet6.xml', 'xl/worksheets/sheet9.xml', 'xl/worksheets/sheet10.xml',
          'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet5.xml', 'xl/worksheets/sheet7.xml', 'xl/worksheets/sheet8.xml', 'xl/worksheets/sheet1.xml']:
    print(p, fix_ext(p))
for f in os.listdir(os.path.join(X, 'xl/charts')):
    if f.endswith('.xml'):
        s = rd('xl/charts/'+f); assert S1 not in s and S2 not in s

# ---------------------------------------------------------------- defined names
wb = rd('xl/workbook.xml')
wb = wb.replace("'1. KH_TH'!$A$5:$AK$206", "'1. KH_TH'!$A$4:$AM$205").replace("'1. KH_TH'!$A$1:$AK$40", "'1. KH_TH'!$A$1:$AM$206")
wr('xl/workbook.xml', wb)

# ---------------------------------------------------------------- comments + vml
def move_comments(cpath, vpath, fn):
    c = rd(cpath)
    c = re.sub(r'<comment ref="([A-Z]+)(\d+)"', lambda m: '<comment ref="%s%d"' % fn(m.group(1), int(m.group(2))), c)
    wr(cpath, c)
    v = rd(vpath)
    def shp(m):
        b = m.group(0)
        r = int(re.search(r'<x:Row>(\d+)</x:Row>', b).group(1)); col = int(re.search(r'<x:Column>(\d+)</x:Column>', b).group(1))
        nc, nr = fn(n2c(col+1), r+1); nci, nri = c2n(nc)-1, nr-1
        dc, dr = nci-col, nri-r
        b = re.sub(r'<x:Row>\d+</x:Row>', f'<x:Row>{nri}</x:Row>', b)
        b = re.sub(r'<x:Column>\d+</x:Column>', f'<x:Column>{nci}</x:Column>', b)
        def anc(mm):
            a = [x.strip() for x in mm.group(1).split(',')]
            a[0] = str(int(a[0])+dc); a[4] = str(int(a[4])+dc); a[2] = str(int(a[2])+dr); a[6] = str(int(a[6])+dr)
            return '<x:Anchor>' + ', '.join(a) + '</x:Anchor>'
        b = re.sub(r'<x:Anchor>\s*([^<]*?)\s*</x:Anchor>', anc, b)
        return b
    v = re.sub(r'<v:shape [^>]*>.*?</v:shape>', shp, v, flags=re.S)
    wr(vpath, v)
move_comments('xl/comments2.xml', 'xl/drawings/vmlDrawing2.vml', lambda col, r: (cm1(col), rowmap[r]))
move_comments('xl/comments3.xml', 'xl/drawings/vmlDrawing3.vml', lambda col, r: (cm2(col), rm2(r)))

# ---------------------------------------------------------------- calc chain
if os.path.exists(os.path.join(X, 'xl/calcChain.xml')):
    os.remove(os.path.join(X, 'xl/calcChain.xml'))
    r = rd('xl/_rels/workbook.xml.rels'); r = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', r); wr('xl/_rels/workbook.xml.rels', r)
    ct = rd('[Content_Types].xml'); ct = re.sub(r'<Override [^>]*calcChain[^>]*/>', '', ct); wr('[Content_Types].xml', ct)

print('rows', len(data), 'bands', band_rows)
for r, cs in data: print(rowmap[r], cval(cs['A']), LEVELS[level(cval(cs['C']))][:2], cval(cs['B']), cval(cs['C']))
