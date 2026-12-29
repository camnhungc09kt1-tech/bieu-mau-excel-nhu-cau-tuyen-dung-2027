import re, sys, zipfile
SRC, OUT = sys.argv[1:3]
z = zipfile.ZipFile(SRC); names = z.namelist(); data = {n: z.read(n) for n in names}
s = data["xl/worksheets/sheet2.xml"].decode("utf-8")
st = data["xl/styles.xml"].decode("utf-8")
def colnum(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
def colname(n):
    r = ""
    while n: n, m = divmod(n - 1, 26); r = chr(65 + m) + r
    return r
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
def row_parts(r):
    m = re.search(r'<row r="%d"([^>]*)>(.*?)</row>' % r, s, re.S)
    return m, m.group(1), {c.group(1): c.group(0) for c in CELL_RE.finditer(m.group(2))}
def recell(xml, ref, style):
    xml = re.sub(r'^<c r="[A-Z]+\d+"', f'<c r="{ref}"', xml)
    return re.sub(r' s="\d+"', f' s="{style}"', xml, count=1)

# header styles with wrap text
cx = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', cx.group(2), re.S); assert len(xfs) == int(cx.group(1))
added = []; wrap = {}
for i in (213, 217, 223, 249, 255):
    x = xfs[i].replace('vertical="center"/>', 'vertical="center" wrapText="1"/>'); assert x != xfs[i]
    added.append(x); wrap[i] = len(xfs) + len(added) - 1
st = st[:cx.start()] + f'<cellXfs count="{len(xfs)+len(added)}">' + cx.group(2) + "".join(added) + "</cellXfs>" + st[cx.end():]

old = {r: row_parts(r)[2] for r in (5, 6, 7, 9, 10, 11)}
# card: (source header row, source col) -> header/value/status cells in rows r, r+1, r+2
cards_src = [(5, "C"), (5, "G"), (5, "L"), (5, "Q"), (9, "C"), (9, "L")]
spans = [("C", "D"), ("E", "H"), ("I", "K"), ("L", "O"), ("P", "R"), ("S", "U")]
new = {5: {}, 6: {}, 7: {}}
moves = {}
for (sr, sc), (a, b) in zip(cards_src, spans):
    cols = [colname(i) for i in range(colnum(a), colnum(b) + 1)]
    for k, (nr, mid, end) in enumerate(((5, 214, 215), (6, 219, 236), (7, 230, 231))):
        srcxml = old[sr + k][sc]
        first_style = int(re.search(r' s="(\d+)"', srcxml).group(1))
        if nr == 5: first_style = wrap[first_style]
        new[nr][cols[0]] = recell(srcxml, f"{cols[0]}{nr}", first_style)
        for c in cols[1:-1]: new[nr][c] = f'<c r="{c}{nr}" s="{mid}"/>'
        new[nr][cols[-1]] = f'<c r="{cols[-1]}{nr}" s="{end}"/>'
    moves[f"{sc}{sr+2}"] = f"{a}7"
def write_row(r, cells, extra_attrs=None, hidden=False):
    global s
    m, attrs, cur = row_parts(r)
    cur = {k: v for k, v in cur.items() if not ("C" <= k <= "U" and len(k) == 1)}
    cur.update(cells)
    attrs = re.sub(r' spans="[^"]*"', "", attrs)
    if extra_attrs:
        for k, v in extra_attrs.items():
            attrs = re.sub(r' %s="[^"]*"' % k, "", attrs); attrs = f' {k}="{v}"' + attrs
    if hidden: attrs = ' hidden="1"' + re.sub(r' hidden="[^"]*"', "", attrs)
    s = s[:m.start()] + f'<row r="{r}"{attrs}>' + "".join(cur[c] for c in sorted(cur, key=colnum)) + "</row>" + s[m.end():]
write_row(5, new[5], {"ht": "36", "customHeight": "1"})
write_row(6, new[6]); write_row(7, new[7])
for r in (9, 10, 11):
    write_row(r, {colname(i): f'<c r="{colname(i)}{r}" s="74"/>' for i in range(3, 22)}, hidden=True)
write_row(8, {}, hidden=True)

# merges
drop = {f"{a}{r}:{b}{r}" for r in (5, 6, 7) for a, b in (("C", "F"), ("G", "K"), ("L", "P"), ("Q", "U"))} | \
       {f"{a}{r}:{b}{r}" for r in (9, 10, 11) for a, b in (("C", "K"), ("L", "U"))}
mc = re.search(r'<mergeCells count="\d+">(.*?)</mergeCells>', s, re.S)
refs = re.findall(r'<mergeCell ref="([^"]+)"/>', mc.group(1))
assert drop <= set(refs), drop - set(refs)
refs = [x for x in refs if x not in drop] + [f"{a}{r}:{b}{r}" for r in (5, 6, 7) for a, b in spans]
s = s[:mc.start()] + f'<mergeCells count="{len(refs)}">' + "".join(f'<mergeCell ref="{x}"/>' for x in refs) + "</mergeCells>" + s[mc.end():]

# conditional formatting of status cells
def cf_move(m):
    blk, old_ref = m.group(0), m.group(1); new_ref = moves[old_ref]
    return re.sub(r'(?<![A-Z$])%s(?!\d)' % old_ref, new_ref, blk)
s, n = re.subn(r'<conditionalFormatting sqref="(C7|G7|L7|Q7|C11|L11)">.*?</conditionalFormatting>', cf_move, s, flags=re.S)
assert n == 6
s = s.replace('<selection activeCell="C10" sqref="C10:K10"/>', '<selection activeCell="C5" sqref="C5:D5"/>')
data["xl/worksheets/sheet2.xml"] = s.encode("utf-8"); data["xl/styles.xml"] = st.encode("utf-8")
# force full recalc on open, drop stale calc chain
wbx = data["xl/workbook.xml"].decode("utf-8")
wbx = re.sub(r'<calcPr([^>]*?)/>', lambda m: '<calcPr' + re.sub(r' fullCalcOnLoad="\w+"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wbx)
data["xl/workbook.xml"] = wbx.encode("utf-8")
if "xl/calcChain.xml" in data:
    names.remove("xl/calcChain.xml")
    for p in ("xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
        data[p] = re.sub(rb'<(Relationship|Override) [^>]*calcChain[^>]*/>', b"", data[p])
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zo:
    for n_ in names: zo.writestr(n_, data[n_])
print("moves", moves)
