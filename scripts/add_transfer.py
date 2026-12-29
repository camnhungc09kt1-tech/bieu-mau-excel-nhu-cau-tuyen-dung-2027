"""Add '8. ĐIỀU CHUYỂN' sheet + 'Chuyển đến'/'Chuyển đi' columns (AJ, AK) on '1. KH_TH'.
usage: python -I add_transfer.py <unzipped_dir>
"""
import re, sys, os, html
X = sys.argv[1]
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
            c, r = fn(shn, m.group('col1'), int(m.group('row1')))
            s = (sh+'!' if sh else '') + m.group('c1')+c+m.group('r1')+str(r)
            if m.group('col2'):
                c, r = fn(shn, m.group('col2'), int(m.group('row2')))
                s += ':'+m.group('c2')+c+m.group('r2')+str(r)
            return s
        out.append(REF.sub(rep, p))
    return ''.join(out)
esc = lambda t: html.escape(t, quote=False)
S1 = '1. KH_TH'; INS = 36; K = 2          # insert 2 columns before AJ
DC = "'8. ĐIỀU CHUYỂN'"
def cm(col): n = c2n(col); return n2c(n+K) if n >= INS else col
def fn_own(sh, col, row): return (cm(col), row) if sh in (None, S1) else (col, row)
def fn_ext(sh, col, row): return (cm(col), row) if sh == S1 else (col, row)

# ---------------------------------------------------------------- sheet3
s = rd('xl/worksheets/sheet3.xml')
assert 't="shared"' not in s
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROWRE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)
def sattr(a):
    m = re.search(r'\ss="(\d+)"', a); return m.group(1) if m else None
bands = [int(m) for m in re.findall(r'<mergeCell ref="A(\d+):H\1"/>', s) if 6 <= int(m) <= 205]
print('bands', bands)
def fix_row(m):
    r = int(m.group(1)); attrs = re.sub(r'\sspans="[^"]*"', ' spans="1:42"', m.group(2)); inner = m.group(3) or ''
    cells = {}
    for cmm in CELL.finditer(inner):
        col, a, ci = cmm.group(1), cmm.group(3), cmm.group(4) or ''
        nc = cm(col)
        fm = re.search(r'<f([^>]*)>(.*?)</f>', ci, re.S)
        if fm:
            f = map_refs(html.unescape(fm.group(2)), fn_own)
            if nc == 'AL' and re.fullmatch(rf'V{r}-AI{r}', f): f = f'V{r}-AI{r}+AJ{r}-AK{r}'
            ci = ci[:fm.start()] + f'<f{fm.group(1)}>' + esc(f) + '</f>' + ci[fm.end():]
            ci = re.sub(r'<v>.*?</v>|<v/>', '', ci)
        cells[nc] = (a, ci)
    ai = cells.get('AI')
    def mk(col, st, f=None, istr=None):
        a = f' s="{st}"' if st else ''
        if istr is not None: return (a, None, istr)
        return (a, f)
    new = {}
    if r == 1: new = {c: f'<c r="{c}1" s="197"/>' for c in ('AJ', 'AK')}
    elif r == 3: new = {c: f'<c r="{c}3" s="288"/>' for c in ('AJ', 'AK')}
    elif r == 4:
        st = sattr(ai[0])
        new = {c: f'<c r="{c}4" s="{st}" t="inlineStr"><is><t>{t}</t></is></c>' for c, t in (('AJ', 'Chuyển đến'), ('AK', 'Chuyển đi'))}
    elif r == 5: new = {c: f'<c r="{c}5" s="45"/>' for c in ('AJ', 'AK')}
    elif r in bands:
        fa = html.unescape(re.search(r'<f>(.*?)</f>', ai[1], re.S).group(1)); st = sattr(ai[0])
        new = {c: f'<c r="{c}{r}" s="{st}"><f>{esc(fa.replace("AI$", c + "$"))}</f></c>' for c in ('AJ', 'AK')}
    elif 6 <= r <= 205:
        st = sattr(ai[0])
        fin = (f"IF(OR(D{r}=\"\",B{r}=\"\"),0,COUNTIFS({DC}!$E$4:$E$203,C{r},{DC}!$F$4:$F$203,D{r},"
               f"{DC}!$G$4:$G$203,\">=\"&DATE(B{r},1,1),{DC}!$G$4:$G$203,\"<=\"&DATE(B{r},12,31)))")
        fout = (f"IF(OR(D{r}=\"\",B{r}=\"\"),0,COUNTIFS({DC}!$C$4:$C$203,C{r},{DC}!$D$4:$D$203,D{r},{DC}!$H$4:$H$203,\"Có\","
                f"{DC}!$G$4:$G$203,\">=\"&DATE(B{r},1,1),{DC}!$G$4:$G$203,\"<=\"&DATE(B{r},12,31)))")
        new = {'AJ': f'<c r="AJ{r}" s="{st}"><f>{esc(fin)}</f></c>', 'AK': f'<c r="AK{r}" s="{st}"><f>{esc(fout)}</f></c>'}
    elif r == 206:
        st = sattr(ai[0])
        new = {c: f'<c r="{c}206" s="{st}"><f>{esc(f"SUMIFS({c}6:{c}205,$B$6:$B$205,\"<>\")")}</f></c>' for c in ('AJ', 'AK')}
    xs = []
    for c, (a, ci) in cells.items():
        xs.append((c2n(c), f'<c r="{c}{r}"{a}>{ci}</c>' if ci else f'<c r="{c}{r}"{a}/>'))
    for c, x in new.items(): xs.append((c2n(c), x))
    xs.sort()
    return f'<row r="{r}"{attrs}>' + ''.join(x for _, x in xs) + '</row>'
i = s.find('<sheetData>'); j = s.find('</sheetData>')
pre, body, post = s[:i], s[i:j], s[j:]
body = ROWRE.sub(fix_row, body)
pre = re.sub(r'<dimension ref="A1:[A-Z]+(\d+)"/>', r'<dimension ref="A1:AP\1"/>', pre)
def colfix(m):
    a, b = int(m.group(1)), int(m.group(2)); rest = m.group(3)
    if a >= INS: a += K
    if b >= INS and b < 16384: b += K
    return f'<col min="{a}" max="{b}"{rest}/>'
cols = re.search(r'<cols>(.*?)</cols>', pre, re.S).group(1)
cols = re.sub(r'<col min="(\d+)" max="(\d+)"([^/]*)/>', colfix, cols)
cols = cols.replace(f'<col min="{INS+K}"', f'<col min="{INS}" max="{INS+1}" width="9" style="121" customWidth="1"/><col min="{INS+K}"', 1)
pre = re.sub(r'<cols>.*?</cols>', '<cols>' + cols + '</cols>', pre, flags=re.S)
post = re.sub(r'(<mergeCell ref=")([A-Z]+)(\d+):([A-Z]+)(\d+)"', lambda m: f'{m.group(1)}{cm(m.group(2))}{m.group(3)}:{cm(m.group(4))}{m.group(5)}"', post)
post = re.sub(r'(<autoFilter ref=")([^"]+)"', lambda m: m.group(1) + map_refs(m.group(2), fn_own) + '"', post)
post = re.sub(r'sqref="([^"]+)"', lambda m: 'sqref="' + ' '.join(map_refs(p, fn_own) for p in m.group(1).split()) + '"', post)
post = re.sub(r'(<formula1?>)(.*?)(</formula1?>)', lambda m: m.group(1) + esc(map_refs(html.unescape(m.group(2)), fn_own)) + m.group(3), post)
wr('xl/worksheets/sheet3.xml', pre + body + post)

# ---------------------------------------------------------------- other sheets
for k in [1, 2, 4, 5, 6, 7, 8, 9, 10]:
    p = f'xl/worksheets/sheet{k}.xml'; t = rd(p); cnt = [0]
    def rep(m):
        ft = html.unescape(m.group(2))
        if S1 not in ft: return m.group(0)
        cnt[0] += 1; return m.group(1) + esc(map_refs(ft, fn_ext)) + m.group(3)
    t = re.sub(r'(<f(?:\s[^>]*)?(?<!/)>)([^<]*)(</f>)', rep, t)
    t = re.sub(r'(<formula1?>|<formula2>|<xm:f>)([^<]*)(</formula1?>|</formula2>|</xm:f>)', rep, t)
    if k == 9:   # vacancy days: include transfer-out dates that need replacement
        pat = (r"SUMPRODUCT\(MAX\(\('5\. DS NGHỈ VIỆC'!\$B\$4:\$B\$203=(\$?E\d+)\)\*\('5\. DS NGHỈ VIỆC'!\$C\$4:\$C\$203=(\$?D\d+)\)"
               r"\*\('5\. DS NGHỈ VIỆC'!\$G\$4:\$G\$203=\"Có\"\)\*'5\. DS NGHỈ VIỆC'!\$E\$4:\$E\$203\)\)")
        def vac(m):
            e, d = m.group(1), m.group(2)
            return (f"MAX({m.group(0)},SUMPRODUCT(MAX(({DC}!$C$4:$C$203={e})*({DC}!$D$4:$D$203={d})"
                    f"*({DC}!$H$4:$H$203=\"Có\")*{DC}!$G$4:$G$203)))")
        t, nv = re.subn(pat, vac, t)
        print('vacancy terms', nv)
    wr(p, t); print(p, cnt[0])

# ---------------------------------------------------------------- workbook / names
wb = rd('xl/workbook.xml')
wb = re.sub(r"'1\. KH_TH'!\$A\$(\d+):\$AM\$(\d+)", r"'1. KH_TH'!$A$\1:$AO$\2", wb)
# new sheet after '5. DS NGHỈ VIỆC'
wb = wb.replace('<sheet name="5. DS NGHỈ VIỆC" sheetId="7" r:id="rId7"/>',
                '<sheet name="5. DS NGHỈ VIỆC" sheetId="7" r:id="rId7"/><sheet name="8. ĐIỀU CHUYỂN" sheetId="11" r:id="rId14"/>')
assert '8. ĐIỀU CHUYỂN' in wb
# localSheetId indices after position 6 shift by 1 (new sheet index 7)
wb = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1))+1 if int(m.group(1)) >= 7 else int(m.group(1))}"', wb)
wr('xl/workbook.xml', wb)
r = rd('xl/_rels/workbook.xml.rels')
assert 'rId14' not in r
r = r.replace('</Relationships>', '<Relationship Id="rId14" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet11.xml"/></Relationships>')
wr('xl/_rels/workbook.xml.rels', r)
ct = rd('[Content_Types].xml')
ct = ct.replace('</Types>', '<Override PartName="/xl/worksheets/sheet11.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
wr('[Content_Types].xml', ct)
if os.path.exists(os.path.join(X, 'docProps/app.xml')):
    a = rd('docProps/app.xml')
    m = re.search(r'<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>(\d+)</vt:i4>', a)
    if m and '<vt:lpstr>5. DS NGHỈ VIỆC</vt:lpstr>' in a:
        a = a.replace(m.group(0), m.group(0).replace(f'<vt:i4>{m.group(1)}</vt:i4>', f'<vt:i4>{int(m.group(1))+1}</vt:i4>'))
        a = a.replace('<vt:lpstr>5. DS NGHỈ VIỆC</vt:lpstr>', '<vt:lpstr>5. DS NGHỈ VIỆC</vt:lpstr><vt:lpstr>8. ĐIỀU CHUYỂN</vt:lpstr>')
        a = re.sub(r'(<TitlesOfParts><vt:vector size=")(\d+)"', lambda mm: f'{mm.group(1)}{int(mm.group(2))+1}"', a)
        wr('docProps/app.xml', a)

# ---------------------------------------------------------------- styles: wrap note style
st = rd('xl/styles.xml')
cx = st[st.find('<cellXfs'):st.find('</cellXfs>')]
XF = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', cx, re.S)
n0 = len(XF)
base = XF[11]
note = re.sub(r'<alignment[^>]*/>', '', base)
note = (note[:-2] + '>' if note.endswith('/>') else note.replace('</xf>', ''))
if 'applyAlignment' not in note: note = note.replace('<xf ', '<xf applyAlignment="1" ', 1)
note += '<alignment vertical="center" wrapText="1"/></xf>'
st = st.replace('</cellXfs>', note + '</cellXfs>')
st = re.sub(r'<cellXfs count="\d+"', f'<cellXfs count="{n0+1}"', st, count=1)
wr('xl/styles.xml', st)
NOTE = n0

# ---------------------------------------------------------------- sheet11
def c_(ref, s, v=None, f=None, t=None):
    if f is not None:
        return f'<c r="{ref}" s="{s}"{" t=\"str\"" if t == "str" else ""}><f>{esc(f)}</f></c>'
    if v is not None: return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{esc(v)}</t></is></c>'
    return f'<c r="{ref}" s="{s}"/>'
heads = ['STT', 'Họ tên / Mã NV', 'Từ nhóm chức năng', 'Từ vị trí', 'Sang nhóm chức năng', 'Sang vị trí',
         'Ngày điều chuyển', 'Vị trí cũ cần tuyển thay?', 'Ghi chú', 'Kiểm tra (tự tính)']
rows = []
rows.append('<row r="1" spans="1:10" ht="30" customHeight="1" x14ac:dyDescent="0.25">' + c_('A1', 258, 'ĐIỀU CHUYỂN NỘI BỘ | NHÂN SỰ CHUYỂN GIỮA CÁC BỘ PHẬN') + ''.join(c_(f'{n2c(i)}1', 213) for i in range(2, 11)) + '</row>')
note_txt = ('Mỗi lần điều chuyển nhập 1 dòng. Không nhập người điều chuyển vào "5. DS NGHỈ VIỆC". '
            'Tên nhóm và vị trí phải ghi đúng như sheet "1. KH_TH". Vị trí đến được cộng vào TH ròng (cột Chuyển đến). '
            'Nếu vị trí cũ cần tuyển người thay thì chọn "Có": vị trí cũ bị trừ khỏi TH ròng (cột Chuyển đi) và hiện cần tuyển bù. '
            'Năm được lấy theo ngày điều chuyển.')
rows.append('<row r="2" spans="1:10" ht="48" customHeight="1" x14ac:dyDescent="0.25">' + c_('A2', NOTE, note_txt) + ''.join(c_(f'{n2c(i)}2', NOTE) for i in range(2, 11)) + '</row>')
rows.append('<row r="3" spans="1:10" ht="32.1" customHeight="1" x14ac:dyDescent="0.25">' + ''.join(c_(f'{n2c(i+1)}3', 9, h) for i, h in enumerate(heads)) + '</row>')
KH = "'1. KH_TH'"
for r in range(4, 204):
    chk = (f'IF(B{r}="","",IF(G{r}="","Thiếu ngày điều chuyển",'
           f'IF(COUNTIFS({KH}!$B$6:$B$205,YEAR(G{r}),{KH}!$C$6:$C$205,E{r},{KH}!$D$6:$D$205,F{r})=0,"Vị trí đến chưa có trong KH_TH năm "&YEAR(G{r}),'
           f'IF(AND(H{r}="Có",COUNTIFS({KH}!$B$6:$B$205,YEAR(G{r}),{KH}!$C$6:$C$205,C{r},{KH}!$D$6:$D$205,D{r})=0),"Vị trí đi chưa có trong KH_TH năm "&YEAR(G{r}),"OK"))))')
    cells = [c_(f'A{r}', 16, f=f'IF(B{r}="","",COUNTA($B$4:B{r}))')]
    cells += [c_(f'{c}{r}', 12) for c in 'BCDEF'] + [c_(f'G{r}', 21), c_(f'H{r}', 16), c_(f'I{r}', 12), c_(f'J{r}', 16, f=chk, t='str')]
    rows.append(f'<row r="{r}" spans="1:10" x14ac:dyDescent="0.25">' + ''.join(cells) + '</row>')
widths = [6, 24, 16, 24, 16, 24, 13, 14, 26, 30]
cols = ''.join(f'<col min="{i+1}" max="{i+1}" width="{w}" style="120" customWidth="1"/>' for i, w in enumerate(widths))
sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
 '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">'
 '<sheetPr><tabColor theme="6" tint="0.79998168889431442"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:J203"/>'
 '<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozen"/>'
 '<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="B4" sqref="B4"/></sheetView></sheetViews>'
 '<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols>' + cols + '</cols><sheetData>' + ''.join(rows) + '</sheetData>'
 '<autoFilter ref="A3:J203"/><mergeCells count="2"><mergeCell ref="A1:J1"/><mergeCell ref="A2:J2"/></mergeCells>'
 '<conditionalFormatting sqref="J4:J203"><cfRule type="expression" dxfId="19" priority="1"><formula>AND(J4&lt;&gt;"",J4&lt;&gt;"OK")</formula></cfRule></conditionalFormatting>'
 '<dataValidations count="2"><dataValidation type="date" operator="greaterThan" allowBlank="1" showErrorMessage="1" error="Nhập ngày hợp lệ" sqref="G4:G203"><formula1>36526</formula1></dataValidation>'
 '<dataValidation type="list" allowBlank="1" showErrorMessage="1" error="Chọn Có hoặc Không" sqref="H4:H203"><formula1>"Có,Không"</formula1></dataValidation></dataValidations>'
 '<pageMargins left="0.4" right="0.4" top="1" bottom="1" header="0.5" footer="0.5"/><pageSetup paperSize="9" fitToHeight="0" orientation="landscape"/></worksheet>')
wr('xl/worksheets/sheet11.xml', sheet)

if os.path.exists(os.path.join(X, 'xl/calcChain.xml')):
    os.remove(os.path.join(X, 'xl/calcChain.xml'))
    rr = rd('xl/_rels/workbook.xml.rels'); wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rr))
    ct = rd('[Content_Types].xml'); wr('[Content_Types].xml', re.sub(r'<Override [^>]*calcChain[^>]*/>', '', ct))
wb = rd('xl/workbook.xml')
if 'fullCalcOnLoad' not in wb: wb = wb.replace('<calcPr ', '<calcPr fullCalcOnLoad="1" ', 1); wr('xl/workbook.xml', wb)
print('ok')
