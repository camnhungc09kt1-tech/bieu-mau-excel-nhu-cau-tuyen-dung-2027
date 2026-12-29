import re, sys, os, shutil, zipfile
from xml.sax.saxutils import escape
SRC, OUT = sys.argv[1], sys.argv[2]
X = OUT + "_dir"
shutil.rmtree(X, ignore_errors=True); os.makedirs(X)
zipfile.ZipFile(SRC).extractall(X)
def rd(p): return open(os.path.join(X, p), encoding="utf-8").read()
def wr(p, s): open(os.path.join(X, p), "w", encoding="utf-8").write(s)

def colnum(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
def fcell(ref, s, f):  return f'<c r="{ref}" s="{s}"><f>{escape(f)}</f></c>'
def tcell(ref, s, t):  return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{escape(t)}</t></is></c>'
def scell(ref, s, f):  return f'<c r="{ref}" s="{s}" t="str"><f>{escape(f)}</f></c>'
def ncell(ref, s, v):  return f'<c r="{ref}" s="{s}"><v>{v}</v></c>'
def ecell(ref, s):     return f'<c r="{ref}" s="{s}"/>'

def set_cells(xml, rownum, cells, row_attrs=None):
    """cells: dict col->xml. Replaces/creates cells in row rownum, keeping order."""
    m = re.search(r'<row r="%d"( [^>]*)?(?:/>|>(.*?)</row>)' % rownum, xml, re.S)
    if m:
        attrs = m.group(1) or ""; body = m.group(2) or ""
        existing = {c.group(1): c.group(0) for c in CELL_RE.finditer(body)}
    else:
        attrs = ' x14ac:dyDescent="0.25"'; existing = {}
    existing.update(cells)
    if row_attrs:
        for k, v in row_attrs.items():
            if re.search(r'\b%s="[^"]*"' % k, attrs): attrs = re.sub(r'\b%s="[^"]*"' % k, f'{k}="{v}"', attrs)
            else: attrs = f' {k}="{v}"' + attrs
    cols = sorted(existing, key=colnum)
    attrs = re.sub(r' spans="[^"]*"', "", attrs)
    new = f'<row r="{rownum}"{attrs}>' + "".join(existing[c] for c in cols) + "</row>"
    if m: return xml[:m.start()] + new + xml[m.end():]
    # insert in order
    for mm in re.finditer(r'<row r="(\d+)"', xml):
        if int(mm.group(1)) > rownum: return xml[:mm.start()] + new + xml[mm.start():]
    i = xml.index("</sheetData>"); return xml[:i] + new + xml[i:]

# ---------- styles: clone xfs with new number formats ----------
st = rd("xl/styles.xml")
cx = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', cx.group(2), re.S)
assert len(xfs) == int(cx.group(1))
added = []
def clone(i, numfmt):
    x = re.sub(r'numFmtId="\d+"', f'numFmtId="{numfmt}"', xfs[i], count=1)
    if "applyNumberFormat" not in x: x = x.replace("<xf ", '<xf applyNumberFormat="1" ', 1)
    added.append(x); return len(xfs) + len(added) - 1
S_NUM1 = clone(110, 167); S_NUM1B = clone(93, 167); S_TOT1 = clone(113, 167); S_PCT_HELP = clone(23, 9)
newcx = f'<cellXfs count="{len(xfs)+len(added)}">' + cx.group(2) + "".join(added) + "</cellXfs>"
st = st[:cx.start()] + newcx + st[cx.end():]
wr("xl/styles.xml", st)

DS = "'3. DS ỨNG VIÊN'!"
R1, R2 = 4, 1503
def rg(c): return f"{DS}${c}${R1}:${c}${R2}"
YR = "Dashboard!$M$3"
P = "'6. THAM SỐ'!"

# ---------- sheet8: THAM SỐ – new parameter B17 ----------
s8 = rd("xl/worksheets/sheet8.xml")
s8 = set_cells(s8, 17, {
    "A": tcell("A17", 6, "Tỷ trọng ghi nhận người tìm hồ sơ"),
    "B": ncell("B17", 8, "0.5"),
    "C": tcell("C17", 2, "1 hồ sơ = 1 suất ghi nhận. Người tìm hồ sơ nhận tỷ lệ này, phần còn lại chia đều cho người liên hệ (1 hoặc 2 người). Chỉ có 1 vai trò thì người đó nhận 100%."),
}, {"ht": "36", "customHeight": "1"})
wr("xl/worksheets/sheet8.xml", s8)

# ---------- sheet5: DS ỨNG VIÊN – roles + helper weights ----------
s5 = rd("xl/worksheets/sheet5.xml")
s5 = set_cells(s5, 2, {"V": tcell("V2", 128, "PHÂN CÔNG TUYỂN DỤNG"), **{c: ecell(f"{c}2", 128) for c in "WXYZ"}})
s5 = set_cells(s5, 3, {
    "V": tcell("V3", 27, "Người tìm hồ sơ"),
    "W": tcell("W3", 27, "Người liên hệ 1"),
    "X": tcell("X3", 27, "Người liên hệ 2 (nếu cùng liên hệ)"),
    "Y": tcell("Y3", 27, "Tỷ trọng – người tìm (tự tính)"),
    "Z": tcell("Z3", 27, "Tỷ trọng – mỗi người liên hệ (tự tính)"),
})
def rows_update(xml):
    out = []; pos = 0
    for m in re.finditer(r'<row r="(\d+)"([^>]*)>(.*?)</row>', xml, re.S):
        r = int(m.group(1))
        if R1 <= r <= R2:
            body = m.group(3)
            assert not re.search(r'<c r="[W-Z]%d"' % r, body)
            nW = f'(W{r}<>"")+(X{r}<>"")'
            add = (ecell(f"W{r}", 13) + ecell(f"X{r}", 13)
                   + fcell(f"Y{r}", S_PCT_HELP, f'IF(V{r}="",0,IF({nW}=0,1,{P}$B$17))')
                   + fcell(f"Z{r}", S_PCT_HELP, f'IF({nW}=0,0,IF(V{r}="",1,1-{P}$B$17)/({nW}))'))
            attrs = re.sub(r' spans="[^"]*"', "", m.group(2))
            out.append(xml[pos:m.start()] + f'<row r="{r}"{attrs}>' + body + add + "</row>")
            pos = m.end()
    out.append(xml[pos:]); return "".join(out)
s5 = rows_update(s5)
s5 = s5.replace('<dimension ref="A1:V1503"/>', '<dimension ref="A1:Z1503"/>')
s5 = re.sub(r'<col min="22" max="23"[^>]*/><col min="24" max="25"[^>]*/><col min="26" max="16384"([^>]*)/>',
            '<col min="22" max="24" width="20" style="122" customWidth="1"/><col min="25" max="26" width="12" style="122" customWidth="1"/><col min="27" max="16384"\\1/>', s5)
assert 'min="22" max="24"' in s5
s5 = s5.replace('<autoFilter ref="A3:U1503"/>', '<autoFilter ref="A3:Z1503"/>')
s5 = s5.replace('<mergeCells count="5">', '<mergeCells count="6"><mergeCell ref="V2:Z2"/>')
dv_list = (f'<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Nhân sự tuyển dụng" '
           f'error="Chọn tên trong danh sách (sheet 6. THAM SỐ, cột S)" sqref="V4:X1503"><formula1>{escape(P)}$S$4:$S$11</formula1></dataValidation>')
s5 = s5.replace('<dataValidations count="1">', '<dataValidations count="2">' + dv_list)
assert dv_list in s5
wr("xl/worksheets/sheet5.xml", s5)

# ---------- sheet10: HQ TEAM TD ----------
s10 = rd("xl/worksheets/sheet10.xml")
def wt(name): return f'(({rg("V")}={name})*{rg("Y")}+(({rg("W")}={name})+({rg("X")}={name}))*{rg("Z")})'
WT_NONE = f'(({rg("V")}="")*({rg("W")}="")*({rg("X")}=""))'
def metrics(r, w, guard):
    T, U = f"({rg('T')}={YR})", f"({rg('U')}={YR})"
    g = (lambda f: f'IF($A{r}="","",{f})') if guard else (lambda f: f)
    return {
        "B": fcell(f"B{r}", S_NUM1, g(f"SUMPRODUCT({T}*{w})")),
        "C": fcell(f"C{r}", S_NUM1, g(f'SUMPRODUCT({T}*({rg("G")}<>"")*{w})')),
        "D": fcell(f"D{r}", S_NUM1, g(f'SUMPRODUCT({T}*(({rg("L")}="Nhận")+({rg("L")}="Từ chối"))*{w})')),
        "E": fcell(f"E{r}", S_NUM1B, g(f"SUMPRODUCT({U}*{w})")),
        "F": fcell(f"F{r}", 116, g(f'IF(D{r}=0,0,SUMPRODUCT({T}*({rg("L")}="Nhận")*{w})/D{r})')),
        "G": fcell(f"G{r}", 111, g(f'IFERROR(SUMPRODUCT({U}*{w},{rg("S")})/SUMPRODUCT({U}*{w}*ISNUMBER({rg("S")})),0)')),
        "H": fcell(f"H{r}", S_NUM1, g(f'SUMPRODUCT({U}*({rg("O")}="Đã qua thử việc")*{w})')),
        "I": fcell(f"I{r}", S_NUM1, g(f'SUMPRODUCT({U}*({rg("O")}="Nghỉ trong thử việc")*{w})')),
        "J": fcell(f"J{r}", 116, g(f"IF(H{r}+I{r}=0,0,H{r}/(H{r}+I{r}))")),
        "K": fcell(f"K{r}", 116, g(f"IF(B{r}=0,0,E{r}/B{r})")),
    }
s10 = set_cells(s10, 36, {"A": tcell("A36", 278, "C.  HIỆU QUẢ THEO NHÂN SỰ – QUY ĐỔI THEO VAI TRÒ (cộng các dòng = kết quả cả team)")})
for k, r in enumerate(range(38, 46)):
    s10 = set_cells(s10, r, metrics(r, wt(f"$A{r}"), True))
s10 = set_cells(s10, 46, {"A": tcell("A46", 117, "Chưa phân công (trống cả 3 cột)"), **metrics(46, WT_NONE, False)})
s10 = set_cells(s10, 47, {c: fcell(f"{c}47", S_TOT1, f"SUM({c}38:{c}46)") for c in "BCDHI"})
note = ("Cách tính: mỗi hồ sơ là 1 suất ghi nhận, chia theo vai trò ở sheet 3 (Người tìm hồ sơ / Người liên hệ 1 / Người liên hệ 2). "
        "Người tìm nhận tỷ lệ ở '6. THAM SỐ' ô B17 (mặc định 50%), phần còn lại chia đều cho người liên hệ; chỉ có 1 vai trò thì người đó nhận 100%. "
        "Vì vậy số có thể lẻ (0,5) nhưng tổng các dòng luôn bằng kết quả cả team.")
s10 = set_cells(s10, 48, {"A": tcell("A48", 274, note)}, {"ht": "30", "customHeight": "1"})
s10 = set_cells(s10, 49, {}, {"ht": "30", "customHeight": "1"})
# Section D – participation counts
D0 = 51
s10 = set_cells(s10, D0, {"A": tcell(f"A{D0}", 278, "D.  MỨC ĐỘ THAM GIA THEO VAI TRÒ (đếm số hồ sơ – 1 hồ sơ có thể tính cho nhiều người)"),
                          **{c: ecell(f"{c}{D0}", 279) for c in "BCDEFGHIJKL"}}, {"ht": "24", "customHeight": "1"})
heads = ["NHÂN SỰ", "HỒ SƠ TỰ TÌM", "HỒ SƠ ĐƯỢC GIAO LIÊN HỆ", "TRONG ĐÓ LIÊN HỆ CÙNG NGƯỜI KHÁC", "LIÊN HỆ HỒ SƠ NGƯỜI KHÁC TÌM",
         "NHẬN VIỆC TỪ HỒ SƠ TỰ TÌM", "NHẬN VIỆC CÓ MÌNH LIÊN HỆ", "% TÌM → NHẬN VIỆC", "% LIÊN HỆ → NHẬN VIỆC"]
s10 = set_cells(s10, D0 + 1, {chr(65 + i): tcell(f"{chr(65+i)}{D0+1}", 91, h) for i, h in enumerate(heads)}, {"ht": "42", "customHeight": "1"})
for k in range(8):
    r = D0 + 2 + k; A = f"$A{r}"; g = lambda f: f'IF({A}="","",{f})'
    T, U, V, W, Xc = rg("T"), rg("U"), rg("V"), rg("W"), rg("X")
    s10 = set_cells(s10, r, {
        "A": scell(f"A{r}", 92, f'IF({P}S{4+k}="","",{P}S{4+k})'),
        "B": fcell(f"B{r}", 110, g(f"COUNTIFS({T},{YR},{V},{A})")),
        "C": fcell(f"C{r}", 110, g(f"COUNTIFS({T},{YR},{W},{A})+COUNTIFS({T},{YR},{Xc},{A})")),
        "D": fcell(f"D{r}", 110, g(f'COUNTIFS({T},{YR},{W},{A},{Xc},"<>")+COUNTIFS({T},{YR},{Xc},{A},{W},"<>")')),
        "E": fcell(f"E{r}", 110, g(f'SUMPRODUCT(({T}={YR})*(({W}={A})+({Xc}={A}))*({V}<>{A})*({V}<>""))')),
        "F": fcell(f"F{r}", 93, g(f"COUNTIFS({U},{YR},{V},{A})")),
        "G": fcell(f"G{r}", 93, g(f"COUNTIFS({U},{YR},{W},{A})+COUNTIFS({U},{YR},{Xc},{A})")),
        "H": fcell(f"H{r}", 116, g(f"IF(B{r}=0,0,F{r}/B{r})")),
        "I": fcell(f"I{r}", 116, g(f"IF(C{r}=0,0,G{r}/C{r})")),
    })
NR = D0 + 10
s10 = set_cells(s10, NR, {"A": tcell(f"A{NR}", 274, "Bảng D dùng để xem ai làm khâu nào (tìm nguồn hay liên hệ/chốt). Không cộng dọc bảng này vì 1 hồ sơ có thể được đếm cho 2–3 người; số dùng để đánh giá/so sánh là bảng C."),
                          **{c: ecell(f"{c}{NR}", 209) for c in "BCDEFGHIJKL"}}, {"ht": "30", "customHeight": "1"})
s10 = s10.replace('<dimension ref="A1:N49"/>', f'<dimension ref="A1:N{NR}"/>')
s10 = s10.replace('<mergeCells count="20">', f'<mergeCells count="22"><mergeCell ref="A{D0}:L{D0}"/><mergeCell ref="A{NR}:L{NR}"/>')
wr("xl/worksheets/sheet10.xml", s10)

# ---------- workbook: defined names, drop calcChain, force recalc ----------
wbx = rd("xl/workbook.xml")
wbx = wbx.replace("'3. DS ỨNG VIÊN'!$A$3:$U$1503", "'3. DS ỨNG VIÊN'!$A$3:$Z$1503")
wbx = wbx.replace("'5. HQ TEAM TD'!$A$1:$V$49", f"'5. HQ TEAM TD'!$A$1:$V${NR}")
if "<calcPr" in wbx:
    wbx = re.sub(r'<calcPr([^>]*?)/>', lambda m: '<calcPr' + re.sub(r' fullCalcOnLoad="\w+"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wbx)
else:
    wbx = wbx.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
wr("xl/workbook.xml", wbx)
os.remove(os.path.join(X, "xl/calcChain.xml"))
rels = rd("xl/_rels/workbook.xml.rels")
rels = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", rels); wr("xl/_rels/workbook.xml.rels", rels)
ct = rd("[Content_Types].xml")
ct = re.sub(r'<Override [^>]*calcChain[^>]*/>', "", ct); wr("[Content_Types].xml", ct)

# ---------- zip (keep original order) ----------
names = zipfile.ZipFile(SRC).namelist()
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    for n in names:
        if n == "xl/calcChain.xml": continue
        z.write(os.path.join(X, n), n)
shutil.rmtree(X)
print("ok", S_NUM1, S_NUM1B, S_TOT1, S_PCT_HELP)
