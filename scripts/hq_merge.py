import re, sys, os, shutil, zipfile
from xml.sax.saxutils import escape
SRC, OUT = sys.argv[1], sys.argv[2]
z = zipfile.ZipFile(SRC); names = z.namelist(); data = {n: z.read(n) for n in names}
s = data["xl/worksheets/sheet10.xml"].decode("utf-8")
def colnum(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
def fcell(ref, st, f): return f'<c r="{ref}" s="{st}"><f>{escape(f)}</f></c>'
def scell(ref, st, f): return f'<c r="{ref}" s="{st}" t="str"><f>{escape(f)}</f></c>'
def tcell(ref, st, t): return f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{escape(t)}</t></is></c>'
def ecell(ref, st): return f'<c r="{ref}" s="{st}"/>'
def put_row(xml, r, cells, attrs=' x14ac:dyDescent="0.25"'):
    new = f'<row r="{r}"{attrs}>' + "".join(cells[c] for c in sorted(cells, key=colnum)) + "</row>"
    m = re.search(r'<row r="%d"[^>]*?(?:/>|>.*?</row>)' % r, xml, re.S)
    if m: return xml[:m.start()] + new + xml[m.end():]
    for mm in re.finditer(r'<row r="(\d+)"', xml):
        if int(mm.group(1)) > r: return xml[:mm.start()] + new + xml[mm.start():]
    i = xml.index("</sheetData>"); return xml[:i] + new + xml[i:]
def drop_row(xml, r): return re.sub(r'<row r="%d"[^>]*?(?:/>|>.*?</row>)' % r, "", xml, flags=re.S)

S_NUM1, S_NUM1B, S_TOT1 = 284, 285, 286
DS = "'3. DS ỨNG VIÊN'!"; YR = "Dashboard!$M$3"; P = "'6. THAM SỐ'!"
def rg(c): return f"{DS}${c}$4:${c}$1503"
def wt(n): return f'(({rg("V")}={n})*{rg("Y")}+(({rg("W")}={n})+({rg("X")}={n}))*{rg("Z")})'
WT_NONE = f'(({rg("V")}="")*({rg("W")}="")*({rg("X")}=""))'
T, U = f"({rg('T')}={YR})", f"({rg('U')}={YR})"
COLS = "ABCDEFGHIJKLM"

def row_cells(r, w, guard, name_cell):
    g = (lambda f: f'IF($A{r}="","",{f})') if guard else (lambda f: f)
    A = f"$A{r}"
    c = {"A": name_cell}
    if guard:
        c["B"] = fcell(f"B{r}", 110, g(f"COUNTIFS({rg('T')},{YR},{rg('V')},{A})"))
        c["C"] = fcell(f"C{r}", 110, g(f"COUNTIFS({rg('T')},{YR},{rg('W')},{A})+COUNTIFS({rg('T')},{YR},{rg('X')},{A})"))
    else:
        c["B"] = tcell(f"B{r}", 110, "–"); c["C"] = tcell(f"C{r}", 110, "–")
    c["D"] = fcell(f"D{r}", S_NUM1, g(f"SUMPRODUCT({T}*{w})"))
    c["E"] = fcell(f"E{r}", S_NUM1, g(f'SUMPRODUCT({T}*({rg("G")}<>"")*{w})'))
    c["F"] = fcell(f"F{r}", S_NUM1, g(f'SUMPRODUCT({T}*(({rg("L")}="Nhận")+({rg("L")}="Từ chối"))*{w})'))
    c["G"] = fcell(f"G{r}", S_NUM1B, g(f"SUMPRODUCT({U}*{w})"))
    c["H"] = fcell(f"H{r}", 116, g(f'IF(F{r}=0,0,SUMPRODUCT({T}*({rg("L")}="Nhận")*{w})/F{r})'))
    c["I"] = fcell(f"I{r}", 111, g(f'IFERROR(SUMPRODUCT({U}*{w},{rg("S")})/SUMPRODUCT({U}*{w}*ISNUMBER({rg("S")})),0)'))
    c["J"] = fcell(f"J{r}", S_NUM1, g(f'SUMPRODUCT({U}*({rg("O")}="Đã qua thử việc")*{w})'))
    c["K"] = fcell(f"K{r}", S_NUM1, g(f'SUMPRODUCT({U}*({rg("O")}="Nghỉ trong thử việc")*{w})'))
    c["L"] = fcell(f"L{r}", 116, g(f"IF(J{r}+K{r}=0,0,J{r}/(J{r}+K{r}))"))
    c["M"] = fcell(f"M{r}", 116, g(f"IF(D{r}=0,0,G{r}/D{r})"))
    return c

s = put_row(s, 36, {"A": tcell("A36", 278, "C.  HIỆU QUẢ THEO NHÂN SỰ TUYỂN DỤNG"), **{c: ecell(f"{c}36", 279) for c in COLS[1:]}},
            ' ht="24" customHeight="1" x14ac:dyDescent="0.25"')
heads = ["NHÂN SỰ", "HỒ SƠ TỰ TÌM", "HỒ SƠ ĐƯỢC GIAO LIÊN HỆ", "HỒ SƠ (QUY ĐỔI)", "ĐÃ PV", "OFFER", "NHẬN VIỆC",
         "OFFER ACCEPTANCE", "TTF BQ (NGÀY)", "QUA THỬ VIỆC", "NGHỈ THỬ VIỆC", "% QUA THỬ VIỆC", "HỒ SƠ → NHẬN VIỆC"]
s = put_row(s, 37, {COLS[i]: tcell(f"{COLS[i]}37", 91, h) for i, h in enumerate(heads)}, ' ht="42" customHeight="1" x14ac:dyDescent="0.25"')
for k, r in enumerate(range(38, 46)):
    s = put_row(s, r, row_cells(r, wt(f"$A{r}"), True, scell(f"A{r}", 92, f'IF({P}S{4+k}="","",{P}S{4+k})')))
s = put_row(s, 46, row_cells(46, WT_NONE, False, tcell("A46", 117, "Chưa phân công (trống cả 3 cột)")))
tot = {"A": tcell("A47", 112, "TỔNG")}
for c in "BCDEFGJK": tot[c] = fcell(f"{c}47", 113 if c in "BC" else S_TOT1, f"SUM({c}38:{c}45)" if c in "BC" else f"SUM({c}38:{c}46)")
tot["H"] = fcell("H47", 114, "B11"); tot["I"] = fcell("I47", 115, "B13")
tot["L"] = fcell("L47", 114, "IF(J47+K47=0,0,J47/(J47+K47))"); tot["M"] = fcell("M47", 114, "IF(D47=0,0,G47/D47)")
s = put_row(s, 47, tot)
note = ("Cột B–C đếm số hồ sơ thật mỗi người tham gia (1 hồ sơ 2 người cùng liên hệ thì đếm cho cả 2). "
        "Cột D–M là kết quả QUY ĐỔI: mỗi hồ sơ = 1 suất, người tìm nhận tỷ lệ ở '6. THAM SỐ' ô B17 (mặc định 50%), phần còn lại chia đều cho người liên hệ; "
        "chỉ 1 vai trò thì người đó nhận 100%. Số có thể lẻ (0,5) nhưng cộng các dòng luôn bằng kết quả cả team.")
s = put_row(s, 48, {"A": tcell("A48", 274, note), **{c: ecell(f"{c}48", 209) for c in COLS[1:]}}, ' ht="30" customHeight="1" x14ac:dyDescent="0.25"')
s = put_row(s, 49, {c: ecell(f"{c}49", 209) for c in COLS}, ' ht="30" customHeight="1" x14ac:dyDescent="0.25"')
for r in range(50, 63): s = drop_row(s, r)
mc = re.search(r'<mergeCells count="\d+">(.*?)</mergeCells>', s, re.S)
refs = [x for x in re.findall(r'<mergeCell ref="([^"]+)"/>', mc.group(1)) if x not in ("A51:L51", "A61:L61")]
refs = ["A36:M36" if x == "A36:L36" else "A48:M49" if x == "A48:L49" else x for x in refs]
s = s[:mc.start()] + f'<mergeCells count="{len(refs)}">' + "".join(f'<mergeCell ref="{x}"/>' for x in refs) + "</mergeCells>" + s[mc.end():]
s = re.sub(r'<dimension ref="[^"]+"/>', '<dimension ref="A1:N49"/>', s)
s, n = re.subn(r'<col min="12" max="12" [^>]*/><col min="13" max="13" [^>]*/>', '<col min="12" max="13" width="13" style="125" customWidth="1"/>', s)
assert n == 1
data["xl/worksheets/sheet10.xml"] = s.encode("utf-8")
wbx = data["xl/workbook.xml"].decode("utf-8")
wbx = re.sub(r"'5\. HQ TEAM TD'!\$A\$1:\$V\$\d+", "'5. HQ TEAM TD'!$A$1:$V$49", wbx); data["xl/workbook.xml"] = wbx.encode("utf-8")
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zo:
    for n in names: zo.writestr(n, data[n])
print("ok")
