import sys
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
src, out = sys.argv[1:3]
wb = load_workbook(src)
nc, th = wb["NCTD"], wb["TH"]
F = "Times New Roman"
def font(**k): return Font(name=F, **k)
thin = Side(style="thin", color="A6A6A6"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
INP = PatternFill("solid", fgColor="FFF9DB"); CAL = PatternFill("solid", fgColor="F2F2F2")
NEW = PatternFill("solid", fgColor="548235")  # green header = phần thực tuyển
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
INT = '#,##0;(#,##0);"-"'; PCT = '0%;-0%;"-"'
def style_like(dst, srccell):
    dst.font = copy(srccell.font); dst.fill = copy(srccell.fill); dst.border = copy(srccell.border)
    dst.alignment = copy(srccell.alignment); dst.number_format = srccell.number_format

S, E, T = 6, 25, 26          # NCTD data rows / total row
months = [nc.cell(row=4, column=c).value for c in range(9, 22)]  # I..U

# ---------------- Sheet Thực tuyển ----------------
tt = wb.create_sheet("Thực tuyển")
LS, LE = 6, 205
tt.merge_cells("A1:H1"); tt["A1"] = "THEO DÕI THỰC TUYỂN NĂM 2027"
tt["A1"].font = font(size=18, bold=True, color="1F4E78"); tt["A1"].alignment = C; tt.row_dimensions[1].height = 30
tt["A2"] = "Ngày theo dõi:"; tt["A2"].font = font(bold=True); tt.merge_cells("A2:B2")
tt["C2"] = "=TODAY()"; tt["C2"].number_format = "dd/mm/yyyy"; tt["C2"].font = font(bold=True, color="0000FF"); tt["C2"].fill = INP; tt["C2"].border = B
tt["C2"].comment = Comment("Mặc định = hôm nay. Có thể gõ đè 1 ngày cố định (vd 31/03/2027) để xem tình trạng tại thời điểm đó.", "HR")
tt["D2"] = "Mỗi người nhận việc nhập 1 dòng. Dự án + Vị trí phải gõ/chọn ĐÚNG như sheet NCTD để được tính."
tt["D2"].font = font(italic=True, size=9, color="595959")
hdr = [("STT",5),("Ngày nhận việc",13),("Tháng",10),("Dự án",10),("Vị trí tuyển dụng",30),("Họ và tên",24),("Nguồn tuyển",18),("Ghi chú",34)]
for i,(h,w) in enumerate(hdr,1):
    c = tt.cell(row=5, column=i, value=h); c.font = font(bold=True, color="FFFFFF", size=10); c.fill = NEW; c.alignment = C; c.border = B
    tt.column_dimensions[L(i)].width = w
tt.row_dimensions[5].height = 30
for r in range(LS, LE+1):
    for i in range(1, 9):
        c = tt.cell(row=r, column=i); c.border = B
        calc = i in (1, 3)
        c.font = font(size=10, color="000000" if calc else "0000FF"); c.fill = CAL if calc else INP
        c.alignment = LW if i in (5, 6, 8) else C
    tt[f"A{r}"] = f'=IF(OR(E{r}="",B{r}=""),"",COUNT($B${LS}:B{r}))'
    tt[f"C{r}"] = f'=IF(B{r}="","",DATE(YEAR(B{r}),MONTH(B{r}),1))'
    tt[f"B{r}"].number_format = "dd/mm/yyyy"; tt[f"C{r}"].number_format = "mm/yyyy"
tt.freeze_panes = f"A{LS}"; tt.auto_filter.ref = f"A5:H{LE}"
projects = []
for r in range(S, E+1):
    p = nc[f"B{r}"].value
    if p and p not in projects: projects.append(p)
dvp = DataValidation(type="list", formula1='"' + ",".join(projects) + '"', allow_blank=True, showErrorMessage=True,
                     errorTitle="Dự án", error="Chọn dự án có trong sheet NCTD")
dvv = DataValidation(type="list", formula1="TH!$B$6:$B$16", allow_blank=True, showErrorMessage=True,
                     errorTitle="Vị trí", error="Chọn vị trí có trong danh sách (sheet TH)")
dvd = DataValidation(type="date", operator="between", formula1="DATE(2026,1,1)", formula2="DATE(2028,12,31)", showErrorMessage=True, error="Nhập ngày hợp lệ (dd/mm/yyyy)")
dvs = DataValidation(type="list", formula1='"Nội bộ,Website tuyển dụng,Mạng xã hội,Giới thiệu,Headhunter,Trường học/Hội chợ việc làm"', allow_blank=True)
for d, rg in ((dvp, f"D{LS}:D{LE}"), (dvv, f"E{LS}:E{LE}"), (dvd, f"B{LS}:B{LE}"), (dvs, f"G{LS}:G{LE}")):
    tt.add_data_validation(d); d.add(rg)
TT = "'Thực tuyển'!"
def TR(c): return f"{TT}${c}${LS}:${c}${LE}"
DATE_REF = f"{TT}$C$2"

# ---------------- NCTD: fixes + new columns ----------------
for r in range(S, E+1):
    nc[f"A{r}"] = f'=IF(D{r}="","",ROW()-{S-1})'
    nc[f"V{r}"] = f'=IF(D{r}="","",SUM(I{r}:U{r}))'
    nc[f"W{r}"] = f'=IF(D{r}="","",IFERROR(INDEX($I$4:$U$4,MATCH(TRUE,INDEX(I{r}:U{r}>0,0),0)),"Chưa xác định"))'
    for col in "AVW":                      # rows that lacked formulas get same style as row above
        if r > S and nc[f"{col}{r}"].font.name != nc[f"{col}{S}"].font.name:
            style_like(nc[f"{col}{r}"], nc[f"{col}{S}"])
newc = [("Z","Đã tuyển (thực tế)",9),("AA","Còn phải tuyển",9),("AB","% hoàn thành",9),("AC","KH lũy kế đến ngày theo dõi",11),("AD","Tình trạng",13)]
nc.merge_cells("Z3:AD3"); 
for col, name, w in newc:
    nc.merge_cells(f"{col}4:{col}4") if False else None
hdr_src = nc["V3"]
for col, name, w in newc:
    c = nc[f"{col}4"]; c.value = name; style_like(c, hdr_src); c.fill = NEW; c.font = font(bold=True, size=10, color="FFFFFF"); c.alignment = C
    nc.column_dimensions[col].width = w
c = nc["Z3"]; c.value = "THỰC TUYỂN (tự động từ sheet 'Thực tuyển')"; style_like(c, hdr_src); c.fill = NEW; c.font = font(bold=True, size=10, color="FFFFFF"); c.alignment = C
for col in ("AA","AB","AC","AD"): nc[f"{col}3"].border = B; nc[f"{col}3"].fill = NEW
mh = "$I$4:$U$4"
for r in range(S, E+1):
    nc[f"Z{r}"]  = f'=IF(D{r}="","",COUNTIFS({TR("D")},B{r},{TR("E")},D{r},{TR("B")},"<>"))'
    nc[f"AA{r}"] = f'=IF(D{r}="","",MAX(V{r}-Z{r},0))'
    nc[f"AB{r}"] = f'=IF(OR(D{r}="",N(V{r})=0),"",Z{r}/V{r})'
    nc[f"AC{r}"] = f'=IF(D{r}="","",SUMPRODUCT((DATE(RIGHT({mh},4),LEFT({mh},2),1)<={DATE_REF})*I{r}:U{r}))'
    nc[f"AD{r}"] = (f'=IF(D{r}="","",IF(N(V{r})=0,IF(Z{r}>0,"Ngoài kế hoạch","Không có KH"),'
                    f'IF(Z{r}>=V{r},"Đã đủ",IF(Z{r}<AC{r},"Trễ hạn",IF(Z{r}>0,"Đang tuyển","Chưa đến hạn")))))')
    for col, fmt in (("Z",INT),("AA",INT),("AB",PCT),("AC",INT),("AD","General")):
        c = nc[f"{col}{r}"]; style_like(c, nc[f"V{S}"]); c.number_format = fmt; c.alignment = C
        c.font = font(size=10, bold=(col in ("Z","AD")), color="000000")
for col in ("Z","AA","AC"):
    c = nc[f"{col}{T}"]; c.value = f"=SUM({col}{S}:{col}{E})"; style_like(c, nc[f"V{T}"])
c = nc[f"AB{T}"]; c.value = f'=IF(N(V{T})=0,"",Z{T}/V{T})'; style_like(c, nc[f"V{T}"]); c.number_format = PCT
style_like(nc[f"AD{T}"], nc[f"V{T}"])
rng = f"AD{S}:AD{E}"
for txt, color in (("Trễ hạn","F8CBAD"),("Đã đủ","C6EFCE"),("Đang tuyển","FFEB9C"),("Ngoài kế hoạch","BDD7EE")):
    nc.conditional_formatting.add(rng, FormulaRule(formula=[f'$AD{S}="{txt}"'], fill=PatternFill("solid", fgColor=color)))
nc.auto_filter.ref = f"A5:AD{T}"

# ---------------- TH: fixes + new columns + plan vs actual ----------------
TS, TE, TT_ = 6, 16, 17
for r in range(TS, TE+1):
    if th[f"B{r}"].value is not None or th[f"A{r}"].value is not None:
        th[f"A{r}"] = f'=IF(B{r}="","",ROW()-{TS-1})'
th["W17"] = None
NC = "NCTD!"
def NR(c): return f"{NC}${c}${S}:${c}${E}"
tnew = [("X","Đã tuyển (thực tế)"),("Y","Còn phải tuyển"),("Z","% hoàn thành")]
th.merge_cells("X3:Z3"); c = th["X3"]; c.value = "THỰC TUYỂN"; style_like(c, th["J4"]); c.fill = NEW; c.font = font(bold=True, size=10, color="FFFFFF")
for col in ("Y","Z"): th[f"{col}3"].border = B; th[f"{col}3"].fill = NEW
for col, name in tnew:
    c = th[f"{col}4"]; c.value = name; style_like(c, th["J4"]); c.fill = NEW; c.font = font(bold=True, size=9, color="FFFFFF"); c.alignment = C
    th.column_dimensions[col].width = 10
for r in range(TS, TE+1):
    has = th[f"B{r}"].value is not None
    for col in ("X","Y","Z"):
        c = th[f"{col}{r}"]; style_like(c, th[f"V{r}"] if th[f"V{r}"].has_style else th[f"V{TS}"]); c.alignment = C
    if has:
        th[f"X{r}"] = f"=SUMIFS({NR('Z')},{NR('D')},$B{r})"
        th[f"Y{r}"] = f"=SUMIFS({NR('AA')},{NR('D')},$B{r})"
        th[f"Z{r}"] = f'=IF(N(I{r})=0,"",X{r}/I{r})'
    th[f"Z{r}"].number_format = PCT
for col in ("X","Y"):
    c = th[f"{col}{TT_}"]; c.value = f"=SUM({col}{TS}:{col}{TE})"; style_like(c, th[f"V{TT_}"])
c = th[f"Z{TT_}"]; c.value = f'=IF(N(I{TT_})=0,"",X{TT_}/I{TT_})'; style_like(c, th[f"V{TT_}"]); c.number_format = PCT
th.auto_filter.ref = f"A5:Z{TT_}"

# plan vs actual by month (columns J..V align with month headers)
R0 = 22
th.cell(row=R0, column=2, value="KẾ HOẠCH vs THỰC TẾ THEO THÁNG").font = font(bold=True, size=12, color="1F4E78")
th.cell(row=R0+1, column=2, value="Chỉ tiêu"); 
for j, m in enumerate(months):
    th.cell(row=R0+1, column=10+j, value=m)
th.cell(row=R0+1, column=9, value="Cả năm")
for i in [2] + list(range(9, 23)):
    c = th.cell(row=R0+1, column=i); c.font = font(bold=True, size=9, color="FFFFFF"); c.fill = NEW; c.alignment = C; c.border = B
th.merge_cells(start_row=R0+1, start_column=2, end_row=R0+1, end_column=8)
labels = ["Kế hoạch tuyển", "Thực tuyển", "Chênh lệch (TT − KH)", "KH lũy kế", "TT lũy kế", "% hoàn thành lũy kế"]
for k, lab in enumerate(labels):
    r = R0 + 2 + k
    th.cell(row=r, column=2, value=lab); th.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
    for j in range(len(months)):
        col = 10 + j; cl = L(col); ncol = L(9 + j); hdrc = f"{cl}${R0+1}"
        d0 = f"DATE(RIGHT({hdrc},4),LEFT({hdrc},2),1)"
        if k == 0: f = f"=NCTD!{ncol}{T}"
        elif k == 1: f = f'=COUNTIFS({TR("B")},">="&{d0},{TR("B")},"<"&EDATE({d0},1))'
        elif k == 2: f = f"={cl}{R0+3}-{cl}{R0+2}"
        elif k == 3: f = f"=SUM($J{R0+2}:{cl}{R0+2})"
        elif k == 4: f = f"=SUM($J{R0+3}:{cl}{R0+3})"
        else: f = f'=IF(N({cl}{R0+5})=0,"",{cl}{R0+6}/{cl}{R0+5})'
        c = th.cell(row=r, column=col, value=f); c.number_format = PCT if k == 5 else INT
    if k in (0, 1, 2):
        th.cell(row=r, column=9, value=f"=SUM(J{r}:V{r})").number_format = INT
    elif k == 5:
        th.cell(row=r, column=9, value=f'=IF(N(I{R0+2})=0,"",I{R0+3}/I{R0+2})').number_format = PCT
    for i in [2] + list(range(9, 23)):
        c = th.cell(row=r, column=i); c.border = B; c.alignment = C if i > 2 else LW
        c.font = font(size=10, bold=(k in (1, 5)))
th.cell(row=R0+9, column=2, value="Thực tuyển tính theo Ngày nhận việc ở sheet 'Thực tuyển'. Người nhận việc trước 12/2026 hoặc sau 12/2027 không nằm trong bảng tháng.").font = font(italic=True, size=9, color="595959")
th.conditional_formatting.add(f"J{R0+4}:V{R0+4}", FormulaRule(formula=[f"J{R0+4}<0"], font=Font(color="C00000", bold=True)))

wb.move_sheet("Thực tuyển", offset=0)
wb.save(out)
print("projects", projects)
