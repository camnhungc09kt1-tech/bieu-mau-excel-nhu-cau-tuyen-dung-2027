import sys, re, zipfile
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter as L
src, out, logo = sys.argv[1:4]

# capture x14 list validations before openpyxl drops them
xml = zipfile.ZipFile(src).read("xl/worksheets/sheet1.xml").decode()
x14 = re.findall(r'<x14:dataValidation [^>]*>.*?<xm:f>(.*?)</xm:f>.*?<xm:sqref>(.*?)</xm:sqref>', xml, re.S)

wb = load_workbook(src)
ws = wb["Nhu cầu tuyển dụng 2027"]
for f, sq in x14:
    d = DataValidation(type="list", formula1=f.replace("&amp;","&"), allow_blank=True, showErrorMessage=True,
                       errorTitle="Giá trị không hợp lệ", error="Vui lòng chọn trong danh sách (sửa ở sheet Danh mục).")
    ws.add_data_validation(d); d.add(sq)

# restore row formulas in data area (rows 5-59) where they were lost / shifted
S, E = 5, 59
for r in range(S, E + 1):
    ws[f"A{r}"] = f'=IF(D{r}="","",ROW()-{S-1})'
    ws[f"H{r}"] = f'=IF(D{r}="","",F{r}-G{r})'
    ws[f"V{r}"] = f'=IF(D{r}="","",SUM(I{r}:U{r}))'
    ws[f"W{r}"] = f'=IF(D{r}="","",IFERROR(INDEX($I$4:$U$4,MATCH(TRUE,INDEX(I{r}:U{r}>0,0),0)),"Chưa xác định"))'

# ---------- new sheet ----------
F = "Arial"
def font(**k): return Font(name=F, **k)
thin = Side(style="thin", color="A6A6A6"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR = PatternFill("solid", fgColor="1F4E78"); HDR2 = PatternFill("solid", fgColor="2E75B6")
SUB = PatternFill("solid", fgColor="D9E1F2"); CAL = PatternFill("solid", fgColor="F2F2F2")
C = Alignment(horizontal="center", vertical="center", wrap_text=True)
LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
INT = '#,##0;(#,##0);"-"'

positions, levels, projects = [], {}, []
for r in range(S, E + 1):
    p, d, e = ws[f"B{r}"].value, ws[f"D{r}"].value, ws[f"E{r}"].value
    if d and d not in positions: positions.append(d); levels[d] = e
    if p and p not in projects: projects.append(p)
months = [ws.cell(row=4, column=c).value for c in range(9, 22)]  # I..U

th = wb.create_sheet("Tổng hợp theo vị trí", 1)
M = "'Nhu cầu tuyển dụng 2027'!"
def R(c): return f"{M}${c}${S}:${c}${E}"
cols = ["STT", "Vị trí tuyển dụng", "Cấp bậc", "Định biên (ĐB)", "Hiện có (HC)", "Thiếu so với ĐB"] \
     + [f"Cần tuyển {p}" for p in projects] + ["Tổng SL cần tuyển"] + months + ["Tháng cần sớm nhất"]
N = len(cols)
th.merge_cells(start_row=1, start_column=1, end_row=1, end_column=N)
th["A1"] = "TỔNG HỢP NHU CẦU TUYỂN DỤNG 2027 THEO VỊ TRÍ"
th["A1"].font = Font(name="Times New Roman", size=16, bold=True, color="1F4E78"); th["A1"].alignment = C
th.row_dimensions[1].height = 30
th["A2"] = "Tự động lấy số liệu từ sheet 'Nhu cầu tuyển dụng 2027' (cộng tất cả dự án có cùng tên vị trí)."
th["A2"].font = font(italic=True, size=9, color="595959")

H1, H2 = 4, 5
pj0 = 7; tot = pj0 + len(projects); m0 = tot + 1; m1 = m0 + len(months) - 1; early = m1 + 1
for i, name in enumerate(cols, 1):
    if pj0 <= i < tot or m0 <= i <= m1:
        th.cell(row=H2, column=i, value=name.replace("Cần tuyển ", "") if i < tot else name)
    else:
        th.merge_cells(start_row=H1, start_column=i, end_row=H2, end_column=i); th.cell(row=H1, column=i, value=name)
th.merge_cells(start_row=H1, start_column=pj0, end_row=H1, end_column=tot - 1); th.cell(row=H1, column=pj0, value="Cần tuyển theo dự án")
th.merge_cells(start_row=H1, start_column=m0, end_row=H1, end_column=m1); th.cell(row=H1, column=m0, value="Số lượng cần tuyển theo tháng")
for r in (H1, H2):
    for i in range(1, N + 1):
        c = th.cell(row=r, column=i); c.font = font(bold=True, color="FFFFFF", size=9)
        c.fill = HDR2 if (pj0 <= i < tot or m0 <= i <= m1) else HDR; c.alignment = C; c.border = B
th.row_dimensions[H1].height = 24; th.row_dimensions[H2].height = 30

r0 = H2 + 1
for k, pos in enumerate(positions):
    r = r0 + k
    th.cell(row=r, column=1, value=f'=IF(B{r}="","",ROW()-{r0-1})')
    th.cell(row=r, column=2, value=pos)
    th.cell(row=r, column=3, value=levels[pos])
    for i, c in ((4, "F"), (5, "G"), (6, "H")):
        th.cell(row=r, column=i, value=f"=SUMIFS({R(c)},{R('D')},$B{r})")
    for j, p in enumerate(projects):
        th.cell(row=r, column=pj0 + j, value=f"=SUMIFS({R('V')},{R('D')},$B{r},{R('B')},{L(pj0+j)}${H2})")
    th.cell(row=r, column=tot, value=f"=SUM({L(m0)}{r}:{L(m1)}{r})")
    for j in range(len(months)):
        mc = L(9 + j)
        th.cell(row=r, column=m0 + j, value=f"=SUMIFS({R(mc)},{R('D')},$B{r})")
    th.cell(row=r, column=early, value=f'=IFERROR(INDEX(${L(m0)}${H2}:${L(m1)}${H2},MATCH(TRUE,INDEX({L(m0)}{r}:{L(m1)}{r}>0,0),0)),"Chưa xác định")')
    for i in range(1, N + 1):
        c = th.cell(row=r, column=i); c.border = B; c.font = font(size=10); c.alignment = LW if i == 2 else C
        if i >= 4 and i != early: c.number_format = INT
    th.row_dimensions[r].height = 22
t = r0 + len(positions)
th.merge_cells(start_row=t, start_column=1, end_row=t, end_column=3); th.cell(row=t, column=1, value="TỔNG CỘNG")
for i in range(4, early):
    th.cell(row=t, column=i, value=f"=SUM({L(i)}{r0}:{L(i)}{t-1})").number_format = INT
for i in range(1, N + 1):
    c = th.cell(row=t, column=i); c.font = font(bold=True); c.fill = SUB; c.border = B; c.alignment = C
# check vs main sheet
ck = t + 2
th.cell(row=ck, column=2, value="Kiểm tra: tổng cần tuyển ở sheet chính").font = font(italic=True, size=9)
th.cell(row=ck, column=tot, value=f"={M}V{E+1}").number_format = INT
th.cell(row=ck, column=early, value=f'=IF({L(tot)}{ck}={L(tot)}{t},"Khớp","LỆCH – có vị trí chưa có trong bảng này")')
for i in (tot, early): th.cell(row=ck, column=i).font = font(italic=True, size=9, bold=True)
th.cell(row=ck + 1, column=2, value="Thêm vị trí mới ở sheet chính → chèn thêm 1 dòng ở bảng này (trước dòng TỔNG CỘNG), gõ đúng tên vị trí và copy công thức dòng trên.").font = font(italic=True, size=9, color="595959")

widths = {1: 5, 2: 30, 3: 13, 4: 10, 5: 10, 6: 10, tot: 11, early: 12}
for i in range(1, N + 1): th.column_dimensions[L(i)].width = widths.get(i, 8 if pj0 <= i < tot else 7.5)
th.freeze_panes = f"D{r0}"
th.page_setup.orientation = "landscape"; th.page_setup.fitToWidth = 1; th.page_setup.fitToHeight = 0
th.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 1
wb.save(out)
print(len(positions), positions, projects)
