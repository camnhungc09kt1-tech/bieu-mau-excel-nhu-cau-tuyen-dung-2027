from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

F="Arial"
def font(**k): return Font(name=F, **k)
thin=Side(style="thin",color="A6A6A6"); B=Border(left=thin,right=thin,top=thin,bottom=thin)
HDR=PatternFill("solid",fgColor="1F4E78"); SUB=PatternFill("solid",fgColor="D9E1F2")
INP=PatternFill("solid",fgColor="FFF9DB"); CAL=PatternFill("solid",fgColor="F2F2F2")
EX=PatternFill("solid",fgColor="E2EFDA")
C=Alignment(horizontal="center",vertical="center",wrap_text=True)
LW=Alignment(horizontal="left",vertical="center",wrap_text=True)
MONEY='#,##0;(#,##0);"-"'; INT='#,##0;(#,##0);"-"'

wb=Workbook()
# ---------- Danh mục ----------
dm=wb.active; dm.title="Danh mục"
lists={
 "Phòng ban":["Ban Giám đốc","Hành chính - Nhân sự","Kế toán - Tài chính","Kinh doanh","Marketing","Công nghệ thông tin","Sản xuất","Kho vận - Logistics","Chăm sóc khách hàng","Mua hàng"],
 "Cấp bậc":["Thực tập sinh","Nhân viên","Chuyên viên","Trưởng nhóm","Phó phòng","Trưởng phòng","Giám đốc"],
 "Lý do tuyển":["Thay thế nghỉ việc","Mở rộng quy mô","Vị trí mới","Dự án ngắn hạn","Thay thế nghỉ thai sản/ốm dài hạn"],
 "Hình thức":["Toàn thời gian","Bán thời gian","Thời vụ","Thực tập","Cộng tác viên"],
 "Trình độ":["THPT","Trung cấp","Cao đẳng","Đại học","Thạc sĩ","Tiến sĩ","Không yêu cầu"],
 "Ưu tiên":["Cao","Trung bình","Thấp"],
 "Nguồn tuyển":["Nội bộ","Website tuyển dụng","Mạng xã hội","Giới thiệu","Headhunter","Hội chợ việc làm/Trường học"],
}
dm["A1"]="DANH MỤC LỰA CHỌN (có thể sửa / bổ sung - danh sách sổ xuống sẽ cập nhật theo)"; dm["A1"].font=font(bold=True,size=12,color="1F4E78")
ranges={}
for i,(k,v) in enumerate(lists.items(),1):
    c=dm.cell(row=3,column=i,value=k); c.font=font(bold=True,color="FFFFFF"); c.fill=HDR; c.alignment=C; c.border=B
    for j in range(20):
        cell=dm.cell(row=4+j,column=i,value=v[j] if j<len(v) else None); cell.font=font(); cell.border=B
        cell.fill=INP
    ranges[k]=f"'Danh mục'!${L(i)}$4:${L(i)}$23"
    dm.column_dimensions[L(i)].width=30

# ---------- Nhu cầu ----------
ws=wb.create_sheet("Nhu cầu tuyển dụng 2027",0)
cols=[("STT",6),("Phòng ban",22),("Vị trí tuyển dụng",26),("Cấp bậc",14),("Nhân sự hiện có",11),("Định biên 2027",11),
("Q1",7),("Q2",7),("Q3",7),("Q4",7),("Tổng SL cần tuyển",11),("Lý do tuyển dụng",22),("Hình thức làm việc",16),
("Trình độ",13),("Chuyên ngành",20),("Kinh nghiệm (năm)",11),("Kỹ năng / yêu cầu chính",36),
("Lương từ (VNĐ/tháng)",15),("Lương đến (VNĐ/tháng)",15),("Chi phí lương dự kiến/năm (VNĐ)",18),
("Ngân sách tuyển dụng (VNĐ)",16),("Ngày cần nhân sự",13),("Nguồn tuyển ưu tiên",18),("Mức ưu tiên",11),("Người đề xuất",18),("Ghi chú",24)]
N=len(cols); last=L(N)
ws.merge_cells(f"A1:{last}1"); ws["A1"]="BIỂU MẪU NHU CẦU TUYỂN DỤNG NĂM 2027"
ws["A1"].font=font(bold=True,size=16,color="1F4E78"); ws["A1"].alignment=C; ws.row_dimensions[1].height=30
info=[("Tên công ty:","C2"),("Phòng ban đề xuất:","C3"),("Người lập:","C4")]
info2=[("Ngày lập:","M2"),("Mã biểu mẫu:","M3"),("Phiên bản:","M4")]
for r,(lab,_) in enumerate(info,2):
    ws.cell(row=r,column=1,value=lab).font=font(bold=True); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2)
    ws.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)
    c=ws.cell(row=r,column=3); c.fill=INP; c.font=font(color="0000FF"); c.border=B
for r,(lab,_) in enumerate(info2,2):
    ws.cell(row=r,column=11,value=lab).font=font(bold=True); ws.merge_cells(start_row=r,start_column=11,end_row=r,end_column=12)
    ws.merge_cells(start_row=r,start_column=13,end_row=r,end_column=15)
    c=ws.cell(row=r,column=13); c.fill=INP; c.font=font(color="0000FF"); c.border=B
ws["M3"]="HR-TD-2027"; ws["M4"]="01"; ws["M2"].number_format="dd/mm/yyyy"

# header rows 6-7
H1,H2=6,7
for i,(name,w) in enumerate(cols,1):
    ws.column_dimensions[L(i)].width=w
    if name in("Q1","Q2","Q3","Q4"): continue
    ws.merge_cells(start_row=H1,start_column=i,end_row=H2,end_column=i)
    ws.cell(row=H1,column=i,value=name)
ws.merge_cells("G6:J6"); ws["G6"]="Số lượng cần tuyển theo quý"
for i,q in enumerate(["Q1","Q2","Q3","Q4"]): ws.cell(row=H2,column=7+i,value=q)
for r in (H1,H2):
    for i in range(1,N+1):
        c=ws.cell(row=r,column=i); c.font=font(bold=True,color="FFFFFF",size=10); c.fill=HDR; c.alignment=C; c.border=B
ws.row_dimensions[H1].height=24; ws.row_dimensions[H2].height=36
# column index helper
idx={n:i for i,(n,_) in enumerate(cols,1)}
def col(n): return L(idx[n])
start=8; rows=50; end=start+rows-1
calc_cols={"STT","Tổng SL cần tuyển","Chi phí lương dự kiến/năm (VNĐ)"}
for r in range(start,end+1):
    for n,i in idx.items():
        c=ws.cell(row=r,column=i); c.border=B; c.font=font(size=10,color="0000FF")
        c.alignment=LW if n in("Vị trí tuyển dụng","Kỹ năng / yêu cầu chính","Chuyên ngành","Ghi chú","Phòng ban","Lý do tuyển dụng") else C
        c.fill=CAL if n in calc_cols else INP
    ws[f"A{r}"]=f'=IF(C{r}="","",ROW()-{start-1})'
    ws[f"{col('Tổng SL cần tuyển')}{r}"]=f'=IF(C{r}="","",SUM(G{r}:J{r}))'
    k,lf,lt=col('Tổng SL cần tuyển'),col('Lương từ (VNĐ/tháng)'),col('Lương đến (VNĐ/tháng)')
    ws[f"{col('Chi phí lương dự kiến/năm (VNĐ)')}{r}"]=f'=IF(OR(C{r}="",{lf}{r}=""),"",{k}{r}*AVERAGE({lf}{r}:{lt}{r})*$C${end+4})'
    for n in calc_cols: ws[f"{col(n)}{r}"].font=font(size=10,color="000000")
    for n in("Nhân sự hiện có","Định biên 2027","Q1","Q2","Q3","Q4","Tổng SL cần tuyển","Kinh nghiệm (năm)"): ws[f"{col(n)}{r}"].number_format=INT
    for n in("Lương từ (VNĐ/tháng)","Lương đến (VNĐ/tháng)","Chi phí lương dự kiến/năm (VNĐ)","Ngân sách tuyển dụng (VNĐ)"):
        ws[f"{col(n)}{r}"].number_format=MONEY; ws[f"{col(n)}{r}"].alignment=Alignment(horizontal="right",vertical="center")
    ws[f"{col('Ngày cần nhân sự')}{r}"].number_format="dd/mm/yyyy"
    ws.row_dimensions[r].height=30
# example row
ex=dict(zip(["Phòng ban","Vị trí tuyển dụng","Cấp bậc","Nhân sự hiện có","Định biên 2027","Q1","Q2","Q3","Q4","Lý do tuyển dụng","Hình thức làm việc","Trình độ","Chuyên ngành","Kinh nghiệm (năm)","Kỹ năng / yêu cầu chính","Lương từ (VNĐ/tháng)","Lương đến (VNĐ/tháng)","Ngân sách tuyển dụng (VNĐ)","Nguồn tuyển ưu tiên","Mức ưu tiên","Người đề xuất","Ghi chú"],
 ["Kinh doanh","Nhân viên kinh doanh B2B","Nhân viên",8,12,2,1,1,0,"Mở rộng quy mô","Toàn thời gian","Đại học","Quản trị kinh doanh",1,"Giao tiếp tốt, đàm phán, sử dụng CRM; có bằng lái xe là lợi thế",12000000,18000000,8000000,"Website tuyển dụng","Cao","Nguyễn Văn A","DÒNG VÍ DỤ - xóa hoặc ghi đè khi sử dụng"]))
import datetime
for n,v in ex.items(): ws[f"{col(n)}{start}"]=v
ws[f"{col('Ngày cần nhân sự')}{start}"]=datetime.date(2027,2,15)
for i in range(1,N+1): ws.cell(row=start,column=i).fill=EX
ws[f"A{start}"].comment=Comment("Dòng 8 là dòng ví dụ (nền xanh lá). Xóa nội dung hoặc ghi đè khi sử dụng.","HR")

# total row
t=end+1
ws.merge_cells(f"A{t}:D{t}"); ws[f"A{t}"]="TỔNG CỘNG"
for n in("Nhân sự hiện có","Định biên 2027","Q1","Q2","Q3","Q4","Tổng SL cần tuyển","Chi phí lương dự kiến/năm (VNĐ)","Ngân sách tuyển dụng (VNĐ)"):
    c=col(n); ws[f"{c}{t}"]=f"=SUM({c}{start}:{c}{end})"
    ws[f"{c}{t}"].number_format=MONEY if "VNĐ" in n else INT
for i in range(1,N+1):
    c=ws.cell(row=t,column=i); c.font=font(bold=True); c.fill=SUB; c.border=B; c.alignment=C
ws.row_dimensions[t].height=24
# assumption
ws[f"A{end+4}"]="Số tháng lương tính chi phí/năm:"; ws[f"A{end+4}"].font=font(bold=True)
ws.merge_cells(f"A{end+4}:B{end+4}")
ws[f"C{end+4}"]=12; ws[f"C{end+4}"].font=font(color="0000FF",bold=True); ws[f"C{end+4}"].fill=PatternFill("solid",fgColor="FFFF00"); ws[f"C{end+4}"].border=B
ws[f"D{end+4}"]="Giả định: Chi phí lương/năm = Tổng SL × lương trung bình (từ–đến) × số tháng này. Có thể đổi thành 13 nếu tính lương tháng 13."
ws[f"D{end+4}"].font=font(italic=True,size=9,color="595959")
# signatures
s=end+7
sig=[("NGƯỜI LẬP",2),("TRƯỞNG BỘ PHẬN",8),("PHÒNG NHÂN SỰ",15),("BAN GIÁM ĐỐC PHÊ DUYỆT",21)]
for lab,cidx in sig:
    ws.merge_cells(start_row=s,start_column=cidx,end_row=s,end_column=cidx+3)
    ws.cell(row=s,column=cidx,value=lab).font=font(bold=True); ws.cell(row=s,column=cidx).alignment=C
    ws.merge_cells(start_row=s+1,start_column=cidx,end_row=s+1,end_column=cidx+3)
    ws.cell(row=s+1,column=cidx,value="(Ký, ghi rõ họ tên)").font=font(italic=True,size=9); ws.cell(row=s+1,column=cidx).alignment=C

# validations
def dv(listkey,colname,prompt):
    d=DataValidation(type="list",formula1=ranges[listkey],allow_blank=True,showErrorMessage=True,
        errorTitle="Giá trị không hợp lệ",error="Vui lòng chọn trong danh sách (sửa ở sheet Danh mục).",promptTitle=colname,prompt=prompt,showInputMessage=True)
    ws.add_data_validation(d); d.add(f"{col(colname)}{start}:{col(colname)}{end}")
dv("Phòng ban","Phòng ban","Chọn phòng ban"); dv("Cấp bậc","Cấp bậc","Chọn cấp bậc")
dv("Lý do tuyển","Lý do tuyển dụng","Chọn lý do"); dv("Hình thức","Hình thức làm việc","Chọn hình thức")
dv("Trình độ","Trình độ","Chọn trình độ"); dv("Ưu tiên","Mức ưu tiên","Cao / Trung bình / Thấp")
dv("Nguồn tuyển","Nguồn tuyển ưu tiên","Chọn nguồn tuyển")
num=DataValidation(type="whole",operator="greaterThanOrEqual",formula1="0",showErrorMessage=True,error="Nhập số nguyên ≥ 0")
ws.add_data_validation(num)
for n in("Nhân sự hiện có","Định biên 2027","Q1","Q2","Q3","Q4"): num.add(f"{col(n)}{start}:{col(n)}{end}")
dt=DataValidation(type="date",operator="between",formula1="DATE(2027,1,1)",formula2="DATE(2027,12,31)",showErrorMessage=True,error="Ngày phải nằm trong năm 2027")
ws.add_data_validation(dt); dt.add(f"{col('Ngày cần nhân sự')}{start}:{col('Ngày cần nhân sự')}{end}")
lt=col('Lương đến (VNĐ/tháng)'); lf=col('Lương từ (VNĐ/tháng)')
sal=DataValidation(type="custom",formula1=f"{lt}{start}>={lf}{start}",showErrorMessage=True,error="Lương 'đến' phải ≥ lương 'từ'")
ws.add_data_validation(sal); sal.add(f"{lt}{start}:{lt}{end}")
ws.freeze_panes=f"D{start}"
ws.auto_filter.ref=f"A{H2}:{last}{end}"
ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=9; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.print_title_rows=f"{H1}:{H2}"

# ---------- Tổng hợp ----------
th=wb.create_sheet("Tổng hợp",1)
th["A1"]="TỔNG HỢP NHU CẦU TUYỂN DỤNG 2027 (tự động)"; th["A1"].font=font(bold=True,size=14,color="1F4E78")
S="'Nhu cầu tuyển dụng 2027'!"
def rng(n): c=col(n); return f"{S}${c}${start}:${c}${end}"
def table(r0,title,key,listkey,metrics):
    th.cell(row=r0,column=1,value=title).font=font(bold=True,size=12,color="1F4E78")
    hdr=[key]+[m[0] for m in metrics]
    for i,h in enumerate(hdr,1):
        c=th.cell(row=r0+1,column=i,value=h); c.font=font(bold=True,color="FFFFFF"); c.fill=HDR; c.alignment=C; c.border=B
    items=lists[listkey]; r=r0+2
    for j,it in enumerate(items):
        rr=r+j; th.cell(row=rr,column=1,value=f"='Danh mục'!{ranges[listkey].split('!')[1].split(':')[0].replace('$','')[0]}{4+j}")
        for i,(mn,src,fmt) in enumerate(metrics,2):
            th.cell(row=rr,column=i,value=f'=SUMIFS({rng(src)},{rng(key_src[key])},$A{rr})').number_format=fmt
        for i in range(1,len(hdr)+1):
            c=th.cell(row=rr,column=i); c.border=B; c.font=font()
    tr=r+len(items)
    th.cell(row=tr,column=1,value="Tổng cộng")
    for i in range(2,len(hdr)+1):
        cl=L(i); th.cell(row=tr,column=i,value=f"=SUM({cl}{r}:{cl}{tr-1})").number_format=metrics[i-2][2]
    for i in range(1,len(hdr)+1):
        c=th.cell(row=tr,column=i); c.font=font(bold=True); c.fill=SUB; c.border=B
    return tr+3
key_src={"Phòng ban":"Phòng ban","Lý do tuyển dụng":"Lý do tuyển dụng","Mức ưu tiên":"Mức ưu tiên","Cấp bậc":"Cấp bậc"}
m_full=[("Hiện có","Nhân sự hiện có",INT),("Định biên 2027","Định biên 2027",INT),("Q1","Q1",INT),("Q2","Q2",INT),("Q3","Q3",INT),("Q4","Q4",INT),
        ("Tổng cần tuyển","Tổng SL cần tuyển",INT),("Chi phí lương/năm (VNĐ)","Chi phí lương dự kiến/năm (VNĐ)",MONEY),("Ngân sách tuyển dụng (VNĐ)","Ngân sách tuyển dụng (VNĐ)",MONEY)]
m_short=[("Tổng cần tuyển","Tổng SL cần tuyển",INT),("Chi phí lương/năm (VNĐ)","Chi phí lương dự kiến/năm (VNĐ)",MONEY),("Ngân sách tuyển dụng (VNĐ)","Ngân sách tuyển dụng (VNĐ)",MONEY)]
r=3
r=table(r,"1. Theo phòng ban","Phòng ban","Phòng ban",m_full)
r=table(r,"2. Theo cấp bậc","Cấp bậc","Cấp bậc",m_short)
r=table(r,"3. Theo lý do tuyển dụng","Lý do tuyển dụng","Lý do tuyển",m_short)
r=table(r,"4. Theo mức ưu tiên","Mức ưu tiên","Ưu tiên",m_short)
th.column_dimensions["A"].width=34
for i in range(2,11): th.column_dimensions[L(i)].width=16
th.freeze_panes="B3"

# ---------- Hướng dẫn ----------
hd=wb.create_sheet("Hướng dẫn",0)
hd.column_dimensions["A"].width=4; hd.column_dimensions["B"].width=28; hd.column_dimensions["C"].width=95
hd["B1"]="HƯỚNG DẪN SỬ DỤNG BIỂU MẪU NHU CẦU TUYỂN DỤNG 2027"; hd["B1"].font=font(bold=True,size=14,color="1F4E78")
rows_=[("Ký hiệu màu",""),
("Nền vàng nhạt, chữ xanh","Ô nhập liệu – điền thông tin vào đây."),
("Nền xám, chữ đen","Ô công thức tự động (STT, Tổng SL, Chi phí lương) – KHÔNG sửa."),
("Nền xanh lá","Dòng ví dụ (dòng 8) – xóa nội dung hoặc ghi đè khi dùng."),
("Nền vàng đậm","Giả định quan trọng (số tháng lương tính chi phí/năm)."),
("",""),("Các bước",""),
("Bước 1","Điền thông tin chung (Tên công ty, Phòng ban đề xuất, Người lập, Ngày lập) ở đầu sheet 'Nhu cầu tuyển dụng 2027'."),
("Bước 2","Mỗi vị trí tuyển dụng là 1 dòng. Cột Phòng ban, Cấp bậc, Lý do, Hình thức, Trình độ, Nguồn tuyển, Mức ưu tiên chọn từ danh sách sổ xuống."),
("Bước 3","Nhập số lượng cần tuyển theo từng quý (Q1–Q4); cột 'Tổng SL cần tuyển' tự cộng."),
("Bước 4","Nhập khoảng lương dự kiến (VNĐ/tháng). Chi phí lương/năm = Tổng SL × lương trung bình × số tháng (mặc định 12)."),
("Bước 5","Ngày cần nhân sự phải nằm trong năm 2027 (định dạng dd/mm/yyyy)."),
("Bước 6","Xem sheet 'Tổng hợp' để có số liệu theo phòng ban, cấp bậc, lý do, mức ưu tiên (tự động cập nhật)."),
("Bước 7","In biểu mẫu (khổ A4 ngang), trình ký: Người lập → Trưởng bộ phận → Phòng Nhân sự → Ban Giám đốc."),
("",""),("Lưu ý",""),
("Danh mục","Có thể sửa/bổ sung giá trị trong sheet 'Danh mục' (tối đa 20 mục mỗi danh sách). Sheet Tổng hợp liệt kê 10 phòng ban / 7 cấp bậc… đầu tiên; nếu thêm mục mới, chèn thêm dòng tương ứng ở Tổng hợp."),
("Số dòng","Biểu mẫu có sẵn 50 dòng (dòng 8–57). Cần thêm thì chèn dòng ở giữa vùng để công thức tổng vẫn đúng."),
]
fills={"Nền vàng nhạt, chữ xanh":INP,"Nền xám, chữ đen":CAL,"Nền xanh lá":EX,"Nền vàng đậm":PatternFill("solid",fgColor="FFFF00")}
for i,(a,b) in enumerate(rows_,3):
    ca=hd.cell(row=i,column=2,value=a); cb=hd.cell(row=i,column=3,value=b)
    ca.font=font(bold=(b=="" or a.startswith("Bước") or a in("Danh mục","Số dòng")),color="1F4E78" if b=="" else "000000",size=12 if b=="" else 10)
    cb.font=font(size=10); cb.alignment=LW; ca.alignment=LW
    if a in fills: ca.fill=fills[a]; ca.border=B
    if a in("Danh mục","Số dòng"): hd.row_dimensions[i].height=30

wb.active=1
wb.save("/home/user/out/Bieu_mau_nhu_cau_tuyen_dung_2027.xlsx")
