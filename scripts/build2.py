from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
import datetime
F="Arial"
def font(**k): return Font(name=F, **k)
thin=Side(style="thin",color="A6A6A6"); B=Border(left=thin,right=thin,top=thin,bottom=thin)
HDR=PatternFill("solid",fgColor="1F4E78"); HDR2=PatternFill("solid",fgColor="2E75B6"); SUB=PatternFill("solid",fgColor="D9E1F2")
INP=PatternFill("solid",fgColor="FFF9DB"); CAL=PatternFill("solid",fgColor="F2F2F2"); YEL=PatternFill("solid",fgColor="FFFF00")
WARN=PatternFill("solid",fgColor="F8CBAD")
C=Alignment(horizontal="center",vertical="center",wrap_text=True)
LW=Alignment(horizontal="left",vertical="center",wrap_text=True)
MONEY='#,##0;(#,##0);"-"'; INT='#,##0;(#,##0);"-"'
SRC="Nguồn: file 'Định biên QLVH các dự án_Hungnp_27112026' (cập nhật 27/11/2026)"

wb=Workbook()
dm=wb.active; dm.title="Danh mục"
lists={
 "Dự án":["Ban điều hành","GSL","HGX","TT","TT (shopping mall)"],
 "Bộ phận":["TT DVKH"],
 "Cấp bậc":["Giám đốc","Trưởng phòng","Trợ lý","Kế toán trưởng","Kỹ sư trưởng","Đội trưởng","Trưởng ca","Trưởng team","Tổ trưởng","Nhân viên"],
 "Lý do tuyển":["Bổ sung theo định biên","Dự án mới","Thay thế nghỉ việc","Mở rộng quy mô","Thay thế nghỉ thai sản/ốm dài hạn","Thời vụ/bàn giao nhà"],
 "Hình thức":["Toàn thời gian","Ca 12h","Bán thời gian","Thời vụ","Thực tập"],
 "Trình độ":["THPT","Trung cấp","Cao đẳng","Đại học","Thạc sĩ","Không yêu cầu"],
 "Ưu tiên":["Cao","Trung bình","Thấp"],
 "Nguồn tuyển":["Nội bộ","Website tuyển dụng","Mạng xã hội","Giới thiệu","Headhunter","Trường học/Hội chợ việc làm"],
}
dm["A1"]="DANH MỤC LỰA CHỌN (có thể sửa / bổ sung - danh sách sổ xuống cập nhật theo)"; dm["A1"].font=font(bold=True,size=12,color="1F4E78")
ranges={}
for i,(k,v) in enumerate(lists.items(),1):
    c=dm.cell(row=3,column=i,value=k); c.font=font(bold=True,color="FFFFFF"); c.fill=HDR; c.alignment=C; c.border=B
    for j in range(20):
        cell=dm.cell(row=4+j,column=i,value=v[j] if j<len(v) else None); cell.font=font(); cell.border=B; cell.fill=INP
    ranges[k]=f"'Danh mục'!${L(i)}$4:${L(i)}$23"; dm.column_dimensions[L(i)].width=28

MONTHS=["12/2026"]+[f"{m:02d}/2027" for m in range(1,13)]
cols=[("STT",5),("Dự án",11),("Bộ phận",11),("Vị trí tuyển dụng",28),("Cấp bậc",12),
("Định biên (ĐB)",9),("Hiện có (HC)",9),("Thiếu so với ĐB",9)]+[(m,6.5) for m in MONTHS]+[
("Tổng SL cần tuyển",9),("Tháng cần sớm nhất",10),("Lý do tuyển dụng",18),("Hình thức làm việc",13),("Trình độ",11),
("Chuyên ngành",16),("Kinh nghiệm (năm)",10),("Kỹ năng / yêu cầu chính",30),("Lương từ (VNĐ/tháng)",14),("Lương đến (VNĐ/tháng)",14),
("Chi phí lương dự kiến/năm (VNĐ)",17),("Ngân sách tuyển dụng (VNĐ)",15),("Nguồn tuyển ưu tiên",16),("Mức ưu tiên",10),("Người đề xuất",14),("Ghi chú",38)]
N=len(cols); last=L(N); idx={n:i for i,(n,_) in enumerate(cols,1)}
def col(n): return L(idx[n])
M0,M1=col(MONTHS[0]),col(MONTHS[-1])

ws=wb.create_sheet("Nhu cầu tuyển dụng 2027",0)
ws.merge_cells(f"A1:{last}1"); ws["A1"]="BIỂU MẪU NHU CẦU TUYỂN DỤNG NĂM 2027"
ws["A1"].font=font(bold=True,size=16,color="1F4E78"); ws["A1"].alignment=C; ws.row_dimensions[1].height=30
for r,(lab,val) in enumerate([("Tên công ty:","TBS LAND"),("Phòng ban đề xuất:","TT DVKH"),("Người lập:",None)],2):
    ws.cell(row=r,column=1,value=lab).font=font(bold=True); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3)
    ws.merge_cells(start_row=r,start_column=4,end_row=r,end_column=7)
    c=ws.cell(row=r,column=4,value=val); c.fill=INP; c.font=font(color="0000FF"); c.border=B
for r,(lab,val) in enumerate([("Ngày lập:",datetime.date(2026,11,27)),("Mã biểu mẫu:","HR-TD-2027"),("Phiên bản:","01")],2):
    ws.cell(row=r,column=14,value=lab).font=font(bold=True); ws.merge_cells(start_row=r,start_column=14,end_row=r,end_column=16)
    ws.merge_cells(start_row=r,start_column=17,end_row=r,end_column=20)
    c=ws.cell(row=r,column=17,value=val); c.fill=INP; c.font=font(color="0000FF"); c.border=B; c.alignment=Alignment(horizontal="left")
ws["Q2"].number_format="dd/mm/yyyy"
ws["A5"]=SRC; ws["A5"].font=font(italic=True,size=9,color="595959")

H1,H2=6,7
for i,(name,w) in enumerate(cols,1):
    ws.column_dimensions[L(i)].width=w
    if name in MONTHS: ws.cell(row=H2,column=i,value=name); continue
    ws.merge_cells(start_row=H1,start_column=i,end_row=H2,end_column=i); ws.cell(row=H1,column=i,value=name)
ws.merge_cells(f"{M0}6:{M1}6"); ws[f"{M0}6"]="Số lượng cần tuyển theo tháng (thời gian dự kiến tuyển dụng)"
for r in (H1,H2):
    for i in range(1,N+1):
        c=ws.cell(row=r,column=i); c.font=font(bold=True,color="FFFFFF",size=9); c.fill=HDR2 if cols[i-1][0] in MONTHS else HDR; c.alignment=C; c.border=B
ws.row_dimensions[H1].height=24; ws.row_dimensions[H2].height=40

start=8; rows=60; end=start+rows-1; ASSUME=end+4
calc={"STT","Thiếu so với ĐB","Tổng SL cần tuyển","Tháng cần sớm nhất","Chi phí lương dự kiến/năm (VNĐ)"}
left={"Vị trí tuyển dụng","Kỹ năng / yêu cầu chính","Chuyên ngành","Ghi chú","Lý do tuyển dụng"}
D,Cc=col("Vị trí tuyển dụng"),None
K,lf,lt=col("Tổng SL cần tuyển"),col("Lương từ (VNĐ/tháng)"),col("Lương đến (VNĐ/tháng)")
for r in range(start,end+1):
    for n,i in idx.items():
        c=ws.cell(row=r,column=i); c.border=B
        c.font=font(size=10,color="000000" if n in calc else "0000FF")
        c.alignment=LW if n in left else C; c.fill=CAL if n in calc else INP
    ws[f"A{r}"]=f'=IF({D}{r}="","",ROW()-{start-1})'
    ws[f"{col('Thiếu so với ĐB')}{r}"]=f'=IF({D}{r}="","",{col("Định biên (ĐB)")}{r}-{col("Hiện có (HC)")}{r})'
    ws[f"{K}{r}"]=f'=IF({D}{r}="","",SUM({M0}{r}:{M1}{r}))'
    ws[f"{col('Tháng cần sớm nhất')}{r}"]=f'=IF({D}{r}="","",IFERROR(INDEX(${M0}${H2}:${M1}${H2},MATCH(TRUE,INDEX({M0}{r}:{M1}{r}>0,0),0)),"Chưa xác định"))'
    ws[f"{col('Chi phí lương dự kiến/năm (VNĐ)')}{r}"]=f'=IF(OR({D}{r}="",{lf}{r}=""),"",{K}{r}*AVERAGE({lf}{r}:{lt}{r})*$D${ASSUME})'
    for n in ["Định biên (ĐB)","Hiện có (HC)","Thiếu so với ĐB","Tổng SL cần tuyển","Kinh nghiệm (năm)"]+MONTHS: ws[f"{col(n)}{r}"].number_format=INT
    for n in("Lương từ (VNĐ/tháng)","Lương đến (VNĐ/tháng)","Chi phí lương dự kiến/năm (VNĐ)","Ngân sách tuyển dụng (VNĐ)"):
        ws[f"{col(n)}{r}"].number_format=MONEY; ws[f"{col(n)}{r}"].alignment=Alignment(horizontal="right",vertical="center")
    ws.row_dimensions[r].height=30

# ---- data from uploaded file ----
LD="Bổ sung theo định biên"
data=[
# du_an, bo_phan, vi_tri, cap_bac, DB, HC, {month:qty}, ghi chu
("GSL","BP Tài chính - Kế toán","Kế toán viên","Nhân viên",1,0,{"03/2027":1},"Mã gốc: NV – KẾ TOÁN VIÊN"),
("GSL","BP Kỹ thuật - Bảo trì","Trưởng ca kỹ thuật (QL HTKT-ME)","Trưởng ca",3,0,{"12/2026":3},"Mã gốc: T.CA – QL HTKT-ME"),
("GSL","BP Kỹ thuật - Bảo trì","Nhân viên kỹ thuật (QL HTKT-ME)","Nhân viên",8,1,{"12/2026":7},"Mã gốc: NV – QL HTKT-ME. Hiện có: Huy"),
("GSL","GSDV","Nhân viên giám sát dịch vụ","Nhân viên",2,0,{"12/2026":1,"06/2027":1},"Mã gốc: NV – GSDV"),
("GSL","CSKH","Trưởng team CSKH / Lễ tân","Trưởng team",1,0,{"12/2026":1},"Mã gốc: T. TEAM – CSKH/LT"),
("GSL","CSKH","Nhân viên CSKH / Lễ tân","Nhân viên",7,5,{"12/2026":2},"Mã gốc: NV – CSKH/LT. Hiện có: Hương, Thảo, Hằng, Vi, Quỳnh"),
("HGX","Ban điều hành","Trưởng phòng QLVH (BQLTN)","Trưởng phòng",1,0,{"12/2026":1},"Mã gốc: TP – QLVH"),
("HGX","BP Tài chính - Kế toán","Kế toán tổng hợp","Nhân viên",1,0,{"03/2027":1},"Mã gốc: NV – KẾ TOÁN TỔNG HỢP"),
("HGX","BP Tài chính - Kế toán","Kế toán viên","Nhân viên",1,0,{"12/2027":1},"Mã gốc: NV – KẾ TOÁN VIÊN"),
("HGX","BP Kỹ thuật - Bảo trì","Kỹ sư trưởng / TP kỹ thuật (QL HTKT-ME)","Kỹ sư trưởng",1,0,{"12/2026":1},"Mã gốc: TP/KST – QL HTKT-ME"),
("HGX","BP Kỹ thuật - Bảo trì","Trưởng ca kỹ thuật (QL HTKT-ME)","Trưởng ca",3,0,{"12/2026":1,"06/2027":1,"12/2027":1},"Mã gốc: T.CA – QL HTKT-ME"),
("HGX","BP Kỹ thuật - Bảo trì","Nhân viên kỹ thuật (QL HTKT-ME)","Nhân viên",8,0,{"12/2026":4,"06/2027":4},"Mã gốc: NV – QL HTKT-ME"),
("HGX","GSDV","Nhân viên giám sát dịch vụ","Nhân viên",2,0,{"12/2026":1,"06/2027":1},"Mã gốc: NV – GSDV"),
("HGX","CSKH","Trưởng team CSKH / Lễ tân","Trưởng team",1,0,{"12/2026":1},"Mã gốc: T. TEAM – CSKH/LT"),
("HGX","CSKH","Nhân viên CSKH / Lễ tân","Nhân viên",7,2,{"12/2026":2,"06/2027":3},"Mã gốc: NV – CSKH/LT. Hiện có: Phương, Hạnh"),
("HGX","ANBV-PCCC","Đội trưởng ANBV-PCCC","Đội trưởng",1,0,{"12/2026":1},"Mã gốc: ĐT – ANBV-PCCC"),
("HGX","ANBV-PCCC","Trưởng ca ANBV-PCCC","Trưởng ca",2,0,{"12/2026":2},"Mã gốc: T. CA – ANBV-PCCC"),
("HGX","ANBV-PCCC","Nhân viên ANBV-PCCC","Nhân viên",8,0,{"12/2026":8},"Mã gốc: NV – ANBV-PCCC"),
("Ban điều hành","BP Tài chính - Kế toán","Kế toán trưởng","Kế toán trưởng",1,0,{},"Thiếu theo định biên Ban ĐH – file gốc CHƯA có thời gian tuyển dự kiến"),
("Ban điều hành","BP Kỹ thuật - Bảo trì","Kỹ sư trưởng / TP kỹ thuật (QL HTKT-ME)","Kỹ sư trưởng",1,0,{},"Thiếu theo định biên Ban ĐH – file gốc CHƯA có thời gian tuyển dự kiến"),
("Ban điều hành","ANBV-PCCC","Đội trưởng ANBV-PCCC","Đội trưởng",1,0,{},"Thiếu theo định biên Ban ĐH – file gốc CHƯA có thời gian tuyển dự kiến"),
("Ban điều hành","VSCN-CSCX","Tổ trưởng VSCN-CSCX","Tổ trưởng",1,0,{},"Thiếu theo định biên Ban ĐH – file gốc CHƯA có thời gian tuyển dự kiến"),
]
for k,(da,bp,vt,cb,db,hc,mq,gc) in enumerate(data):
    r=start+k
    ws[f"{col('Dự án')}{r}"]=da; ws[f"{col('Bộ phận')}{r}"]="TT DVKH"; ws[f"{D}{r}"]=vt; ws[f"{col('Cấp bậc')}{r}"]=cb
    ws[f"{col('Định biên (ĐB)')}{r}"]=db; ws[f"{col('Hiện có (HC)')}{r}"]=hc
    for m,q in mq.items(): ws[f"{col(m)}{r}"]=q
    ws[f"{col('Lý do tuyển dụng')}{r}"]=LD; ws[f"{col('Ghi chú')}{r}"]=gc
    if da=="GSL" and bp=="ANBV-PCCC": pass
t=end+1
ws.merge_cells(f"A{t}:E{t}"); ws[f"A{t}"]="TỔNG CỘNG"
for n in ["Định biên (ĐB)","Hiện có (HC)","Thiếu so với ĐB","Tổng SL cần tuyển","Chi phí lương dự kiến/năm (VNĐ)","Ngân sách tuyển dụng (VNĐ)"]+MONTHS:
    c=col(n); ws[f"{c}{t}"]=f"=SUM({c}{start}:{c}{end})"; ws[f"{c}{t}"].number_format=MONEY if "VNĐ" in n else INT
for i in range(1,N+1):
    c=ws.cell(row=t,column=i); c.font=font(bold=True); c.fill=SUB; c.border=B; c.alignment=C
ws.row_dimensions[t].height=24
# highlight mismatch Thiếu vs Tổng
TH=col("Thiếu so với ĐB")
ws.conditional_formatting.add(f"{TH}{start}:{TH}{end}",FormulaRule(formula=[f'AND(${D}{start}<>"",${TH}{start}<>${K}{start})'],fill=WARN))
ws.conditional_formatting.add(f"{K}{start}:{K}{end}",FormulaRule(formula=[f'AND(${D}{start}<>"",${TH}{start}<>${K}{start})'],fill=WARN))
ws[f"A{end+2}"]="Ô tô cam ở cột 'Thiếu so với ĐB' / 'Tổng SL cần tuyển': số lượng dự kiến tuyển KHÁC số thiếu theo định biên – cần rà soát."
ws[f"A{end+2}"].font=font(italic=True,size=9,color="C00000")
ws[f"A{ASSUME}"]="Số tháng lương tính chi phí/năm:"; ws[f"A{ASSUME}"].font=font(bold=True); ws.merge_cells(f"A{ASSUME}:C{ASSUME}")
ws[f"D{ASSUME}"]=12; ws[f"D{ASSUME}"].font=font(color="0000FF",bold=True); ws[f"D{ASSUME}"].fill=YEL; ws[f"D{ASSUME}"].border=B
ws[f"E{ASSUME}"]="Giả định: Chi phí lương/năm = Tổng SL × lương trung bình (từ–đến) × số tháng này (đổi thành 13 nếu tính lương tháng 13)."
ws[f"E{ASSUME}"].font=font(italic=True,size=9,color="595959")
s=ASSUME+3
for lab,ci in [("NGƯỜI LẬP",2),("TRƯỞNG BỘ PHẬN",9),("PHÒNG NHÂN SỰ",18),("BAN GIÁM ĐỐC PHÊ DUYỆT",27)]:
    for rr,txt,f_ in [(s,lab,font(bold=True)),(s+1,"(Ký, ghi rõ họ tên)",font(italic=True,size=9))]:
        ws.merge_cells(start_row=rr,start_column=ci,end_row=rr,end_column=ci+4)
        c=ws.cell(row=rr,column=ci,value=txt); c.font=f_; c.alignment=C

def dv(listkey,colname):
    d=DataValidation(type="list",formula1=ranges[listkey],allow_blank=True,showErrorMessage=True,
        errorTitle="Giá trị không hợp lệ",error="Vui lòng chọn trong danh sách (sửa ở sheet Danh mục).")
    ws.add_data_validation(d); d.add(f"{col(colname)}{start}:{col(colname)}{end}")
for lk,cn in [("Dự án","Dự án"),("Bộ phận","Bộ phận"),("Cấp bậc","Cấp bậc"),("Lý do tuyển","Lý do tuyển dụng"),
              ("Hình thức","Hình thức làm việc"),("Trình độ","Trình độ"),("Ưu tiên","Mức ưu tiên"),("Nguồn tuyển","Nguồn tuyển ưu tiên")]: dv(lk,cn)
num=DataValidation(type="whole",operator="greaterThanOrEqual",formula1="0",showErrorMessage=True,error="Nhập số nguyên ≥ 0")
ws.add_data_validation(num)
for n in ["Định biên (ĐB)","Hiện có (HC)"]+MONTHS: num.add(f"{col(n)}{start}:{col(n)}{end}")
sal=DataValidation(type="custom",formula1=f"{lt}{start}>={lf}{start}",showErrorMessage=True,error="Lương 'đến' phải ≥ lương 'từ'")
ws.add_data_validation(sal); sal.add(f"{lt}{start}:{lt}{end}")
ws.freeze_panes=f"E{start}"; ws.auto_filter.ref=f"A{H2}:{last}{end}"
ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=8; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.print_title_rows=f"{H1}:{H2}"

# ---- Tổng hợp ----
th=wb.create_sheet("Tổng hợp",1)
th["A1"]="TỔNG HỢP NHU CẦU TUYỂN DỤNG 2027 (tự động)"; th["A1"].font=font(bold=True,size=14,color="1F4E78")
S="'Nhu cầu tuyển dụng 2027'!"
def rng(n): c=col(n); return f"{S}${c}${start}:${c}${end}"
def sif(n,keycol,cell): return f"SUMIFS({rng(n)},{rng(keycol)},{cell})"
def table(r0,title,keycol,listkey,metrics):
    th.cell(row=r0,column=1,value=title).font=font(bold=True,size=12,color="1F4E78")
    hdr=[keycol]+[m[0] for m in metrics]
    for i,h in enumerate(hdr,1):
        c=th.cell(row=r0+1,column=i,value=h); c.font=font(bold=True,color="FFFFFF",size=9); c.fill=HDR; c.alignment=C; c.border=B
    th.row_dimensions[r0+1].height=32
    lc=ranges[listkey].split("!")[1].replace("$","")[0]; r=r0+2; n_=len(lists[listkey])
    for j in range(n_):
        rr=r+j; th.cell(row=rr,column=1,value=f"='Danh mục'!{lc}{4+j}")
        for i,(mn,srcs,fmt) in enumerate(metrics,2):
            th.cell(row=rr,column=i,value="="+"+".join(sif(s_,keycol,f"$A{rr}") for s_ in srcs)).number_format=fmt
        for i in range(1,len(hdr)+1): c=th.cell(row=rr,column=i); c.border=B; c.font=font(size=10)
    tr=r+n_; th.cell(row=tr,column=1,value="Tổng cộng")
    for i in range(2,len(hdr)+1):
        cl=L(i); th.cell(row=tr,column=i,value=f"=SUM({cl}{r}:{cl}{tr-1})").number_format=metrics[i-2][2]
    for i in range(1,len(hdr)+1): c=th.cell(row=tr,column=i); c.font=font(bold=True,size=10); c.fill=SUB; c.border=B
    return tr+3
Q=[("T12/2026 (tuyển trước)",["12/2026"],INT),("Quý 1/2027",["01/2027","02/2027","03/2027"],INT),("Quý 2/2027",["04/2027","05/2027","06/2027"],INT),
   ("Quý 3/2027",["07/2027","08/2027","09/2027"],INT),("Quý 4/2027",["10/2027","11/2027","12/2027"],INT)]
full=[("Định biên",["Định biên (ĐB)"],INT),("Hiện có",["Hiện có (HC)"],INT),("Thiếu so với ĐB",["Thiếu so với ĐB"],INT)]+Q+[
      ("Tổng cần tuyển",["Tổng SL cần tuyển"],INT),("Chi phí lương/năm (VNĐ)",["Chi phí lương dự kiến/năm (VNĐ)"],MONEY),("Ngân sách tuyển dụng (VNĐ)",["Ngân sách tuyển dụng (VNĐ)"],MONEY)]
monthly=[(m,[m],INT) for m in MONTHS]+[("Tổng",["Tổng SL cần tuyển"],INT)]
r=3
r=table(r,"1. Theo dự án","Dự án","Dự án",full)
r=table(r,"2. Theo cấp bậc","Cấp bậc","Cấp bậc",full)
r=table(r,"3. Kế hoạch tuyển theo tháng – theo dự án","Dự án","Dự án",monthly)
th.column_dimensions["A"].width=26
for i in range(2,16): th.column_dimensions[L(i)].width=12
th.freeze_panes="B3"

# ---- Hướng dẫn ----
hd=wb.create_sheet("Hướng dẫn",0)
hd.column_dimensions["A"].width=4; hd.column_dimensions["B"].width=28; hd.column_dimensions["C"].width=100
hd["B1"]="HƯỚNG DẪN SỬ DỤNG BIỂU MẪU NHU CẦU TUYỂN DỤNG 2027"; hd["B1"].font=font(bold=True,size=14,color="1F4E78")
items=[("Ký hiệu màu",""),("Nền vàng nhạt, chữ xanh","Ô nhập liệu."),("Nền xám, chữ đen","Ô công thức tự động (STT, Thiếu so với ĐB, Tổng SL, Tháng cần sớm nhất, Chi phí lương) – KHÔNG sửa."),
("Nền cam","Cảnh báo: tổng số dự kiến tuyển khác số thiếu theo định biên."),("Nền vàng đậm","Giả định quan trọng (số tháng lương tính chi phí/năm)."),
("",""),("Dữ liệu đã nhập",""),
("Nguồn","File 'Định biên QLVH các dự án_Hungnp_27112026': sheet GSL, HGX (thời gian tuyển theo tháng) và sheet 'Định biên các dự án' (Ban điều hành)."),
("Phạm vi","Chỉ đưa vào các vị trí còn thiếu so với định biên (ĐB > HC). Vị trí đã đủ người không đưa vào."),
("Cần bổ sung","Trình độ, chuyên ngành, kinh nghiệm, kỹ năng, khoảng lương, ngân sách, nguồn tuyển, mức ưu tiên, người đề xuất – file gốc không có, cần các bộ phận điền."),
("",""),("Các bước",""),
("Bước 1","Mỗi vị trí 1 dòng; các cột Dự án, Bộ phận (TT DVKH), Cấp bậc, Lý do, Hình thức, Trình độ, Nguồn tuyển, Mức ưu tiên chọn từ danh sách."),
("Bước 2","Nhập số lượng tuyển vào đúng tháng dự kiến (12/2026 → 12/2027); cột Tổng và Tháng cần sớm nhất tự tính."),
("Bước 3","Nhập khoảng lương (VNĐ/tháng) để tính chi phí lương/năm."),
("Bước 4","Xem sheet 'Tổng hợp' theo dự án, cấp bậc, theo quý và theo tháng."),
("Bước 5","In (A3 ngang) và trình ký: Người lập → Trưởng bộ phận → Phòng Nhân sự → Ban Giám đốc."),
("",""),("Lưu ý",""),("Danh mục","Sửa/bổ sung giá trị ở sheet 'Danh mục' (tối đa 20 mục/danh sách). Nếu thêm mục mới, chèn thêm dòng tương ứng ở sheet Tổng hợp."),
("Số dòng","Có sẵn 60 dòng (8–67). Cần thêm thì chèn dòng ở giữa vùng để công thức tổng vẫn đúng.")]
fills={"Nền vàng nhạt, chữ xanh":INP,"Nền xám, chữ đen":CAL,"Nền cam":WARN,"Nền vàng đậm":YEL}
for i,(a,b) in enumerate(items,3):
    ca=hd.cell(row=i,column=2,value=a); cb=hd.cell(row=i,column=3,value=b)
    ca.font=font(bold=True,color="1F4E78" if b=="" else "000000",size=12 if b=="" else 10); cb.font=font(size=10); cb.alignment=LW; ca.alignment=LW
    if a in fills: ca.fill=fills[a]; ca.border=B
    if len(b)>95: hd.row_dimensions[i].height=28
wb.active=1
wb.save("/home/user/out/Nhu_cau_tuyen_dung_2027_QLVH.xlsx")
