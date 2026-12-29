# Biểu mẫu Excel nhu cầu tuyển dụng 2027

Biểu mẫu và công cụ hỗ trợ lập, theo dõi nhu cầu tuyển dụng.

## excel/
| File | Nội dung |
|---|---|
| `Bieu_mau_nhu_cau_tuyen_dung_2027.xlsx` | Biểu mẫu trống: nhu cầu tuyển dụng năm 2027 |
| `Nhu_cau_tuyen_dung_2027_QLVH.xlsx` | Nhu cầu 2027 của TT DVKH (QLVH các dự án), lấy theo định biên |
| `Nhu_cau_tuyen_dung_2027_QLVH_3.xlsx` | Như trên, thêm sheet tổng hợp theo vị trí |
| `TBSL_NHU_CAU_TUYEN_DUNG_co_thuc_tuyen.xlsx` | Nhu cầu tuyển dụng kèm theo dõi thực tuyển |

## scripts/
Các script Python (openpyxl / sửa XML trực tiếp) đã dùng để tạo và chỉnh các file Excel:
tạo biểu mẫu, sắp xếp sheet KH_TH theo năm và cấp bậc, chấm điểm hiệu quả team tuyển dụng,
gộp dòng trùng, thêm sheet điều chuyển nội bộ. Mỗi script nhận đường dẫn file / thư mục giải nén làm tham số.

Các file báo cáo tuyển dụng có danh sách ứng viên và nhân viên nghỉ việc (dữ liệu cá nhân) không được đưa lên đây.
