# Smart Course Scheduler — Hệ thống Lập Thời khóa biểu Cá nhân Thông minh

Đồ án **Project 1** — Học kỳ 2026.1  
Sinh viên thực hiện: **Bùi Hoàng Dũng** (MSSV: **202416458**)

## Tính năng chính
- **Quản lý dữ liệu 3 cấp (Master–Detail)**: Học phần → Lớp học phần → Buổi học, lưu tự động vào `schedule_data.json`.
- **Nhập / Xuất Excel (`.xlsx`) & CSV (`.csv`) hai chiều**: Đọc/ghi trực tiếp OpenXML 3 sheet (`HocPhan`, `LopHocPhan`, `BuoiHoc`) không cần Microsoft Excel.
- **Lập lịch tự động bằng Quay lui cắt nhánh sớm (Backtracking with Early Pruning)**: Sinh toàn bộ phương án không trùng tiết, xử lý hàng nghìn tổ hợp trong vài chục mili-giây.
- **Cá nhân hóa & Xếp hạng tối ưu đa tiêu chí**: Ưu tiên buổi học (sáng/chiều), ít ngày đến trường, hạn chế tiết trống giữa giờ, tránh tiết 1, ngày nghỉ cố định và giảng viên ưu tiên.
- **Quản lý TKB đã lưu & Đổi lớp chống trùng tức thời**.
- **Kết xuất thời khóa biểu chất lượng cao**: Ảnh PNG (200 DPI) và PDF vector tiếng Việt.

## Cách chạy ứng dụng
Yêu cầu: Python 3.10+ và `PyMuPDF` (cho chức năng xuất PNG/PDF):

```bash
pip install pymupdf
python smart_course_scheduler.py
```

## Cấu trúc chính
- `smart_course_scheduler.py` — Mã nguồn chính của ứng dụng.
- `Bao_Cao_Tong_Ket_Smart_Course_Scheduler.pdf` / `.md` — Báo cáo tổng kết đồ án.
- `202416458_Bùi Hoàng Dũng_Smart Schedule.pptx` — Slide bảo vệ.
- `TKB20262_Demo.xlsx`, `TKB20262-FULL.xlsx`, `danh_muc_hoc_phan.csv`, `schedule_data.json` — Bộ dữ liệu mẫu.
- `report_screenshots/` — Ảnh chụp thực tế các màn hình ứng dụng.
