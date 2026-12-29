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
### Cách 1: Chạy trực tiếp bản đóng gói (Windows)
Giải nén file **`SmartCourseScheduler_App.zip`** và chạy **`SmartCourseScheduler.exe`** (không cần cài Python).

### Cách 2: Chạy từ mã nguồn Python
Yêu cầu Python 3.10+ và `PyMuPDF`:

```bash
pip install pymupdf
python smart_course_scheduler.py
```

## Cấu trúc repository
- `smart_course_scheduler.py` — Mã nguồn chính của ứng dụng.
- `SmartCourseScheduler_App.zip` — Bản đóng gói chạy độc lập trên Windows.
- `README.md` — Tài liệu hướng dẫn sử dụng.
