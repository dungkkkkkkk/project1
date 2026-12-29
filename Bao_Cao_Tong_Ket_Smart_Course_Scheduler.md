# BÁO CÁO TỔNG KẾT KẾT QUẢ ĐỒ ÁN PROJECT 1

## HỆ THỐNG LẬP THỜI KHÓA BIỂU CÁ NHÂN THÔNG MINH (SMART COURSE SCHEDULER)

| Thông tin | Chi tiết |
| :--- | :--- |
| **Tên đề tài** | Hệ thống Lập Thời khóa biểu Cá nhân Thông minh (**Smart Course Scheduler**) |
| **Học phần** | Đồ án Project 1 — Học kỳ 2026.1 |
| **Sinh viên thực hiện** | **Bùi Hoàng Dũng** |
| **Mã số sinh viên** | **202416458** |
| **Ngôn ngữ & Công nghệ** | Python 3.12, Tkinter/ttk, PyMuPDF, OpenXML (`.xlsx` thuần), CSV UTF-8, JSON, PyInstaller |
| **Phiên bản đóng gói** | Mã nguồn `smart_course_scheduler.py` (2.117 dòng) & Bản đóng gói độc lập `SmartCourseScheduler_App` |

---

## 1. Tóm tắt điều hành (Executive Summary)

Trong đào tạo theo học chế tín chỉ, sinh viên thường phải đăng ký từ **5 đến 8+ học phần** (14–22 tín chỉ) mỗi học kỳ, trong khi mỗi học phần mở nhiều lớp với khung giờ và giảng viên khác nhau. Khi số học phần tăng lên, không gian tổ hợp tăng theo cấp số nhân (ví dụ 8 học phần × 3 lớp/môn tạo ra $3^8 = 6.561$ tổ hợp), khiến việc xếp lịch thủ công dễ xảy ra trùng tiết, lịch rời rạc có nhiều tiết trống, hoặc bỏ sót phương án tối ưu.

**Smart Course Scheduler** được xây dựng nhằm giải quyết trọn vẹn bài toán trên với một ứng dụng desktop hoàn chỉnh, không phụ thuộc Internet hay phần mềm bên thứ ba (không cần cài Microsoft Excel để nhập/xuất `.xlsx`). Hệ thống đã hoàn thành **100% các mục tiêu đề ra**:

- **Quản lý danh mục 3 cấp (Master–Detail)** trực quan (Học phần → Lớp học phần → Buổi học) với kiểm tra ràng buộc toàn vẹn dữ liệu.
- **Nhập / Xuất dữ liệu hai chiều chuẩn Excel 3 sheet (`.xlsx`) và CSV (`.csv`)** hỗ trợ 2 chế độ **Gộp/Cập nhật** hoặc **Thay thế toàn bộ**.
- **Thuật toán Quay lui cắt nhánh sớm (Backtracking with Early Pruning)** giúp loại bỏ nhanh 79,42% – 100% nhánh không hợp lệ, hoàn tất duyệt 6.561 tổ hợp chỉ trong vài chục mili-giây.
- **Bộ lọc ràng buộc cứng & Hàm chấm điểm đa tiêu chí** cho phép cá nhân hóa theo buổi học (sáng/chiều), ít ngày đến trường, hạn chế tiết trống, tránh tiết 1, ngày nghỉ cố định và giảng viên ưu tiên.
- **Lưu trữ, đối chiếu & chỉnh sửa đổi lớp chống trùng tức thời** ngay trên các phương án đã lưu.
- **Kết xuất thời khóa biểu sắc nét** ra **ảnh PNG (200 DPI)** và **tài liệu PDF vector** hỗ trợ đầy đủ tiếng Việt.
- **Đóng gói thành ứng dụng chạy độc lập (`.exe`)** kèm bộ dữ liệu mẫu, sẵn sàng sử dụng ngay.

---

## 2. Mức độ hoàn thành các nhóm chức năng

| STT | Nhóm chức năng | Mô tả chi tiết | Trạng thái |
| :-: | :--- | :--- | :-: |
| 1 | **Quản lý dữ liệu 3 cấp** | Thêm / Sửa / Xóa Học phần, Lớp học phần, Buổi học; lưu tự động `schedule_data.json` | Hoàn thành |
| 2 | **Kiểm tra toàn vẹn dữ liệu** | Chuẩn hóa mã HP in hoa, cấm trùng mã, tín chỉ > 0, Thứ $\in [2, 8]$, Tiết $\in [1, 12]$, `start <= end` | Hoàn thành |
| 3 | **Nhập / Xuất Excel & CSV** | Đọc/ghi `.xlsx` 3 sheet (`HocPhan`, `LopHocPhan`, `BuoiHoc`) & `.csv` UTF-8-SIG; chế độ Gộp / Thay thế | Hoàn thành |
| 4 | **Lập lịch tự động (Backtracking)** | Sinh toàn bộ phương án không trùng tiết (biên đóng), cắt nhánh sớm theo xung đột & ràng buộc | Hoàn thành |
| 5 | **Cá nhân hóa & Xếp hạng tối ưu** | Chấm điểm đa tiêu chí (buổi học, số ngày, tiết trống, tiết 1, GV ưu tiên), xếp hạng giảm dần | Hoàn thành |
| 6 | **Lưới TKB trực quan 12 tiết** | Tự động gộp ô (`rowspan`), phân màu theo học phần, hiển thị mã lớp, tên môn, giảng viên | Hoàn thành |
| 7 | **Quản lý TKB đã lưu & Đổi lớp** | Lưu nhiều phương án, đổi tên, xóa, đổi lớp từng môn có kiểm tra trùng lịch trước khi lưu | Hoàn thành |
| 8 | **Kết xuất PNG & PDF** | Xuất ảnh PNG 200 DPI và file PDF vector tiếng Việt sẵn sàng in ấn hoặc chia sẻ | Hoàn thành |
| 9 | **Đóng gói ứng dụng độc lập** | Đóng gói bản phân phối độc lập `SmartCourseScheduler_App` (`.exe`) kèm bộ dữ liệu mẫu | Hoàn thành |

---

## 3. Kiến trúc hệ thống & Thuật toán cốt lõi

### 3.1. Kiến trúc tổng thể & Mô hình dữ liệu 3 cấp

Hệ thống được thiết kế theo kiến trúc phân tầng rõ ràng trong `smart_course_scheduler.py`:

1. **Tầng Dữ liệu & Trao đổi file**:
   - Lưu trữ cục bộ bằng JSON (`schedule_data.json`) gồm hai nhánh: `courses` và `saved_schedules`.
   - Bộ đọc/ghi `.xlsx` tự xây dựng theo chuẩn OpenXML (`zipfile` + `xml.etree.ElementTree`) với 3 sheet chuẩn hóa: `HocPhan` (`MaHP`, `TenHP`, `SoTinChi`), `LopHocPhan` (`MaHP`, `MaLop`), `BuoiHoc` (`MaHP`, `MaLop`, `Thu`, `TietBatDau`, `TietKetThuc`, `GiangVien`).
   - Bộ đọc/ghi `.csv` bảng phẳng mã hóa UTF-8 có BOM (`utf-8-sig`) tương thích trực tiếp khi mở bằng Excel.
2. **Tầng Xử lý nghiệp vụ & Tối ưu hóa**:
   - Kiểm tra xung đột thời gian (`meetings_conflict`, `class_conflicts_with_schedule`).
   - Kiểm tra ràng buộc cứng (`class_violates_constraints`).
   - Bộ sinh lịch quay lui cắt nhánh (`generate_schedules`) và bộ phân tích – chấm điểm – xếp hạng (`analyze_schedule`, `score_schedule`, `rank_schedules`).
3. **Tầng Giao diện & Kết xuất**:
   - Giao diện desktop Tkinter/ttk chia 3 tab tách biệt (`1. Quản lý dữ liệu`, `2. Lập & Tối ưu TKB`, `3. TKB đã lưu & Xuất file`).
   - Bộ kết xuất đồ họa vector PDF & raster PNG 200 DPI bằng `PyMuPDF` (`export_timetable_pdf`, `export_timetable_png`).

### 3.2. Thuật toán Quay lui cắt nhánh sớm & Hàm mục tiêu chấm điểm

- **Kiểm tra trùng tiết (biên đóng)**: Hai buổi học $m_1, m_2$ trùng nhau khi cùng Thứ và giao nhau trên đoạn tiết đóng:
  $$\text{conflict}(m_1, m_2) \iff (m_1.\text{day} = m_2.\text{day}) \land (m_1.\text{start} \le m_2.\text{end}) \land (m_2.\text{start} \le m_1.\text{end})$$
- **Cắt nhánh sớm**: Tại mỗi bước đệ quy chọn lớp cho học phần thứ $i$, ứng viên bị loại **ngay lập tức** nếu vi phạm ngày nghỉ cố định, vi phạm bộ lọc cứng giảng viên (áp dụng cho học phần có mở lớp của GV đó), hoặc trùng tiết với bất kỳ lớp nào đã chọn từ bước $0 \dots i-1$.
- **Hàm chấm điểm đa tiêu chí (`score_schedule`)**:

$$\text{Score} = 100 \pm 5 \times N_{\text{buổi}} - 10 \times N_{\text{ngày}} - 6 \times N_{\text{tiết trống}} - 8 \times N_{\text{tiết 1}} + 8 \times N_{\text{lớp đúng GV}}$$

Trong đó:
- **Ưu tiên buổi học** (Sáng / Chiều): $+5$ điểm cho mỗi buổi đúng khung mong muốn, $-5$ điểm cho buổi trái khung.
- **Ít ngày đến trường**: $-10$ điểm cho mỗi ngày phải đến trường.
- **Hạn chế tiết trống giữa giờ**: $-6$ điểm cho mỗi tiết trống xen giữa 2 buổi học trong cùng một ngày.
- **Tránh học quá sớm (tiết 1)**: $-8$ điểm cho mỗi buổi bắt đầu từ tiết 1.
- **Giảng viên ưu tiên**: $+8$ điểm cho mỗi lớp học phần có giảng viên nằm trong danh sách ưu tiên.

---

## 4. Báo cáo chi tiết chức năng & Hình ảnh thực tế ứng dụng

Toàn bộ ảnh chụp dưới đây được ghi nhận trực tiếp từ ứng dụng **Smart Course Scheduler** đang chạy thực tế trên bộ dữ liệu mở rộng gồm **8 học phần (22 tín chỉ), 24 lớp học phần, 30 buổi học** trải dài trên khung **12 tiết/ngày**.

---

### 4.1. Phân hệ 1 — Quản lý dữ liệu 3 cấp & Nhập/Xuất Excel–CSV

#### Hình 1: Giao diện tổng quan Tab 1 — Quản lý dữ liệu Master–Detail 3 cột
Giao diện Tab 1 bố trí thanh công cụ **Nhập / Xuất Excel (`.xlsx`) & CSV (`.csv`)** kết hợp nhãn thống kê tổng quan thời gian thực (`8 học phần (22 TC) | 24 lớp học phần | 30 buổi học`). Phía dưới là 3 bảng liên kết cha–con: chọn học phần `CT101` ở cột 1 sẽ tự động lọc 3 lớp (`CT101-01`, `CT101-02`, `CT101-03`) ở cột 2, và chọn `CT101-01` hiển thị chi tiết các buổi học ở cột 3.

![Tab 1 - Quản lý dữ liệu 3 cột](report_screenshots/01_tab1_quan_ly_du_lieu.png)

#### Hình 2: Chức năng Thêm / Sửa học phần
Hộp thoại nhập liệu cho phép thêm mới hoặc cập nhật Mã học phần (tự động chuẩn hóa chữ in hoa, chống trùng mã), Tên học phần và Số tín chỉ (kiểm tra bắt buộc là số nguyên dương).

![Tab 1 - Form Thêm / Sửa học phần](report_screenshots/02_tab1_form_hoc_phan.png)

#### Hình 3: Chức năng Thêm / Sửa buổi học
Hộp thoại cấu hình chi tiết từng buổi học thuộc một lớp học phần: Thứ (2–8), Tiết bắt đầu (1–12), Tiết kết thúc (1–12, đảm bảo `Từ tiết <= Đến tiết`) và Mã/Tên Giảng viên. Mọi thay đổi được lưu ngay xuống `schedule_data.json` và đồng bộ tức thời sang Tab 2 và Tab 3.

![Tab 1 - Form Thêm / Sửa buổi học](report_screenshots/03_tab1_form_buoi_hoc.png)

---

### 4.2. Phân hệ 2 — Lập lịch tự động, Cá nhân hóa & Xếp hạng tối ưu

#### Hình 4: Lập & Xếp hạng thời khóa biểu tối ưu mặc định (8 học phần — 22 tín chỉ)
Người dùng chọn toàn bộ 8 học phần (22 TC) trong khung danh sách có thanh cuộn (Canvas + Scrollbar), bật hai tiêu chí mặc định (*Ưu tiên ít ngày đến trường* và *Hạn chế tiết trống giữa giờ*) rồi nhấn **Tạo & Xếp hạng thời khóa biểu**.
- Hệ thống duyệt qua **6.561 tổ hợp**, tìm ra **1.350 phương án hợp lệ** và đưa phương án **Hạng #1 (60 điểm)** lên đầu.
- Kết quả tối ưu chỉ cần **4 ngày học (Thứ 2 – Thứ 5)**, **0 tiết trống giữa giờ**, nghỉ trọn Thứ 6 – Thứ 7 – Chủ nhật, hiển thị trực quan trên lưới 12 tiết có gộp ô và phân màu theo từng học phần.

![Tab 2 - Xếp hạng tối ưu mặc định Hạng #1](report_screenshots/04_tab2_toi_uu_mac_dinh.png)

#### Hình 5: Duyệt và so sánh các phương án thay thế (`Trước ◀` / `Sau ▶`)
Ứng dụng cho phép duyệt nhanh qua toàn bộ danh sách phương án đã xếp hạng để sinh viên so sánh trực quan sự thay đổi về lớp học phần, phân bổ buổi sáng/chiều và điểm tối ưu trước khi quyết định lưu.

![Tab 2 - Duyệt phương án thay thế Hạng #2](report_screenshots/05_tab2_duyet_phuong_an_2.png)

#### Hình 6: Bộ lọc cá nhân hóa — Ngày nghỉ cố định (T6, T7) + Ưu tiên học sáng + Tránh tiết 1
Khi sinh viên bật đồng thời ràng buộc cứng **Nghỉ cố định Thứ 6 & Thứ 7** cùng tiêu chí mềm **Ưu tiên học sáng (tiết 1–6)** và **Tránh học quá sớm tiết 1 (-8đ/buổi)**:
- Thuật toán cắt nhánh ngay **99,33%** không gian tìm kiếm, thu gọn còn **44 phương án thỏa mãn** chỉ trong **5,10 ms**.
- Lưới kết quả đảm bảo trống hoàn toàn Thứ 6, Thứ 7, CN và xếp hạng lại điểm tối ưu (36 điểm) theo đúng bộ tiêu chí mới.

![Tab 2 - Lọc ngày nghỉ T6, T7 và ưu tiên buổi sáng](report_screenshots/06_tab2_loc_ngay_nghi_buoi_sang.png)

#### Hình 7: Bộ lọc Giảng viên ưu tiên (`GV01, GV03`) kết hợp chế độ lọc cứng
Sinh viên nhập danh sách giảng viên mong muốn (`GV01, GV03`), tick **Chỉ lấy lớp của GV đã nhập (nếu môn có)** và chọn **Nghỉ cố định Thứ 7**:
- Hệ thống tự động áp dụng lọc cứng cho các môn có giảng viên `GV01` hoặc `GV03`, đồng thời cộng thưởng `+8đ` cho mỗi lớp khớp giảng viên ưu tiên.
- Kết quả tìm ra **235 phương án hợp lệ**, **Hạng #1 đạt 84 điểm** (4 ngày học, 0 tiết trống), chọn đúng các lớp `CT101-03 (GV01)`, `MA101-02 (GV03)`, `MA102-03 (GV03)`.

![Tab 2 - Lọc cứng Giảng viên ưu tiên](report_screenshots/07_tab2_loc_giang_vien.png)

#### Hình 8: Xử lý thông minh trường hợp ràng buộc quá chặt (Không có lịch hợp lệ)
Khi người dùng đặt điều kiện mâu thuẫn hoặc quá chặt (ví dụ yêu cầu nghỉ cố định cả Thứ 2, 3, 4, 5 và Thứ 7 cho 8 học phần), thuật toán cắt nhánh loại bỏ 100% không gian tổ hợp trong **0,02 ms**, hiển thị trạng thái rõ ràng `Phương án: 0 / 0 (Không có lịch thỏa mãn)` kèm cảnh báo gợi ý nới lỏng điều kiện, đồng thời tự động khóa các nút **Lưu TKB / Xuất ảnh PNG / Xuất PDF** để đảm bảo an toàn thao tác.

![Tab 2 - Cảnh báo không có lịch hợp lệ](report_screenshots/08_tab2_khong_co_lich_hop_le.png)

---

### 4.3. Phân hệ 3 — Quản lý TKB đã lưu & Chỉnh sửa đổi lớp chống trùng

#### Hình 9: Tab 3 — Danh sách các phương án TKB đã lưu & đối chiếu trực quan
Sinh viên có thể lưu nhiều phương án dự phòng khác nhau (ví dụ: *PA #1 - Tối ưu nhất*, *PA #2 - Nghỉ T6, T7 & Học sáng*, *PA #3 - Ưu tiên GV01, GV03*) vào tệp JSON. Tab 3 cho phép chọn từng phương án để xem chi tiết lưới thời khóa biểu, tổng tín chỉ, số ngày học, số tiết trống, thực hiện **Đổi tên**, **Xóa**, **Chỉnh sửa lớp** hoặc **Xuất PNG / PDF** trực tiếp.

![Tab 3 - Danh sách TKB đã lưu](report_screenshots/09_tab3_tkb_da_luu.png)

#### Hình 10: Hộp thoại Chỉnh sửa / Đổi lớp học phần có kiểm tra trùng lịch tức thời
Chức năng **Chỉnh sửa lớp** mở hộp thoại liệt kê toàn bộ 8 môn học kèm `Combobox` chọn lớp mới (hiển thị đầy đủ mã lớp, thứ, tiết và giảng viên). Khi nhấn **Lưu thay đổi**, hệ thống chạy bộ kiểm tra xung đột (`class_conflicts_with_schedule`) trước khi ghi đè — nếu phát hiện trùng tiết giữa 2 lớp bất kỳ, ứng dụng sẽ chặn lưu và báo rõ tên lớp bị xung đột.

![Tab 3 - Hộp thoại Chỉnh sửa đổi lớp chống trùng](report_screenshots/10_tab3_chinh_sua_doi_lop.png)

---

### 4.4. Phân hệ 4 — Kết xuất Thời khóa biểu chất lượng cao (PNG & PDF)

#### Hình 11: File ảnh PNG xuất ra từ ứng dụng (độ phân giải 200 DPI)
Chức năng **Xuất ảnh PNG** dựng bảng thời khóa biểu sắc nét (200 DPI) với tiêu đề, dòng tóm tắt thông số (Hạng, Điểm, Số ngày, Tiết trống, Tín chỉ), gộp ô theo khoảng tiết và mã màu hài hòa — thuận tiện lưu về điện thoại hoặc chia sẻ nhanh.

![Kết quả xuất ảnh PNG 200 DPI](report_screenshots/11_export_tkb_8hp_png.png)

#### Hình 12: Bản xem trước file PDF vector xuất ra từ ứng dụng
Chức năng **Xuất PDF** sử dụng thư viện `PyMuPDF` nhúng font hệ thống hỗ trợ đầy đủ dấu tiếng Việt, định dạng vector khổ ngang (Landscape) không vỡ nét khi phóng to hoặc in giấy.

![Kết quả xuất file PDF vector](report_screenshots/12_export_tkb_8hp_pdf_preview.png)

---

## 5. Đánh giá hiệu năng thực nghiệm

### Đánh giá hiệu năng thuật toán cắt nhánh sớm (Thực nghiệm 7 kịch bản)

Các số liệu dưới đây được đo trực tiếp bằng `time.perf_counter()` trên máy chạy ứng dụng (bao gồm toàn bộ thời gian **sinh tổ hợp quay lui + phân tích + chấm điểm + xếp hạng**):

| Kịch bản thực nghiệm | Tổng tổ hợp | PA hợp lệ | Tỷ lệ cắt nhánh | Thời gian xử lý | Hạng #1 (Điểm / Ngày / Trống) |
| :--- | --: | --: | --: | --: | :---: |
| 5 HP cơ bản (14 TC) — Không ràng buộc | 32 | 24 | 25,00% | **0,34 ms** | 70đ / 3 ngày / 0 trống |
| 8 HP mở rộng (22 TC) — Không ràng buộc | 6.561 | 1.350 | 79,42% | **55,79 ms** | 60đ / 4 ngày / 0 trống |
| 8 HP (22 TC) — Nghỉ cố định Thứ 7 | 6.561 | 530 | 91,92% | **27,07 ms** | 60đ / 4 ngày / 0 trống |
| 8 HP (22 TC) — Nghỉ Thứ 6 & Thứ 7 | 6.561 | 44 | 99,33% | **0,88 ms** | 60đ / 4 ngày / 0 trống |
| 8 HP (22 TC) — Nghỉ T6, T7 + Sáng + Tránh tiết 1 | 6.561 | 44 | 99,33% | **5,10 ms** | 36đ / 4 ngày / 0 trống |
| 8 HP (22 TC) — Lọc cứng GV01, GV03 | 6.561 | 607 | 90,75% | **32,86 ms** | 84đ / 4 ngày / 0 trống |
| 8 HP (22 TC) — Quá chặt (Nghỉ T2, T3, T4, T5) | 6.561 | 0 | 100,00% | **0,02 ms** | Không có lịch thỏa mãn |

**Nhận xét thực nghiệm:**
- Ngay cả khi mở rộng quy mô lên **8 học phần (22 tín chỉ, 6.561 tổ hợp)** không có bất kỳ ràng buộc nào, hệ thống vẫn phản hồi gần như tức thời (**55,79 ms**, nhanh hơn rất nhiều so với ngưỡng cảm nhận độ trễ 100 ms của người dùng).
- Khi sinh viên áp dụng càng nhiều ràng buộc cá nhân (ngày nghỉ cố định, lọc cứng giảng viên), tỷ lệ cắt nhánh sớm càng tăng mạnh (**90,75% – 99,33%**), giúp thời gian xử lý giảm xuống chỉ còn **0,88 ms – 32,86 ms**.
- Với kịch bản vô nghiệm (ràng buộc quá chặt), thuật toán cắt nhánh ngay từ các tầng đầu tiên và kết thúc chỉ sau **0,02 ms**.

---

## 6. Kết luận

Đồ án **Smart Course Scheduler** đã hoàn thiện trọn vẹn từ khâu phân tích bài toán, thiết kế cấu trúc dữ liệu 3 cấp, hiện thực thuật toán quay lui cắt nhánh sớm, xây dựng hàm chấm điểm tối ưu đa tiêu chí, giao diện desktop 3 tab trực quan, nhập/xuất Excel–CSV không cần thư viện ngoài, kết xuất ảnh PNG/PDF sắc nét, cho đến đóng gói phần mềm độc lập. Ứng dụng hoạt động ổn định, chính xác và sẵn sàng sử dụng thực tế cho sinh viên mỗi kỳ đăng ký tín chỉ.
