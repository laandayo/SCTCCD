# SCTCCD — Phần Mềm Quản Lý Hồ Sơ, Nhập Điểm & Xuất Biểu Mẫu Đào Tạo Tùy Biến

Phần mềm Desktop Windows (`.NET 8 / WPF`) xây dựng chuẩn theo kiến trúc `PROJECT_TEMPLATE_BLUEPRINT.md`, hỗ trợ tự động thu thập và hợp nhất dữ liệu từ phần mềm quản lý đào tạo của trường, nhập điểm nhanh, xuất Excel & in ấn toàn bộ hệ thống biểu mẫu đào tạo chuẩn cùng trình thiết kế mẫu Excel tùy biến.

## 📥 Tải Về Bản Chạy Ngay (`.exe`)

Truy cập mục **[Releases](https://github.com/laandayo/SCTCCD/releases)** (hoặc thẻ **Actions** → gói Artifact `SCTCCD-v1.1.0-Windows-EXE`):

- **`SCTCCD-v1.2.1-win-x64-Portable.exe`**: Bản chạy ngay 1 file duy nhất (đã tích hợp sẵn .NET 8 Runtime, mở trực tiếp trên mọi máy Windows 10/11 64-bit).
- **`SCTCCD-Setup-v1.2.1.exe`**: Bộ cài đặt tự động tạo biểu tượng ngoài Desktop & Start Menu.

---

## ✨ Tính Năng Trọng Tâm

1. **Thu thập & Hợp nhất dữ liệu thông minh (`.xlsx`, `.xls`, `.csv`)**:
   - **Mẫu 1 — Danh sách học viên (`HỒ SƠ SINH VIÊN` - 51 trường)**: Tự động đọc toàn bộ thông tin cá nhân, ngày sinh, dân tộc, hộ khẩu, cha mẹ, hồ sơ giấy tờ, trạng thái học tập, xếp loại.
   - **Mẫu 2 — Danh sách điểm môn học (`BẢNG ĐIỂM MÔN ...` - 30 cột & tương thích cả mẫu cũ)**: Tự động đọc một hoặc nhiều file điểm môn học của lớp (`HS 11..14`, `HS 21..26`, `TBKT`, `Thi 1..3`, `Lần 1..3`, `Lần học`, `Đăng ký`, `Hệ thống`), tự động ghép nối thông minh giữa mã lớp viết tắt (ví dụ `TCTHUDAK28`) với tên lớp đầy đủ (`Trung cấp Tin học ứng dụng A khóa 28`) và `Mã SV`.
2. **Danh sách Điểm môn học & Xuất Gộp Nhiều Môn (A, B, C...) Vào Chung 1 File Excel Từng Sheet**:
   - Nhập trực tiếp điểm `HS 11..14`, `HS 21..26`, % giờ vắng, SBD, Số tờ, Số phách, Đề số, Điểm Viết + Vấn đáp, Điểm GV hướng dẫn + Doanh nghiệp, Điểm Thi 1/2.
   - Tự động tính tức thì `TBKT`, xét **`Đủ điều kiện` / `Không đủ điều kiện`** dự thi, tính tổng kết môn (`0,4 * TBKT + 0,6 * Thi`), đọc điểm ra **chữ tiếng Việt**, tổng hợp **TBC học kỳ theo tín chỉ** và lọc **Danh sách học viên thi lại**.
   - **Xuất Nhiều Môn (Từng Sheet)**: Cho phép tích chọn các môn học A, B, C... của một lớp (ví dụ lớp Tin học ứng dụng có môn _HQT CSDL Access_, _Tin học văn phòng_, _Lập trình cơ bản_) để xuất gộp vào **chung 1 file Excel `.xlsx` dưới dạng từng Sheet riêng biệt** (hỗ trợ chọn kiểu mẫu từng Sheet: _Mẫu chuẩn 30 cột_, _Điểm tổng kết_, _Xét ĐK dự thi_, _Phòng thi_, hoặc _Mẫu Excel Tùy biến_).
3. **Kho 12 Biểu Mẫu Đào Tạo Chuẩn (Đầy đủ các Sheet từ File 2 + File 1 + File 3)**:
   1. Danh sách trích ngang học sinh / sinh viên
   2. Danh sách học sinh trúng tuyển biên chế lớp (kèm Quyết định)
   3. Danh sách kết quả xét điều kiện dự thi kết thúc MH/MĐ
   4. Danh sách học sinh dự thi kết thúc MH/MĐ (Thi Viết — SBD, Số tờ, Phách)
   5. Danh sách học sinh dự thi kết thúc MH/MĐ (Vấn đáp / Thực hành — Đề số, Điểm số & Điểm chữ)
   6. Phiếu tổng hợp điểm thi (Viết + Vấn đáp)
   7. Điểm tổng kết môn học / mô đun (`0,4*TBKT + 0,6*Thi`)
   8. Điểm tổng kết môn Thực tập trải nghiệm / Doanh nghiệp (`GVHD + Doanh nghiệp`)
   9. Bảng tổng hợp kết quả học tập - rèn luyện theo Học kỳ / Toàn khóa (kèm bảng thống kê tỷ lệ `XLHT`)
   10. Danh sách học sinh thi lại theo Học kỳ (gom nhóm theo môn La Mã `I, II, III...`)
   11. Xuất ngược Bảng điểm chi tiết môn chuẩn **File 1**
   12. Xuất ngược Hồ sơ sinh viên 51 cột chuẩn **File 3**
   - Hỗ trợ **Xuất trọn bộ Sổ điểm tổng hợp 10 Sheet vào chung 1 file `.xlsx`** giống hệt File 2, cùng chức năng **Xem trước bản in A4 & In trực tiếp**.
4. **Trình Thiết Kế & Lưu Mẫu Excel Tùy Biến**:
   - Import bất kỳ file mẫu `.xlsx` / `.xls` / `.csv` nào vào phần mềm.
   - Tùy biến ánh xạ từng cột Excel (`A, B, C...`) với hơn 60 trường dữ liệu đã thu thập của khóa và gán các biến tiêu đề (`{{ClassName}}`, `{{SubjectName}}`, `{{TeacherName}}`, `{{TodayDateLine}}`...).
   - Lưu mẫu vĩnh viễn trong thư viện phần mềm (kèm Xuất/Nhập gói mẫu `.sctpl.json`), xuất file `.xlsx` giữ nguyên 100% khung viền/định dạng gốc và in ấn trực tiếp.
5. **Giao diện Sáng / Tối & Tự Động Cập Nhật**:
   - Màn hình Intro `natie.gif` nền trong suốt chạy đúng 1 vòng lặp đầu.
   - Chuyển đổi nóng 2 tông màu **Light / Dark**, tự động kiểm tra và nâng cấp phiên bản mới qua **GitHub Releases** ngay trong mục Cài đặt.
