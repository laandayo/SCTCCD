<div align="center">

# 🎓 SCTCCD

### Hệ Thống Quản Lý Hồ Sơ, Nhập Điểm, Rèn Luyện & Xuất Biểu Mẫu Đào Tạo Toàn Diện

**Phần mềm Desktop Windows (`.NET 8 / WPF`) đồng bộ SQL Server 2022 theo thời gian thực — tối ưu cho công tác quản lý đào tạo, tổng hợp điểm, tổ chức thi, đánh giá rèn luyện và in ấn biểu mẫu chuẩn trường.**

<p>
  <a href="https://github.com/laandayo/SCTCCD/releases"><img src="https://img.shields.io/badge/Version-v3.0.0-2563EB?style=for-the-badge" alt="Version v3.0.0" /></a>
  <img src="https://img.shields.io/badge/.NET-8.0%20WPF-512BD4?style=for-the-badge&logo=dotnet&logoColor=white" alt=".NET 8 WPF" />
  <img src="https://img.shields.io/badge/Database-SQL%20Server%202022-CC2927?style=for-the-badge&logo=microsoftsqlserver&logoColor=white" alt="SQL Server 2022" />
  <img src="https://img.shields.io/badge/Excel-ClosedXML-107C41?style=for-the-badge&logo=microsoftexcel&logoColor=white" alt="ClosedXML" />
  <img src="https://img.shields.io/badge/Tests-54%2F54%20Passed-10B981?style=for-the-badge" alt="xUnit 54/54 Passed" />
  <img src="https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0078D6?style=for-the-badge&logo=windows&logoColor=white" alt="Windows x64" />
</p>

<p>
  <a href="#-tải-về-bản-chạy-ngay-exe">📥 Tải về (.exe)</a> •
  <a href="#-hệ-sinh-thái-tính-năng">✨ Tính năng</a> •
  <a href="#-kiến-trúc-hệ-thống">🏗️ Kiến trúc</a> •
  <a href="#-thiết-lập-sql-server-2022">🗄️ SQL Server</a> •
  <a href="#-dành-cho-lập-trình-viên">🛠️ Build & Test</a>
</p>

</div>

---

## 📥 Tải Về Bản Chạy Ngay (`.exe`)

Truy cập mục **[GitHub Releases](https://github.com/laandayo/SCTCCD/releases)** để tải bản phát hành mới nhất (**`v3.0.0`**) được đóng gói tự động qua GitHub Actions:

| Gói tải về | Mô tả | Yêu cầu hệ thống |
| :--- | :--- | :--- |
| **`SCTCCD-v3.0.0-win-x64-Portable.exe`** | Bản chạy ngay **1 file duy nhất** (đã tích hợp sẵn .NET 8 Runtime) | Windows 10 / 11 (64-bit) |
| **`SCTCCD-Setup-v3.0.0.exe`** | Bộ cài đặt tự động tạo lối tắt trên Desktop & Start Menu | Windows 10 / 11 (64-bit) |

> **Tự động cập nhật:** Ngay trong mục **Cài đặt & Cập nhật**, phần mềm hỗ trợ kiểm tra và tải bản mới trực tiếp từ GitHub Releases.

---

## ✨ Hệ Sinh Thái Tính Năng

### 1. 📊 Trang Tổng Quan Điều Hành Gọn Gàng
- **4 thẻ chỉ số KPI** súc tích: *Lớp học*, *Học viên* (đang học / nghỉ), *Môn học & Lịch thi*, *Rèn luyện & Giáo viên*.
- **Bảng Tổng Quan Lớp Học** tập trung vào thông tin cốt lõi: lọc theo **Khóa**, tìm nhanh theo tên lớp / mã lớp / GVCN; **nhấp đúp** vào lớp để mở thẳng danh sách học viên.
- **Thu gọn mặc định (`Expander`)**: Các công cụ ít dùng thường xuyên (*Thu thập dữ liệu Excel*, *Công cụ quản lý & Tệp `.sctccd`*) được xếp gọn để không gây rối mắt khi mở phần mềm.
- **Tìm kiếm lớp toàn cục** ngay trên thanh tiêu đề trên cùng (gõ không dấu, phím `↓`/`Enter` mở dropdown, `Esc` xóa nhanh).

### 2. 👥 Danh Sách Học Viên & Biên Chế Lớp (51 trường chuẩn)
- Quản lý trọn vẹn hồ sơ sinh viên chuẩn Mẫu 1 (thông tin cá nhân, hộ khẩu, cha/mẹ, hồ sơ giấy tờ, hệ TN, quyết định biên chế...).
- Chọn nhiều học viên trực quan bằng **Click / `Shift` + Click / `Ctrl` + Click** (bỏ cột checkbox rườm rà).
- **Flag bỏ học theo từng học kỳ** (`Kỳ 1` → `Kỳ 6`): không xóa mất dữ liệu gốc, tự động ẩn hoặc bôi màu vàng nhạt ở đúng kỳ bỏ học và các kỳ sau (giữ trống cột Ghi chú ở các kỳ trước đó).
- **Dropdown GV Chủ nhiệm** kết nối trực tiếp từ bảng `dbo.Teachers`, hiển thị badge GVCN và **nút SĐT bấm để tự copy vào Clipboard**.
- **Sửa Khóa & Niên khóa hàng loạt (Bulk)**, tự nhận diện khóa từ tên lớp (`khóa 28`, `khoá 28`, `K28`...).
- **Chuột phải → Xem Tổng Hợp Điểm & Hồ Sơ Học Viên** mở trang cá nhân trực quan cho từng em.

### 3. 📝 Danh Sách Điểm Môn Học, Khóa Dòng & Thi Lại
- **Bulk Import theo học kỳ** (kéo thả file/thư mục Excel): tự nhận diện môn học & tín chỉ từ **Danh mục Môn học** (hoặc ĐVHT trong file mà không làm thay đổi danh mục gốc), bỏ qua các cột thừa `HS 11..26` khi cần.
- **Khóa dòng điểm (`IsLocked`)**: chuột phải khóa/mở khóa từng dòng; dòng bị khóa tô màu xanh lá ngọc, chống sửa tay và **chống bị ghi đè khi Bulk Import lại**.
- **Đánh dấu môn `Không tính vào điểm tổng kết`**: vẫn hiển thị trong bảng điểm xuất ra nhưng không cộng điểm/tín chỉ vào TBC & tổng kết.
- **Tô màu trực quan khi xuất Excel**: ô điểm `= 0` nền xám đậm (`#616161`), ô điểm `< 5` nền xám nhạt (`#BDBDBD`), học viên bỏ học nền vàng nhạt (`#FFF263`), ô `TBKT < 5` tự cảnh báo vàng.
- **Xuất gộp thông minh**:
  - Xuất nhiều môn `A, B, C...` vào chung **1 file `.xlsx` nhiều Sheet**.
  - Xuất **Tổng hợp theo từng Kỳ (`Kỳ 1`, `Kỳ 2`, `Kỳ 3`...)** kèm **Sheet `TK` toàn khóa** (hiện tín chỉ từng môn).
- **Danh Sách Thi Lại**: tự động lọc theo quy tắc *(1) Vắng thi cả L1 & L2*, hoặc *(2) `TKM < 5` (ưu tiên TKM L2 nếu có thi lại)* — loại trừ học viên bỏ học. Hỗ trợ xuất riêng từng lớp, gộp theo kỳ hoặc **gộp nhiều lớp vào chung 1 Sheet duy nhất**.

### 4. 📋 In / Xuất Biên Bản Thi & Thi Lại Hàng Loạt
- Tích hợp **3 hình thức thi** theo đúng mẫu chuẩn của trường:
  - **Viết**: `DS LÝ THUYẾT`, `TỔNG KẾT LT`
  - **Thực hành**: `TỔNG KẾT THỰC HÀNH`, `DS THI THỰC HÀNH`
  - **Tiếng Anh**: `DS LÝ THUYẾT`, `TỔNG KẾT LT`, `PHIẾU TỔNG HỢP English`, `DS HS English`
- **Lưu lịch thi vĩnh viễn vào Database** (`dbo.ExamPaperSchedules` & `dbo.ExamRooms`): sắp xếp môn mới thêm lên đầu, popup quản lý phòng thi (chọn/tạo mới), `DatePicker` định dạng chuẩn **`dd/MM/yyyy`**, chọn buổi `Sáng`/`Chiều`, nút **`+1` ngày** và nút **`✕`** cho phép **bỏ trống Buổi/Ngày**.
- **Chế độ Thi Lại ngay trên lịch đã phân**:
  - Dropdown chuyển nhanh **`Thi Lần 1 (Tất cả HV đủ ĐK)`** ↔ **`Thi Lại (Chỉ HV thi lại từng môn)`**.
  - Nút **`🎯 Chỉ chọn môn có thi lại`**, hover cột **`HV dự thi`** xem danh sách chi tiết từng học viên thi lại.
  - Tự động thêm nhãn **`(THI LẠI)`**, đặt tên file **`BienBanThiLai_...`** và **bỏ qua môn 0 HV thi lại**.
- **Xuất / In nhiều lớp & đa kỳ**: hiển thị mọi cặp `(Lớp, Kỳ)` đã phân lịch, thống kê rõ số môn & số lượt theo **`Viết / Thực hành / Tiếng Anh`**, tự tách thư mục con `<Tên lớp>\Ky_x` khi xuất hàng loạt.

### 5. 🛡️ Danh Sách Rèn Luyện, Ngành & Giáo Viên
- **Import thông minh Word (`.docx`) & Excel (`.xlsx`)**:
  - Tự động bật **hộp thoại chọn Sheet** khi file Excel có nhiều sheet.
  - Nhận diện linh hoạt theo **từ khóa không dấu** (đọc được bảng Word gộp ô ngang `gridSpan` & dọc `vMerge`), ưu tiên **Tổng kết năm / Cả năm**, hỗ trợ cả **file chỉ có cột `Loại rèn luyện` / `Xếp loại`**.
  - Tự động khớp `Mã SV` theo lớp đang chọn ở thanh trên cùng bằng **Họ tên + Ngày sinh** (chịu được lệch dấu & đảo định dạng `MM/dd/yyyy ↔ dd/MM/yyyy`).
  - **Cửa sổ Xem trước (Preview)** cho phép sửa tay từng ô, chọn **`Năm học` từ dropdown Database**, khớp lại lớp rồi mới bấm lưu.
- **Thao tác nhanh trên bảng**:
  - Sắp xếp mặc định **A–Z theo `Mã SV`**.
  - Tự động cập nhật **`Loại RL`** ngay khi sửa tay điểm (ví dụ `71 → 81` tự đổi `Khá → Tốt`).
  - **Tạo năm học mới** tự nạp sẵn danh sách học viên của lớp đang chọn để nhập tay.
  - **⚡ Tính điểm tự động (tính bẩn)**: dựa theo GPA kỳ được chọn (`< 7.0 → 71đ Khá`, `≥ 7.0 → 73đ Khá`), có thống kê xem trước & tùy chọn ghi đè.
  - **🔄 Đổi / Chuyển năm học**: chuyển dữ liệu sang năm trống hoặc hoán đổi hai năm cho nhau.
  - **Xóa dòng chọn**: hỗ trợ `Shift`/`Ctrl` + Click, nút xóa, chuột phải hoặc phím `Delete`.
- **Báo cáo Tổng hợp Kết quả Học tập & Rèn luyện**: chọn nhiều lớp, **tự chọn kỳ riêng cho từng lớp**, tự động khớp năm học rèn luyện theo niên khóa của lớp, xuất Excel & in A4 theo từng Khoa và Tổng hợp toàn trường.
- **Danh sách Ngành** & **Giáo viên**: phân chia ngành/lớp và phân chủ nhiệm hàng loạt nhanh chóng; **click SĐT giáo viên tự sao chép vào Clipboard**.

### 6. 📑 Kho 12 Biểu Mẫu Chuẩn, Mẫu Tùy Biến & Print Preview A4
- Đầy đủ **12 biểu mẫu đào tạo chuẩn** và khả năng xuất trọn bộ Sổ điểm tổng hợp nhiều sheet.
- **Trình thiết kế Mẫu Excel tùy biến**: nạp file mẫu `.xlsx`/`.xls`/`.csv`, ánh xạ **60+ trường dữ liệu** và biến tiêu đề (`{{ClassName}}`, `{{SubjectName}}`, `{{TodayDateLine}}`...), giữ nguyên khung viền/định dạng gốc, lưu & chia sẻ gói `.sctpl.json`.
- **Print Preview A4 trực quan**: căn chỉnh độ rộng cột, chọn in dọc/ngang trực tiếp; định dạng in A4 của **Biên bản thi** khớp sát với file Excel.
- **Chuẩn Page Setup toàn phần mềm**: **100% file Excel xuất ra** đều mặc định **`Fit to 1 page wide by 1 page tall`** (`FitToPages(1, 1)`) và **`Center on page horizontally`** (`CenterHorizontally = true`).

### 7. 🗄️ SQL Server 2022, Đồng Bộ Realtime LAN & Backup `.bak`
- Chạy song song **Local JSON** (dự phòng an toàn) và **SQL Server 2022 (SSMS)**; hỗ trợ Windows Auth hoặc SQL Login (mật khẩu mã hóa an toàn bằng Windows DPAPI).
- **Đồng bộ thời gian thực giữa nhiều PC trong mạng LAN**: máy A sửa dữ liệu → SQL Server cập nhật `RowVersion` → máy B tự nhận biết và làm mới ngay lập tức, kèm cảnh báo xử lý xung đột.
- **Backup Database (`.bak`)** trực tiếp trong mục **Cài đặt** (tự gợi ý thư mục Backup mặc định của SQL Server).
- **Tra cứu SQL & Nhật ký đồng bộ** (`dbo.AppSyncLogs`) hỗ trợ lọc nhanh toàn trường và xuất Excel.

### 8. 🔒 Chế Độ Dò (Inspect Mode) & 4 Bảng Màu
- **Chế độ Dò bật mặc định mỗi khi mở app**: khóa toàn bộ thao tác thêm/sửa/xóa/import trên mọi trang và hộp thoại (kể cả *In biên bản thi* và *Phòng thi*), chỉ cho phép xem, lọc, xuất Excel và in ấn.
- **Giữ nút tròn ở thanh bên trái 2 giây** để chuyển mượt giữa:
  - **Chế độ Dò** (*Inspect Light / Inspect Dark* — tông xanh ngọc Emerald bảo vệ dữ liệu).
  - **Chế độ Chỉnh sửa** (*Light / Dark* — tông xanh dương Luminous Blue).
- Tối ưu tương phản đầy đủ cho **Dark Theme** trên mọi control (`ComboBox` chỉnh sửa được, `DatePicker`, `Calendar`, `ListBox`, `DataGrid`, `ToolTip`...).

---

## 🏗️ Kiến Trúc Hệ Thống

```mermaid
flowchart LR
    UI["WPF UI (Light / Dark / Inspect)"] --> VM["AppShellController (MVVM Shell)"]
    VM --> SVC["Core Services (ClosedXML / Docx XML / GradeCalculator)"]
    VM --> JSON["Local JSON Backup (.sctccd)"]
    VM --> SQL["SqlServerStorageService"]
    SQL --> DB[("SQL Server 2022 (SSMS)")]
    DB <--> SYNC["SqlRealtimeSyncService (RowVersion LAN)"]
    SVC --> OUT["Excel (.xlsx - Fit 1x1) & A4 Print Preview"]
```

### Cấu trúc thư mục chính

```text
SCTCCD/
├── app-metadata.props                  # Nguồn duy nhất cho tên app, phiên bản (v3.0.0), repo GitHub
├── build-release.ps1                   # Script chạy test xUnit, đóng gói Portable .exe & Setup .exe
├── database/
│   └── SCTCCD_Init_SSMS2022.sql        # Script khởi tạo đầy đủ schema SQL Server 2022 (SSMS)
├── src/SCTCCD/
│   ├── Models/                         # Domain models (Class, Student, Subject, Grade, Conduct, Teacher...)
│   ├── Services/                       # Excel/Word Import, GradeCalculator, Report/ExamPaper/Conduct/SQL Services
│   ├── Themes/                         # Light, Dark, InspectLight, InspectDark & ModernStyles.xaml
│   ├── ViewModels/                     # AppShellController (state, inspect guard, realtime SQL sync)
│   └── Views/
│       ├── Pages/                      # Overview, Students, StudentDetail, Grades, Catalog, Conduct, Departments, Teachers, Reports, Templates, SqlQuery, Settings
│       └── Dialogs/                    # BulkImport, ConductPreview, ExcelSheetPicker, AutoEstimate, SwapYear, ExamPaper, MultiClassExamPaper, Retake, PrintPreview...
└── tests/SCTCCD.Tests/                 # 54 bài kiểm thử tự động xUnit (net8.0)
```

---

## 🗄️ Thiết Lập SQL Server 2022 (SSMS)

1. Mở phần mềm → vào **Cài đặt & Cập nhật** → mục **Kết nối Cơ sở dữ liệu SQL Server**.
2. Bấm **Xuất Script SSMS (`.sql`)** hoặc **Copy Script SQL** (hoặc mở trực tiếp [SCTCCD_Init_SSMS2022.sql](database/SCTCCD_Init_SSMS2022.sql)).
3. Mở file trong **SQL Server Management Studio 2022** → nhấn **`F5`** để khởi tạo Database `SCTCCD_DB` cùng đầy đủ các bảng:
   - `dbo.SchoolClasses`, `dbo.Students`, `dbo.Subjects`, `dbo.StudentGrades`, `dbo.CustomTemplates`
   - `dbo.SubjectCatalog`, `dbo.ExamRooms`, `dbo.ExamPaperSchedules`
   - `dbo.ConductRecords`, `dbo.ConductAcademicYears`, `dbo.DepartmentGroups`, `dbo.Teachers`, `dbo.AppSyncLogs`
4. Quay lại **Cài đặt**, chọn `SQL Server (SSMS 2022)`, nhập `Server / Instance` (VD: `.\SQLEXPRESS` hoặc `IP,1433`), bấm **Kiểm Tra Kết Nối** → **Lưu Cấu Hình SQL**.
5. Khi cần sao lưu toàn bộ CSDL, bấm **`🗄️ Backup Database (.bak)`** ngay trong mục Cài đặt.

> **Lưu ý nâng cấp từ bản cũ:** Phần mềm có cơ chế tự động kiểm tra và nâng cấp các bảng/cột còn thiếu khi kết nối SQL Server, hoặc bồ có thể chạy lại file `SCTCCD_Init_SSMS2022.sql` an toàn (idempotent).

---

## 🛠️ Dành Cho Lập Trình Viên

### Yêu cầu
- **.NET 8 SDK** (trên Windows để build WPF; trên Linux/macOS vẫn chạy được toàn bộ bộ kiểm thử `SCTCCD.Tests`).

### Chạy kiểm thử tự động (xUnit)

```bash
dotnet test tests/SCTCCD.Tests/SCTCCD.Tests.csproj -c Release
```

### Đóng gói bản phát hành Windows (`.exe`)

```powershell
.\build-release.ps1 -Configuration Release -Runtime win-x64
```

Workflow GitHub Actions tự động đọc `<AppVersion>` từ [app-metadata.props](app-metadata.props), chạy toàn bộ test xUnit, xuất bản `Portable .exe` + `Setup .exe` và phát hành lên GitHub Releases.

---

<div align="center">
  <p><b>Quản Lý Điểm &amp; Biểu Mẫu Đào Tạo SCTCCD — v3.0.0</b></p>
  <p>Phát triển bởi <b>PT Khánh Lân</b> • <a href="https://github.com/laandayo/SCTCCD">github.com/laandayo/SCTCCD</a></p>
</div>
