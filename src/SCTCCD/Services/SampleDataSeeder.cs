using SCTCCD.Models;

namespace SCTCCD.Services;

public static class SampleDataSeeder
{
    public static void SeedRealisticCohortData(CohortWorkspace workspace)
    {
        var importer = new ExcelImportService();

        // 1. Nạp Lớp Trung cấp Tin học ứng dụng A khóa 28 (Danh sách học viên Mẫu 1 + 3 môn học Mẫu 2: Access, Tin học VP, Lập trình CB)
        importer.ImportCsvText(workspace, SampleStudentRosterTinHocK28ACsv, "DanhSachHocVien_TCTHUDAK28");
        importer.ImportCsvText(workspace, SampleSubjectGradeAccessTinHocK28ACsv, "BangDiem_Access_TCTHUDAK28");
        importer.ImportCsvText(workspace, SampleSubjectGradeOfficeTinHocK28ACsv, "BangDiem_TinHocVP_TCTHUDAK28");
        importer.ImportCsvText(workspace, SampleSubjectGradeProgTinHocK28ACsv, "BangDiem_LapTrinhCB_TCTHUDAK28");

        // 2. Nạp thêm Lớp Chế biến món ăn K28A & K29B để thử nghiệm đa khóa / đa ngành
        importer.ImportCsvText(workspace, SampleFile3K28ACsv, "DanhSachHocVien_CBMA_K28A");
        importer.ImportCsvText(workspace, SampleFile1K28ACsv, "BangDiem_CheBienMonAnAAu_K28A", "Học kỳ II (Năm thứ nhất)");
        importer.ImportCsvText(workspace, SampleRosterK29BCsv, "BienChe_K29B");
        importer.ImportCsvText(workspace, SampleSemester1K29BCsv, "TongHop_HK1_K29B");
    }

    public const string SampleStudentRosterTinHocK28ACsv = """
HỒ SƠ SINH VIÊN,,,,,,THÔNG TIN SINH VIÊN,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
Chọn,Mã SV,Họ đệm,Tên,Giới tính,Ngày sinh,Nhóm lớp,CMND,Nơi sinh,Dân tộc,Tôn giáo,Lớp học,Bậc đào tạo,Lớp VH,Số điện thoại,Điểm 1,Điểm 2,Điểm 3,Cán bộ tuyển sinh,Hộ khẩu thường trú,TĐHV,Địa chỉ liên lạc,Trường THPT,Năm TN,Số hiệu BTN,Tên mẹ,Điện thoại mẹ,Tên cha,Điện thoại cha,X.nhận C.tác,Giấy Báo Nhập học,Giấy KS,Giấy CMND,HKTT,C.nhận TN TT,Bằng TN,C.nhận / BTN khác,Bảng điểm,Học bạ,Ảnh thẻ,Học phí đợt 1,Nợ học phí,Quyết định,Trạng thái,Ghi chú,Xếp loại,TCB,Tỉnh-TP,Đối tượng miễn giảm,PT miễn,Quận-Huyện
Unchecked,TC04K28A01,Nguyễn Đàm Quốc,Bảo,Nam,07/10/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Hòa Trạch, Quảng Trị",,,,,,Đàm Thị Long,,Nguyễn Nhật Thanh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Hòa Trạch
Unchecked,TC04K28A02,Trần Văn,Dũng,Nam,06/07/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Bùi Thị Ngân,,Trần Văn Dương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A03,Trịnh Đức,Duy,Nam,11/08/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Trịnh Thị Hạnh,,,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A04,Nguyễn Tuấn,Đạt,Nam,08/05/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Phạm Thị Hương,,Nguyễn Trường Thành,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A05,Trần Hoàng,Đức,Nam,05/09/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Hoàng Thị Xinh,,Trần Văn Lương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A06,Võ Minh,Hiếu,Nam,18/10/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Nguyễn Thị Lan,,Võ Văn Phương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A07,Vũ Thị Ngọc,Huyền,Nam,15/12/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Phú Trạch, Quảng Trị",,,,,,Phạm Thị Hạnh ,,Vũ Văn Quý,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Phú Trạch
Unchecked,TC04K28A08,Nguyễn Chiến,Khang,Nam,02/10/2008,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Nguyễn Thị Xinh,,Nguyễn Thanh Sơn,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A09,Phạm Thành,Long,Nam,28/01/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Quảng Trạch, Quảng Trị",,,,,,Đặng Thị Năm,,Phạm Văn Châu,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Quảng Trạch
Unchecked,TC04K28A10,Nguyễn Hà,My,Nam,17/08/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Phú Trạch, Quảng Trị",,,,,,Nguyễn Thị Hà,,Nguyễn Văn Chiến,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Phú Trạch
Unchecked,TC04K28A11,Trần Minh,Nghĩa,Nam,19/10/2008,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Phường Bắc Gianh, Quảng Trị",,,,,,Nguyễn Thị Đuyền,,Trần Văn Dữ,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Phường Bắc Gianh
Unchecked,TC04K28A12,Nguyễn Thị Hồng,Ngọc,Nam,14/10/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Trung Thuần, Quảng Trị",,,,,,Trương Thị Tình,,Nguyễn Văn Sanh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Trung Thuần
Unchecked,TC04K28A13,Phạm Thị Như,Ngọc,Nam,24/05/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Xã Phú Trạch, Quảng Trị",,,,,,Từ Thị Hồng,,Phạm Thành Chung,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Xã Phú Trạch
Unchecked,TC04K28A14,Trần Thị Cát,Tường,Nam,14/08/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Phường Ba Đồn, Quảng Trị",,,,,,Vũ Thị Kim Oanh,,Trần Quang Chung,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Phường Ba Đồn
Unchecked,TC04K28A15,Nguyễn Văn,Thịnh,Nam,15/12/1990,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Quảng Hưng, Quảng Trạch, Quảng Bình",,,,,,Phạm Thị Ấn,,Nguyễn Văn Phòng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Đang học,,,,,,0,
Unchecked,TC04K28A16,Trình Thị,Thỏa,Nam,14/08/1976,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Quảng Châu, Quảng Trạch, Quảng Bình",,,,,,Đàm Thị Điểm,,Trình Văn Chài,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Đang học,,,,,,0,
Unchecked,TC04K28A17,Hoàng Thị Thùy,Trang,Nam,02/12/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Phường Ba Đồn, Quảng Trị",,,,,,Nguyễn Thị Hồng,,Nguyễn Văn Tuyết,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Phường Ba Đồn
Unchecked,TC04K28A18,Trần Việt,Hoàng,Nam,25/09/2009,0,,,Kinh,,Trung cấp Tin học ứng dụng A khóa 28,Trung cấp,,,0,0,0,,"Phường Ba Đồn, Quảng Trị",,,,,,Trần Thị Huyền,,Trần Văn Hùng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Unchecked,,Đang học,,,,Quảng Trị,,0,Phường Ba Đồn
""";

    public const string SampleSubjectGradeAccessTinHocK28ACsv = """
UBND TỈNH QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
TRƯỜNG CAO ĐẲNG KỸ THUẬT CÔNG - NÔNG NGHIỆP QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
BẢNG ĐIỂM MÔN D-HQTCSDLACES-HQT CSDL ACCESS _ LỚP TCTHUDAK28 _ NIÊN HỌC 2025 - 2026 _ HỌC KÌ 1,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
SINH VIÊN,,,,KT THƯỜNG XUYÊN (HS1),,,,KT ĐỊNH KÌ (HS2),,,,,,TBKT,KT HẾT MÔN,,,TKM,,,LẦN HỌC,,ĐĂNG KÝ,,,Hệ thống,,,
Mã SV,Họ đệm,Tên,Ngày sinh,HS 11,HS 12,HS 13,HS 14,HS 21,HS 22,HS 23,HS 24,HS 25,HS 26,TBKT,Thi 1,Thi 2,Thi 3,Lần 1,Lần 2,Lần 3,Nhóm,Lần học,Không ĐK,Điểm chuyển,Miễn học,Ngày tạo,Người tạo,Ngày sửa,Người sửa
TC04K28A01,Nguyễn Đàm Quốc,Bảo,07/10/2009,7,,,,8,7,7,,,,7.3,8,,,7.7,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A02,Trần Văn,Dũng,06/07/2009,8,,,,8,6,7,,,,7.1,9,,,8.2,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A03,Trịnh Đức,Duy,11/08/2009,7,,,,7,8,7,,,,7.3,8.5,,,8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A04,Nguyễn Tuấn,Đạt,08/05/2009,7,,,,8,6,7,,,,7,8.5,,,7.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A05,Trần Hoàng,Đức,05/09/2009,7,,,,7,6,8,,,,7,9,,,8.2,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A06,Võ Minh,Hiếu,18/10/2009,6,,,,8,7,7,,,,7.1,8,,,7.6,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A07,Vũ Thị Ngọc,Huyền,15/12/2009,7,,,,8,7,7,,,,7.3,8,,,7.7,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A08,Nguyễn Chiến,Khang,02/10/2008,8,,,,7,8,8,,,,7.7,8.5,,,8.2,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A09,Phạm Thành,Long,28/01/2009,8,,,,8,7,8,,,,7.7,9,,,8.5,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A10,Nguyễn Hà,My,17/08/2009,7,,,,7,8,8,,,,7.6,8.5,,,8.1,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A11,Trần Minh,Nghĩa,19/10/2008,6,,,,6,7,7,,,,6.6,8,,,7.4,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A12,Nguyễn Thị Hồng,Ngọc,14/10/2009,8,,,,8,6,7,,,,7.1,9,,,8.2,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A13,Phạm Thị Như,Ngọc,24/05/2009,9,,,,8,8,8,,,,8.1,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A14,Trần Thị Cát,Tường,14/08/2009,8,,,,8,8,8,,,,8,8,,,8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A15,Nguyễn Văn,Thịnh,15/12/1990,6,,,,7,7,7,,,,6.9,7.5,,,7.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A16,Trình Thị,Thỏa,14/08/1976,,,,,,,,,,,,0,,,0,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A17,Hoàng Thị Thùy,Trang,02/12/2009,7,,,,7,8,8,,,,7.6,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A18,Trần Việt,Hoàng,25/09/2009,7,,,,8,8,8,,,,7.9,8,,,8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
""";

    public const string SampleSubjectGradeOfficeTinHocK28ACsv = """
UBND TỈNH QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
TRƯỜNG CAO ĐẲNG KỸ THUẬT CÔNG - NÔNG NGHIỆP QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
BẢNG ĐIỂM MÔN D-THVP-TIN HỌC VĂN PHÒNG _ LỚP TCTHUDAK28 _ NIÊN HỌC 2025 - 2026 _ HỌC KÌ 1,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
SINH VIÊN,,,,KT THƯỜNG XUYÊN (HS1),,,,KT ĐỊNH KÌ (HS2),,,,,,TBKT,KT HẾT MÔN,,,TKM,,,LẦN HỌC,,ĐĂNG KÝ,,,Hệ thống,,,
Mã SV,Họ đệm,Tên,Ngày sinh,HS 11,HS 12,HS 13,HS 14,HS 21,HS 22,HS 23,HS 24,HS 25,HS 26,TBKT,Thi 1,Thi 2,Thi 3,Lần 1,Lần 2,Lần 3,Nhóm,Lần học,Không ĐK,Điểm chuyển,Miễn học,Ngày tạo,Người tạo,Ngày sửa,Người sửa
TC04K28A01,Nguyễn Đàm Quốc,Bảo,07/10/2009,8,8,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A02,Trần Văn,Dũng,06/07/2009,7,8,,,7,8,,,,,7.5,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A03,Trịnh Đức,Duy,11/08/2009,8,7,,,8,7,,,,,7.5,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A04,Nguyễn Tuấn,Đạt,08/05/2009,7,7,,,8,7,,,,,7.3,7.5,,,7.4,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A05,Trần Hoàng,Đức,05/09/2009,8,8,,,8,9,,,,,8.3,8.5,,,8.4,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A06,Võ Minh,Hiếu,18/10/2009,7,7,,,7,7,,,,,7,7.5,,,7.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A07,Vũ Thị Ngọc,Huyền,15/12/2009,8,8,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A08,Nguyễn Chiến,Khang,02/10/2008,8,9,,,8,8,,,,,8.2,9,,,8.7,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A09,Phạm Thành,Long,28/01/2009,9,8,,,9,8,,,,,8.5,9,,,8.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A10,Nguyễn Hà,My,17/08/2009,8,8,,,7,8,,,,,7.7,8,,,7.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A11,Trần Minh,Nghĩa,19/10/2008,7,7,,,7,6,,,,,6.7,7,,,6.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A12,Nguyễn Thị Hồng,Ngọc,14/10/2009,8,8,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A13,Phạm Thị Như,Ngọc,24/05/2009,9,9,,,8,9,,,,,8.7,9,,,8.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A14,Trần Thị Cát,Tường,14/08/2009,8,8,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A15,Nguyễn Văn,Thịnh,15/12/1990,7,7,,,7,7,,,,,7,7.5,,,7.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A16,Trình Thị,Thỏa,14/08/1976,,,,,,,,,,,,0,,,0,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A17,Hoàng Thị Thùy,Trang,02/12/2009,8,7,,,8,8,,,,,7.8,8,,,7.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A18,Trần Việt,Hoàng,25/09/2009,8,8,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
""";

    public const string SampleSubjectGradeProgTinHocK28ACsv = """
UBND TỈNH QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
TRƯỜNG CAO ĐẲNG KỸ THUẬT CÔNG - NÔNG NGHIỆP QUẢNG TRỊ,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
BẢNG ĐIỂM MÔN D-LTCB-LẬP TRÌNH CƠ BẢN _ LỚP TCTHUDAK28 _ NIÊN HỌC 2025 - 2026 _ HỌC KÌ 1,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
SINH VIÊN,,,,KT THƯỜNG XUYÊN (HS1),,,,KT ĐỊNH KÌ (HS2),,,,,,TBKT,KT HẾT MÔN,,,TKM,,,LẦN HỌC,,ĐĂNG KÝ,,,Hệ thống,,,
Mã SV,Họ đệm,Tên,Ngày sinh,HS 11,HS 12,HS 13,HS 14,HS 21,HS 22,HS 23,HS 24,HS 25,HS 26,TBKT,Thi 1,Thi 2,Thi 3,Lần 1,Lần 2,Lần 3,Nhóm,Lần học,Không ĐK,Điểm chuyển,Miễn học,Ngày tạo,Người tạo,Ngày sửa,Người sửa
TC04K28A01,Nguyễn Đàm Quốc,Bảo,07/10/2009,8,,,,8,7,,,,,7.6,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A02,Trần Văn,Dũng,06/07/2009,7,,,,7,8,,,,,7.4,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A03,Trịnh Đức,Duy,11/08/2009,8,,,,8,8,,,,,8,8.5,,,8.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A04,Nguyễn Tuấn,Đạt,08/05/2009,7,,,,7,7,,,,,7,7.5,,,7.3,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A05,Trần Hoàng,Đức,05/09/2009,8,,,,8,8,,,,,8,8,,,8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A06,Võ Minh,Hiếu,18/10/2009,7,,,,7,6,,,,,6.6,7,,,6.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A07,Vũ Thị Ngọc,Huyền,15/12/2009,7,,,,8,7,,,,,7.4,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A08,Nguyễn Chiến,Khang,02/10/2008,8,,,,8,9,,,,,8.4,8.5,,,8.5,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A09,Phạm Thành,Long,28/01/2009,8,,,,9,8,,,,,8.4,9,,,8.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A10,Nguyễn Hà,My,17/08/2009,7,,,,8,8,,,,,7.8,8,,,7.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A11,Trần Minh,Nghĩa,19/10/2008,6,,,,7,6,,,,,6.4,7,,,6.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A12,Nguyễn Thị Hồng,Ngọc,14/10/2009,8,,,,7,8,,,,,7.6,8.5,,,8.1,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A13,Phạm Thị Như,Ngọc,24/05/2009,9,,,,8,9,,,,,8.6,9,,,8.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A14,Trần Thị Cát,Tường,14/08/2009,8,,,,8,7,,,,,7.6,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A15,Nguyễn Văn,Thịnh,15/12/1990,6,,,,7,7,,,,,6.8,7,,,6.9,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A16,Trình Thị,Thỏa,14/08/1976,,,,,,,,,,,,0,,,0,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A17,Hoàng Thị Thùy,Trang,02/12/2009,7,,,,8,7,,,,,7.4,8,,,7.8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
TC04K28A18,Trần Việt,Hoàng,25/09/2009,8,,,,8,8,,,,,8,8,,,8,,,0,1,Unchecked,Unchecked,Unchecked,2026-04-15,duongthidiu,2026-04-15,duongthidiu
""";

    public const string SampleFile1K28ACsv = """
BẢNG ĐIỂM CHI TIẾT MÔN HỌC ,,,,,,,,,,,,,,,,,,,,,,,
Lớp: Trung cấp Kỹ thuật chế biến món ăn A khóa 28,,,,,,,,,,,,,,,,,,,,,,,
Môn học/mô đun: Chế biến món ăn Á-Âu,,,,,,,,,,,,,,,,,,,,,,,
TT,MÃ SỐ,HỌ ĐỆM,TÊN,HỆ SỐ 1,,,HỆ SỐ 2,,,,,,,,,,,TBKT,ĐIỂM THI,,TKM,,GHI CHÚ
,,,,1,2,3,4,5,6,7,8,9,10,11,12,13,14,,L1,L2,L1,L2,
TT,StudentCode,StudentFirstName,StudentLastName,Mark11,Mark12,Mark13,Mark21,Mark22,Mark23,Mark24,Mark25,Mark26,Mark27,Mark28,Mark29,Mark210,Mark211,TestAverage,Exam1,Exam2,Summary1,Summary2,Description
1,TC10K28A01,Phạm Tuấn,Anh,8,,,8,8,,,,,,,,,,8,8.5,,8.3,,
2,TC10K28A02,Nguyễn Đăng,Anh,8,,,8,8,,,,,,,,,,8,8,,8,,
3,TC10K28A03,Nguyễn Viết Hoàng,Anh,8,,,7,8,,,,,,,,,,7.6,7,,7.2,,
4,TC10K28A04,Nguyễn Lê Tuấn,Anh,,,,,,,,,,,,,,,,0,,0,,
5,TC10K28A05,Hoàng Khánh,Duy,7,,,8,7,,,,,,,,,,7.4,8,,7.8,,
6,TC10K28A06,Nguyễn Đức,Duy,8,,,8,8,,,,,,,,,,8,8,,8,,
7,TC10K28A07,Trần Viết,Đạt,7,,,7,8,,,,,,,,,,7.4,7,,7.2,,
8,TC10K28A08,Bùi Quốc,Hải,,,,,,,,,,,,,,,,0,,0,,
9,TC10K28A09,Nguyễn Hoàng,Hải,8,,,7,8,,,,,,,,,,7.6,7,,7.2,,
10,TC10K28A10,Nguyễn Diệu,Hằng,8,,,8,7,,,,,,,,,,7.6,9,,8.4,,
11,TC10K28A11,Nguyễn Thị Thanh,Hằng,7,,,8,7,,,,,,,,,,7.4,8,,7.8,,
12,TC10K28A12,Đinh Mạnh,Hùng,7,,,7,8,,,,,,,,,,7.4,8,,7.8,,
13,TC10K28A13,Đào Hữu Đức,Lộc,,,,,,,,,,,,,,,,0,,0,,
14,TC10K28A14,Hoàng Bảo,Nam,8,,,8,7,,,,,,,,,,7.6,8.5,,8.1,,
15,TC10K28A15,Phạm Thanh,Nam,8,,,8,7,,,,,,,,,,7.6,8.5,,8.1,,
16,TC10K28A16,Trần Tố,Nga,8,,,7,8,,,,,,,,,,7.6,8,,7.8,,
17,TC10K28A17,Hoàng Kim,Ngân,8,,,8,8,,,,,,,,,,8,9,,8.6,,
18,TC10K28A18,Phan Như,Ngọc,8,,,9,7,,,,,,,,,,8,9,,8.6,,
19,TC10K28A19,Lê Thị Hoài,Nhi,9,,,8,9,,,,,,,,,,8.6,9,,8.8,,
20,TC10K28A20,Trần Thị Yến,Nhi,8,,,9,8,,,,,,,,,,8.4,9,,8.8,,
21,TC10K28A21,Lê Thị Lan,Nhi,7,,,8,7,,,,,,,,,,7.4,8,,7.8,,
22,TC10K28A22,Phan Ngọc,Phú,7,,,7,8,,,,,,,,,,7.4,7,,7.2,,
23,TC10K28A23,Nguyễn Hà,Sang,,,,,,,,,,,,,,,,0,,0,,
24,TC10K28A24,Cao Thái,Sơn,7,,,8,7,,,,,,,,,,7.4,8,,7.8,,
25,TC10K28A25,Trương Tấn,Tài,,,,,,,,,,,,,,,,0,,0,,
26,TC10K28A26,Trần Ánh,Tuyết,8,,,8,8,,,,,,,,,,8,8,,8,,
27,TC10K28A27,Bùi Thị Phương,Thảo,7,,,8,9,,,,,,,,,,8.2,8,,8.1,,
28,TC10K28A28,Nguyễn Xuân,Thắng,7,,,8,7,,,,,,,,,,7.4,8,,7.8,,
29,TC10K28A29,Đào Thị Hoài,Thương,9,,,9,8,,,,,,,,,,8.6,9,,8.8,,
30,TC10K28A30,Trần Thị,Thương,8,,,7,8,,,,,,,,,,7.6,8,,7.8,,
31,TC10K28A31,Lê Thị Hoài,Thương,7,,,7,8,,,,,,,,,,7.4,7,,7.2,,
32,TC10K28A32,Nguyễn Bảo,Thy,8,,,9,8,,,,,,,,,,8.4,9,,8.8,,
33,TC10K28A33,Đỗ Thị Quỳnh,Trang,,,,,,,,,,,,,,,,0,,0,,
34,TC10K28A34,Nguyễn Ngọc Bảo,Trân,8,,,8,8,,,,,,,,,,8,8,,8,,
35,TC10K28A35,Đào Ngọc,Vy,8,,,9,8,,,,,,,,,,8.4,9,,8.8,,
""";

    public const string SampleFile3K28ACsv = """
HỒ SƠ SINH VIÊN,,,,,,THÔNG TIN SINH VIÊN,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
Chọn,Mã SV,Họ đệm,Tên,Giới tính,Ngày sinh,Nhóm lớp,CMND,Nơi sinh,Dân tộc,Tôn giáo,Lớp học,Bậc đào tạo,Lớp VH,Số điện thoại,Điểm 1,Điểm 2,Điểm 3,Cán bộ tuyển sinh,Hộ khẩu thường trú,TĐHV,Địa chỉ liên lạc,Trường THPT,Năm TN,Số hiệu BTN,Tên mẹ,Điện thoại mẹ,Tên cha,Điện thoại cha,X.nhận C.tác,Giấy Báo Nhập học,Giấy KS,Giấy CMND,HKTT,C.nhận TN TT,Bằng TN,C.nhận / BTN khác,Bảng điểm,Học bạ,Ảnh thẻ,Học phí đợt 1,Nợ học phí,Quyết định,Trạng thái,Ghi chú,Xếp loại,TCB,Tỉnh-TP,Đối tượng miễn giảm,PT miễn,Quận-Huyện
Unchecked,TC10K28A01,Phạm Tuấn,Anh,Nam,03/05/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0829722357,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Phạm Văn Sữu,,Bùi Thị Hoài Thương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.9,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A02,Nguyễn Đăng,Anh,Nam,29/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0914748321,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Lê Thị Thúy,,Nguyễn Quý Tâm,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.1,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A03,Nguyễn Viết Hoàng,Anh,Nam,10/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Hoàng Thị Na,,Nguyễn Viết Quý,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Trung bình,6.7,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A04,Nguyễn Lê Tuấn,Anh,Nam,28/11/2006,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0373708456,0,0,0,,"Phong Thủy, Lệ Thủy, Quảng Trị",THCS,,,,,Lê Thị Hải,,Nguyễn Xuân Hánh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,Quảng Trị,,0,Lệ Thủy
Unchecked,TC10K28A05,Hoàng Khánh,Duy,Nam,20/09/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0334327244,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Trần Thị Tâm,,Hoàng Đức Hướng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.4,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A06,Nguyễn Đức,Duy,Nam,04/07/2009,0,,,Kinh,Không,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,03393975566,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Hoàng Thị Thủy,,Nguyễn Quốc Huy,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.5,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A07,Trần Viết,Đạt,Nam,10/06/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0399702030,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Trần Thị Vĩnh Hồng,,Trần Viết Giáp,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A08,Bùi Quốc,Hải,Nam,07/05/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0942837361,0,0,0,,"Bắc Nghĩa, Đồng Hới, Quảng Trị",THCS,,,,,Cao Thị Kim Lương,,Bùi Văn Ngọc,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,Quảng Trị,,0,Đồng Hới
Unchecked,TC10K28A09,Nguyễn Hoàng,Hải,Nam,25/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0383420201,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Hoàng Thị Tươi,,Nguyễn Văn Thắng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.3,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A10,Nguyễn Diệu,Hằng,Nữ,14/11/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0378030471,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Hoàng Thị Lẫn,,Nguyễn Hải Hà,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.7,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A11,Nguyễn Thị Thanh,Hằng,Nữ,23/06/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0844363695,0,0,0,,"Xã Hoàn Lão, Quảng Trị",THCS,,,,,Nguyễn Thị Hoài,,Nguyễn Văn Hiền,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.5,Quảng Trị,,0,Xã Hoàn Lão
Unchecked,TC10K28A12,Đinh Mạnh,Hùng,Nam,13/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0773356095,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Đinh Thị Thiện,,Đinh Xuân Hiển,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.3,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A13,Đào Hữu Đức,Lộc,Nam,03/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0945758599,0,0,0,,"Nghĩa Ninh, Đồng Hới, Quảng Trị",THCS,,,,,Nguyễn Thị Minh Tuệ,,Đào Hữu Lượng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,Quảng Trị,,0,Đồng Hới
Unchecked,TC10K28A14,Hoàng Bảo,Nam,Nam,01/06/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0369200215,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Hoàng Thị Hải Hương,,Hoàng Văn Hạ,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.9,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A15,Phạm Thanh,Nam,Nam,27/12/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0886851066,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Nguyễn Thị Thanh,,Phạm Thanh Huân,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.2,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A16,Trần Tố,Nga,Nữ,02/06/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0343908175,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Trần Thị Linh,,Trần Văn Mười,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.6,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A17,Hoàng Kim,Ngân,Nữ,14/10/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0899572055,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Hoàng Thị Tươi,,Hoàng Trung Thực,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.9,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A18,Phan Như,Ngọc,Nữ,03/03/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,,0,0,0,,"Phường Đồng Thuận, Quảng Trị",THCS,,,,,Phan Thị Kim Cương,,Phan Lê Tân,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.1,Quảng Trị,,0,Phường Đồng Thuận
Unchecked,TC10K28A19,Lê Thị Hoài,Nhi,Nữ,09/07/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0985834720,0,0,0,,"Xã Sen Ngư, Quảng Trị",THCS,,,,,Trần Thị Hiến,,Lê Văn Minh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.3,Quảng Trị,,0,Xã Sen Ngư
Unchecked,TC10K28A20,Trần Thị Yến,Nhi,Nữ,12/08/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0818887369,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Trần Thị Hiệp,,Trần Văn Thống,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.2,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A21,Lê Thị Lan,Nhi,Nữ,20/08/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0961036957,0,0,0,,"Xã Quảng Ninh, Quảng Trị",THCS,,,,,Lê Thị Mừng,,Lê Văn Phong,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.4,Quảng Trị,,0,Xã Quảng Ninh
Unchecked,TC10K28A22,Phan Ngọc,Phú,Nữ,18/05/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0987534075,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Đặng Thị Xuyến,,Phan Nhất,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.4,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A23,Nguyễn Hà,Sang,Nữ,20/06/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0946674225,0,0,0,,"Bắc Nghĩa, Đồng Hới, Quảng Trị",THCS,,,,,Hà Thị Mỹ Trúc,,Nguyễn Lê Ánh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,Quảng Trị,,0,Đồng Hới
Unchecked,TC10K28A24,Cao Thái,Sơn,Nữ,02/03/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0348048957,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Trương Thị Hồng,,Cao Quốc Hương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.4,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A25,Trương Tấn,Tài,Nam,26/04/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0767695173,0,0,0,,Bảo Ninh,THCS,,,,,Phạm Thị Hương,,Trương Hoàng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,,,0,
Unchecked,TC10K28A26,Trần Ánh,Tuyết,Nữ,22/10/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0799108395,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Đặng Thị Thắm,,Trần Văn Xuẩn,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.7,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A27,Bùi Thị Phương,Thảo,Nữ,30/06/2008,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0776246176,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Hoàng Thị Hồng,,Bùi Quang Vinh,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.3,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A28,Nguyễn Xuân,Thắng,Nam,02/10/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,,0,0,0,,"Phường Đồng Hới, Quảng Trị",THCS,,,,,Lê Thị Bắc,,Nguyễn Văn Lương,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.6,Quảng Trị,,0,Phường Đồng Hới
Unchecked,TC10K28A29,Đào Thị Hoài,Thương,Nữ,02/03/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0854910851,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Đào Thị Thu,,Đào Văn Tiền,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8.2,Quảng Trị,,0,Phường Đồng Sơn
Unchecked,TC10K28A30,Trần Thị,Thương,Nữ,09/10/2008,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0961052081,0,0,0,,"Xã Quảng Ninh, Quảng Trị",THCS,,,,,Nguyễn Thị Thanh,,Trần Hữu Thông,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.6,Quảng Trị,,0,Xã Quảng Ninh
Unchecked,TC10K28A31,Lê Thị Hoài,Thương,Nữ,15/05/2008,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0378501127,0,0,0,,"Xã Quảng Ninh, Quảng Trị",THCS,,,,,Lê Quốc Ân,,Phùng Văn Tho,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Đang học,,Trung bình,6.7,Quảng Trị,,0,Xã Quảng Ninh
Unchecked,TC10K28A32,Nguyễn Bảo,Thy,Nữ,08/11/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0849992256,0,0,0,,"Xã Quảng Ninh, Quảng Trị",THCS,,,,,Nguyễn Thị Như,,Nguyễn Minh Tuấn,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.7,Quảng Trị,,0,Xã Quảng Ninh
Unchecked,TC10K28A33,Đỗ Thị Quỳnh,Trang,Nữ,14/09/2006,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0896538299,0,0,0,,Lệ Thủy,THCS,,,,,Trương Thị Tú,,Đỗ Trung Hải,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Thôi học,,,,,,0,
Unchecked,TC10K28A34,Nguyễn Ngọc Bảo,Trân,Nữ,18/05/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0393103277,0,0,0,,"Xã Quảng Ninh, Quảng Trị",THCS,,,,,Nguyễn Thị Thủy,,Nguyễn Văn Đăng,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Khá,7.5,Quảng Trị,,0,Xã Quảng Ninh
Unchecked,TC10K28A35,Đào Ngọc,Vy,Nữ,02/08/2009,0,,,Kinh,,Trung cấp Kỹ thuật chế biến món ăn A khóa 28,Trung cấp,,0836256120,0,0,0,,"Phường Đồng Sơn, Quảng Trị",THCS,,,,,Đào Thị Lân,,,,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,Unchecked,,Unchecked,Unchecked,Unchecked,Checked,Checked,,Tốt nghiệp,,Giỏi,8,Quảng Trị,,0,Phường Đồng Sơn
""";

    public const string SampleRosterK29BCsv = """
DANH SÁCH HỌC SINH TRÚNG TUYỂN BIÊN CHẾ LỚP  ,,,,,,,,,,
LỚP: TRUNG CẤP KỸ THUẬT CHẾ BIẾN MÓN ĂN B - KHÓA 29,,,,,,,,,,
TT,"Mã số HS, SV",Họ đệm,Tên,Ngày sinh,Phái,Dân tộc,Hộ khẩu thường trú,Hệ tốt nghiệp,Ngành học,Ghi chú
1,TC10K29B01,Nguyễn Minh,An,2010-06-30,Nam,Kinh,"Phường Đồng Hới, Quảng Trị",THCS,Kỹ thuật CBMA,
2,TC10K29B02,Trần Thái,Duy,2010-06-20,Nam,Kinh,"Quảng Ninh, Quảng Trị",THCS,Kỹ thuật CBMA,
3,TC10K29B03,Nguyễn Trần Tâm,Đan,28/07/2010,Nữ,Kinh,"Xã Minh Hóa, Quảng Trị",THCS,Kỹ thuật CBMA,
4,TC10K29B04,Nguyễn Anh,Khoa,2010-11-17,Nam,Kinh,"Phường Đồng Sơn, Quảng Trị",THCS,Kỹ thuật CBMA,
5,TC10K29B05,Trần Khánh,Linh,2010-05-20,Nam,Kinh,"Phường Đồng Sơn, Quảng Trị",THCS,Kỹ thuật CBMA,
6,TC10K29B06,Võ Hồ Anh,Long,2010-09-20,Nam,Kinh,"Phường Đồng Sơn, Quảng Trị",THCS,Kỹ thuật CBMA,
7,TC10K29B07,Trương Thị,Lương,10/02/2005,Nữ,Kinh,"Phường Đồng Hới, Quảng Trị",THCS,Kỹ thuật CBMA,
8,TC10K29B08,Đặng Hà Anh,Minh,06/12/2010,Nam,Kinh,"Phường Đồng Hới, Quảng Trị",THCS,Kỹ thuật CBMA,
9,TC10K29B09,Hồ Thị,Ngân,30/04/1998,Nữ,Bru-Vân Kiều,"Xã Kim Ngân, Quảng Trị",THCS,Kỹ thuật CBMA,
10,TC10K29B10,Lê Kiều,Phong,30/08/2010,Nam,Kinh,"Xã Quảng Ninh, Quảng Trị",THCS,Kỹ thuật CBMA,
""";

    public const string SampleSemester1K29BCsv = """
BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
LỚP: TRUNG CẤP KỸ THUẬT CHẾ BIẾN MÓN ĂN B - KHÓA 29,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
Học kì 1 (Năm thứ 1) - Khóa học 2025 - 2027,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,,
,,,,,,3,,,,,5,,,,,2,,,,,3,,,,,3,,,,,3,,,,,,,,,,,
TT,"Mã số HS, SV",Họ và tên,,"GT  (1. Nam, 0. Nữ)",Năm sinh,Giáo dục QP_AN,,,,,Kỹ năng giao tiếp,,,,,Kỹ thuật CB về CBMA,,,,,Tin học,,,,,Tổng quan du lịch,,,,,Văn hóa ẩm thực,,,,,TBC học tập,XL học tập,XL HK,Ghi chú,"TL, HL (ĐVHT)"
,,,,,,KT,Thi,,Đ.MH/MĐ,,KT,Thi,,Đ.MH/MĐ,,KT,Thi,,Đ.MH/MĐ,,KT,Thi,,Đ.MH/MĐ,,KT,Thi,,Đ.MH/MĐ,,KT,Thi,,Đ.MH/MĐ,,,,,
,,,,,,,L1,L2,L1,L2,,L1,L2,L1,L2,,L1,L2,L1,L2,,L1,L2,L1,L2,,L1,L2,L1,L2,,L1,L2,L1,L2,,,,,
1,TC10K29B01,Nguyễn Minh,An,,2010-06-30,7.7,8,,7.9,,8.3,8,,8.1,,8.1,8,,8,,8.5,8,,8.2,,7.4,9,,8.4,,8,8.5,,8.3,,8.1,Giỏi,,,
2,TC10K29B02,Trần Thái,Duy,,2010-06-20,7.3,8,,7.7,,6.1,8,,7.2,,7,7,,7,,7.3,7,,7.1,,6.7,8,,7.5,,7.1,7.5,,7.3,,7.3,Khá,,,
3,TC10K29B03,Nguyễn Trần Tâm,Đan,,28/07/2010,7,7,,7,,6.1,8,,7.2,,7.2,7,,7.1,,7.8,7.5,,7.6,,7,8.5,,7.9,,7.7,8,,7.9,,7.4,Khá,,,
4,TC10K29B04,Nguyễn Anh,Khoa,,2010-11-17,7.7,8,,7.9,,7.9,7,,7.4,,8.4,8,,8.2,,7.5,7.5,,7.5,,8,8,,8,,8,8,,8,,7.9,Khá,,,
5,TC10K29B05,Trần Khánh,Linh,,2010-05-20,7.4,7,,7.2,,7.3,7,,7.1,,7.4,7,,7.2,,7,7,,7,,8.4,7.5,,7.9,,8.3,6.5,,7.2,,7.3,Khá,,,
6,TC10K29B06,Võ Hồ Anh,Long,,2010-09-20,0,0,,0,,5.9,0,,2.4,,6.2,0,,2.5,,5.3,0,,2.1,,0,0,,0,,6.4,0,,2.6,,1.7,Yếu,,,
7,TC10K29B07,Trương Thị,Lương,,10/02/2005,7.4,7,,7.2,,7.1,8,,7.6,,7.8,9,,8.5,,7.5,7,,7.2,,8,8.5,,8.3,,8,8,,8,,7.9,Khá,,,
8,TC10K29B08,Đặng Hà Anh,Minh,,06/12/2010,7.7,7,,7.3,,7.9,7.5,,7.7,,8.4,8,,8.2,,7.5,7.5,,7.5,,8.1,7,,7.4,,8,8,,8,,7.8,Khá,,,
9,TC10K29B09,Hồ Thị,Ngân,,30/04/1998,7,7,,7,,5.7,8,,7.1,,7.6,9,,8.4,,6.8,6,,6.3,,8.7,8.5,,8.6,,8,8.5,,8.3,,7.8,Khá,,,
10,TC10K29B10,Lê Kiều,Phong,,30/08/2010,6.4,6,,6.2,,8.3,8,,8.1,,7.6,7,,7.2,,5.3,6,,5.7,,6.7,8,,7.5,,7.7,8.5,,8.2,,7.3,Khá,,,
""";
}
