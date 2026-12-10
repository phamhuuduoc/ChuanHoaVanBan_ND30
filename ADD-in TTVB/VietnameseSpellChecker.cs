using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Kiểm tra chính tả tiếng Việt (phân tích cấu trúc âm tiết + từ điển lỗi hay gặp),
    /// chuẩn mã Unicode NFC (TCVN 6909:2001), dấu câu và viết hoa theo Phụ lục II NĐ 30/2020/NĐ-CP.
    /// </summary>
    internal static class VietnameseSpellChecker
    {
        private static readonly HashSet<string> LegacyNonUnicodeFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".VnTime", ".VnTimeH", ".VnArial", ".VnArialH", ".VnUniverse", ".VnCourier",
            "VNI-Times", "VNI-Helve", "VNI-Aptima", "VNI-Book", "VNI-Top", "ABC"
        };

        private static readonly KeyValuePair<string, string>[] CommonTypos =
        {
            new KeyValuePair<string, string>("nghành", "ngành"),
            new KeyValuePair<string, string>("xát nhập", "sáp nhập"),
            new KeyValuePair<string, string>("sát nhập", "sáp nhập"),
            new KeyValuePair<string, string>("suất sắc", "xuất sắc"),
            new KeyValuePair<string, string>("xác xuất", "xác suất"),
            new KeyValuePair<string, string>("sử lý", "xử lý"),
            new KeyValuePair<string, string>("xữ lý", "xử lý"),
            new KeyValuePair<string, string>("xử lí", "xử lý"),
            new KeyValuePair<string, string>("bổ xung", "bổ sung"),
            new KeyValuePair<string, string>("bỗ sung", "bổ sung"),
            new KeyValuePair<string, string>("triễn khai", "triển khai"),
            new KeyValuePair<string, string>("chuyển khai", "triển khai"),
            new KeyValuePair<string, string>("kiễm tra", "kiểm tra"),
            new KeyValuePair<string, string>("kiểm cha", "kiểm tra"),
            new KeyValuePair<string, string>("kiễm điểm", "kiểm điểm"),
            new KeyValuePair<string, string>("kiễm soát", "kiểm soát"),
            new KeyValuePair<string, string>("nghiễm thu", "nghiệm thu"),
            new KeyValuePair<string, string>("phát triễn", "phát triển"),
            new KeyValuePair<string, string>("đề suất", "đề xuất"),
            new KeyValuePair<string, string>("trao đỗi", "trao đổi"),
            new KeyValuePair<string, string>("lảnh đạo", "lãnh đạo"),
            new KeyValuePair<string, string>("lãnh đao", "lãnh đạo"),
            new KeyValuePair<string, string>("lảnh tụ", "lãnh tụ"),
            new KeyValuePair<string, string>("chỉ đao", "chỉ đạo"),
            new KeyValuePair<string, string>("hướng dẩn", "hướng dẫn"),
            new KeyValuePair<string, string>("hổ trợ", "hỗ trợ"),
            new KeyValuePair<string, string>("nổ lực", "nỗ lực"),
            new KeyValuePair<string, string>("nguyên tắt", "nguyên tắc"),
            new KeyValuePair<string, string>("tắt cả", "tất cả"),
            new KeyValuePair<string, string>("bắc buộc", "bắt buộc"),
            new KeyValuePair<string, string>("bắt buột", "bắt buộc"),
            new KeyValuePair<string, string>("khắt phục", "khắc phục"),
            new KeyValuePair<string, string>("chặt chẻ", "chặt chẽ"),
            new KeyValuePair<string, string>("rỏ ràng", "rõ ràng"),
            new KeyValuePair<string, string>("đầy đũ", "đầy đủ"),
            new KeyValuePair<string, string>("cụ thễ", "cụ thể"),
            new KeyValuePair<string, string>("dữ kiến", "dự kiến"),
            new KeyValuePair<string, string>("dữ trù", "dự trù"),
            new KeyValuePair<string, string>("sữa chữa", "sửa chữa"),
            new KeyValuePair<string, string>("chỉnh sữa", "chỉnh sửa"),
            new KeyValuePair<string, string>("sữa đổi", "sửa đổi"),
            new KeyValuePair<string, string>("sữa lỗi", "sửa lỗi"),
            new KeyValuePair<string, string>("sữa bài", "sửa bài"),
            new KeyValuePair<string, string>("sữa lại", "sửa lại"),
            new KeyValuePair<string, string>("lổi", "lỗi"),
            new KeyValuePair<string, string>("chính tã", "chính tả"),
            new KeyValuePair<string, string>("thăm quan", "tham quan"),
            new KeyValuePair<string, string>("kỉ luật", "kỷ luật"),
            new KeyValuePair<string, string>("kĩ luật", "kỷ luật"),
            new KeyValuePair<string, string>("kĩ thuật", "kỹ thuật"),
            new KeyValuePair<string, string>("kĩ năng", "kỹ năng"),
            new KeyValuePair<string, string>("kỉ năng", "kỹ năng"),
            new KeyValuePair<string, string>("mĩ thuật", "mỹ thuật"),
            new KeyValuePair<string, string>("lí luận", "lý luận"),
            new KeyValuePair<string, string>("quản lí", "quản lý"),
            new KeyValuePair<string, string>("qui định", "quy định"),
            new KeyValuePair<string, string>("qui chế", "quy chế"),
            new KeyValuePair<string, string>("qui trình", "quy trình"),
            new KeyValuePair<string, string>("chuẩn đoán", "chẩn đoán"),
            new KeyValuePair<string, string>("chuẫn hóa", "chuẩn hóa"),
            new KeyValuePair<string, string>("giành cho", "dành cho"),
            new KeyValuePair<string, string>("dành giải", "giành giải"),
            new KeyValuePair<string, string>("chưng cầu", "trưng cầu"),
            new KeyValuePair<string, string>("xúc tích", "súc tích"),
            new KeyValuePair<string, string>("bàng giao", "bàn giao"),
            new KeyValuePair<string, string>("trình bài", "trình bày"),
            new KeyValuePair<string, string>("giãng dạy", "giảng dạy"),
            new KeyValuePair<string, string>("giảng day", "giảng dạy"),
            new KeyValuePair<string, string>("chủ trưong", "chủ trương"),
            new KeyValuePair<string, string>("chủ chương", "chủ trương"),
            new KeyValuePair<string, string>("tổng hộp", "tổng hợp"),
            new KeyValuePair<string, string>("phối hộp", "phối hợp"),
            new KeyValuePair<string, string>("nhiệm vủ", "nhiệm vụ"),
            new KeyValuePair<string, string>("thực hiên", "thực hiện"),
            new KeyValuePair<string, string>("thực hện", "thực hiện"),
            new KeyValuePair<string, string>("chính sát", "chính xác"),
            new KeyValuePair<string, string>("chính xát", "chính xác"),
            new KeyValuePair<string, string>("tỗ chức", "tổ chức"),
            new KeyValuePair<string, string>("tổ chứt", "tổ chức"),
            new KeyValuePair<string, string>("bảo đản", "bảo đảm"),
            new KeyValuePair<string, string>("đảm bão", "đảm bảo"),
            new KeyValuePair<string, string>("đãm bảo", "đảm bảo"),
            new KeyValuePair<string, string>("thông bão", "thông báo"),
            new KeyValuePair<string, string>("báo cáu", "báo cáo"),
            new KeyValuePair<string, string>("bão cáo", "báo cáo"),
            new KeyValuePair<string, string>("kết quã", "kết quả"),
            new KeyValuePair<string, string>("hiệu quã", "hiệu quả"),
            new KeyValuePair<string, string>("cơ sỡ", "cơ sở"),
            new KeyValuePair<string, string>("giãi pháp", "giải pháp"),
            new KeyValuePair<string, string>("giãi quyết", "giải quyết"),
            new KeyValuePair<string, string>("giải phát", "giải pháp"),
            new KeyValuePair<string, string>("biện phát", "biện pháp"),
            new KeyValuePair<string, string>("học xinh", "học sinh"),
            new KeyValuePair<string, string>("học sin", "học sinh"),
            new KeyValuePair<string, string>("giáo giục", "giáo dục"),
            new KeyValuePair<string, string>("thời giang", "thời gian"),
            new KeyValuePair<string, string>("tiếng việc", "tiếng Việt"),
            new KeyValuePair<string, string>("văn bãn", "văn bản"),
            new KeyValuePair<string, string>("biên bãn", "biên bản"),
            new KeyValuePair<string, string>("quyết đinh", "quyết định"),
            new KeyValuePair<string, string>("nghị đinh", "nghị định"),
            new KeyValuePair<string, string>("nghị quyêt", "nghị quyết"),
            new KeyValuePair<string, string>("kết luân", "kết luận"),
            new KeyValuePair<string, string>("chỉ thi", "chỉ thị"),
            new KeyValuePair<string, string>("tờ trinh", "tờ trình"),
            new KeyValuePair<string, string>("kế hoặch", "kế hoạch"),
            new KeyValuePair<string, string>("hoạt đọng", "hoạt động"),
            new KeyValuePair<string, string>("công tát", "công tác"),
            new KeyValuePair<string, string>("cán bô", "cán bộ"),
            new KeyValuePair<string, string>("chi bô", "chi bộ"),
            new KeyValuePair<string, string>("đảng bô", "đảng bộ"),
            new KeyValuePair<string, string>("đảng uy", "đảng ủy"),
            new KeyValuePair<string, string>("hội nghi", "hội nghị"),
            new KeyValuePair<string, string>("xã hôi", "xã hội"),
            new KeyValuePair<string, string>("chủ nghỉa", "chủ nghĩa"),
            new KeyValuePair<string, string>("độc lâp", "độc lập"),
            new KeyValuePair<string, string>("độc lặp", "độc lập"),
            new KeyValuePair<string, string>("kế họach", "kế hoạch"),
            new KeyValuePair<string, string>("hòan thành", "hoàn thành"),
            new KeyValuePair<string, string>("hòan thiện", "hoàn thiện"),
            new KeyValuePair<string, string>("tòan diện", "toàn diện"),
            new KeyValuePair<string, string>("tòan bộ", "toàn bộ"),
            new KeyValuePair<string, string>("tòan thể", "toàn thể"),
            new KeyValuePair<string, string>("họat động", "hoạt động"),
            new KeyValuePair<string, string>("ngòai ra", "ngoài ra"),
            new KeyValuePair<string, string>("lọai hình", "loại hình"),
            new KeyValuePair<string, string>("đòan thể", "đoàn thể"),
            new KeyValuePair<string, string>("đòan kết", "đoàn kết"),
            new KeyValuePair<string, string>("hiểu trưởng", "hiệu trưởng"),
            new KeyValuePair<string, string>("hiệu trưỡng", "hiệu trưởng"),
            new KeyValuePair<string, string>("phó hiểu trưởng", "phó hiệu trưởng"),
            new KeyValuePair<string, string>("hoàn thạnh", "hoàn thành"),
            new KeyValuePair<string, string>("chất lựong", "chất lượng"),
            new KeyValuePair<string, string>("chất lương", "chất lượng"),
            new KeyValuePair<string, string>("khen thưỡng", "khen thưởng"),
            new KeyValuePair<string, string>("bảo dưởng", "bảo dưỡng"),
            new KeyValuePair<string, string>("bồi dưởng", "bồi dưỡng"),
            new KeyValuePair<string, string>("tu dưởng", "tu dưỡng"),
            new KeyValuePair<string, string>("sắp sếp", "sắp xếp"),
            new KeyValuePair<string, string>("nhận sét", "nhận xét"),
            new KeyValuePair<string, string>("nghiêm tút", "nghiêm túc"),
            new KeyValuePair<string, string>("nghiêm chĩnh", "nghiêm chỉnh"),
            new KeyValuePair<string, string>("tính năn", "tính năng"),
            new KeyValuePair<string, string>("tiếp tụt", "tiếp tục"),
            new KeyValuePair<string, string>("trách nhiêm", "trách nhiệm"),
            new KeyValuePair<string, string>("quan chọng", "quan trọng"),
            new KeyValuePair<string, string>("quang trọng", "quan trọng"),
            new KeyValuePair<string, string>("cần thiếc", "cần thiết"),
            new KeyValuePair<string, string>("vắn đề", "vấn đề"),
            new KeyValuePair<string, string>("phân tít", "phân tích"),
            new KeyValuePair<string, string>("mụt đích", "mục đích"),
            new KeyValuePair<string, string>("mục đít", "mục đích"),
            new KeyValuePair<string, string>("đánh dá", "đánh giá"),
            new KeyValuePair<string, string>("phê duyêt", "phê duyệt"),
            new KeyValuePair<string, string>("tỗng kết", "tổng kết"),
            new KeyValuePair<string, string>("tổng kêt", "tổng kết"),
            new KeyValuePair<string, string>("nội rưng", "nội dung"),
            new KeyValuePair<string, string>("nỗi dung", "nội dung"),
            new KeyValuePair<string, string>("chương chình", "chương trình"),
            new KeyValuePair<string, string>("trương trình", "chương trình"),
            new KeyValuePair<string, string>("kính gữi", "kính gửi"),
            new KeyValuePair<string, string>("kính gũi", "kính gửi"),
            new KeyValuePair<string, string>("xử dụng", "sử dụng"),
            new KeyValuePair<string, string>("phát biễu", "phát biểu"),
            new KeyValuePair<string, string>("sai xót", "sai sót"),
            new KeyValuePair<string, string>("xãy ra", "xảy ra"),
            new KeyValuePair<string, string>("sãy ra", "xảy ra"),
            new KeyValuePair<string, string>("dể dàng", "dễ dàng"),
            new KeyValuePair<string, string>("cố gắn", "cố gắng"),
            new KeyValuePair<string, string>("chắc chắng", "chắc chắn"),
            new KeyValuePair<string, string>("chửa lỗi", "chữa lỗi"),
            new KeyValuePair<string, string>("sửa chửa", "sửa chữa"),
            new KeyValuePair<string, string>("chức vủ", "chức vụ"),
            new KeyValuePair<string, string>("trức vụ", "chức vụ"),
            new KeyValuePair<string, string>("thể thứt", "thể thức"),
            new KeyValuePair<string, string>("thễ thức", "thể thức"),
            new KeyValuePair<string, string>("phông chử", "phông chữ"),
            new KeyValuePair<string, string>("cở chữ", "cỡ chữ"),
            new KeyValuePair<string, string>("bảng mã củ", "bảng mã cũ"),
            new KeyValuePair<string, string>("mẩu mã", "mẫu mã"),
            new KeyValuePair<string, string>("hoàn hão", "hoàn hảo"),
            new KeyValuePair<string, string>("ngừơi", "người"),
            new KeyValuePair<string, string>("ngưòi", "người"),
            new KeyValuePair<string, string>("đươc", "được"),
            new KeyValuePair<string, string>("đượt", "được"),
            new KeyValuePair<string, string>("khôg", "không"),
            new KeyValuePair<string, string>("khônh", "không"),
            new KeyValuePair<string, string>("trườg", "trường"),
            new KeyValuePair<string, string>("phòg", "phòng"),
            new KeyValuePair<string, string>("chính ta", "chính tả"),
            new KeyValuePair<string, string>("văn ban", "văn bản"),
            new KeyValuePair<string, string>("thuc hien", "thực hiện"),
            new KeyValuePair<string, string>("kiem tra", "kiểm tra"),
            new KeyValuePair<string, string>("chinh ta", "chính tả"),
            new KeyValuePair<string, string>("van ban", "văn bản"),
            new KeyValuePair<string, string>("bao cao", "báo cáo"),
            new KeyValuePair<string, string>("ke hoach", "kế hoạch"),
            new KeyValuePair<string, string>("quyet dinh", "quyết định"),
            new KeyValuePair<string, string>("thong bao", "thông báo"),
            new KeyValuePair<string, string>("huong dan", "hướng dẫn"),
            new KeyValuePair<string, string>("nghi dinh", "nghị định"),
            new KeyValuePair<string, string>("nghi quyet", "nghị quyết"),
            new KeyValuePair<string, string>("giao vien", "giáo viên"),
            new KeyValuePair<string, string>("hoc sinh", "học sinh"),
            new KeyValuePair<string, string>("hieu truong", "hiệu trưởng"),
            new KeyValuePair<string, string>("chuc vu", "chức vụ"),
            new KeyValuePair<string, string>("phan mem", "phần mềm"),
            new KeyValuePair<string, string>("chuc nang", "chức năng"),
            new KeyValuePair<string, string>("tinh nang", "tính năng"),
            new KeyValuePair<string, string>("sua loi", "sửa lỗi"),
            new KeyValuePair<string, string>("phat hien", "phát hiện"),
            new KeyValuePair<string, string>("nguoi dung", "người dùng"),
            new KeyValuePair<string, string>("cong viec", "công việc"),
            new KeyValuePair<string, string>("the thuc", "thể thức"),
            new KeyValuePair<string, string>("quy dinh", "quy định"),
            new KeyValuePair<string, string>("noi dung", "nội dung"),
            new KeyValuePair<string, string>("chuong trinh", "chương trình"),
            new KeyValuePair<string, string>("cau hinh", "cấu hình"),
            new KeyValuePair<string, string>("tieng viet", "tiếng Việt"),
            new KeyValuePair<string, string>("trinh bay", "trình bày"),
            new KeyValuePair<string, string>("hoan thanh", "hoàn thành"),
            new KeyValuePair<string, string>("trien khai", "triển khai"),
            new KeyValuePair<string, string>("xu ly", "xử lý"),
            new KeyValuePair<string, string>("ket qua", "kết quả"),
            new KeyValuePair<string, string>("hieu qua", "hiệu quả"),
            new KeyValuePair<string, string>("chat luong", "chất lượng"),
            new KeyValuePair<string, string>("thoi gian", "thời gian"),
            new KeyValuePair<string, string>("trach nhiem", "trách nhiệm"),
            new KeyValuePair<string, string>("to chuc", "tổ chức"),
            new KeyValuePair<string, string>("de nghi", "đề nghị"),
            new KeyValuePair<string, string>("danh gia", "đánh giá"),
            new KeyValuePair<string, string>("tat ca", "tất cả"),
            new KeyValuePair<string, string>("quan trong", "quan trọng"),
            new KeyValuePair<string, string>("chinh xac", "chính xác"),
            new KeyValuePair<string, string>("khong the", "không thể"),
            new KeyValuePair<string, string>("nhu vay", "như vậy"),
            new KeyValuePair<string, string>("mặt định", "mặc định"),
            new KeyValuePair<string, string>("giữ liệu", "dữ liệu"),
            new KeyValuePair<string, string>("màng hình", "màn hình"),
            new KeyValuePair<string, string>("cửa xổ", "cửa sổ"),
            new KeyValuePair<string, string>("cửa sỗ", "cửa sổ"),
            new KeyValuePair<string, string>("nhắn nút", "nhấn nút"),
            new KeyValuePair<string, string>("công củ", "công cụ"),
            new KeyValuePair<string, string>("đoạn văng", "đoạn văn"),
            new KeyValuePair<string, string>("hộp thoai", "hộp thoại"),
            new KeyValuePair<string, string>("tự đọng", "tự động"),
            new KeyValuePair<string, string>("phát hiên", "phát hiện"),
            new KeyValuePair<string, string>("phát hện", "phát hiện"),
            new KeyValuePair<string, string>("chế đọ", "chế độ"),
            new KeyValuePair<string, string>("chế đỗ", "chế độ"),
            new KeyValuePair<string, string>("xố trang", "số trang"),
            new KeyValuePair<string, string>("số chang", "số trang"),
            new KeyValuePair<string, string>("phần mền", "phần mềm"),
            new KeyValuePair<string, string>("thay đỗi", "thay đổi"),
            new KeyValuePair<string, string>("lần lựơt", "lần lượt"),
            new KeyValuePair<string, string>("lần lượp", "lần lượt"),
            new KeyValuePair<string, string>("hiễu", "hiểu"),
            new KeyValuePair<string, string>("bãn", "bản"),
            new KeyValuePair<string, string>("quã", "quả"),
            new KeyValuePair<string, string>("triễn", "triển"),
            new KeyValuePair<string, string>("kiễm", "kiểm"),
            new KeyValuePair<string, string>("nghiễm", "nghiệm"),
            new KeyValuePair<string, string>("dẩn", "dẫn"),
            new KeyValuePair<string, string>("nhửng", "những"),
            new KeyValuePair<string, string>("chử", "chữ"),
            new KeyValuePair<string, string>("mổi", "mỗi"),
            new KeyValuePair<string, string>("rấc", "rất"),
            new KeyValuePair<string, string>("phãi", "phải"),
            new KeyValuePair<string, string>("trướt", "trước"),
            new KeyValuePair<string, string>("bướt", "bước"),
            new KeyValuePair<string, string>("nướt", "nước"),
            new KeyValuePair<string, string>("đượp", "được"),
            new KeyValuePair<string, string>("việp", "việc"),
            new KeyValuePair<string, string>("cũa", "của"),
            new KeyValuePair<string, string>("nhiểu", "nhiều"),
            new KeyValuePair<string, string>("ngưỡi", "người"),
            new KeyValuePair<string, string>("chường", "trường"),
            new KeyValuePair<string, string>("dúp", "giúp"),
            new KeyValuePair<string, string>("nhìu", "nhiều"),
            new KeyValuePair<string, string>("hếc", "hết"),
            new KeyValuePair<string, string>("nêng", "nên"),
            new KeyValuePair<string, string>("chên", "trên"),
            new KeyValuePair<string, string>("thựt", "thực"),
            new KeyValuePair<string, string>("chứt", "chức"),
            new KeyValuePair<string, string>("sịnh", "sinh"),
            new KeyValuePair<string, string>("thưỡng", "thưởng"),
            new KeyValuePair<string, string>("dưởng", "dưỡng"),
            new KeyValuePair<string, string>("tưỡng", "tưởng"),
            new KeyValuePair<string, string>("ngị", "nghị"),
            new KeyValuePair<string, string>("nghỵ", "nghị"),
            new KeyValuePair<string, string>("đãm", "đảm"),
            new KeyValuePair<string, string>("chĩnh", "chỉnh"),
            new KeyValuePair<string, string>("khẵng", "khẳng"),
            new KeyValuePair<string, string>("phẫm", "phẩm"),
            new KeyValuePair<string, string>("chuyễn", "chuyển"),
            new KeyValuePair<string, string>("tỗng", "tổng"),
            new KeyValuePair<string, string>("bỗ", "bổ"),
            new KeyValuePair<string, string>("thữ", "thử"),
            new KeyValuePair<string, string>("tãi", "tải"),
            new KeyValuePair<string, string>("gữi", "gửi"),
            new KeyValuePair<string, string>("xãy", "xảy"),
            new KeyValuePair<string, string>("sãy", "xảy"),
            new KeyValuePair<string, string>("cữa", "cửa"),
            new KeyValuePair<string, string>("giửa", "giữa"),
            new KeyValuePair<string, string>("đỗi", "đổi"),
            new KeyValuePair<string, string>("biễu", "biểu"),
            new KeyValuePair<string, string>("đúg", "đúng"),
            new KeyValuePair<string, string>("côg", "công"),
            new KeyValuePair<string, string>("gỳ", "gì"),
            new KeyValuePair<string, string>("khy", "khi"),
            new KeyValuePair<string, string>("thỳ", "thì"),
            new KeyValuePair<string, string>("vỳ", "vì"),
            new KeyValuePair<string, string>("chỷ", "chỉ"),
            new KeyValuePair<string, string>("nghỷ", "nghỉ"),
            new KeyValuePair<string, string>("nhỷ", "nhỉ")
        };

        private static readonly KeyValuePair<string, string>[] GovCapitalizationFixes =
        {
            new KeyValuePair<string, string>("Ủy ban Nhân dân", "Ủy ban nhân dân"),
            new KeyValuePair<string, string>("Uỷ ban Nhân dân", "Ủy ban nhân dân"),
            new KeyValuePair<string, string>("ủy ban nhân dân", "Ủy ban nhân dân"),
            new KeyValuePair<string, string>("Hội đồng Nhân dân", "Hội đồng nhân dân"),
            new KeyValuePair<string, string>("hội đồng nhân dân", "Hội đồng nhân dân"),
            new KeyValuePair<string, string>("Cộng hòa Xã hội Chủ nghĩa Việt Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam"),
            new KeyValuePair<string, string>("Cộng hoà Xã hội Chủ nghĩa Việt Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam"),
            new KeyValuePair<string, string>("Độc Lập - Tự Do - Hạnh Phúc", "Độc lập - Tự do - Hạnh phúc"),
            new KeyValuePair<string, string>("Độc lập – Tự do – Hạnh phúc", "Độc lập - Tự do - Hạnh phúc"),
            new KeyValuePair<string, string>("Sở Giáo Dục và Đào Tạo", "Sở Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Sở Giáo dục và Đào Tạo", "Sở Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Phòng Giáo Dục và Đào Tạo", "Phòng Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Phòng Giáo dục và Đào Tạo", "Phòng Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Bộ Giáo Dục và Đào Tạo", "Bộ Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Bộ Giáo dục và Đào Tạo", "Bộ Giáo dục và Đào tạo")
        };

        private static readonly KeyValuePair<string, string>[] PartyCapitalizationFixes =
        {
            new KeyValuePair<string, string>("Đảng Cộng Sản Việt Nam", "Đảng Cộng sản Việt Nam"),
            new KeyValuePair<string, string>("Ban chấp hành Trung ương", "Ban Chấp hành Trung ương"),
            new KeyValuePair<string, string>("Ban Chấp Hành Trung Ương", "Ban Chấp hành Trung ương"),
            new KeyValuePair<string, string>("ban chấp hành trung ương", "Ban Chấp hành Trung ương"),
            new KeyValuePair<string, string>("Ban thường vụ", "Ban Thường vụ"),
            new KeyValuePair<string, string>("Ban Thường Vụ", "Ban Thường vụ"),
            new KeyValuePair<string, string>("ban thường vụ", "Ban Thường vụ"),
            new KeyValuePair<string, string>("Uỷ ban Kiểm tra", "Ủy ban Kiểm tra"),
            new KeyValuePair<string, string>("Ủy ban kiểm tra", "Ủy ban Kiểm tra"),
            new KeyValuePair<string, string>("Ủy Ban Kiểm Tra", "Ủy ban Kiểm tra"),
            new KeyValuePair<string, string>("Văn phòng Trung Ương Đảng", "Văn phòng Trung ương Đảng"),
            new KeyValuePair<string, string>("Đảng bộ Xã", "Đảng bộ xã"),
            new KeyValuePair<string, string>("Đảng ủy Xã", "Đảng ủy xã"),
            new KeyValuePair<string, string>("Đảng ủy Đặc khu", "Đảng ủy đặc khu"),
            new KeyValuePair<string, string>("Đảng uỷ Đặc khu", "Đảng uỷ đặc khu"),
            new KeyValuePair<string, string>("Ban tuyên giáo và dân vận", "Ban Tuyên giáo và Dân vận"),
            new KeyValuePair<string, string>("Ban Tuyên Giáo và Dân Vận", "Ban Tuyên giáo và Dân vận"),
            new KeyValuePair<string, string>("Ban xây dựng Đảng", "Ban Xây dựng Đảng"),
            new KeyValuePair<string, string>("Ban tổ chức", "Ban Tổ chức"),
            new KeyValuePair<string, string>("Ban nội chính", "Ban Nội chính"),
            new KeyValuePair<string, string>("Chi Bộ", "Chi bộ")
        };

        private static readonly Regex RegexSpaceBeforePunct = new Regex(
            @"(?<=[A-Za-zÀ-ỹ0-9\)])\s+(?=[,\.;:\?\!\)])",
            RegexOptions.Compiled);

        private static readonly Regex RegexDoubleSpaces = new Regex(
            @"(?<=\S) {2,}(?=\S)",
            RegexOptions.Compiled);

        private static readonly Regex RegexMissingSpaceAfterPunct = new Regex(
            @"(?<=[A-Za-zÀ-ỹ][,;:\?\!])(?=\p{L})",
            RegexOptions.Compiled);

        private static readonly Regex RegexMissingSpaceAfterListNumber = new Regex(
            @"^\s*(?<num>\d{1,3})\.(?=\p{L})",
            RegexOptions.Compiled);

        private static readonly Regex RegexAsciiTelexTypo = new Regex(
            @"^(?:[a-zA-Z]{2,}[jJ]|[a-zA-Z]*(?:uw|uow|ieen|ieet|ieem|ieep|ieec|ieeng|uyeen|uyeet|ooi|aai|aau|eeu|uooi|uoon|uoot|uooc|uoong|uoom)[a-zA-Z]*|[b-df-hj-np-tv-zB-DF-HJ-NP-TV-Z]+(?:ai|ao|au|ay|eo|ia|iu|oa|oe|oi|ua|ui|uy)[fjxFJX]|[b-df-hj-np-tv-zB-DF-HJ-NP-TV-Z]+(?:ua|au|ay|oi|ui)r|[a-zA-Z]*(?:nh|ng|ch|tr|th|ph|kh|gh)[fjwFJW]|[a-zA-Z]{2,}(?:aa|ii|uu|cc|hh|gg|mm|nn))$",
            RegexOptions.Compiled);

        private static readonly HashSet<string> EnglishDoubleEndingExceptions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "inn", "egg", "hmm", "mmm", "err"
        };

        private static readonly Regex RegexDoublePunct = new Regex(
            @"(?<![\.])(?:,,|;;|::|,;|;,|,\.|\.,)(?!\.)",
            RegexOptions.Compiled);

        private static readonly Regex RegexRepeatedWord = new Regex(
            @"(?<![\p{L}\p{N}_])(?<w>[\p{L}]{2,})\s+\k<w>(?![\p{L}\p{N}_])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly HashSet<string> ValidReduplicatives = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "xa", "gần", "nhỏ", "to", "xinh", "xanh", "vàng", "trắng", "đen", "đỏ",
            "vui", "buồn", "lâu", "thường", "từ", "chậm", "nhanh", "nhẹ", "nặng",
            "kỹ", "kĩ", "rõ", "đều", "liền", "hàng", "lớp", "đời", "người", "nhà",
            "ngày", "năm", "tháng", "giờ", "phút", "giây", "đêm", "sáng", "chiều",
            "tối", "khắp", "nơi", "chỗ", "lúc", "khi", "ai", "đâu", "sao", "mãi",
            "luôn", "hay", "nhiều", "ít", "khẽ", "sâu", "cao", "dài", "rộng", "hẹp"
        };

        private static readonly Regex RegexMissingCapAfterSentence = new Regex(
            @"(?<=[\.\?\!]\s)(?<ch>\p{Ll})(?=\p{L}*)",
            RegexOptions.Compiled);

        private static readonly Regex RegexStickyWord = new Regex(
            @"\b[\p{Ll}]{2,}[\p{Lu}][\p{Ll}\p{Lu}]*\b",
            RegexOptions.Compiled);

        private static readonly Regex RegexWordToken = new Regex(
            @"[\p{L}]+",
            RegexOptions.Compiled);

        private static readonly HashSet<string> CommonAbbreviationsBeforeDot = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "v.v", "tp", "ths", "ts", "pgs", "gs", "đ/c", "qđ", "nđ", "tt", "ubnd", "hđnd", "p"
        };

        // Bộ vần tiếng Việt hợp lệ (không dấu thanh) sau khi tách âm đầu.
        private static readonly HashSet<string> ValidBaseRhymes = new HashSet<string>(StringComparer.Ordinal)
        {
            // Vần mở & nguyên âm đôi mở
            "a", "e", "ê", "i", "y", "o", "ô", "ơ", "u", "ư",
            "ia", "ua", "ưa", "oa", "oe", "uê", "uy", "uơ", "uya",
            // Bán âm cuối i / y / o / u
            "ai", "ay", "ây", "ôi", "ơi", "ui", "ưi", "oai", "oay", "uây", "uôi", "ươi",
            "ao", "au", "âu", "eo", "êu", "iu", "iêu", "yêu", "ưu", "oao", "oau", "oeo", "ươu", "uyu",
            // Âm cuối m
            "am", "ăm", "âm", "em", "êm", "im", "om", "ôm", "ơm", "um", "iêm", "yêm", "uôm", "ươm", "oam", "oăm", "oem",
            // Âm cuối n
            "an", "ăn", "ân", "en", "ên", "in", "on", "ôn", "ơn", "un", "iên", "yên", "uôn", "ươn",
            "oan", "oăn", "uân", "oen", "uên", "uyn", "uyên",
            // Âm cuối ng
            "ang", "ăng", "âng", "eng", "êng", "ong", "ông", "ung", "ưng", "iêng", "uông", "ương",
            "oang", "oăng", "uâng", "oong",
            // Âm cuối nh
            "anh", "ênh", "inh", "oanh", "uênh", "uynh", "ynh",
            // Âm cuối c
            "ac", "ăc", "âc", "ec", "oc", "ôc", "uc", "ưc", "iêc", "uôc", "ươc", "oac", "oăc", "ooc",
            // Âm cuối ch
            "ach", "êch", "ich", "oach", "uêch", "uych", "ych",
            // Âm cuối p
            "ap", "ăp", "âp", "ep", "êp", "ip", "op", "ôp", "ơp", "up", "iêp", "uôp", "ươp", "oap", "uyp", "yp",
            // Âm cuối t
            "at", "ăt", "ât", "et", "êt", "it", "ot", "ôt", "ơt", "ut", "ưt", "iêt", "yêt", "uôt", "ươt",
            "oat", "oăt", "uât", "oet", "uêt", "uyt", "uyêt", "yt"
        };

        private static readonly string[] OrderedOnsets =
        {
            "ngh", "ng", "nh", "ch", "tr", "th", "ph", "kh", "gh", "gi", "qu",
            "b", "c", "d", "đ", "g", "h", "k", "l", "m", "n", "p", "r", "s", "t", "v", "x"
        };

        internal static List<SpellingIssue> ScanDocument(Word.Document doc, AddInConfig config = null, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            List<SpellingIssue> issues = new List<SpellingIssue>();
            int count = doc.Paragraphs.Count;

            for (int i = 1; i <= count; i++)
            {
                Word.Range rng = doc.Paragraphs[i].Range;
                string fontName = rng.Font.Name;
                if (!string.IsNullOrEmpty(fontName) && LegacyNonUnicodeFonts.Contains(fontName))
                {
                    issues.Add(new SpellingIssue(
                        i,
                        "Bảng mã cũ",
                        fontName,
                        string.Empty,
                        $"Đoạn dùng phông bảng mã cũ ({fontName}), cần chuyển sang Unicode (Times New Roman).",
                        BuildExcerpt(CleanText(rng.Text), 0, 40),
                        canAutoFix: false,
                        isUnicodeNormalize: false));
                }

                string text = CleanText(rng.Text);
                if (string.IsNullOrWhiteSpace(text))
                {
                    continue;
                }

                // 1. Kiểm tra chuẩn Unicode dựng sẵn NFC (TCVN 6909:2001)
                if (!text.IsNormalized(NormalizationForm.FormC))
                {
                    issues.Add(new SpellingIssue(
                        i,
                        "Mã Unicode",
                        "[Unicode tổ hợp NFD]",
                        "[Unicode dựng sẵn NFC]",
                        "Đoạn chứa ký tự Unicode tổ hợp (dễ lỗi dấu khi tìm kiếm/in ấn), nên chuẩn hóa về Unicode dựng sẵn NFC.",
                        BuildExcerpt(text, 0, 50),
                        canAutoFix: true,
                        isUnicodeNormalize: true));
                }

                // Kiểm tra trên bản NFC để không làm nhiễu phân tích âm tiết khi chuỗi đang ở NFD.
                string nfcText = text.Normalize(NormalizationForm.FormC);
                HashSet<string> reportedInParagraph = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                List<KeyValuePair<int, int>> coveredSpans = new List<KeyValuePair<int, int>>();

                // 2. Kiểm tra từ dính chữ thường + chữ hoa (ví dụ: "trườngNăm")
                foreach (Match m in RegexStickyWord.Matches(nfcText))
                {
                    int splitPos = -1;
                    for (int k = 1; k < m.Value.Length; k++)
                    {
                        if (char.IsLower(m.Value[k - 1]) && char.IsUpper(m.Value[k]))
                        {
                            splitPos = k;
                            break;
                        }
                    }

                    if (splitPos > 0)
                    {
                        string fixedSplit = m.Value.Substring(0, splitPos) + " " + m.Value.Substring(splitPos);
                        reportedInParagraph.Add(m.Value);
                        issues.Add(new SpellingIssue(
                            i,
                            "Dính chữ",
                            m.Value,
                            fixedSplit,
                            $"Hai từ dính liền không có khoảng trắng: \"{m.Value}\" → \"{fixedSplit}\".",
                            BuildExcerpt(nfcText, m.Index, m.Length),
                            canAutoFix: true,
                            isUnicodeNormalize: false));
                    }
                }

                // 3. Kiểm tra lỗi từ vựng chính tả tiếng Việt thường gặp (ưu tiên cụm nhiều từ trước)
                List<KeyValuePair<string, string>> orderedTypos = new List<KeyValuePair<string, string>>(CommonTypos);
                orderedTypos.Sort((a, b) =>
                {
                    bool aMulti = a.Key.IndexOf(' ') >= 0;
                    bool bMulti = b.Key.IndexOf(' ') >= 0;
                    if (aMulti != bMulti) return aMulti ? -1 : 1;
                    return b.Key.Length.CompareTo(a.Key.Length);
                });

                foreach (KeyValuePair<string, string> pair in orderedTypos)
                {
                    string escaped = Regex.Escape(pair.Key).Replace(@"\ ", @"\s+");
                    string pattern = $@"(?<![\p{{L}}\p{{N}}_]){escaped}(?![\p{{L}}\p{{N}}_])";
                    foreach (Match m in Regex.Matches(nfcText, pattern, RegexOptions.IgnoreCase))
                    {
                        if ((config != null && config.IsWordIgnored(m.Value)) ||
                            OverlapsSpan(coveredSpans, m.Index, m.Length))
                        {
                            continue;
                        }
                        string fixedWord = MatchCase(m.Value, pair.Value);
                        reportedInParagraph.Add(m.Value);
                        coveredSpans.Add(new KeyValuePair<int, int>(m.Index, m.Index + m.Length));
                        issues.Add(new SpellingIssue(
                            i,
                            "Chính tả",
                            m.Value,
                            fixedWord,
                            $"Sai chính tả \"{m.Value}\" → nên sửa thành \"{fixedWord}\".",
                            BuildExcerpt(nfcText, m.Index, m.Length),
                            canAutoFix: true,
                            isUnicodeNormalize: false));
                    }
                }

                // 3b. Kiểm tra lặp từ liên tiếp (ví dụ: "và và", "của của")
                foreach (Match m in RegexRepeatedWord.Matches(nfcText))
                {
                    string word = m.Groups["w"].Value;
                    if (ValidReduplicatives.Contains(word) || OverlapsSpan(coveredSpans, m.Index, m.Length))
                    {
                        continue;
                    }
                    coveredSpans.Add(new KeyValuePair<int, int>(m.Index, m.Index + m.Length));
                    issues.Add(new SpellingIssue(
                        i,
                        "Chính tả",
                        m.Value,
                        word,
                        $"Lặp từ liên tiếp \"{m.Value}\" → nên rút gọn thành \"{word}\".",
                        BuildExcerpt(nfcText, m.Index, m.Length),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 4. Kiểm tra cấu trúc âm tiết tiếng Việt & lỗi gõ nhầm Telex/VNI
                foreach (Match m in RegexWordToken.Matches(nfcText))
                {
                    string token = m.Value;
                    if (reportedInParagraph.Contains(token) ||
                        OverlapsSpan(coveredSpans, m.Index, m.Length) ||
                        (config != null && config.IsWordIgnored(token)))
                    {
                        continue;
                    }

                    if (ContainsVietnameseSpecificChar(token))
                    {
                        if (!IsValidVietnameseSyllable(token, out string reason))
                        {
                            reportedInParagraph.Add(token);
                            bool hasFix = TrySuggestVietnameseWordFix(token, out string suggestion);
                            string msg = hasFix
                                ? $"Từ \"{token}\" sai chính tả ({reason}) → nên sửa thành \"{suggestion}\"."
                                : $"Từ \"{token}\" sai cấu trúc chính tả tiếng Việt ({reason}).";
                            issues.Add(new SpellingIssue(
                                i,
                                "Sai âm tiết TV",
                                token,
                                suggestion,
                                msg,
                                BuildExcerpt(nfcText, m.Index, m.Length),
                                canAutoFix: hasFix,
                                isUnicodeNormalize: false));
                        }
                    }
                    else if (token.Length >= 3 && !IsAllUpperCase(token) && !EnglishDoubleEndingExceptions.Contains(token) && RegexAsciiTelexTypo.IsMatch(token))
                    {
                        reportedInParagraph.Add(token);
                        bool hasFix = TryDecodeAsciiTelex(token, out string decoded);
                        string msg = hasFix
                            ? $"Từ \"{token}\" lỗi gõ phím Telex → nên sửa thành \"{decoded}\"."
                            : $"Từ \"{token}\" có dấu hiệu gõ nhầm phím Telex/VNI hoặc thừa ký tự.";
                        issues.Add(new SpellingIssue(
                            i,
                            "Sai âm tiết TV",
                            token,
                            decoded,
                            msg,
                            BuildExcerpt(nfcText, m.Index, m.Length),
                            canAutoFix: hasFix,
                            isUnicodeNormalize: false));
                    }
                }

                // 5. Kiểm tra viết hoa sai theo quy định riêng từng chuẩn (NĐ 30 hoặc Đảng 36-HD)
                KeyValuePair<string, string>[] capList = mode == DocumentStandardMode.Dang36HD
                    ? PartyCapitalizationFixes
                    : GovCapitalizationFixes;
                string capCategory = mode == DocumentStandardMode.Dang36HD ? "Viết hoa Đảng" : "Viết hoa NĐ 30";
                string capStdDesc = mode == DocumentStandardMode.Dang36HD ? "quy định văn bản Đảng" : "Phụ lục II NĐ 30";

                foreach (KeyValuePair<string, string> capPair in capList)
                {
                    string pattern = $@"(?<![\p{{L}}\p{{N}}_]){Regex.Escape(capPair.Key)}(?![\p{{L}}\p{{N}}_])";
                    foreach (Match m in Regex.Matches(nfcText, pattern, RegexOptions.None))
                    {
                        issues.Add(new SpellingIssue(
                            i,
                            capCategory,
                            m.Value,
                            capPair.Value,
                            $"Viết hoa chưa đúng {capStdDesc}: \"{m.Value}\" → \"{capPair.Value}\".",
                            BuildExcerpt(nfcText, m.Index, m.Length),
                            canAutoFix: true,
                            isUnicodeNormalize: false));
                    }
                }

                // 6. Kiểm tra viết hoa sau dấu kết thúc câu (. ? !)
                foreach (Match m in RegexMissingCapAfterSentence.Matches(nfcText))
                {
                    if (IsPrecededByAbbreviation(nfcText, m.Index))
                    {
                        continue;
                    }

                    int wordEnd = m.Index;
                    while (wordEnd < nfcText.Length && char.IsLetter(nfcText[wordEnd]))
                    {
                        wordEnd++;
                    }
                    string wrongWord = nfcText.Substring(m.Index, wordEnd - m.Index);
                    string fixedWord = char.ToUpper(wrongWord[0]) + wrongWord.Substring(1);
                    int ctxStart = Math.Max(0, m.Index - 2);
                    string origCtx = nfcText.Substring(ctxStart, (m.Index - ctxStart) + wrongWord.Length);
                    string fixedCtx = nfcText.Substring(ctxStart, m.Index - ctxStart) + fixedWord;
                    issues.Add(new SpellingIssue(
                        i,
                        "Viết hoa đầu câu",
                        origCtx,
                        fixedCtx,
                        $"Sau dấu kết thúc câu cần viết hoa chữ cái đầu: \"{wrongWord}\" → \"{fixedWord}\".",
                        BuildExcerpt(nfcText, m.Index, wrongWord.Length),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 7. Khoảng trắng thừa trước dấu câu
                foreach (Match m in RegexSpaceBeforePunct.Matches(nfcText))
                {
                    int start = Math.Max(0, m.Index - 1);
                    int len = Math.Min(nfcText.Length - start, m.Length + 2);
                    string snippet = nfcText.Substring(start, len);
                    string cleaned = nfcText[start] + nfcText[m.Index + m.Length].ToString();

                    issues.Add(new SpellingIssue(
                        i,
                        "Dấu câu",
                        snippet,
                        cleaned,
                        "Dư khoảng trắng trước dấu câu.",
                        BuildExcerpt(nfcText, m.Index, m.Length + 1),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 8. Hai khoảng trắng liên tiếp (bỏ qua dòng Số:     /... và dòng điền trống)
                if (!nfcText.StartsWith("Số:", StringComparison.OrdinalIgnoreCase) && !nfcText.Contains("..."))
                {
                    foreach (Match m in RegexDoubleSpaces.Matches(nfcText))
                    {
                        int start = Math.Max(0, m.Index - 1);
                        int len = Math.Min(nfcText.Length - start, m.Length + 2);
                        string snippet = nfcText.Substring(start, len);
                        string cleaned = nfcText[start] + " " + nfcText[m.Index + m.Length];

                        issues.Add(new SpellingIssue(
                            i,
                            "Khoảng trắng",
                            snippet,
                            cleaned,
                            "Có nhiều khoảng trắng liên tiếp.",
                            BuildExcerpt(nfcText, m.Index, m.Length),
                            canAutoFix: true,
                            isUnicodeNormalize: false));
                    }
                }

                // 9. Thiếu khoảng trắng sau dấu phẩy/chấm phẩy/hai chấm
                foreach (Match m in RegexMissingSpaceAfterPunct.Matches(nfcText))
                {
                    int start = Math.Max(0, m.Index - 1);
                    int len = Math.Min(nfcText.Length - start, 2);
                    string snippet = nfcText.Substring(start, len);
                    string cleaned = nfcText[start] + " " + nfcText[m.Index];

                    issues.Add(new SpellingIssue(
                        i,
                        "Dấu câu",
                        snippet,
                        cleaned,
                        "Thiếu khoảng trắng sau dấu câu.",
                        BuildExcerpt(nfcText, start, len),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 9b. Thiếu khoảng trắng sau số thứ tự đầu dòng (ví dụ: 1.Chuyển -> 1. Chuyển)
                Match listDotMatch = RegexMissingSpaceAfterListNumber.Match(nfcText);
                if (listDotMatch.Success)
                {
                    string orig = listDotMatch.Value.TrimStart();
                    string fixedNum = orig + " ";
                    issues.Add(new SpellingIssue(
                        i,
                        "Dấu câu",
                        orig,
                        fixedNum,
                        $"Thiếu khoảng trắng sau dấu chấm đánh số thứ tự: \"{orig}\" → \"{fixedNum}\".",
                        BuildExcerpt(nfcText, listDotMatch.Index, listDotMatch.Length + 10),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 9c. Dấu câu liền nhau sai (ví dụ: ,, ;; ,; ., ,.)
                foreach (Match m in RegexDoublePunct.Matches(nfcText))
                {
                    string fixedPunct = m.Value[m.Value.Length - 1].ToString();
                    issues.Add(new SpellingIssue(
                        i,
                        "Dấu câu",
                        m.Value,
                        fixedPunct,
                        $"Dư dấu câu liền nhau \"{m.Value}\" → \"{fixedPunct}\".",
                        BuildExcerpt(nfcText, m.Index, m.Length),
                        canAutoFix: true,
                        isUnicodeNormalize: false));
                }

                // 10. Bổ sung lỗi từ bộ kiểm tra gốc của Word nếu đoạn đang đặt ngôn ngữ Tiếng Việt
                if (rng.LanguageID == Word.WdLanguageID.wdVietnamese)
                {
                    foreach (Word.Range err in rng.SpellingErrors)
                    {
                        string errWord = CleanText(err.Text);
                        if (string.IsNullOrWhiteSpace(errWord) || reportedInParagraph.Contains(errWord))
                        {
                            continue;
                        }
                        reportedInParagraph.Add(errWord);
                        issues.Add(new SpellingIssue(
                            i,
                            "Word Proofing",
                            errWord,
                            string.Empty,
                            $"Word đánh dấu lỗi chính tả: \"{errWord}\".",
                            BuildExcerpt(nfcText, Math.Max(0, nfcText.IndexOf(errWord, StringComparison.Ordinal)), errWord.Length),
                            canAutoFix: false,
                            isUnicodeNormalize: false));
                    }
                }
            }

            return issues;
        }

        internal static bool NavigateToIssue(Word.Application app, Word.Document doc, SpellingIssue issue)
        {
            if (issue == null || issue.ParagraphIndex < 1 || issue.ParagraphIndex > doc.Paragraphs.Count)
            {
                return false;
            }

            Word.Range paraRange = doc.Paragraphs[issue.ParagraphIndex].Range;
            if (!issue.IsUnicodeNormalize && !string.IsNullOrEmpty(issue.OriginalText))
            {
                Word.Range matchRange = FindInParagraph(paraRange, issue.OriginalText);
                if (matchRange != null)
                {
                    matchRange.Select();
                    app.ActiveWindow.ScrollIntoView(matchRange, true);
                    return true;
                }
            }

            paraRange.Select();
            app.ActiveWindow.ScrollIntoView(paraRange, true);
            return true;
        }

        internal static bool ApplyFix(Word.Document doc, SpellingIssue issue)
        {
            if (issue == null || !issue.CanAutoFix || issue.ParagraphIndex < 1 || issue.ParagraphIndex > doc.Paragraphs.Count)
            {
                return false;
            }

            Word.Range paraRange = doc.Paragraphs[issue.ParagraphIndex].Range;
            if (issue.IsUnicodeNormalize)
            {
                bool changed = false;
                foreach (Word.Range wordRng in paraRange.Words)
                {
                    string w = wordRng.Text;
                    if (!string.IsNullOrEmpty(w) && !w.IsNormalized(NormalizationForm.FormC))
                    {
                        wordRng.Text = w.Normalize(NormalizationForm.FormC);
                        changed = true;
                    }
                }
                return changed;
            }

            if (string.IsNullOrEmpty(issue.OriginalText))
            {
                return false;
            }

            Word.Range found = FindInParagraph(paraRange, issue.OriginalText);
            if (found == null)
            {
                return false;
            }

            found.Text = issue.SuggestedText;
            return true;
        }

        internal static int ApplyAllAutoFixes(Word.Application app, Word.Document doc, IReadOnlyList<SpellingIssue> issues, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            int fixedCount = 0;
            string stdLabel = mode == DocumentStandardMode.Dang36HD ? "Đảng 05-HD" : "NĐ 30";
            DocumentStandardizer.RunInUndoTransaction(app, $"Sửa lỗi chính tả ({stdLabel})", () =>
            {
                foreach (SpellingIssue issue in issues)
                {
                    if (issue.CanAutoFix && ApplyFix(doc, issue))
                    {
                        fixedCount++;
                    }
                }
            });
            return fixedCount;
        }

        private static bool IsValidVietnameseSyllable(string rawWord, out string reason)
        {
            reason = string.Empty;
            string lower = rawWord.ToLower(CultureInfo.GetCultureInfo("vi-VN"));

            // Phân tách dấu thanh trên từng nguyên âm bằng NFD.
            string nfd = lower.Normalize(NormalizationForm.FormD);
            StringBuilder baseBuilder = new StringBuilder(lower.Length);
            int toneCount = 0;
            char toneMark = '\0';
            int toneBaseCharIndex = -1;

            foreach (char ch in nfd)
            {
                if (IsVietnameseToneMark(ch))
                {
                    toneCount++;
                    toneMark = ch;
                    toneBaseCharIndex = baseBuilder.ToString().Normalize(NormalizationForm.FormC).Length - 1;
                }
                else
                {
                    baseBuilder.Append(ch);
                }
            }

            if (toneCount > 1)
            {
                reason = "thừa dấu thanh";
                return false;
            }

            string baseLower = baseBuilder.ToString().Normalize(NormalizationForm.FormC);

            // Tách âm đầu
            string onset = string.Empty;
            string rhyme = baseLower;
            foreach (string candidate in OrderedOnsets)
            {
                if (baseLower.StartsWith(candidate, StringComparison.Ordinal))
                {
                    // Xử lý riêng "gi" đứng trước nguyên âm khác (vd: "gì" -> onset="g", rhyme="i"; "giờ" -> onset="gi", rhyme="ơ").
                    if (candidate == "gi" && baseLower.Length == 2)
                    {
                        onset = "g";
                        rhyme = "i";
                    }
                    else if (candidate == "gi" && baseLower.Length > 2 && !IsVowelBase(baseLower[2]))
                    {
                        onset = "g";
                        rhyme = baseLower.Substring(1);
                    }
                    else
                    {
                        onset = candidate;
                        rhyme = baseLower.Substring(candidate.Length);
                    }
                    break;
                }
            }

            if (string.IsNullOrEmpty(rhyme) || !ValidBaseRhymes.Contains(rhyme))
            {
                reason = "vần không hợp lệ";
                return false;
            }

            // Quy tắc kết hợp âm đầu & vần tiếng Việt
            char firstRhymeChar = rhyme[0];
            if (onset == "c" && (firstRhymeChar == 'e' || firstRhymeChar == 'ê' || firstRhymeChar == 'i' || firstRhymeChar == 'y'))
            {
                reason = "c không đi với e/ê/i/y";
                return false;
            }
            if (onset == "g" && (firstRhymeChar == 'e' || firstRhymeChar == 'ê' || firstRhymeChar == 'y'))
            {
                reason = "g không đi với e/ê/y (phải dùng gh)";
                return false;
            }
            if (onset == "ng" && (firstRhymeChar == 'e' || firstRhymeChar == 'ê' || firstRhymeChar == 'i' || firstRhymeChar == 'y'))
            {
                reason = "ng không đi với e/ê/i/y (phải dùng ngh)";
                return false;
            }
            if ((onset == "gh" || onset == "ngh") && firstRhymeChar != 'e' && firstRhymeChar != 'ê' && firstRhymeChar != 'i')
            {
                reason = $"{onset} chỉ đi với e/ê/i";
                return false;
            }
            if ((rhyme == "ynh" || rhyme == "ych" || rhyme == "yt" || rhyme == "yp") && onset != "qu")
            {
                reason = "vần ynh/ych/yt/yp chỉ đi sau qu";
                return false;
            }
            if (onset == "k" && firstRhymeChar != 'e' && firstRhymeChar != 'ê' && firstRhymeChar != 'i' && firstRhymeChar != 'y')
            {
                reason = "k chỉ đi với e/ê/i/y";
                return false;
            }
            if (onset == "qu" && (firstRhymeChar == 'u' || firstRhymeChar == 'ư'))
            {
                reason = "qu không đi trực tiếp với vần bắt đầu bằng u/ư";
                return false;
            }
            if (rhyme == "y" && onset != string.Empty &&
                onset != "h" && onset != "k" && onset != "l" && onset != "m" &&
                onset != "qu" && onset != "s" && onset != "t" && onset != "v")
            {
                reason = $"âm đầu \"{onset}\" không đi với y";
                return false;
            }
            if (rhyme.StartsWith("yê", StringComparison.Ordinal) && onset != string.Empty && onset != "qu")
            {
                reason = $"âm đầu \"{onset}\" phải dùng iê thay vì yê";
                return false;
            }

            // Âm cuối tắc vô thanh (-c, -ch, -p, -t) CHỈ mang thanh sắc (\u0301) hoặc nặng (\u0323).
            if (rhyme.EndsWith("c", StringComparison.Ordinal) ||
                rhyme.EndsWith("ch", StringComparison.Ordinal) ||
                rhyme.EndsWith("p", StringComparison.Ordinal) ||
                rhyme.EndsWith("t", StringComparison.Ordinal))
            {
                if (toneMark != '\u0301' && toneMark != '\u0323')
                {
                    reason = "âm cuối c/ch/p/t chỉ mang thanh sắc hoặc nặng";
                    return false;
                }
            }

            // Kiểm tra đặt nhầm dấu thanh lên âm đệm hoặc nguyên âm đầu của nguyên âm đôi (ví dụ: tòan, họach, qúy, tíên, cúôn)
            if (toneCount == 1 && toneBaseCharIndex >= onset.Length)
            {
                int posInRhyme = toneBaseCharIndex - onset.Length;
                if ((rhyme.StartsWith("oa", StringComparison.Ordinal) ||
                     rhyme.StartsWith("oă", StringComparison.Ordinal) ||
                     rhyme.StartsWith("oe", StringComparison.Ordinal)) &&
                    rhyme.Length >= 3 && posInRhyme == 0)
                {
                    reason = "đặt sai vị trí dấu thanh";
                    return false;
                }
                if (rhyme.StartsWith("uy", StringComparison.Ordinal) && rhyme.Length >= 3 && posInRhyme == 0)
                {
                    reason = "đặt sai vị trí dấu thanh";
                    return false;
                }
                if ((rhyme.StartsWith("ươ", StringComparison.Ordinal) ||
                     rhyme.StartsWith("iê", StringComparison.Ordinal) ||
                     rhyme.StartsWith("uô", StringComparison.Ordinal) ||
                     rhyme.StartsWith("yê", StringComparison.Ordinal) ||
                     rhyme.StartsWith("uê", StringComparison.Ordinal)) &&
                    posInRhyme == 0)
                {
                    reason = "đặt dấu thanh nhầm lên nguyên âm thứ nhất";
                    return false;
                }
            }

            return true;
        }

        private static bool ContainsVietnameseSpecificChar(string word)
        {
            foreach (char c in word)
            {
                if (c > 127)
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsAllUpperCase(string word)
        {
            foreach (char c in word)
            {
                if (char.IsLetter(c) && !char.IsUpper(c))
                {
                    return false;
                }
            }
            return true;
        }

        private static bool IsVietnameseToneMark(char c)
        {
            return c == '\u0300' || // huyền
                   c == '\u0301' || // sắc
                   c == '\u0309' || // hỏi
                   c == '\u0303' || // ngã
                   c == '\u0323';   // nặng
        }

        private static bool IsVowelBase(char c)
        {
            return c == 'a' || c == 'ă' || c == 'â' ||
                   c == 'e' || c == 'ê' ||
                   c == 'i' || c == 'y' ||
                   c == 'o' || c == 'ô' || c == 'ơ' ||
                   c == 'u' || c == 'ư';
        }

        private static bool OverlapsSpan(List<KeyValuePair<int, int>> spans, int start, int length)
        {
            int end = start + length;
            foreach (KeyValuePair<int, int> span in spans)
            {
                if (start < span.Value && end > span.Key)
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsAllLetters(string s)
        {
            if (string.IsNullOrEmpty(s))
            {
                return false;
            }
            foreach (char c in s)
            {
                if (!char.IsLetter(c))
                {
                    return false;
                }
            }
            return true;
        }

        private static bool TrySuggestVietnameseWordFix(string token, out string suggestion)
        {
            suggestion = string.Empty;
            string lower = token.ToLower(CultureInfo.GetCultureInfo("vi-VN")).Normalize(NormalizationForm.FormC);

            // 1. Sửa thừa ký tự cuối (ví dụ: đượcc -> được, lỗii -> lỗi, vănw -> văn)
            if (lower.Length >= 3 && (lower[lower.Length - 1] == lower[lower.Length - 2] || lower[lower.Length - 1] == 'w'))
            {
                string trimmed = lower.Substring(0, lower.Length - 1);
                if (IsValidVietnameseSyllable(trimmed, out _))
                {
                    suggestion = MatchCase(token, trimmed);
                    return true;
                }
            }

            // 1b. Sửa hoán vị 2 chữ cái đầu (hnân -> nhân, htành -> thành, hpải -> phải, rtường -> trường) hoặc z/f đầu từ
            if (lower.Length >= 3)
            {
                List<string> prefixSwaps = new List<string>();
                string p2 = lower.Substring(0, 2);
                if (p2 == "hn" || p2 == "ht" || p2 == "hp" || p2 == "hc" || p2 == "hk" || p2 == "hg" || p2 == "gn" || p2 == "rt" || p2 == "uq")
                {
                    prefixSwaps.Add(lower[1].ToString() + lower[0].ToString() + lower.Substring(2));
                }
                if (lower[0] == 'z')
                {
                    prefixSwaps.Add("d" + lower.Substring(1));
                    prefixSwaps.Add("v" + lower.Substring(1));
                    prefixSwaps.Add("gi" + lower.Substring(1));
                }
                else if (lower[0] == 'f')
                {
                    prefixSwaps.Add("ph" + lower.Substring(1));
                }

                foreach (string cand in prefixSwaps)
                {
                    if (IsValidVietnameseSyllable(cand, out _))
                    {
                        suggestion = MatchCase(token, cand);
                        return true;
                    }
                }
            }

            // 2. Sửa sai quy tắc âm đầu g/gh, ng/ngh, c/k
            string[] onsetCandidates = null;
            if (lower.StartsWith("ngh", StringComparison.Ordinal) && lower.Length > 3)
            {
                onsetCandidates = new[] { "ng" + lower.Substring(3) };
            }
            else if (lower.StartsWith("gh", StringComparison.Ordinal) && lower.Length > 2)
            {
                onsetCandidates = new[] { "g" + lower.Substring(2) };
            }
            else if (lower.StartsWith("ng", StringComparison.Ordinal) && lower.Length > 2)
            {
                onsetCandidates = new[] { "ngh" + lower.Substring(2) };
            }
            else if (lower.StartsWith("g", StringComparison.Ordinal) && lower.Length > 1)
            {
                onsetCandidates = new[] { "gh" + lower.Substring(1) };
            }
            else if (lower.StartsWith("c", StringComparison.Ordinal) && !lower.StartsWith("ch", StringComparison.Ordinal) && lower.Length > 1)
            {
                onsetCandidates = new[] { "k" + lower.Substring(1) };
            }
            else if (lower.StartsWith("k", StringComparison.Ordinal) && !lower.StartsWith("kh", StringComparison.Ordinal) && lower.Length > 1)
            {
                onsetCandidates = new[] { "c" + lower.Substring(1) };
            }

            if (onsetCandidates != null)
            {
                foreach (string cand in onsetCandidates)
                {
                    if (IsValidVietnameseSyllable(cand, out _))
                    {
                        suggestion = MatchCase(token, cand);
                        return true;
                    }
                }
            }

            // 3. Sửa đặt nhầm vị trí dấu thanh (tòan -> toàn, tíên -> tiến, ngừơi -> người)
            string nfd = lower.Normalize(NormalizationForm.FormD);
            char toneMark = '\0';
            int toneCount = 0;
            StringBuilder stripped = new StringBuilder(nfd.Length);
            foreach (char ch in nfd)
            {
                if (IsVietnameseToneMark(ch))
                {
                    toneMark = ch;
                    toneCount++;
                }
                else
                {
                    stripped.Append(ch);
                }
            }

            if (toneCount == 1)
            {
                string baseLower = stripped.ToString().Normalize(NormalizationForm.FormC);
                int targetVowelIdx = FindTargetToneVowelIndex(baseLower);
                if (targetVowelIdx >= 0)
                {
                    StringBuilder rebuilt = new StringBuilder(baseLower.Length + 2);
                    for (int idx = 0; idx < baseLower.Length; idx++)
                    {
                        rebuilt.Append(baseLower[idx]);
                        if (idx == targetVowelIdx)
                        {
                            rebuilt.Append(toneMark);
                        }
                    }
                    string cand = rebuilt.ToString().Normalize(NormalizationForm.FormC);
                    if (!string.Equals(cand, lower, StringComparison.Ordinal) && IsValidVietnameseSyllable(cand, out _))
                    {
                        suggestion = MatchCase(token, cand);
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool TryDecodeAsciiTelex(string token, out string decoded)
        {
            decoded = string.Empty;
            string lower = token.ToLowerInvariant();
            if (lower.Length < 3)
            {
                return false;
            }

            // Bỏ ký tự cuối lặp nếu có (khongg -> khong, nhann -> nhan)
            if (lower.Length >= 4 && lower[lower.Length - 1] == lower[lower.Length - 2])
            {
                string trimmed = lower.Substring(0, lower.Length - 1);
                if (IsValidVietnameseSyllable(trimmed, out _))
                {
                    decoded = MatchCase(token, trimmed);
                    return true;
                }
                lower = trimmed;
            }

            char toneMark = '\0';
            char last = lower[lower.Length - 1];
            if (last == 's') toneMark = '\u0301';
            else if (last == 'f') toneMark = '\u0300';
            else if (last == 'r') toneMark = '\u0309';
            else if (last == 'x') toneMark = '\u0303';
            else if (last == 'j') toneMark = '\u0323';

            string stem = toneMark != '\0' ? lower.Substring(0, lower.Length - 1) : lower;
            stem = stem.Replace("uow", "ươ")
                       .Replace("uw", "ư")
                       .Replace("ow", "ơ")
                       .Replace("aw", "ă")
                       .Replace("aa", "â")
                       .Replace("ee", "ê")
                       .Replace("oo", "ô");

            if (stem.StartsWith("dd", StringComparison.Ordinal))
            {
                stem = "đ" + stem.Substring(2);
            }

            List<string> candidates = new List<string> { stem };
            if (stem.StartsWith("d", StringComparison.Ordinal))
            {
                candidates.Add("đ" + stem.Substring(1));
            }

            foreach (string baseCand in candidates)
            {
                string fullCand = baseCand;
                if (toneMark != '\0')
                {
                    int vIdx = FindTargetToneVowelIndex(baseCand);
                    if (vIdx < 0)
                    {
                        continue;
                    }
                    StringBuilder sb = new StringBuilder(baseCand.Length + 2);
                    for (int k = 0; k < baseCand.Length; k++)
                    {
                        sb.Append(baseCand[k]);
                        if (k == vIdx)
                        {
                            sb.Append(toneMark);
                        }
                    }
                    fullCand = sb.ToString().Normalize(NormalizationForm.FormC);
                }

                if (IsValidVietnameseSyllable(fullCand, out _))
                {
                    decoded = MatchCase(token, fullCand);
                    return true;
                }
            }

            return false;
        }

        private static int FindTargetToneVowelIndex(string baseLower)
        {
            string[] pairs = { "ươ", "iê", "uô", "yê", "uê" };
            foreach (string pair in pairs)
            {
                int idx = baseLower.IndexOf(pair, StringComparison.Ordinal);
                if (idx >= 0)
                {
                    return idx + 1;
                }
            }

            int startSearch = baseLower.StartsWith("qu", StringComparison.Ordinal) || baseLower.StartsWith("gi", StringComparison.Ordinal)
                ? 2
                : 0;
            List<int> vowelIndices = new List<int>();
            for (int i = startSearch; i < baseLower.Length; i++)
            {
                if (IsVowelBase(baseLower[i]))
                {
                    vowelIndices.Add(i);
                }
            }

            if (vowelIndices.Count == 0)
            {
                return -1;
            }
            if (vowelIndices.Count == 1)
            {
                return vowelIndices[0];
            }
            if (vowelIndices.Count == 2)
            {
                bool hasTrailingConsonant = vowelIndices[1] < baseLower.Length - 1;
                char v0 = baseLower[vowelIndices[0]];
                if (hasTrailingConsonant || v0 == 'o' || v0 == 'u')
                {
                    return vowelIndices[1];
                }
                return vowelIndices[0];
            }

            return vowelIndices[1];
        }

        private static Word.Range FindInParagraph(Word.Range paraRange, string target)
        {
            Word.Range searchRange = paraRange.Duplicate;
            Word.Find find = searchRange.Find;
            find.ClearFormatting();
            find.Text = target;
            find.MatchCase = true;
            find.MatchWholeWord = IsAllLetters(target);
            find.MatchWildcards = false;
            find.Forward = true;
            find.Wrap = Word.WdFindWrap.wdFindStop;

            if (find.Execute() && searchRange.Start >= paraRange.Start && searchRange.End <= paraRange.End)
            {
                return searchRange;
            }

            return null;
        }

        private static bool IsPrecededByAbbreviation(string text, int letterIndex)
        {
            int dotIndex = letterIndex - 2;
            if (dotIndex < 0 || text[dotIndex] != '.')
            {
                return false;
            }

            int start = dotIndex - 1;
            while (start >= 0 && (char.IsLetterOrDigit(text[start]) || text[start] == '.' || text[start] == '/'))
            {
                start--;
            }
            string token = text.Substring(start + 1, dotIndex - (start + 1));
            if (int.TryParse(token, out _))
            {
                return true;
            }

            return CommonAbbreviationsBeforeDot.Contains(token);
        }

        private static string MatchCase(string original, string replacement)
        {
            if (string.IsNullOrEmpty(original) || string.IsNullOrEmpty(replacement))
            {
                return replacement;
            }

            bool allUpper = true;
            foreach (char c in original)
            {
                if (char.IsLetter(c) && !char.IsUpper(c))
                {
                    allUpper = false;
                    break;
                }
            }
            if (allUpper)
            {
                return replacement.ToUpperInvariant();
            }

            if (char.IsUpper(original[0]))
            {
                return char.ToUpper(replacement[0]) + replacement.Substring(1);
            }

            return replacement;
        }

        private static string BuildExcerpt(string text, int index, int length)
        {
            int start = Math.Max(0, index - 20);
            int end = Math.Min(text.Length, index + length + 25);
            string prefix = start > 0 ? "..." : string.Empty;
            string suffix = end < text.Length ? "..." : string.Empty;
            return prefix + text.Substring(start, end - start).Trim() + suffix;
        }

        internal static int FixWhitespaceAndPunctuationInDocument(Word.Document doc)
        {
            List<SpellingIssue> all = ScanDocument(doc);
            int fixedCount = 0;
            foreach (SpellingIssue issue in all)
            {
                if (issue.CanAutoFix &&
                    (issue.Category == "Dấu câu" || issue.Category == "Khoảng trắng" || issue.IsUnicodeNormalize))
                {
                    if (ApplyFix(doc, issue))
                    {
                        fixedCount++;
                    }
                }
            }
            return fixedCount;
        }

        private static string CleanText(string raw)
        {
            return string.IsNullOrEmpty(raw) ? string.Empty : raw.Trim('\r', '\a', '\v', '\f');
        }
    }

    internal sealed class SpellingIssue
    {
        internal int ParagraphIndex { get; }
        internal string Category { get; }
        internal string OriginalText { get; }
        internal string SuggestedText { get; }
        internal string Message { get; }
        internal string Excerpt { get; }
        internal bool CanAutoFix { get; }
        internal bool IsUnicodeNormalize { get; }

        internal SpellingIssue(
            int paragraphIndex,
            string category,
            string originalText,
            string suggestedText,
            string message,
            string excerpt,
            bool canAutoFix,
            bool isUnicodeNormalize)
        {
            ParagraphIndex = paragraphIndex;
            Category = category;
            OriginalText = originalText;
            SuggestedText = suggestedText;
            Message = message;
            Excerpt = excerpt;
            CanAutoFix = canAutoFix;
            IsUnicodeNormalize = isUnicodeNormalize;
        }
    }
}
