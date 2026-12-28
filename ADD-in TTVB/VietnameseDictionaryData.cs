using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Kho từ điển lỗi chính tả tiếng Việt mở rộng (hành chính, giáo dục, văn bản Đảng),
    /// quy tắc chuẩn dấu thanh kiểu mới (hòa, tòa, thủy, ủy), quy chuẩn i/y và ngoại lệ tên riêng/viết tắt.
    /// </summary>
    internal static class VietnameseDictionaryData
    {
        private static readonly Regex RegexEndOaWrongTone = new Regex(
            @"^(?<prefix>[a-zđ]*o)(?<aTone>[àáảãạ])$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexEndUyWrongTone = new Regex(
            @"^(?<prefix>(?:[bcdfghklmnprstvx]|ch|gh|kh|ng|ngh|nh|ph|th|tr)?u)(?<yTone>[ỳýỷỹỵ])$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Dictionary<char, char> OaToneMap = new Dictionary<char, char>
        {
            { 'à', 'ò' }, { 'á', 'ó' }, { 'ả', 'ỏ' }, { 'ã', 'õ' }, { 'ạ', 'ọ' },
            { 'À', 'Ò' }, { 'Á', 'Ó' }, { 'Ả', 'Ỏ' }, { 'Ã', 'Õ' }, { 'Ạ', 'Ọ' }
        };

        private static readonly Dictionary<char, char> UyToneMap = new Dictionary<char, char>
        {
            { 'ỳ', 'ù' }, { 'ý', 'ú' }, { 'ỷ', 'ủ' }, { 'ỹ', 'ũ' }, { 'ỵ', 'ụ' },
            { 'Ỳ', 'Ù' }, { 'Ý', 'Ú' }, { 'Ỷ', 'Ủ' }, { 'Ỹ', 'Ũ' }, { 'Ỵ', 'Ụ' }
        };

        private static readonly Dictionary<string, string> QuiAndIyWordFixes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "qui", "quy" },
            { "quí", "quý" },
            { "quì", "quỳ" },
            { "quỉ", "quỷ" },
            { "quĩ", "quỹ" },
            { "quị", "quỵ" },
            { "kĩ", "kỹ" },
            { "mĩ", "mỹ" }
        };

        internal static readonly HashSet<string> KnownAcronymsAndEnglish = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            // Viết tắt cơ quan Nhà nước, Đảng, đoàn thể, giáo dục
            "UBND", "HĐND", "MTTQ", "MTTQVN", "BCH", "BTV", "BGH", "BTC", "UBKT", "VPTW", "BTG", "BDV",
            "BCHTW", "ĐUK", "TCCSĐ", "TCCS", "CSĐ", "CBCS", "CBGV", "GVCN", "TPT", "TPTĐ", "ĐTNCS", "TNXP",
            "THCS", "THPT", "TH", "MN", "GDTX", "GDNN", "GDĐT", "BGDĐT", "SGDĐT", "PGDĐT", "ĐHQG", "ĐH", "CĐ",
            "CNXH", "XHCN", "CHXHCNVN", "VN", "TW", "TƯ", "VKSND", "TAND", "CAND", "QĐND", "BCHQS", "QH", "CP",
            "KHCN", "CNTT", "PCCC", "CNCH", "ATGT", "VSMT", "VSATTP", "PCBL", "PCLB", "KTXH", "ANQP", "QPAN",
            "BHXH", "BHYT", "BHTN", "CCCD", "CMND", "MST", "STK", "TNHH", "CTCP", "JSC", "HTX", "ODA", "FDI",
            "VND", "USD", "EUR", "ISO", "TCVN", "QCVN", "KPI", "OKR", "SĐT", "ĐT", "FAX",
            // Mã ký hiệu loại văn bản NĐ 30 & 05-HD/VPTW
            "NĐ", "QĐ", "NQ", "CT", "KL", "QC", "QyĐ", "CTr", "TT", "TB", "TTr", "HD", "ĐA", "PA", "TC",
            "CĐ", "CV", "BB", "GM", "GGT", "GNP", "GĐĐ", "GUQ", "PG", "PC", "PB", "BC", "KH", "HĐ",
            // Thuật ngữ CNTT / Office phổ biến
            "WORD", "EXCEL", "POWERPOINT", "OFFICE", "WINDOWS", "MICROSOFT", "VSTO", "ADD", "IN",
            "PDF", "DOC", "DOCX", "XLS", "XLSX", "PPT", "PPTX", "TXT", "CSV", "XML", "JSON", "HTML",
            "HTTP", "HTTPS", "URL", "URI", "USB", "WIFI", "LAN", "WAN", "VPN", "DNS", "IP", "SSL", "TLS",
            "SHA", "EMAIL", "GMAIL", "WEBSITE", "WEB", "ONLINE", "OFFLINE", "FILE", "FOLDER", "LINK",
            "GOOGLE", "CHROME", "EDGE", "ZALO", "ZOOM", "TEAMS", "MEET", "DRIVE", "CLOUD", "SCAN", "PRINT",
            "TCVN3", "UNICODE", "NFC", "NFD", "UTF", "FONT", "TELEX", "VNI", "VIETKEY", "UNIKEY",
            "AI", "IT", "PC", "CPU", "RAM", "SSD", "HDD", "QR", "SMS", "OTP", "ID", "APP", "API",
            // Ngoại lệ tiếng Anh ngắn dễ bị hiểu lầm là Telex typo
            "INN", "EGG", "HMM", "MMM", "ERR", "OFF", "ALL", "BOSS", "PASS", "CLASS", "STAFF", "STILL", "FULL", "CALL"
        };

        /// <summary>
        /// Bộ lỗi chính tả tiếng Việt thường gặp (~330 mục): lỗi từ điển, lỗi vùng miền (ch/tr, s/x, r/d/gi, l/n, hỏi/ngã),
        /// lỗi gõ nhầm phổ biến và cụm từ hành chính thiếu dấu hay gặp.
        /// </summary>
        internal static readonly KeyValuePair<string, string>[] CommonTyposExtended =
        {
            // Lỗi âm đầu & từ vựng hành chính/giáo dục/Đảng rất hay gặp
            new KeyValuePair<string, string>("nghành", "ngành"),
            new KeyValuePair<string, string>("xát nhập", "sáp nhập"),
            new KeyValuePair<string, string>("sát nhập", "sáp nhập"),
            new KeyValuePair<string, string>("suất sắc", "xuất sắc"),
            new KeyValuePair<string, string>("xuất xắc", "xuất sắc"),
            new KeyValuePair<string, string>("xác xuất", "xác suất"),
            new KeyValuePair<string, string>("sác xuất", "xác suất"),
            new KeyValuePair<string, string>("sử lý", "xử lý"),
            new KeyValuePair<string, string>("xữ lý", "xử lý"),
            new KeyValuePair<string, string>("xử lí", "xử lý"),
            new KeyValuePair<string, string>("bổ xung", "bổ sung"),
            new KeyValuePair<string, string>("bỗ sung", "bổ sung"),
            new KeyValuePair<string, string>("triễn khai", "triển khai"),
            new KeyValuePair<string, string>("chuyển khai", "triển khai"),
            new KeyValuePair<string, string>("triển kai", "triển khai"),
            new KeyValuePair<string, string>("kiễm tra", "kiểm tra"),
            new KeyValuePair<string, string>("kiểm cha", "kiểm tra"),
            new KeyValuePair<string, string>("kiễm điểm", "kiểm điểm"),
            new KeyValuePair<string, string>("kiểm điễm", "kiểm điểm"),
            new KeyValuePair<string, string>("kiễm soát", "kiểm soát"),
            new KeyValuePair<string, string>("nghiễm thu", "nghiệm thu"),
            new KeyValuePair<string, string>("nghiệm thuu", "nghiệm thu"),
            new KeyValuePair<string, string>("phát triễn", "phát triển"),
            new KeyValuePair<string, string>("phát chuyển", "phát triển"),
            new KeyValuePair<string, string>("đề suất", "đề xuất"),
            new KeyValuePair<string, string>("trao đỗi", "trao đổi"),
            new KeyValuePair<string, string>("lảnh đạo", "lãnh đạo"),
            new KeyValuePair<string, string>("lãnh đao", "lãnh đạo"),
            new KeyValuePair<string, string>("lảnh tụ", "lãnh tụ"),
            new KeyValuePair<string, string>("chỉ đao", "chỉ đạo"),
            new KeyValuePair<string, string>("trỉ đạo", "chỉ đạo"),
            new KeyValuePair<string, string>("hướng dẩn", "hướng dẫn"),
            new KeyValuePair<string, string>("hổ trợ", "hỗ trợ"),
            new KeyValuePair<string, string>("nổ lực", "nỗ lực"),
            new KeyValuePair<string, string>("lỗ lực", "nỗ lực"),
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
            new KeyValuePair<string, string>("dữ toán", "dự toán"),
            new KeyValuePair<string, string>("sữa chữa", "sửa chữa"),
            new KeyValuePair<string, string>("chỉnh sữa", "chỉnh sửa"),
            new KeyValuePair<string, string>("sửa chửa", "sửa chữa"),
            new KeyValuePair<string, string>("chửa lỗi", "chữa lỗi"),
            new KeyValuePair<string, string>("sữa đổi", "sửa đổi"),
            new KeyValuePair<string, string>("sữa lỗi", "sửa lỗi"),
            new KeyValuePair<string, string>("sữa bài", "sửa bài"),
            new KeyValuePair<string, string>("sữa lại", "sửa lại"),
            new KeyValuePair<string, string>("lổi", "lỗi"),
            new KeyValuePair<string, string>("chính tã", "chính tả"),
            new KeyValuePair<string, string>("thăm quan", "tham quan"),
            new KeyValuePair<string, string>("kỉ luật", "kỷ luật"),
            new KeyValuePair<string, string>("kĩ luật", "kỷ luật"),
            new KeyValuePair<string, string>("kỉ niệm", "kỷ niệm"),
            new KeyValuePair<string, string>("tỗ chức", "tổ chức"),
            new KeyValuePair<string, string>("tổ chứt", "tổ chức"),
            new KeyValuePair<string, string>("bảo đản", "bảo đảm"),
            new KeyValuePair<string, string>("đảm bão", "đảm bảo"),
            new KeyValuePair<string, string>("thông bão", "thông báo"),
            new KeyValuePair<string, string>("báo cáu", "báo cáo"),
            new KeyValuePair<string, string>("bão cáo", "báo cáo"),
            new KeyValuePair<string, string>("kết quã", "kết quả"),
            new KeyValuePair<string, string>("hiệu quã", "hiệu quả"),
            new KeyValuePair<string, string>("cơ sỡ", "cơ sở"),
            new KeyValuePair<string, string>("giãi pháp", "giải pháp"),
            new KeyValuePair<string, string>("giải phát", "giải pháp"),
            new KeyValuePair<string, string>("biện phát", "biện pháp"),
            new KeyValuePair<string, string>("học xinh", "học sinh"),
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
            new KeyValuePair<string, string>("kĩ niệm", "kỷ niệm"),
            new KeyValuePair<string, string>("kỉ nguyên", "kỷ nguyên"),
            new KeyValuePair<string, string>("kỉ yếu", "kỷ yếu"),
            new KeyValuePair<string, string>("kĩ thuật", "kỹ thuật"),
            new KeyValuePair<string, string>("kỉ thuật", "kỹ thuật"),
            new KeyValuePair<string, string>("kĩ năng", "kỹ năng"),
            new KeyValuePair<string, string>("kỉ năng", "kỹ năng"),
            new KeyValuePair<string, string>("mĩ thuật", "mỹ thuật"),
            new KeyValuePair<string, string>("thẩm mĩ", "thẩm mỹ"),
            new KeyValuePair<string, string>("lí luận", "lý luận"),
            new KeyValuePair<string, string>("quản lí", "quản lý"),
            new KeyValuePair<string, string>("hợp lí", "hợp lý"),
            new KeyValuePair<string, string>("tâm lí", "tâm lý"),
            new KeyValuePair<string, string>("địa lí", "địa lý"),
            new KeyValuePair<string, string>("vật lí", "vật lý"),
            new KeyValuePair<string, string>("lí do", "lý do"),
            new KeyValuePair<string, string>("qui định", "quy định"),
            new KeyValuePair<string, string>("qui chế", "quy chế"),
            new KeyValuePair<string, string>("qui trình", "quy trình"),
            new KeyValuePair<string, string>("qui chuẩn", "quy chuẩn"),
            new KeyValuePair<string, string>("qui hoạch", "quy hoạch"),
            new KeyValuePair<string, string>("qui mô", "quy mô"),
            new KeyValuePair<string, string>("chuẩn đoán", "chẩn đoán"),
            new KeyValuePair<string, string>("chuẫn hóa", "chuẩn hóa"),
            new KeyValuePair<string, string>("chuẫn mực", "chuẩn mực"),
            new KeyValuePair<string, string>("tiêu chuẫn", "tiêu chuẩn"),
            new KeyValuePair<string, string>("chỉnh chu", "chỉn chu"),
            new KeyValuePair<string, string>("tựu chung", "tựu trung"),
            new KeyValuePair<string, string>("cổ xúy", "cổ súy"),
            new KeyValuePair<string, string>("cỗ xúy", "cổ súy"),
            new KeyValuePair<string, string>("cỗ súy", "cổ súy"),
            new KeyValuePair<string, string>("xúc tích", "súc tích"),
            new KeyValuePair<string, string>("đường xá", "đường sá"),
            new KeyValuePair<string, string>("dành mạch", "rành mạch"),
            new KeyValuePair<string, string>("rứt khoát", "dứt khoát"),
            new KeyValuePair<string, string>("lảng phí", "lãng phí"),
            new KeyValuePair<string, string>("bỗ nhiệm", "bổ nhiệm"),
            new KeyValuePair<string, string>("xáng suốt", "sáng suốt"),
            new KeyValuePair<string, string>("sáng xủa", "sáng sủa"),
            new KeyValuePair<string, string>("lưu í", "lưu ý"),
            new KeyValuePair<string, string>("í kiến", "ý kiến"),
            new KeyValuePair<string, string>("giành cho", "dành cho"),
            new KeyValuePair<string, string>("dành giải", "giành giải"),
            new KeyValuePair<string, string>("chưng cầu", "trưng cầu"),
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
            new KeyValuePair<string, string>("chính sác", "chính xác"),
            new KeyValuePair<string, string>("đòan thể", "đoàn thể"),
            new KeyValuePair<string, string>("đòan kết", "đoàn kết"),
            new KeyValuePair<string, string>("hiểu trưởng", "hiệu trưởng"),
            new KeyValuePair<string, string>("hiệu trưỡng", "hiệu trưởng"),
            new KeyValuePair<string, string>("phó hiểu trưởng", "phó hiệu trưởng"),
            new KeyValuePair<string, string>("hoàn thạnh", "hoàn thành"),
            new KeyValuePair<string, string>("chất lựong", "chất lượng"),
            new KeyValuePair<string, string>("chất lương", "chất lượng"),
            new KeyValuePair<string, string>("trất lượng", "chất lượng"),
            new KeyValuePair<string, string>("khen thưỡng", "khen thưởng"),
            new KeyValuePair<string, string>("bảo dưởng", "bảo dưỡng"),
            new KeyValuePair<string, string>("bồi dưởng", "bồi dưỡng"),
            new KeyValuePair<string, string>("tu dưởng", "tu dưỡng"),
            new KeyValuePair<string, string>("sắp sếp", "sắp xếp"),
            new KeyValuePair<string, string>("xắp xếp", "sắp xếp"),
            new KeyValuePair<string, string>("xắp sếp", "sắp xếp"),
            new KeyValuePair<string, string>("nhận sét", "nhận xét"),
            new KeyValuePair<string, string>("nghiêm tút", "nghiêm túc"),
            new KeyValuePair<string, string>("nghiêm chĩnh", "nghiêm chỉnh"),
            new KeyValuePair<string, string>("tính năn", "tính năng"),
            new KeyValuePair<string, string>("tiếp tụt", "tiếp tục"),
            new KeyValuePair<string, string>("trách nhiêm", "trách nhiệm"),
            new KeyValuePair<string, string>("chách nhiệm", "trách nhiệm"),
            new KeyValuePair<string, string>("quan chọng", "quan trọng"),
            new KeyValuePair<string, string>("quang trọng", "quan trọng"),
            new KeyValuePair<string, string>("cần thiếc", "cần thiết"),
            new KeyValuePair<string, string>("vắn đề", "vấn đề"),
            new KeyValuePair<string, string>("phân tít", "phân tích"),
            new KeyValuePair<string, string>("mụt đích", "mục đích"),
            new KeyValuePair<string, string>("mục đít", "mục đích"),
            new KeyValuePair<string, string>("đánh dá", "đánh giá"),
            new KeyValuePair<string, string>("phê duyêt", "phê duyệt"),
            new KeyValuePair<string, string>("phê ruyệt", "phê duyệt"),
            new KeyValuePair<string, string>("tỗng kết", "tổng kết"),
            new KeyValuePair<string, string>("tổng kêt", "tổng kết"),
            new KeyValuePair<string, string>("xơ kết", "sơ kết"),
            new KeyValuePair<string, string>("nội rưng", "nội dung"),
            new KeyValuePair<string, string>("nỗi dung", "nội dung"),
            new KeyValuePair<string, string>("lội dung", "nội dung"),
            new KeyValuePair<string, string>("chương chình", "chương trình"),
            new KeyValuePair<string, string>("trương trình", "chương trình"),
            new KeyValuePair<string, string>("kính gữi", "kính gửi"),
            new KeyValuePair<string, string>("kính gũi", "kính gửi"),
            new KeyValuePair<string, string>("xử dụng", "sử dụng"),
            new KeyValuePair<string, string>("sữ dụng", "sử dụng"),
            new KeyValuePair<string, string>("phát biễu", "phát biểu"),
            new KeyValuePair<string, string>("sai xót", "sai sót"),
            new KeyValuePair<string, string>("xãy ra", "xảy ra"),
            new KeyValuePair<string, string>("sãy ra", "xảy ra"),
            new KeyValuePair<string, string>("dể dàng", "dễ dàng"),
            new KeyValuePair<string, string>("cố gắn", "cố gắng"),
            new KeyValuePair<string, string>("chắc chắng", "chắc chắn"),
            new KeyValuePair<string, string>("chức vủ", "chức vụ"),
            new KeyValuePair<string, string>("trức vụ", "chức vụ"),
            new KeyValuePair<string, string>("thể thứt", "thể thức"),
            new KeyValuePair<string, string>("thễ thức", "thể thức"),
            new KeyValuePair<string, string>("phông chử", "phông chữ"),
            new KeyValuePair<string, string>("cở chữ", "cỡ chữ"),
            new KeyValuePair<string, string>("bảng mã củ", "bảng mã cũ"),
            new KeyValuePair<string, string>("mẩu mã", "mẫu mã"),
            new KeyValuePair<string, string>("hoàn hão", "hoàn hảo"),
            new KeyValuePair<string, string>("đồng trí", "đồng chí"),
            new KeyValuePair<string, string>("tri bộ", "chi bộ"),
            new KeyValuePair<string, string>("đãng viên", "đảng viên"),
            new KeyValuePair<string, string>("đãng ủy", "đảng ủy"),
            new KeyValuePair<string, string>("ngị quyết", "nghị quyết"),
            new KeyValuePair<string, string>("nghỵ quyết", "nghị quyết"),
            new KeyValuePair<string, string>("thẫm định", "thẩm định"),
            new KeyValuePair<string, string>("khẫn trương", "khẩn trương"),
            new KeyValuePair<string, string>("giải quyêt", "giải quyết"),
            new KeyValuePair<string, string>("giãi quyết", "giải quyết"),
            new KeyValuePair<string, string>("học sin", "học sinh"),
            new KeyValuePair<string, string>("ráo viên", "giáo viên"),
            new KeyValuePair<string, string>("truyên môn", "chuyên môn"),
            new KeyValuePair<string, string>("kế hoạc", "kế hoạch"),
            new KeyValuePair<string, string>("báo káo", "báo cáo"),
            new KeyValuePair<string, string>("nâng kao", "nâng cao"),
            new KeyValuePair<string, string>("lâng cao", "nâng cao"),
            new KeyValuePair<string, string>("lăng lực", "năng lực"),
            new KeyValuePair<string, string>("lền nếp", "nền nếp"),
            new KeyValuePair<string, string>("nền nết", "nền nếp"),
            new KeyValuePair<string, string>("xây rựng", "xây dựng"),
            new KeyValuePair<string, string>("bảo đẳm", "bảo đảm"),
            new KeyValuePair<string, string>("đãm bảo", "đảm bảo"),
            new KeyValuePair<string, string>("tổ trức", "tổ chức"),
            new KeyValuePair<string, string>("bình đẵng", "bình đẳng"),
            new KeyValuePair<string, string>("diễn biên", "diễn biến"),
            new KeyValuePair<string, string>("ngã ngũ", "ngã ngũ"),
            new KeyValuePair<string, string>("bở ngỡ", "bỡ ngỡ"),
            new KeyValuePair<string, string>("sững xờ", "sững sờ"),
            new KeyValuePair<string, string>("lĩnh họi", "lĩnh hội"),
            new KeyValuePair<string, string>("cỡi mở", "cởi mở"),
            new KeyValuePair<string, string>("xố liệu", "số liệu"),
            new KeyValuePair<string, string>("xẵn sàng", "sẵn sàng"),
            new KeyValuePair<string, string>("sẳn sàng", "sẵn sàng"),
            new KeyValuePair<string, string>("trân chọng", "trân trọng"),
            new KeyValuePair<string, string>("kính trảo", "kính chào"),
            new KeyValuePair<string, string>("chủ tịt", "chủ tịch"),
            new KeyValuePair<string, string>("bí thưu", "bí thư"),
            new KeyValuePair<string, string>("ủy viêng", "ủy viên"),
            new KeyValuePair<string, string>("thông qua", "thông qua"),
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
            // Lỗi đơn âm tiết rõ ràng (nhanh/lỗi đánh máy phổ biến)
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
            new KeyValuePair<string, string>("nhỷ", "nhỉ"),
            // Cụm từ hành chính bị bỏ quên dấu tiếng Việt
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
            new KeyValuePair<string, string>("nhu vay", "như vậy")
        };

        internal static readonly KeyValuePair<string, string>[] GovCapitalizationFixes =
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
            new KeyValuePair<string, string>("Bộ Giáo dục và Đào Tạo", "Bộ Giáo dục và Đào tạo"),
            new KeyValuePair<string, string>("Chính Phủ", "Chính phủ"),
            new KeyValuePair<string, string>("Quốc Hội", "Quốc hội"),
            new KeyValuePair<string, string>("Thủ tướng chính phủ", "Thủ tướng Chính phủ"),
            new KeyValuePair<string, string>("Chủ tịch Nước", "Chủ tịch nước"),
            new KeyValuePair<string, string>("Tòa án Nhân dân", "Tòa án nhân dân"),
            new KeyValuePair<string, string>("Viện Kiểm sát Nhân dân", "Viện kiểm sát nhân dân"),
            new KeyValuePair<string, string>("Ban Giám Hiệu", "Ban Giám hiệu"),
            new KeyValuePair<string, string>("Hội Đồng Trường", "Hội đồng trường")
        };

        internal static readonly KeyValuePair<string, string>[] PartyCapitalizationFixes =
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
            new KeyValuePair<string, string>("Bộ Chính Trị", "Bộ Chính trị"),
            new KeyValuePair<string, string>("Ban bí thư", "Ban Bí thư"),
            new KeyValuePair<string, string>("Tổng bí thư", "Tổng Bí thư"),
            new KeyValuePair<string, string>("Mặt trận Tổ Quốc", "Mặt trận Tổ quốc"),
            new KeyValuePair<string, string>("Đoàn Thanh Niên", "Đoàn Thanh niên"),
            new KeyValuePair<string, string>("Hội Liên Hiệp Phụ Nữ", "Hội Liên hiệp Phụ nữ"),
            new KeyValuePair<string, string>("Đảng bộ Xã", "Đảng bộ xã"),
            new KeyValuePair<string, string>("Đảng ủy Xã", "Đảng ủy xã"),
            new KeyValuePair<string, string>("Đảng ủy Đặc khu", "Đảng ủy đặc khu"),
            new KeyValuePair<string, string>("Đảng uỷ Đặc khu", "Đảng ủy đặc khu"),
            new KeyValuePair<string, string>("Ban tuyên giáo và dân vận", "Ban Tuyên giáo và Dân vận"),
            new KeyValuePair<string, string>("Ban Tuyên Giáo và Dân Vận", "Ban Tuyên giáo và Dân vận"),
            new KeyValuePair<string, string>("Ban xây dựng Đảng", "Ban Xây dựng Đảng"),
            new KeyValuePair<string, string>("Ban tổ chức", "Ban Tổ chức"),
            new KeyValuePair<string, string>("Ban nội chính", "Ban Nội chính"),
            new KeyValuePair<string, string>("Chi Bộ", "Chi bộ")
        };

        /// <summary>
        /// Kiểm tra và gợi ý chuẩn hóa dấu thanh kiểu mới (hòa, tòa, thủy, ủy) và quy chuẩn i/y (kỹ, mỹ, quy, quý).
        /// </summary>
        internal static bool TryFixModernToneOrIY(string token, out string fixedToken, out string reason)
        {
            fixedToken = string.Empty;
            reason = string.Empty;
            if (string.IsNullOrWhiteSpace(token) || token.Length < 2)
            {
                return false;
            }

            string lower = token.ToLowerInvariant().Normalize(NormalizationForm.FormC);

            // Loại trừ ngoại lệ phổ biến như "quí" -> bắt ở QuiAndIyWordFixes, giữ "thúy", "quấy", "hủy" (đã đúng).
            if (QuiAndIyWordFixes.TryGetValue(lower, out string directReplacement))
            {
                fixedToken = MatchTokenCase(token, directReplacement);
                reason = $"Chuẩn hóa i/y hiện hành: \"{token}\" → \"{fixedToken}\".";
                return !string.Equals(token, fixedToken, StringComparison.Ordinal);
            }

            Match mOa = RegexEndOaWrongTone.Match(lower);
            if (mOa.Success)
            {
                string prefix = mOa.Groups["prefix"].Value;
                char aChar = mOa.Groups["aTone"].Value[0];
                if (OaToneMap.TryGetValue(aChar, out char oWithTone))
                {
                    string cand = prefix.Substring(0, prefix.Length - 1) + oWithTone + "a";
                    fixedToken = MatchTokenCase(token, cand);
                    reason = $"Chuẩn vị trí dấu thanh kiểu mới (đặt trên âm chính 'o'): \"{token}\" → \"{fixedToken}\".";
                    return true;
                }
            }

            Match mUy = RegexEndUyWrongTone.Match(lower);
            if (mUy.Success)
            {
                string prefix = mUy.Groups["prefix"].Value;
                char yChar = mUy.Groups["yTone"].Value[0];
                if (UyToneMap.TryGetValue(yChar, out char uWithTone))
                {
                    string cand = prefix.Substring(0, prefix.Length - 1) + uWithTone + "y";
                    fixedToken = MatchTokenCase(token, cand);
                    reason = $"Chuẩn vị trí dấu thanh kiểu mới (đặt trên âm chính 'u'): \"{token}\" → \"{fixedToken}\".";
                    return true;
                }
            }

            return false;
        }

        internal static bool IsLikelyProperNameOrReferenceCode(string nfcText, int index, int length)
        {
            if (string.IsNullOrEmpty(nfcText) || index < 0 || index + length > nfcText.Length)
            {
                return false;
            }

            // Nằm trong URL, email hoặc mã số văn bản (có /, @, http, chữ số liền kề)
            int left = index - 1;
            if (left >= 0 && (nfcText[left] == '/' || nfcText[left] == '-' || nfcText[left] == '@' || nfcText[left] == '.' || char.IsDigit(nfcText[left])))
            {
                return true;
            }
            int right = index + length;
            if (right < nfcText.Length && (nfcText[right] == '/' || nfcText[right] == '-' || nfcText[right] == '@' || char.IsDigit(nfcText[right])))
            {
                return true;
            }

            string token = nfcText.Substring(index, length);
            if (KnownAcronymsAndEnglish.Contains(token))
            {
                return true;
            }

            // Nếu toàn chữ in hoa >= 2 ký tự (viết tắt hoặc tiêu đề in hoa), bỏ qua kiểm tra âm tiết/ngoại lai
            bool allUpper = token.Length >= 2;
            foreach (char ch in token)
            {
                if (!char.IsUpper(ch))
                {
                    allUpper = false;
                    break;
                }
            }
            return allUpper;
        }

        private static string MatchTokenCase(string original, string replacement)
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
    }
}
