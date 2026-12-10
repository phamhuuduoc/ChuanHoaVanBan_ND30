using System.Collections.Generic;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Danh mục tên loại và chữ viết tắt văn bản của Đảng theo Hướng dẫn số 05-HD/VPTW ngày 27/5/2026
    /// của Văn phòng Trung ương Đảng (thay thế Hướng dẫn 36-HD/VPTW và bãi bỏ CV 3294-CV/VPTW/nb).
    /// </summary>
    internal static class PartyDocumentCatalog
    {
        internal static IReadOnlyList<DocumentTypeItem> GetAll()
        {
            return new[]
            {
                new DocumentTypeItem("Báo cáo", "BC"),
                new DocumentTypeItem("Kế hoạch", "KH"),
                new DocumentTypeItem("Nghị quyết", "NQ"),
                new DocumentTypeItem("Kết luận", "KL"),
                new DocumentTypeItem("Quyết định", "QĐ"),
                new DocumentTypeItem("Quy định", "QĐ"), // Mục 3.1.2.a (05-HD/VPTW): Quyết định và Quy định thống nhất ký hiệu QĐ
                new DocumentTypeItem("Chỉ thị", "CT"),
                new DocumentTypeItem("Quy chế", "QC"),
                new DocumentTypeItem("Chương trình", "CTr"),
                new DocumentTypeItem("Thông tri", "TT"),
                new DocumentTypeItem("Thông báo", "TB"),
                new DocumentTypeItem("Tờ trình", "TTr"),
                new DocumentTypeItem("Hướng dẫn", "HD"),
                new DocumentTypeItem("Đề án", "ĐA"),
                new DocumentTypeItem("Phương án", "PA"),
                new DocumentTypeItem("Thông cáo", "TC"),
                new DocumentTypeItem("Công điện", "CĐ"),
                new DocumentTypeItem("Công văn", "CV", isOfficialDispatch: true),
                new DocumentTypeItem("Biên bản", "BB"),
                new DocumentTypeItem("Giấy mời", "GM"),
                new DocumentTypeItem("Giấy giới thiệu", "GGT"),
                new DocumentTypeItem("Giấy nghỉ phép", "GNP"),
                new DocumentTypeItem("Giấy đi đường", "GĐĐ")
            };
        }

        internal static string BuildNumberSymbol(DocumentTypeItem item, string agencyAbbreviation)
        {
            string abbr = string.IsNullOrWhiteSpace(agencyAbbreviation)
                ? "CB"
                : agencyAbbreviation.Trim();

            // Mục 3.1.2 & 3.2.2 (Hướng dẫn 05-HD/VPTW): Số XX-LOẠI/CƠQUAN (số < 10 thêm 0 phía trước, không có dấu ':')
            string typeAbbr = (item == null || string.IsNullOrWhiteSpace(item.Abbreviation))
                ? "CV"
                : item.Abbreviation.Trim();

            return $"Số     -{typeAbbr}/{abbr}";
        }
    }
}
