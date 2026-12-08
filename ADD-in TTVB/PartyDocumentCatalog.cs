using System.Collections.Generic;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Danh mục tên loại và chữ viết tắt văn bản của Đảng theo Hướng dẫn 36-HD/VPTW.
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
                new DocumentTypeItem("Quy định", "QĐi"),
                new DocumentTypeItem("Chỉ thị", "CT"),
                new DocumentTypeItem("Quy chế", "QC"),
                new DocumentTypeItem("Chương trình", "CTr"),
                new DocumentTypeItem("Thông tri", "TT"),
                new DocumentTypeItem("Thông báo", "TB"),
                new DocumentTypeItem("Tờ trình", "TTr"),
                new DocumentTypeItem("Hướng dẫn", "HD"),
                new DocumentTypeItem("Công văn", "CV", isOfficialDispatch: true),
                new DocumentTypeItem("Biên bản", "BB"),
                new DocumentTypeItem("Giấy mời", "GM"),
                new DocumentTypeItem("Giấy giới thiệu", "GGT")
            };
        }

        internal static string BuildNumberSymbol(DocumentTypeItem item, string agencyAbbreviation)
        {
            string abbr = string.IsNullOrWhiteSpace(agencyAbbreviation)
                ? "CB"
                : agencyAbbreviation.Trim();

            // Mục 1.3.2 (trang 6-7 Hướng dẫn 36-HD/VPTW): Số XX-LOẠI/CƠQUAN (không có dấu ':')
            string typeAbbr = (item == null || string.IsNullOrWhiteSpace(item.Abbreviation))
                ? "CV"
                : item.Abbreviation.Trim();

            return $"Số     -{typeAbbr}/{abbr}";
        }
    }
}

