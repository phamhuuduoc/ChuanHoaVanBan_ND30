using System.Collections.Generic;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Danh mục tên loại và chữ viết tắt văn bản hành chính theo Phụ lục III Nghị định 30/2020/NĐ-CP.
    /// </summary>
    public sealed class DocumentTypeItem
    {
        public string Name { get; }
        public string Abbreviation { get; }
        public bool IsOfficialDispatch { get; }

        public DocumentTypeItem(string name, string abbreviation, bool isOfficialDispatch = false)
        {
            Name = name;
            Abbreviation = abbreviation;
            IsOfficialDispatch = isOfficialDispatch;
        }

        public override string ToString()
        {
            return IsOfficialDispatch
                ? $"{Name} (không ghi chữ CÔNG VĂN)"
                : $"{Name} ({Abbreviation})";
        }
    }

    internal static class DocumentTypeCatalog
    {
        internal static IReadOnlyList<DocumentTypeItem> GetAll()
        {
            return new[]
            {
                new DocumentTypeItem("Báo cáo", "BC"),
                new DocumentTypeItem("Kế hoạch", "KH"),
                new DocumentTypeItem("Tờ trình", "TTr"),
                new DocumentTypeItem("Thông báo", "TB"),
                new DocumentTypeItem("Công văn", "", isOfficialDispatch: true),
                new DocumentTypeItem("Quyết định", "QĐ"),
                new DocumentTypeItem("Biên bản", "BB"),
                new DocumentTypeItem("Giấy mời", "GM"),
                new DocumentTypeItem("Chương trình", "CTr"),
                new DocumentTypeItem("Hướng dẫn", "HD"),
                new DocumentTypeItem("Nghị quyết", "NQ"),
                new DocumentTypeItem("Chỉ thị", "CT"),
                new DocumentTypeItem("Quy chế", "QC"),
                new DocumentTypeItem("Quy định", "QyĐ"),
                new DocumentTypeItem("Thông cáo", "TC"),
                new DocumentTypeItem("Phương án", "PA"),
                new DocumentTypeItem("Đề án", "ĐA"),
                new DocumentTypeItem("Dự án", "DA"),
                new DocumentTypeItem("Hợp đồng", "HĐ"),
                new DocumentTypeItem("Giấy giới thiệu", "GGT"),
                new DocumentTypeItem("Giấy ủy quyền", "GUQ"),
                new DocumentTypeItem("Giấy nghỉ phép", "GNP"),
                new DocumentTypeItem("Phiếu gửi", "PG"),
                new DocumentTypeItem("Phiếu chuyển", "PC"),
                new DocumentTypeItem("Phiếu báo", "PB")
            };
        }

        internal static string BuildNumberSymbol(DocumentTypeItem item, string agencyAbbreviation)
        {
            string abbr = string.IsNullOrWhiteSpace(agencyAbbreviation)
                ? "CQ"
                : agencyAbbreviation.Trim();

            if (item == null || item.IsOfficialDispatch || string.IsNullOrWhiteSpace(item.Abbreviation))
            {
                return $"Số:     /{abbr}";
            }

            return $"Số:     /{item.Abbreviation}-{abbr}";
        }
    }
}
