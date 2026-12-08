using System;
using System.IO;
using System.Xml.Serialization;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Cấu hình thông tin đơn vị và bộ thông số chuẩn hóa theo Nghị định 30/2020/NĐ-CP.
    /// Lưu bền vững tại %LocalAppData%\ADD-in_TTVB\config.xml.
    /// </summary>
    public class AddInConfig
    {
        public string ParentAgencyName { get; set; } = "UBND XÃ VĨNH PHONG";
        public string IssuerAgencyName { get; set; } = "TRƯỜNG TH&THCS VĨNH PHONG 1";
        public string AgencyAbbreviation { get; set; } = "TH&THCSVP1";
        public string LocationName { get; set; } = "Vĩnh Phong";
        public string SignerAuthority { get; set; } = "HIỆU TRƯỞNG";
        public string SignerFullName { get; set; } = "Họ và tên";

        /// <summary>
        /// Ghi chú 1 Mục V Phụ lục I:
        /// true  = Bộ cỡ chữ 13/14pt (Quốc hiệu 13, Tiêu ngữ 14, Nội dung 14, Ngày tháng 14, Số trang 14).
        /// false = Bộ cỡ chữ 12/13pt (Quốc hiệu 12, Tiêu ngữ 13, Nội dung 13, Ngày tháng 13, Số trang 13).
        /// </summary>
        public bool UseLargeFontScale { get; set; } = true;

        /// <summary>
        /// Giãn dòng nội dung văn bản (Mục II.6.e Phụ lục I: từ 1.0 đến 1.5 lines).
        /// </summary>
        public float BodyLineSpacing { get; set; } = 1.3f;

        /// <summary>
        /// Tự động xóa trường đánh số trang cũ ở Footer khi chuẩn hóa đánh số trang ở Header.
        /// </summary>
        public bool ClearFooterPageNumbers { get; set; } = true;

        [XmlIgnore]
        public float QuocHieuFontSize => UseLargeFontScale ? 13f : 12f;

        [XmlIgnore]
        public float TieuNguFontSize => UseLargeFontScale ? 14f : 13f;

        [XmlIgnore]
        public float AgencyFontSize => UseLargeFontScale ? 13f : 12f;

        [XmlIgnore]
        public float SoKyHieuFontSize => 13f;

        [XmlIgnore]
        public float DateFontSize => UseLargeFontScale ? 14f : 13f;

        [XmlIgnore]
        public float BodyFontSize => UseLargeFontScale ? 14f : 13f;

        [XmlIgnore]
        public float PageNumberFontSize => UseLargeFontScale ? 14f : 13f;

        [XmlIgnore]
        public float ExcerptFontSize => UseLargeFontScale ? 14f : 13f;

        private static string ConfigFilePath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ADD-in_TTVB");
                return Path.Combine(dir, "config.xml");
            }
        }

        public static AddInConfig Load()
        {
            try
            {
                string path = ConfigFilePath;
                if (File.Exists(path))
                {
                    XmlSerializer serializer = new XmlSerializer(typeof(AddInConfig));
                    using (FileStream fs = File.OpenRead(path))
                    {
                        if (serializer.Deserialize(fs) is AddInConfig loaded)
                        {
                            loaded.Normalize();
                            return loaded;
                        }
                    }
                }
            }
            catch
            {
                // Trả về cấu hình mặc định nếu file bị lỗi định dạng.
            }

            return new AddInConfig();
        }

        public void Save()
        {
            Normalize();
            string path = ConfigFilePath;
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            XmlSerializer serializer = new XmlSerializer(typeof(AddInConfig));
            using (FileStream fs = File.Create(path))
            {
                serializer.Serialize(fs, this);
            }
        }

        public void Normalize()
        {
            ParentAgencyName = (ParentAgencyName ?? string.Empty).Trim();
            IssuerAgencyName = string.IsNullOrWhiteSpace(IssuerAgencyName) ? "TRƯỜNG TH&THCS VĨNH PHONG 1" : IssuerAgencyName.Trim();
            AgencyAbbreviation = string.IsNullOrWhiteSpace(AgencyAbbreviation) ? "TH&THCSVP1" : AgencyAbbreviation.Trim();
            LocationName = string.IsNullOrWhiteSpace(LocationName) ? "Vĩnh Phong" : LocationName.Trim();
            SignerAuthority = string.IsNullOrWhiteSpace(SignerAuthority) ? "HIỆU TRƯỞNG" : SignerAuthority.Trim();
            SignerFullName = string.IsNullOrWhiteSpace(SignerFullName) ? "Họ và tên" : SignerFullName.Trim();

            if (BodyLineSpacing < 1.0f || BodyLineSpacing > 1.5f)
            {
                BodyLineSpacing = 1.3f;
            }
        }
    }
}

