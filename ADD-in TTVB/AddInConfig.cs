using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using System.Xml.Serialization;

namespace ADD_in_TTVB
{
    public enum DocumentStandardMode
    {
        NghiDinh30 = 0,
        Dang36HD = 1
    }

    /// <summary>
    /// Hồ sơ thông tin của một cơ quan / tổ chức ban hành văn bản (Chính quyền NĐ 30 hoặc Đảng 36-HD/VPTW).
    /// </summary>
    public class AgencyProfile
    {
        public DocumentStandardMode StandardMode { get; set; } = DocumentStandardMode.NghiDinh30;
        public string ParentAgencyName { get; set; } = "UBND XÃ VĨNH PHONG";
        public string IssuerAgencyName { get; set; } = "TRƯỜNG TH&THCS VĨNH PHONG 1";
        public string AgencyAbbreviation { get; set; } = "TH&THCSVP1";
        public string LocationName { get; set; } = "Vĩnh Phong";
        public string SignerAuthority { get; set; } = "HIỆU TRƯỞNG";
        public string SignerRole { get; set; } = string.Empty;
        public string SignerFullName { get; set; } = "Họ và tên";
        public string Address { get; set; } = string.Empty;
        public string Phone { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string Website { get; set; } = string.Empty;

        public AgencyProfile Clone()
        {
            return new AgencyProfile
            {
                StandardMode = StandardMode,
                ParentAgencyName = ParentAgencyName,
                IssuerAgencyName = IssuerAgencyName,
                AgencyAbbreviation = AgencyAbbreviation,
                LocationName = LocationName,
                SignerAuthority = SignerAuthority,
                SignerRole = SignerRole,
                SignerFullName = SignerFullName,
                Address = Address,
                Phone = Phone,
                Email = Email,
                Website = Website
            };
        }

        public void Normalize()
        {
            ParentAgencyName = (ParentAgencyName ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(IssuerAgencyName))
            {
                IssuerAgencyName = StandardMode == DocumentStandardMode.Dang36HD
                    ? "CHI BỘ TRƯỜNG TH&THCS VĨNH PHONG 1"
                    : "TRƯỜNG TH&THCS VĨNH PHONG 1";
            }
            else
            {
                IssuerAgencyName = IssuerAgencyName.Trim();
            }

            if (string.IsNullOrWhiteSpace(AgencyAbbreviation))
            {
                AgencyAbbreviation = StandardMode == DocumentStandardMode.Dang36HD ? "CB" : "TH&THCSVP1";
            }
            else
            {
                AgencyAbbreviation = AgencyAbbreviation.Trim();
            }

            LocationName = string.IsNullOrWhiteSpace(LocationName) ? "Vĩnh Phong" : LocationName.Trim();

            if (string.IsNullOrWhiteSpace(SignerAuthority))
            {
                SignerAuthority = StandardMode == DocumentStandardMode.Dang36HD ? "T/M CHI BỘ" : "HIỆU TRƯỞNG";
            }
            else
            {
                SignerAuthority = SignerAuthority.Trim();
            }

            SignerRole = (SignerRole ?? string.Empty).Trim();
            if (StandardMode == DocumentStandardMode.Dang36HD && string.IsNullOrWhiteSpace(SignerRole))
            {
                SignerRole = "BÍ THƯ";
            }

            SignerFullName = string.IsNullOrWhiteSpace(SignerFullName) ? "Họ và tên" : SignerFullName.Trim();
            Address = (Address ?? string.Empty).Trim();
            Phone = (Phone ?? string.Empty).Trim();
            Email = (Email ?? string.Empty).Trim();
            Website = (Website ?? string.Empty).Trim();
        }
    }

    /// <summary>
    /// Thông tin khối chữ ký dành riêng cho Giáo viên (BGH duyệt, Tổ trưởng chuyên môn, Giáo viên thực hiện).
    /// </summary>
    public class TeacherSignatureSettings
    {
        public int PreferredLayout { get; set; } = 0; // 0: 3 cột ngang; 1: 2 cột trên + BGH ở dưới
        public float FontSizePt { get; set; } = 14f;
        public bool IncludeDateLineAbove { get; set; } = false;

        public string BghTitleLayout1 { get; set; } = "BGH Duyệt";
        public string BghTitleLayout2 { get; set; } = "DUYỆT CỦA BAN GIÁM HIỆU\r\nKT. HIỆU TRƯỞNG\r\nPHÓ HIỆU TRƯỞNG";
        public string BghName { get; set; } = "Nguyễn Thị Bền";

        public string LeaderTitleLayout1 { get; set; } = "Tổ Trưởng ký duyệt";
        public string LeaderTitleLayout2 { get; set; } = "TỔ TRƯỞNG CHUYÊN MÔN";
        public string LeaderName { get; set; } = "Nguyễn Hồng Loan";

        public string TeacherTitleLayout1 { get; set; } = "Giáo viên Thực hiện";
        public string TeacherTitleLayout2 { get; set; } = "NGƯỜI LẬP KẾ HOẠCH";
        public string TeacherName { get; set; } = "Phạm Hữu Dược";

        public TeacherSignatureSettings Clone()
        {
            return new TeacherSignatureSettings
            {
                PreferredLayout = PreferredLayout,
                FontSizePt = FontSizePt,
                IncludeDateLineAbove = IncludeDateLineAbove,
                BghTitleLayout1 = BghTitleLayout1,
                BghTitleLayout2 = BghTitleLayout2,
                BghName = BghName,
                LeaderTitleLayout1 = LeaderTitleLayout1,
                LeaderTitleLayout2 = LeaderTitleLayout2,
                LeaderName = LeaderName,
                TeacherTitleLayout1 = TeacherTitleLayout1,
                TeacherTitleLayout2 = TeacherTitleLayout2,
                TeacherName = TeacherName
            };
        }

        public void Normalize()
        {
            if (PreferredLayout < 0 || PreferredLayout > 1)
            {
                PreferredLayout = 0;
            }
            if (FontSizePt < 12f || FontSizePt > 15f)
            {
                FontSizePt = 14f;
            }

            BghTitleLayout1 = string.IsNullOrWhiteSpace(BghTitleLayout1) ? "BGH Duyệt" : BghTitleLayout1.Trim();
            BghTitleLayout2 = string.IsNullOrWhiteSpace(BghTitleLayout2)
                ? "DUYỆT CỦA BAN GIÁM HIỆU\r\nKT. HIỆU TRƯỞNG\r\nPHÓ HIỆU TRƯỞNG"
                : BghTitleLayout2.Trim();
            BghName = string.IsNullOrWhiteSpace(BghName) ? "Nguyễn Thị Bền" : BghName.Trim();

            LeaderTitleLayout1 = string.IsNullOrWhiteSpace(LeaderTitleLayout1) ? "Tổ Trưởng ký duyệt" : LeaderTitleLayout1.Trim();
            LeaderTitleLayout2 = string.IsNullOrWhiteSpace(LeaderTitleLayout2) ? "TỔ TRƯỞNG CHUYÊN MÔN" : LeaderTitleLayout2.Trim();
            LeaderName = string.IsNullOrWhiteSpace(LeaderName) ? "Nguyễn Hồng Loan" : LeaderName.Trim();

            TeacherTitleLayout1 = string.IsNullOrWhiteSpace(TeacherTitleLayout1) ? "Giáo viên Thực hiện" : TeacherTitleLayout1.Trim();
            TeacherTitleLayout2 = string.IsNullOrWhiteSpace(TeacherTitleLayout2) ? "NGƯỜI LẬP KẾ HOẠCH" : TeacherTitleLayout2.Trim();
            TeacherName = string.IsNullOrWhiteSpace(TeacherName) ? "Phạm Hữu Dược" : TeacherName.Trim();
        }
    }

    /// <summary>
    /// Cấu hình tách biệt hoàn toàn giữa chuẩn Chính quyền (NĐ 30/2020/NĐ-CP) và chuẩn Đảng (Hướng dẫn 36-HD/VPTW).
    /// Lưu bền vững tại %LocalAppData%\ADD-in_TTVB\config.xml.
    /// </summary>
    public class AddInConfig
    {
        public const int MaxProfiles = 9;

        public List<AgencyProfile> Profiles { get; set; } = new List<AgencyProfile>();
        public int ActiveProfileIndex { get; set; } = 0;

        /// <summary>
        /// Chỉ số đơn vị đang dùng riêng cho chuẩn Nghị định 30.
        /// </summary>
        public int ActiveGovProfileIndex { get; set; } = -1;

        /// <summary>
        /// Chỉ số đơn vị đang dùng riêng cho chuẩn Đảng 36-HD/VPTW.
        /// </summary>
        public int ActivePartyProfileIndex { get; set; } = -1;

        // =========================================================================
        // 1. THÔNG SỐ RIÊNG CHO NGHỊ ĐỊNH 30/2020/NĐ-CP
        // =========================================================================

        /// <summary>
        /// NĐ 30: true = Bộ 13/14pt, false = Bộ 12/13pt.
        /// </summary>
        public bool UseLargeFontScale { get; set; } = true;

        /// <summary>
        /// Lề trang đứng NĐ 30 (mm): Trên/Dưới 20–25, Trái 30–35, Phải 15–20.
        /// </summary>
        public float TopMarginMm { get; set; } = 20f;
        public float BottomMarginMm { get; set; } = 20f;
        public float LeftMarginMm { get; set; } = 30f;
        public float RightMarginMm { get; set; } = 15f;

        /// <summary>
        /// Giãn dòng nội dung NĐ 30 (Mục II.6.e Phụ lục I: 1.0 – 1.5 lines).
        /// </summary>
        public float BodyLineSpacing { get; set; } = 1.3f;

        // =========================================================================
        // 2. THÔNG SỐ RIÊNG CHO VĂN BẢN CỦA ĐẢNG (HƯỚNG DẪN 05-HD/VPTW - 27/5/2026)
        // =========================================================================

        /// <summary>
        /// Hướng dẫn 05-HD/VPTW (Phụ lục 2): Nội dung văn bản Đảng 14–15pt (mặc định 14pt).
        /// </summary>
        public float PartyBodyFontSize { get; set; } = 14f;

        /// <summary>
        /// Hướng dẫn 05-HD/VPTW (Mục I.6.2.2): Giãn dòng từ 18pt đến 22pt (Exactly).
        /// </summary>
        public float PartyLineSpacingPt { get; set; } = 18f;

        /// <summary>
        /// Lề trang đứng văn bản Đảng (mm) theo Mục IV.4.1 Hướng dẫn 05-HD/VPTW:
        /// Trên 20mm, Dưới 20mm, Trái 30mm, Phải 15mm.
        /// </summary>
        public float PartyTopMarginMm { get; set; } = 20f;
        public float PartyBottomMarginMm { get; set; } = 20f;
        public float PartyLeftMarginMm { get; set; } = 30f;
        public float PartyRightMarginMm { get; set; } = 15f;

        /// <summary>
        /// In 2 mặt lề đối xứng cho văn bản Đảng (Mục IV.4.2 Hướng dẫn 05-HD/VPTW: mặt sau Trái 15mm, Phải 30mm).
        /// </summary>
        public bool PartyMirrorMargins { get; set; } = false;

        /// <summary>
        /// Giữ lại tên property cũ để tương thích đọc config.xml phiên bản trước.
        /// </summary>
        public bool MirrorMargins { get; set; } = false;

        // =========================================================================
        // 3. TÙY CHỌN CHUNG XỬ LÝ VĂN BẢN, CHÍNH TẢ & CẬP NHẬT
        // =========================================================================
        public const string DefaultUpdateFeedUrl = "https://api.github.com/repos/phamhuuduoc/ChuanHoaVanBan_ND30/releases/latest";

        public bool ClearFooterPageNumbers { get; set; } = true;
        public bool AutoConvertLegacyFontsOnStandardize { get; set; } = true;
        public bool AutoFixWhitespaceOnStandardize { get; set; } = true;
        public bool RunAuditAfterStandardize { get; set; } = true;
        public bool AutoCheckUpdatesOnStartup { get; set; } = true;
        public string UpdateFeedUrl { get; set; } = DefaultUpdateFeedUrl;
        public List<string> IgnoredWords { get; set; } = new List<string>();
        public TeacherSignatureSettings TeacherSignature { get; set; } = new TeacherSignatureSettings();

        [XmlIgnore]
        public AgencyProfile ActiveGovProfile => GetActiveProfile(DocumentStandardMode.NghiDinh30);

        [XmlIgnore]
        public AgencyProfile ActivePartyProfile => GetActiveProfile(DocumentStandardMode.Dang36HD);

        [XmlIgnore]
        public AgencyProfile ActiveProfile
        {
            get
            {
                EnsureProfilesInitialized();
                if (ActiveProfileIndex < 0 || ActiveProfileIndex >= Profiles.Count)
                {
                    ActiveProfileIndex = 0;
                }
                return Profiles[ActiveProfileIndex];
            }
        }

        [XmlIgnore]
        public DocumentStandardMode ActiveStandardMode
        {
            get => ActiveProfile.StandardMode;
            set => ActiveProfile.StandardMode = value;
        }

        [XmlIgnore]
        public bool IsPartyMode => ActiveStandardMode == DocumentStandardMode.Dang36HD;

        // Các thuộc tính cỡ chữ thuần NĐ 30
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

        [XmlIgnore]
        public float DocTypeTitleFontSize => UseLargeFontScale ? 14f : 13f;

        // Các thuộc tính cỡ chữ thuần Đảng 36-HD/VPTW
        [XmlIgnore]
        public float PartyTitleFontSize => 15f;

        [XmlIgnore]
        public float PartyAgencyFontSize => 14f;

        [XmlIgnore]
        public float PartySoKyHieuFontSize => 14f;

        [XmlIgnore]
        public float PartyDateFontSize => 14f;

        [XmlIgnore]
        public float PartyPageNumberFontSize => 14f;

        [XmlIgnore]
        public float PartyExcerptFontSize => 14f;

        [XmlIgnore]
        public float PartyDocTypeTitleFontSize => 15f;

        // Shortcut giữ tương thích cho ActiveGovProfile
        [XmlIgnore]
        public string ParentAgencyName => ActiveGovProfile.ParentAgencyName;

        [XmlIgnore]
        public string IssuerAgencyName => ActiveGovProfile.IssuerAgencyName;

        [XmlIgnore]
        public string AgencyAbbreviation => ActiveGovProfile.AgencyAbbreviation;

        [XmlIgnore]
        public string LocationName => ActiveGovProfile.LocationName;

        [XmlIgnore]
        public string SignerAuthority => ActiveGovProfile.SignerAuthority;

        [XmlIgnore]
        public string SignerRole => ActiveGovProfile.SignerRole;

        [XmlIgnore]
        public string SignerFullName => ActiveGovProfile.SignerFullName;

        public AgencyProfile GetActiveProfile(DocumentStandardMode mode)
        {
            EnsureProfilesInitialized();
            int idx = mode == DocumentStandardMode.Dang36HD ? ActivePartyProfileIndex : ActiveGovProfileIndex;
            if (idx >= 0 && idx < Profiles.Count && Profiles[idx].StandardMode == mode)
            {
                return Profiles[idx];
            }

            for (int i = 0; i < Profiles.Count; i++)
            {
                if (Profiles[i].StandardMode == mode)
                {
                    if (mode == DocumentStandardMode.Dang36HD)
                    {
                        ActivePartyProfileIndex = i;
                    }
                    else
                    {
                        ActiveGovProfileIndex = i;
                    }
                    return Profiles[i];
                }
            }

            return mode == DocumentStandardMode.Dang36HD
                ? CreateDefaultPartyProfile()
                : new AgencyProfile();
        }

        public void SetActiveProfileForMode(DocumentStandardMode mode, int profileIndex)
        {
            EnsureProfilesInitialized();
            if (profileIndex < 0 || profileIndex >= Profiles.Count)
            {
                return;
            }

            if (mode == DocumentStandardMode.Dang36HD)
            {
                ActivePartyProfileIndex = profileIndex;
            }
            else
            {
                ActiveGovProfileIndex = profileIndex;
            }
            ActiveProfileIndex = profileIndex;
        }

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
            return LoadFromFile(ConfigFilePath);
        }

        public static AddInConfig LoadFromFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    XmlSerializer serializer = new XmlSerializer(typeof(AddInConfig));
                    XmlReaderSettings readerSettings = new XmlReaderSettings
                    {
                        DtdProcessing = DtdProcessing.Prohibit,
                        XmlResolver = null
                    };
                    using (FileStream fs = File.OpenRead(path))
                    using (XmlReader reader = XmlReader.Create(fs, readerSettings))
                    {
                        if (serializer.Deserialize(reader) is AddInConfig loaded)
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

            AddInConfig def = new AddInConfig();
            def.Normalize();
            return def;
        }

        public void Save()
        {
            SaveToFile(ConfigFilePath);
        }

        public void SaveToFile(string path)
        {
            Normalize();
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            XmlSerializer serializer = new XmlSerializer(typeof(AddInConfig));
            string tempPath = path + ".tmp." + Guid.NewGuid().ToString("N");
            try
            {
                using (FileStream fs = File.Create(tempPath))
                {
                    serializer.Serialize(fs, this);
                }

                if (File.Exists(path))
                {
                    File.Copy(tempPath, path, overwrite: true);
                }
                else
                {
                    File.Move(tempPath, path);
                }
            }
            finally
            {
                try
                {
                    if (File.Exists(tempPath))
                    {
                        File.Delete(tempPath);
                    }
                }
                catch
                {
                }
            }
        }

        public AddInConfig Clone()
        {
            AddInConfig copy = new AddInConfig
            {
                ActiveProfileIndex = ActiveProfileIndex,
                ActiveGovProfileIndex = ActiveGovProfileIndex,
                ActivePartyProfileIndex = ActivePartyProfileIndex,
                UseLargeFontScale = UseLargeFontScale,
                TopMarginMm = TopMarginMm,
                BottomMarginMm = BottomMarginMm,
                LeftMarginMm = LeftMarginMm,
                RightMarginMm = RightMarginMm,
                BodyLineSpacing = BodyLineSpacing,
                PartyBodyFontSize = PartyBodyFontSize,
                PartyLineSpacingPt = PartyLineSpacingPt,
                PartyTopMarginMm = PartyTopMarginMm,
                PartyBottomMarginMm = PartyBottomMarginMm,
                PartyLeftMarginMm = PartyLeftMarginMm,
                PartyRightMarginMm = PartyRightMarginMm,
                PartyMirrorMargins = PartyMirrorMargins,
                MirrorMargins = MirrorMargins,
                ClearFooterPageNumbers = ClearFooterPageNumbers,
                AutoConvertLegacyFontsOnStandardize = AutoConvertLegacyFontsOnStandardize,
                AutoFixWhitespaceOnStandardize = AutoFixWhitespaceOnStandardize,
                RunAuditAfterStandardize = RunAuditAfterStandardize,
                AutoCheckUpdatesOnStartup = AutoCheckUpdatesOnStartup,
                UpdateFeedUrl = UpdateFeedUrl,
                IgnoredWords = new List<string>(IgnoredWords ?? new List<string>()),
                TeacherSignature = (TeacherSignature ?? new TeacherSignatureSettings()).Clone(),
                Profiles = new List<AgencyProfile>()
            };

            foreach (AgencyProfile p in Profiles)
            {
                copy.Profiles.Add(p.Clone());
            }
            copy.Normalize();
            return copy;
        }

        public void AddIgnoreWord(string word)
        {
            if (string.IsNullOrWhiteSpace(word))
            {
                return;
            }
            string clean = word.Trim();
            if (IgnoredWords == null)
            {
                IgnoredWords = new List<string>();
            }

            foreach (string existing in IgnoredWords)
            {
                if (string.Equals(existing, clean, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }
            IgnoredWords.Add(clean);
        }

        public bool IsWordIgnored(string word)
        {
            if (string.IsNullOrWhiteSpace(word) || IgnoredWords == null)
            {
                return false;
            }
            foreach (string item in IgnoredWords)
            {
                if (string.Equals(item, word.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        public void Normalize()
        {
            EnsureProfilesInitialized();

            if (Profiles.Count > MaxProfiles)
            {
                Profiles.RemoveRange(MaxProfiles, Profiles.Count - MaxProfiles);
            }

            foreach (AgencyProfile profile in Profiles)
            {
                profile.Normalize();
            }

            if (ActiveProfileIndex < 0 || ActiveProfileIndex >= Profiles.Count)
            {
                ActiveProfileIndex = 0;
            }

            SyncModeActiveIndices();

            // NĐ 30
            TopMarginMm = Clamp(TopMarginMm, 20f, 25f, 20f);
            BottomMarginMm = Clamp(BottomMarginMm, 20f, 25f, 20f);
            LeftMarginMm = Clamp(LeftMarginMm, 30f, 35f, 30f);
            RightMarginMm = Clamp(RightMarginMm, 15f, 20f, 15f);
            if (BodyLineSpacing < 1.0f || BodyLineSpacing > 1.5f)
            {
                BodyLineSpacing = 1.3f;
            }

            // Đảng 05-HD/VPTW (27/5/2026)
            PartyTopMarginMm = Clamp(PartyTopMarginMm, 20f, 25f, 20f);
            PartyBottomMarginMm = Clamp(PartyBottomMarginMm, 20f, 25f, 20f);
            PartyLeftMarginMm = Clamp(PartyLeftMarginMm, 30f, 35f, 30f);
            PartyRightMarginMm = Clamp(PartyRightMarginMm, 15f, 20f, 15f);
            if (PartyBodyFontSize < 14f || PartyBodyFontSize > 15f)
            {
                PartyBodyFontSize = 14f;
            }
            if (PartyLineSpacingPt < 18f || PartyLineSpacingPt > 22f)
            {
                PartyLineSpacingPt = Clamp(PartyLineSpacingPt, 18f, 22f, 18f);
            }

            if (string.IsNullOrWhiteSpace(UpdateFeedUrl))
            {
                UpdateFeedUrl = DefaultUpdateFeedUrl;
            }
            else
            {
                UpdateFeedUrl = UpdateFeedUrl.Trim();
            }

            if (IgnoredWords == null)
            {
                IgnoredWords = new List<string>();
            }

            if (TeacherSignature == null)
            {
                TeacherSignature = new TeacherSignatureSettings();
            }
            TeacherSignature.Normalize();
        }

        private void EnsureProfilesInitialized()
        {
            if (Profiles == null)
            {
                Profiles = new List<AgencyProfile>();
            }

            bool hasGov = false;
            bool hasParty = false;
            foreach (AgencyProfile p in Profiles)
            {
                if (p.StandardMode == DocumentStandardMode.NghiDinh30)
                {
                    hasGov = true;
                }
                else if (p.StandardMode == DocumentStandardMode.Dang36HD)
                {
                    hasParty = true;
                }
            }

            if (!hasGov && Profiles.Count < MaxProfiles)
            {
                Profiles.Insert(0, new AgencyProfile());
            }

            if (!hasParty && Profiles.Count < MaxProfiles)
            {
                Profiles.Add(CreateDefaultPartyProfile());
            }

            SyncModeActiveIndices();
        }

        internal static AgencyProfile CreateDefaultPartyProfile()
        {
            return new AgencyProfile
            {
                StandardMode = DocumentStandardMode.Dang36HD,
                ParentAgencyName = "ĐẢNG BỘ XÃ VĨNH PHONG",
                IssuerAgencyName = "CHI BỘ TRƯỜNG TH&THCS VĨNH PHONG 1",
                AgencyAbbreviation = "CB",
                LocationName = "Vĩnh Phong",
                SignerAuthority = "T/M CHI BỘ",
                SignerRole = "BÍ THƯ",
                SignerFullName = "Họ và tên"
            };
        }

        private void SyncModeActiveIndices()
        {
            if (ActiveGovProfileIndex < 0 || ActiveGovProfileIndex >= Profiles.Count ||
                Profiles[ActiveGovProfileIndex].StandardMode != DocumentStandardMode.NghiDinh30)
            {
                ActiveGovProfileIndex = FindFirstProfileIndex(DocumentStandardMode.NghiDinh30);
            }

            if (ActivePartyProfileIndex < 0 || ActivePartyProfileIndex >= Profiles.Count ||
                Profiles[ActivePartyProfileIndex].StandardMode != DocumentStandardMode.Dang36HD)
            {
                ActivePartyProfileIndex = FindFirstProfileIndex(DocumentStandardMode.Dang36HD);
            }
        }

        private int FindFirstProfileIndex(DocumentStandardMode mode)
        {
            for (int i = 0; i < Profiles.Count; i++)
            {
                if (Profiles[i].StandardMode == mode)
                {
                    return i;
                }
            }
            return 0;
        }

        private static float Clamp(float val, float min, float max, float fallback)
        {
            if (float.IsNaN(val) || val < min || val > max)
            {
                return fallback;
            }
            return val;
        }
    }
}
