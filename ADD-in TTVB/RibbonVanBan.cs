using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Tools.Ribbon;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    public partial class RibbonVanBan
    {
        private AddInConfig _config;
        private SpellCheckForm _spellCheckForm;
        private UpdateCheckResult _latestUpdateResult;
        private Task<UpdateCheckResult> _pendingUpdateTask;
        private Timer _updatePollTimer;
        private Timer _periodicUpdateTimer;

        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            _config = AddInConfig.Load();
            ApplyIconsAndBrandingToRibbon();
            InitializeAutoUpdateMonitoring();
        }

        private void InitializeAutoUpdateMonitoring()
        {
            _updatePollTimer = new Timer { Interval = 400 };
            _updatePollTimer.Tick += UpdatePollTimer_Tick;

            // Kiểm tra định kỳ mỗi 4 giờ nếu Word mở lâu
            _periodicUpdateTimer = new Timer { Interval = 4 * 60 * 60 * 1000 };
            _periodicUpdateTimer.Tick += (s, ev) =>
            {
                if (GetConfig().AutoCheckUpdatesOnStartup)
                {
                    StartBackgroundUpdateCheck();
                }
            };
            _periodicUpdateTimer.Start();

            Disposed += (s, ev) =>
            {
                _updatePollTimer?.Stop();
                _updatePollTimer?.Dispose();
                _periodicUpdateTimer?.Stop();
                _periodicUpdateTimer?.Dispose();
            };

            if (GetConfig().AutoCheckUpdatesOnStartup)
            {
                StartBackgroundUpdateCheck();
            }
        }

        private void StartBackgroundUpdateCheck()
        {
            if (_pendingUpdateTask != null && !_pendingUpdateTask.IsCompleted)
            {
                return;
            }

            string feedUrl = GetConfig().UpdateFeedUrl;
            _pendingUpdateTask = AddInUpdaterService.CheckForUpdatesAsync(feedUrl);
            _updatePollTimer?.Start();
        }

        private void UpdatePollTimer_Tick(object sender, EventArgs e)
        {
            if (_pendingUpdateTask == null || !_pendingUpdateTask.IsCompleted)
            {
                return;
            }

            _updatePollTimer.Stop();
            try
            {
                if (_pendingUpdateTask.Status == TaskStatus.RanToCompletion)
                {
                    _latestUpdateResult = _pendingUpdateTask.Result;
                    ApplyUpdateButtonVisualState();
                }
            }
            catch
            {
                // Bỏ qua lỗi kiểm tra ngầm để không làm gián đoạn trải nghiệm mở Word
            }
        }

        private void ApplyIconsAndBrandingToRibbon()
        {
            // Gán icon sắc nét cho toàn bộ nút Tab Nghị định 30 (tông xanh dương)
            btnChuanHoaTatCa.Image = RibbonIconHelper.GetIcon(RibbonIconKind.StandardizeAll, isParty: false);
            btnChuanHoaTrang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageSetupA4, isParty: false);
            btnChuanHoaDoanVan.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Paragraphs, isParty: false);
            btnDanhSoTrang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageNumbers, isParty: false);
            btnChuanHoaBang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Tables, isParty: false);
            btnLatTrangDung.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PortraitPage, isParty: false);
            btnLatTrangNgang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.LandscapePage, isParty: false);
            btnTachTrangMoi.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageBreak, isParty: false);
            btnTachSection.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SectionBreak, isParty: false);
            btnChenQuocHieu.Image = RibbonIconHelper.GetIcon(RibbonIconKind.InsertHeader, isParty: false);
            btnChenChuKyNoiNhan.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SignatureAndRecipients, isParty: false);
            btnChenChuKyGiaoVien.Image = RibbonIconHelper.GetIcon(RibbonIconKind.TeacherSignature, isParty: false);
            btnCongCuChu.Image = RibbonIconHelper.GetIcon(RibbonIconKind.TextTools, isParty: false);
            btnKiemTraChinhTa.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SpellCheck, isParty: false);
            btnKiemTraTheThuc.Image = RibbonIconHelper.GetIcon(RibbonIconKind.AuditFormat, isParty: false);
            btnCaiDat.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Settings, isParty: false);
            btnCapNhat.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: false);

            // Gán icon sắc nét cho toàn bộ nút Tab Thể thức Đảng 36-HD (tông đỏ - vàng)
            btnDangChuanHoaTatCa.Image = RibbonIconHelper.GetIcon(RibbonIconKind.StandardizeAll, isParty: true);
            btnDangChuanHoaTrang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageSetupA4, isParty: true);
            btnDangChuanHoaDoanVan.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Paragraphs, isParty: true);
            btnDangDanhSoTrang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageNumbers, isParty: true);
            btnDangChuanHoaBang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Tables, isParty: true);
            btnDangLatTrangDung.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PortraitPage, isParty: true);
            btnDangLatTrangNgang.Image = RibbonIconHelper.GetIcon(RibbonIconKind.LandscapePage, isParty: true);
            btnDangTachTrangMoi.Image = RibbonIconHelper.GetIcon(RibbonIconKind.PageBreak, isParty: true);
            btnDangTachSection.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SectionBreak, isParty: true);
            btnDangChenTieuDe.Image = RibbonIconHelper.GetIcon(RibbonIconKind.InsertHeader, isParty: true);
            btnDangChenChuKyNoiNhan.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SignatureAndRecipients, isParty: true);
            btnDangCongCuChu.Image = RibbonIconHelper.GetIcon(RibbonIconKind.TextTools, isParty: true);
            btnDangKiemTraChinhTa.Image = RibbonIconHelper.GetIcon(RibbonIconKind.SpellCheck, isParty: true);
            btnDangKiemTraTheThuc.Image = RibbonIconHelper.GetIcon(RibbonIconKind.AuditFormat, isParty: true);
            btnDangCaiDat.Image = RibbonIconHelper.GetIcon(RibbonIconKind.Settings, isParty: true);
            btnDangCapNhat.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: true);

            ApplyUpdateButtonVisualState();
            UpdateDynamicSuperTips();
        }

        private void ApplyUpdateButtonVisualState()
        {
            bool hasUpdate = _latestUpdateResult != null &&
                             _latestUpdateResult.Success &&
                             _latestUpdateResult.IsUpdateAvailable;

            RibbonIconKind kind = hasUpdate
                ? RibbonIconKind.UpdateAvailableCloud
                : RibbonIconKind.UpdateDefault;

            btnCapNhat.Image = RibbonIconHelper.GetIcon(kind, isParty: false);
            btnDangCapNhat.Image = RibbonIconHelper.GetIcon(kind, isParty: true);

            string currentVer = AddInUpdaterService.GetCurrentVersionDisplay();
            if (hasUpdate)
            {
                string tipTitle = $"Có bản cập nhật mới v{_latestUpdateResult.LatestVersion}!";
                string tipBody =
                    $"Phiên bản mới v{_latestUpdateResult.LatestVersion} đã được phát hành (đang dùng v{currentVer}).\n" +
                    $"Nhấp vào nút này để tự động tải về và cập nhật lên bản mới nhất.\n({BrandingHelper.AuthorDisplayName})";

                btnCapNhat.ScreenTip = tipTitle;
                btnCapNhat.SuperTip = tipBody;
                btnDangCapNhat.ScreenTip = tipTitle;
                btnDangCapNhat.SuperTip = tipBody;
            }
            else
            {
                string tipTitle = $"Kiểm tra & Cập nhật (v{currentVer})";
                string tipBody =
                    $"Phiên bản hiện tại: v{currentVer}. Bình thường hiển thị icon cập nhật mặc định; tự động chuyển sang biểu tượng đám mây khi phát hiện bản mới.\n" +
                    $"Nhấp để kiểm tra và tải bản cập nhật tự động.\n({BrandingHelper.AuthorDisplayName})";

                btnCapNhat.ScreenTip = tipTitle;
                btnCapNhat.SuperTip = tipBody;
                btnDangCapNhat.ScreenTip = tipTitle;
                btnDangCapNhat.SuperTip = tipBody;
            }
        }

        private void UpdateDynamicSuperTips()
        {
            AddInConfig cfg = GetConfig();
            AgencyProfile gov = cfg.ActiveGovProfile;
            AgencyProfile party = cfg.ActivePartyProfile;

            btnCaiDat.SuperTip =
                $"Đơn vị Chính quyền (NĐ 30): {gov.IssuerAgencyName} ({gov.AgencyAbbreviation}).\n" +
                $"Nhấp để quản lý đơn vị, xem trước trang A4, chỉnh lề/cỡ chữ NĐ 30 và sao lưu.\n({BrandingHelper.AuthorDisplayName})";

            btnDangCaiDat.SuperTip =
                $"Đơn vị Đảng (05-HD/VPTW): {party.IssuerAgencyName} ({party.AgencyAbbreviation}).\n" +
                $"Nhấp để quản lý tổ chức Đảng, xem trước trang A4, chỉnh lề/giãn dòng 05-HD và sao lưu.\n({BrandingHelper.AuthorDisplayName})";
        }

        private AddInConfig GetConfig()
        {
            if (_config == null)
            {
                _config = AddInConfig.Load();
            }
            return _config;
        }

        // =========================================================================
        // NHÓM SỰ KIỆN TAB 1: NGHỊ ĐỊNH 30/2020/NĐ-CP
        // =========================================================================

        private void btnChuanHoaTrang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                PageSetupResult result = default(PageSetupResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa trang A4 (NĐ 30)", () =>
                {
                    result = DocumentStandardizer.StandardizePageSetup(app, doc, cfg);
                });

                string landscapeNote = result.LandscapeKept > 0
                    ? $"\n(Đã giữ hướng ngang và xoay lề đóng gáy ở {result.LandscapeKept} Section theo Mục I.2 Phụ lục I NĐ 30.)"
                    : string.Empty;

                MessageBox.Show(
                    $"Đã chuẩn hóa khổ giấy A4 và lề NĐ 30 (Trên {cfg.TopMarginMm}mm, Dưới {cfg.BottomMarginMm}mm, Trái {cfg.LeftMarginMm}mm, Phải {cfg.RightMarginMm}mm) cho {result.TotalSections} Section!{landscapeNote}",
                    "Nghị định 30/2020/NĐ-CP",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa trang NĐ 30", ex);
            }
        }

        private void btnChuanHoaDoanVan_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                ParagraphResult result = default(ParagraphResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa đoạn văn (NĐ 30)", () =>
                {
                    result = DocumentStandardizer.StandardizeParagraphs(app, doc, cfg);
                });

                string fontSpec = $"{cfg.BodyFontSize}pt, giãn dòng {cfg.BodyLineSpacing}";
                if (result.WasSelection)
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn đang chọn theo NĐ 30 (Times New Roman {fontSpec}).",
                        "Nghị định 30/2020/NĐ-CP",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn nội dung ({fontSpec}) và bảo vệ {result.ProtectedCount} đoạn thể thức/bảng/tiêu đề/nơi nhận.",
                        "Nghị định 30/2020/NĐ-CP",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa đoạn văn NĐ 30", ex);
            }
        }

        private void btnDanhSoTrang_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyPageNumberWithDialog(DocumentStandardMode.NghiDinh30);
        }

        private void btnChuanHoaBang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                TableStandardizeResult result = default(TableStandardizeResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa bảng biểu (NĐ 30)", () =>
                {
                    result = DocumentStandardizer.StandardizeTables(app, doc, cfg);
                });

                MessageBox.Show(
                    $"Đã chuẩn hóa {result.UpdatedTables} bảng dữ liệu (Times New Roman, vừa khít trang, lặp tiêu đề đầu bảng) và bỏ qua {result.SkippedLayoutTables} bảng bố cục Quốc hiệu/Ký tên.",
                    "Nghị định 30/2020/NĐ-CP",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa bảng biểu NĐ 30", ex);
            }
        }

        private void btnChuanHoaTatCa_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                PageSetupResult pageResult = default(PageSetupResult);
                ParagraphResult paraResult = default(ParagraphResult);
                PageNumberResult pageNumResult = default(PageNumberResult);
                TableStandardizeResult tableResult = default(TableStandardizeResult);
                int legacyFixed = 0;
                int whitespaceFixed = 0;

                using (ProgressForm progress = new ProgressForm(doc.Name, DocumentStandardMode.NghiDinh30))
                {
                    progress.Show();
                    DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa toàn bộ văn bản (NĐ 30)", () =>
                    {
                        progress.SetStep(0, 12, "Đang dọn phông chữ cũ & khoảng trắng thừa...");
                        if (cfg.AutoConvertLegacyFontsOnStandardize)
                        {
                            legacyFixed = VietnameseConverterService.ConvertLegacyToUnicodeInDocument(
                                app, doc, LegacyEncodingMode.AutoDetectByFont);
                        }
                        if (cfg.AutoFixWhitespaceOnStandardize)
                        {
                            whitespaceFixed = VietnameseSpellChecker.FixWhitespaceAndPunctuationInDocument(doc);
                        }

                        progress.SetStep(1, 30, "Đang thiết lập khổ A4 & lề trang chuẩn NĐ 30...");
                        pageResult = DocumentStandardizer.StandardizePageSetup(app, doc, cfg);

                        progress.SetStep(2, 48, "Đang căn chỉnh bảng biểu dữ liệu...");
                        tableResult = DocumentStandardizer.StandardizeTables(app, doc, cfg);

                        progress.SetStep(3, 64, "Đang bảo vệ Kính gửi, Nơi nhận & Tiêu đề NĐ 30...");
                        progress.SetStep(4, 78, "Đang chuẩn hóa phông & giãn dòng nội dung văn bản...");
                        paraResult = DocumentStandardizer.StandardizeParagraphs(app, doc, cfg);

                        progress.SetStep(5, 92, "Đang đánh số trang & rà soát thể thức NĐ 30...");
                        pageNumResult = DocumentStandardizer.StandardizePageNumbers(doc, cfg);
                    });

                    progress.SetStep(6, 100, "Hoàn tất chuẩn hóa NĐ 30!");
                    progress.Close();
                }

                List<AuditIssue> auditIssues = cfg.RunAuditAfterStandardize
                    ? DocumentStandardizer.AuditDocument(app, doc, cfg)
                    : null;

                ShowFullStandardizeSummary(
                    app,
                    cfg,
                    DocumentStandardMode.NghiDinh30,
                    "Nghị định 30/2020/NĐ-CP",
                    pageResult,
                    tableResult,
                    paraResult,
                    pageNumResult,
                    legacyFixed,
                    whitespaceFixed,
                    auditIssues);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa toàn bộ văn bản NĐ 30", ex);
            }
        }

        private void btnTachSection_Click(object sender, RibbonControlEventArgs e)
        {
            InsertSectionBreakForMode(DocumentStandardMode.NghiDinh30);
        }

        private void btnLatTrangNgang_Click(object sender, RibbonControlEventArgs e)
        {
            FlipOrientationForMode(DocumentStandardMode.NghiDinh30, toLandscape: true);
        }

        private void btnLatTrangDung_Click(object sender, RibbonControlEventArgs e)
        {
            FlipOrientationForMode(DocumentStandardMode.NghiDinh30, toLandscape: false);
        }

        private void btnChenQuocHieu_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                using (InsertHeaderForm dlg = new InsertHeaderForm(cfg, DocumentStandardMode.NghiDinh30))
                {
                    if (dlg.ShowDialog() != DialogResult.OK)
                    {
                        return;
                    }

                    DocumentStandardizer.RunInUndoTransaction(app, "Chèn Quốc hiệu & Biểu mẫu (NĐ 30)", () =>
                    {
                        DocumentTemplateService.InsertTemplate(
                            app,
                            doc,
                            cfg,
                            dlg.SelectedDocType,
                            dlg.SymbolText,
                            dlg.ExcerptText,
                            dlg.SelectedMode,
                            dlg.InsertTitleBlock,
                            dlg.InsertAtTop,
                            dlg.InsertContactFooter);
                    });
                }
            }
            catch (Exception ex)
            {
                ShowError("chèn Quốc hiệu và biểu mẫu NĐ 30", ex);
            }
        }

        private void btnChenChuKyNoiNhan_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                DocumentStandardizer.RunInUndoTransaction(app, "Chèn Nơi nhận & Ký tên (NĐ 30)", () =>
                {
                    DocumentStandardizer.InsertChuKyNoiNhan(app, doc, cfg);
                });
            }
            catch (Exception ex)
            {
                ShowError("chèn khối Nơi nhận và Ký tên NĐ 30", ex);
            }
        }

        private void btnChenChuKyGiaoVien_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                using (TeacherSignatureForm dlg = new TeacherSignatureForm(cfg))
                {
                    if (dlg.ShowDialog() != DialogResult.OK || dlg.ResultSettings == null)
                    {
                        return;
                    }

                    cfg.TeacherSignature = dlg.ResultSettings;
                    int layoutIdx = dlg.SelectedLayoutIndex;
                    DocumentStandardizer.RunInUndoTransaction(app, "Chèn khối Ký tên Giáo viên", () =>
                    {
                        DocumentTemplateService.InsertTeacherSignatureBlock(app, doc, cfg, cfg.TeacherSignature, layoutIdx);
                    });
                }
            }
            catch (Exception ex)
            {
                ShowError("chèn khối Ký tên Giáo viên", ex);
            }
        }

        private void btnKiemTraChinhTa_Click(object sender, RibbonControlEventArgs e)
        {
            OpenSpellChecker(DocumentStandardMode.NghiDinh30);
        }

        private void btnKiemTraTheThuc_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                List<AuditIssue> issues = DocumentStandardizer.AuditDocument(app, doc, cfg);
                using (AuditReportForm report = new AuditReportForm(app, cfg, issues, DocumentStandardMode.NghiDinh30))
                {
                    report.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("kiểm tra thể thức NĐ 30", ex);
            }
        }

        private void btnCaiDat_Click(object sender, RibbonControlEventArgs e)
        {
            OpenSettings(DocumentStandardMode.NghiDinh30);
        }

        // =========================================================================
        // NHÓM SỰ KIỆN TAB 2: THỂ THỨC VĂN BẢN CỦA ĐẢNG (HƯỚNG DẪN 05-HD/VPTW)
        // =========================================================================

        private void btnDangChuanHoaTrang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                PageSetupResult result = default(PageSetupResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa trang A4 (Đảng 05-HD)", () =>
                {
                    result = PartyDocumentStandardizer.StandardizePageSetup(app, doc, cfg);
                });

                string landscapeNote = result.LandscapeKept > 0
                    ? $"\n(Đã giữ hướng ngang và xoay lề đóng gáy ở {result.LandscapeKept} Section.)"
                    : string.Empty;

                MessageBox.Show(
                    $"Đã chuẩn hóa khổ giấy A4 và lề Đảng 05-HD (Trên {cfg.PartyTopMarginMm}mm, Dưới {cfg.PartyBottomMarginMm}mm, Trái {cfg.PartyLeftMarginMm}mm, Phải {cfg.PartyRightMarginMm}mm) cho {result.TotalSections} Section!{landscapeNote}",
                    "Hướng dẫn 05-HD/VPTW",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa trang văn bản Đảng", ex);
            }
        }

        private void btnDangChuanHoaDoanVan_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                ParagraphResult result = default(ParagraphResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa đoạn văn (Đảng 05-HD)", () =>
                {
                    result = PartyDocumentStandardizer.StandardizeParagraphs(app, doc, cfg);
                });

                string fontSpec = $"{cfg.PartyBodyFontSize}pt, thụt 1.0cm, giãn dòng cố định {cfg.PartyLineSpacingPt}pt";
                if (result.WasSelection)
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn đang chọn theo chuẩn Đảng (Times New Roman {fontSpec}).",
                        "Hướng dẫn 05-HD/VPTW",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn nội dung ({fontSpec}) và bảo vệ {result.ProtectedCount} đoạn thể thức Đảng/bảng/tiêu đề/nơi nhận.",
                        "Hướng dẫn 05-HD/VPTW",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa đoạn văn Đảng", ex);
            }
        }

        private void btnDangDanhSoTrang_Click(object sender, RibbonControlEventArgs e)
        {
            ApplyPageNumberWithDialog(DocumentStandardMode.Dang36HD);
        }

        private void btnDangChuanHoaBang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                TableStandardizeResult result = default(TableStandardizeResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa bảng biểu (Đảng 05-HD)", () =>
                {
                    result = PartyDocumentStandardizer.StandardizeTables(app, doc, cfg);
                });

                MessageBox.Show(
                    $"Đã chuẩn hóa {result.UpdatedTables} bảng dữ liệu văn bản Đảng (Times New Roman, vừa khít trang, lặp tiêu đề đầu bảng) và bỏ qua {result.SkippedLayoutTables} bảng bố cục.",
                    "Hướng dẫn 05-HD/VPTW",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa bảng biểu văn bản Đảng", ex);
            }
        }

        private void btnDangChuanHoaTatCa_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                PageSetupResult pageResult = default(PageSetupResult);
                ParagraphResult paraResult = default(ParagraphResult);
                PageNumberResult pageNumResult = default(PageNumberResult);
                TableStandardizeResult tableResult = default(TableStandardizeResult);
                int legacyFixed = 0;
                int whitespaceFixed = 0;

                using (ProgressForm progress = new ProgressForm(doc.Name, DocumentStandardMode.Dang36HD))
                {
                    progress.Show();
                    DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa toàn bộ văn bản (Đảng 05-HD)", () =>
                    {
                        progress.SetStep(0, 12, "Đang dọn phông chữ cũ & khoảng trắng thừa...");
                        if (cfg.AutoConvertLegacyFontsOnStandardize)
                        {
                            legacyFixed = VietnameseConverterService.ConvertLegacyToUnicodeInDocument(
                                app, doc, LegacyEncodingMode.AutoDetectByFont);
                        }
                        if (cfg.AutoFixWhitespaceOnStandardize)
                        {
                            whitespaceFixed = VietnameseSpellChecker.FixWhitespaceAndPunctuationInDocument(doc);
                        }

                        progress.SetStep(1, 30, "Đang thiết lập khổ A4 & lề trang chuẩn Đảng 05-HD...");
                        pageResult = PartyDocumentStandardizer.StandardizePageSetup(app, doc, cfg);

                        progress.SetStep(2, 48, "Đang căn chỉnh bảng biểu dữ liệu...");
                        tableResult = PartyDocumentStandardizer.StandardizeTables(app, doc, cfg);

                        progress.SetStep(3, 64, "Đang bảo vệ Kính gửi, Kính trình, Nơi nhận (gạch chân) & Tiêu đề Đảng...");
                        progress.SetStep(4, 78, "Đang chuẩn hóa phông & giãn dòng 18–22pt văn bản Đảng...");
                        paraResult = PartyDocumentStandardizer.StandardizeParagraphs(app, doc, cfg);

                        progress.SetStep(5, 92, "Đang đánh số trang & rà soát thể thức 05-HD/VPTW...");
                        pageNumResult = PartyDocumentStandardizer.StandardizePageNumbers(doc, cfg);
                    });

                    progress.SetStep(6, 100, "Hoàn tất chuẩn hóa Đảng 05-HD!");
                    progress.Close();
                }

                List<AuditIssue> auditIssues = cfg.RunAuditAfterStandardize
                    ? PartyDocumentStandardizer.AuditDocument(app, doc, cfg)
                    : null;

                ShowFullStandardizeSummary(
                    app,
                    cfg,
                    DocumentStandardMode.Dang36HD,
                    "Hướng dẫn 05-HD/VPTW ngày 27/5/2026 (Văn bản của Đảng)",
                    pageResult,
                    tableResult,
                    paraResult,
                    pageNumResult,
                    legacyFixed,
                    whitespaceFixed,
                    auditIssues);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa toàn bộ văn bản Đảng", ex);
            }
        }

        private void btnDangTachSection_Click(object sender, RibbonControlEventArgs e)
        {
            InsertSectionBreakForMode(DocumentStandardMode.Dang36HD);
        }

        private void btnDangLatTrangNgang_Click(object sender, RibbonControlEventArgs e)
        {
            FlipOrientationForMode(DocumentStandardMode.Dang36HD, toLandscape: true);
        }

        private void btnDangLatTrangDung_Click(object sender, RibbonControlEventArgs e)
        {
            FlipOrientationForMode(DocumentStandardMode.Dang36HD, toLandscape: false);
        }

        private void btnDangChenTieuDe_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                using (InsertHeaderForm dlg = new InsertHeaderForm(cfg, DocumentStandardMode.Dang36HD))
                {
                    if (dlg.ShowDialog() != DialogResult.OK)
                    {
                        return;
                    }

                    DocumentStandardizer.RunInUndoTransaction(app, "Chèn Tiêu đề & Biểu mẫu Đảng (05-HD)", () =>
                    {
                        PartyDocumentTemplateService.InsertTemplate(
                            app,
                            doc,
                            cfg,
                            dlg.SelectedDocType,
                            dlg.SymbolText,
                            dlg.ExcerptText,
                            dlg.SelectedMode,
                            dlg.InsertTitleBlock,
                            dlg.InsertAtTop,
                            dlg.InsertContactFooter);
                    });
                }
            }
            catch (Exception ex)
            {
                ShowError("chèn tiêu đề và biểu mẫu Đảng", ex);
            }
        }

        private void btnDangChenChuKyNoiNhan_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                DocumentStandardizer.RunInUndoTransaction(app, "Chèn Nơi nhận & Ký tên (Đảng 05-HD)", () =>
                {
                    PartyDocumentStandardizer.InsertChuKyNoiNhan(app, doc, cfg);
                });
            }
            catch (Exception ex)
            {
                ShowError("chèn khối Nơi nhận và Ký tên Đảng", ex);
            }
        }

        private void btnDangKiemTraChinhTa_Click(object sender, RibbonControlEventArgs e)
        {
            OpenSpellChecker(DocumentStandardMode.Dang36HD);
        }

        private void btnDangKiemTraTheThuc_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                List<AuditIssue> issues = PartyDocumentStandardizer.AuditDocument(app, doc, cfg);
                using (AuditReportForm report = new AuditReportForm(app, cfg, issues, DocumentStandardMode.Dang36HD))
                {
                    report.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("kiểm tra thể thức Đảng 05-HD", ex);
            }
        }

        private void btnDangCaiDat_Click(object sender, RibbonControlEventArgs e)
        {
            OpenSettings(DocumentStandardMode.Dang36HD);
        }

        // =========================================================================
        // HÀM DÙNG CHUNG CHO CẢ 2 TAB
        // =========================================================================

        private void btnTachTrangMoi_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                DocumentStandardizer.RunInUndoTransaction(app, "Ngắt trang mới", () =>
                {
                    PageLayoutService.InsertPageBreak(app, doc);
                });
            }
            catch (Exception ex)
            {
                ShowError("ngắt trang mới", ex);
            }
        }

        private void btnCongCuChu_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document _))
            {
                return;
            }

            try
            {
                using (TextToolsForm dlg = new TextToolsForm(app))
                {
                    dlg.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("mở công cụ xử lý chữ Việt", ex);
            }
        }

        private void ApplyPageNumberWithDialog(DocumentStandardMode mode)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                bool isParty = mode == DocumentStandardMode.Dang36HD;
                float fontSize = isParty ? cfg.PartyPageNumberFontSize : cfg.PageNumberFontSize;

                using (PageNumberForm dlg = new PageNumberForm(mode, fontSize))
                {
                    if (dlg.ShowDialog() != DialogResult.OK || dlg.ResultOptions == null)
                    {
                        return;
                    }

                    PageNumberOptions opts = dlg.ResultOptions;
                    PageNumberResult result = default(PageNumberResult);
                    string undoTitle = isParty ? "Chỉnh số trang (Đảng 05-HD)" : "Chỉnh số trang (NĐ 30)";
                    DocumentStandardizer.RunInUndoTransaction(app, undoTitle, () =>
                    {
                        result = isParty
                            ? PartyDocumentStandardizer.StandardizePageNumbers(doc, cfg, opts)
                            : DocumentStandardizer.StandardizePageNumbers(doc, cfg, opts);
                    });

                    string stdTitle = isParty ? "Hướng dẫn 05-HD/VPTW" : "Nghị định 30/2020/NĐ-CP";
                    if (opts.Placement == PageNumberPlacement.RemoveAll)
                    {
                        MessageBox.Show(
                            $"Đã gỡ bỏ {result.FooterFieldsRemoved} trường số trang trên {result.TotalSections} Section.",
                            stdTitle,
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                        return;
                    }

                    string posText;
                    switch (opts.Placement)
                    {
                        case PageNumberPlacement.TopRight:
                            posText = "góc phải lề trên";
                            break;
                        case PageNumberPlacement.BottomCenter:
                            posText = "giữa lề dưới";
                            break;
                        case PageNumberPlacement.BottomRight:
                            posText = "góc phải lề dưới";
                            break;
                        default:
                            posText = "giữa lề trên";
                            break;
                    }

                    string hideText = opts.HideFirstPage ? ", ẩn trang 1" : ", hiện cả trang 1";
                    string cleanNote = result.FooterFieldsRemoved > 0
                        ? $"\n(Đã dọn {result.FooterFieldsRemoved} trường số trang cũ ở vùng đối diện.)"
                        : string.Empty;

                    MessageBox.Show(
                        $"Đã đánh số trang (Times New Roman {fontSize:0.#}pt, {posText}{hideText}, bắt đầu từ số {opts.StartingNumber}) cho {result.TotalSections} Section.{cleanNote}",
                        stdTitle,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                ShowError("chỉnh số trang", ex);
            }
        }

        private void InsertSectionBreakForMode(DocumentStandardMode mode)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                DocumentStandardizer.RunInUndoTransaction(app, "Tách Section trang mới", () =>
                {
                    PageLayoutService.InsertSectionBreakNextPage(app, doc, cfg, mode);
                });
            }
            catch (Exception ex)
            {
                ShowError("tách Section trang mới", ex);
            }
        }

        private void FlipOrientationForMode(DocumentStandardMode mode, bool toLandscape)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                OrientationFlipResult res = default(OrientationFlipResult);
                string actionName = toLandscape ? "Lật riêng trang sang Ngang" : "Lật riêng trang sang Đứng";
                DocumentStandardizer.RunInUndoTransaction(app, actionName, () =>
                {
                    res = toLandscape
                        ? PageLayoutService.FlipPageToLandscape(app, doc, cfg, mode)
                        : PageLayoutService.FlipPageToPortrait(app, doc, cfg, mode);
                });

                string stdLabel = mode == DocumentStandardMode.Dang36HD ? "Đảng 05-HD" : "NĐ 30";
                string dirLabel = toLandscape ? "Ngang" : "Đứng";
                string msg = res.AlreadyInTargetOrientation
                    ? $"Trang hiện tại đang ở khổ {dirLabel} (đã chuẩn hóa lề & bảng)."
                    : (res.IsolatedNewSection
                        ? $"Đã lật RIÊNG trang/vùng tại con trỏ sang Trang {dirLabel} (chuẩn lề {stdLabel}); các trang còn lại giữ nguyên."
                        : $"Đã chuyển trang hiện tại sang Trang {dirLabel} (chuẩn lề & số trang {stdLabel}).");
                string tblNote = res.RefittedTables > 0
                    ? $"\nĐã tự căn lại {res.RefittedTables} bảng biểu cho vừa trang {dirLabel.ToLowerInvariant()}."
                    : string.Empty;

                MessageBox.Show(msg + tblNote, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError(toLandscape ? "lật trang sang Ngang" : "lật trang sang Đứng", ex);
            }
        }

        private void OpenSpellChecker(DocumentStandardMode mode)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document _))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                if (_spellCheckForm == null || _spellCheckForm.IsDisposed || _spellCheckForm.StandardMode != mode)
                {
                    if (_spellCheckForm != null && !_spellCheckForm.IsDisposed)
                    {
                        _spellCheckForm.Close();
                    }
                    _spellCheckForm = new SpellCheckForm(app, cfg, mode);
                    _spellCheckForm.Show();
                }
                else
                {
                    _spellCheckForm.ReloadIssues();
                    if (_spellCheckForm.WindowState == FormWindowState.Minimized)
                    {
                        _spellCheckForm.WindowState = FormWindowState.Normal;
                    }
                    _spellCheckForm.BringToFront();
                }
            }
            catch (Exception ex)
            {
                ShowError("kiểm tra chính tả tiếng Việt", ex);
            }
        }

        private void btnCapNhat_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                AddInConfig cfg = GetConfig();
                Word.Application app = Globals.ThisAddIn.Application;
                bool quitWordForUpdate = false;
                using (UpdateForm dlg = new UpdateForm(cfg, _latestUpdateResult, app))
                {
                    dlg.ShowDialog();
                    quitWordForUpdate = dlg.ShouldQuitWordForUpdate;
                    if (dlg.LatestCheckResult != null)
                    {
                        _latestUpdateResult = dlg.LatestCheckResult;
                    }
                    if (dlg.ConfigChanged)
                    {
                        _config = AddInConfig.Load();
                    }
                    ApplyUpdateButtonVisualState();
                }

                if (quitWordForUpdate)
                {
                    try
                    {
                        app?.Quit();
                    }
                    catch
                    {
                        // Nếu Word hỏi lưu tài liệu đang mở, trình cập nhật nền vẫn đợi Word đóng an toàn
                    }
                }
            }
            catch (Exception ex)
            {
                ShowError("mở hộp thoại cập nhật Add-in", ex);
            }
        }

        private void OpenSettings(DocumentStandardMode mode)
        {
            try
            {
                Word.Application app = Globals.ThisAddIn.Application;
                AddInConfig cfg = GetConfig();
                using (SettingsForm dlg = new SettingsForm(cfg, app, mode))
                {
                    if (dlg.ShowDialog() == DialogResult.OK && dlg.ResultConfig != null)
                    {
                        _config = dlg.ResultConfig;
                        UpdateDynamicSuperTips();
                        AgencyProfile activeForMode = _config.GetActiveProfile(mode);
                        string stdName = mode == DocumentStandardMode.Dang36HD ? "Đảng (05-HD/VPTW)" : "Chính quyền (NĐ 30)";
                        MessageBox.Show(
                            $"Đã lưu cấu hình!\nĐơn vị đang dùng cho chuẩn {stdName}: {activeForMode.IssuerAgencyName}",
                            "Thông báo",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                ShowError("lưu cấu hình đơn vị", ex);
            }
        }

        private static void ShowFullStandardizeSummary(
            Word.Application app,
            AddInConfig cfg,
            DocumentStandardMode mode,
            string stdName,
            PageSetupResult pageResult,
            TableStandardizeResult tableResult,
            ParagraphResult paraResult,
            PageNumberResult pageNumResult,
            int legacyFixed,
            int whitespaceFixed,
            List<AuditIssue> auditIssues)
        {
            bool hasAuditProblems = false;
            if (auditIssues != null)
            {
                foreach (AuditIssue iss in auditIssues)
                {
                    if (iss.Severity == AuditSeverity.Error || iss.Severity == AuditSeverity.Warning)
                    {
                        hasAuditProblems = true;
                        break;
                    }
                }
            }

            string extraInfo = string.Empty;
            if (legacyFixed > 0)
            {
                extraInfo += $"\n- Đã chuyển {legacyFixed} cụm TCVN3/VNI sang Unicode";
            }
            if (whitespaceFixed > 0)
            {
                extraInfo += $"\n- Đã dọn {whitespaceFixed} lỗi khoảng trắng/dấu câu";
            }

            MessageBox.Show(
                $"Hoàn tất chuẩn hóa theo {stdName} (nhấn Ctrl + Z để hoàn tác):\n" +
                $"- Khổ A4 & lề chuẩn: {pageResult.TotalSections} Section\n" +
                $"- Bảng biểu: {tableResult.UpdatedTables} bảng dữ liệu\n" +
                $"- Đoạn nội dung đã chuẩn hóa: {paraResult.UpdatedCount} (bảo vệ {paraResult.ProtectedCount} đoạn thể thức)\n" +
                $"- Đánh số trang giữa lề trên (ẩn trang 1): {pageNumResult.TotalSections} Section{extraInfo}",
                "Thông báo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            if (hasAuditProblems)
            {
                using (AuditReportForm report = new AuditReportForm(app, cfg, auditIssues, mode))
                {
                    report.ShowDialog();
                }
            }
        }

        private static bool TryGetActiveDocument(out Word.Application app, out Word.Document doc)
        {
            app = Globals.ThisAddIn.Application;
            if (app == null || app.Documents.Count == 0)
            {
                doc = null;
                MessageBox.Show(
                    "Vui lòng mở một văn bản Word trước khi thực hiện thao tác này.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            doc = app.ActiveDocument;
            return doc != null;
        }

        private static void ShowError(string actionDescription, Exception ex)
        {
            MessageBox.Show(
                $"Không thể {actionDescription}.\nChi tiết: {ex.Message}",
                "Lỗi",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}
