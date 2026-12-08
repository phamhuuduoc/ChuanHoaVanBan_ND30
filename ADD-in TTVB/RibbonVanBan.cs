using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Microsoft.Office.Tools.Ribbon;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    public partial class RibbonVanBan
    {
        private AddInConfig _config;

        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            _config = AddInConfig.Load();
        }

        private AddInConfig GetConfig()
        {
            if (_config == null)
            {
                _config = AddInConfig.Load();
            }
            return _config;
        }

        // 1. Chuẩn hóa khổ giấy A4 & Lề trang (Mục I.1-3 Phần I Phụ lục I - NĐ 30/2020/NĐ-CP)
        private void btnChuanHoaTrang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                PageSetupResult result = default(PageSetupResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa trang A4 (NĐ 30)", () =>
                {
                    result = DocumentStandardizer.StandardizePageSetup(app, doc);
                });

                string landscapeNote = result.LandscapeKept > 0
                    ? $"\n(Đã giữ hướng ngang và xoay lề đóng gáy ở {result.LandscapeKept} Section theo Mục I.2 Phụ lục I.)"
                    : string.Empty;

                MessageBox.Show(
                    $"Đã chuẩn hóa khổ giấy A4 và lề trang cho {result.TotalSections} Section theo Nghị định 30/2020/NĐ-CP!{landscapeNote}",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa trang", ex);
            }
        }

        // 2. Chuẩn hóa Font Times New Roman & Đoạn văn nội dung (Mục I.4 & II.6.e Phụ lục I)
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

                if (result.WasSelection)
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn đang chọn (Times New Roman {cfg.BodyFontSize}pt, giãn dòng {cfg.BodyLineSpacing}).",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(
                        $"Đã chuẩn hóa {result.UpdatedCount} đoạn nội dung ({cfg.BodyFontSize}pt, giãn dòng {cfg.BodyLineSpacing}) và bảo vệ {result.ProtectedCount} đoạn thể thức/bảng/tiêu đề/nơi nhận.",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa đoạn văn", ex);
            }
        }

        // 3. Đánh số trang chuẩn (Mục I.7 & V.14 Phụ lục I: giữa lề trên, ẩn trang đầu)
        private void btnDanhSoTrang_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                PageNumberResult result = default(PageNumberResult);
                DocumentStandardizer.RunInUndoTransaction(app, "Đánh số trang (NĐ 30)", () =>
                {
                    result = DocumentStandardizer.StandardizePageNumbers(doc, cfg);
                });

                string footerNote = result.FooterFieldsRemoved > 0
                    ? $"\n(Đã dọn {result.FooterFieldsRemoved} trường số trang cũ ở lề dưới Footer.)"
                    : string.Empty;

                MessageBox.Show(
                    $"Đã đánh số trang chuẩn NĐ 30 (Times New Roman {cfg.PageNumberFontSize}pt đứng, giữa lề trên, ẩn trang 1) cho {result.TotalSections} Section.{footerNote}",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("đánh số trang", ex);
            }
        }

        // 4. Chuẩn hóa Bảng biểu dữ liệu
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
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa bảng biểu", ex);
            }
        }

        // 5. Chuẩn hóa toàn bộ văn bản (Trang A4 + Đoạn văn an toàn + Số trang) trong 1 bước Undo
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

                DocumentStandardizer.RunInUndoTransaction(app, "Chuẩn hóa toàn bộ văn bản (NĐ 30)", () =>
                {
                    pageResult = DocumentStandardizer.StandardizePageSetup(app, doc);
                    paraResult = DocumentStandardizer.StandardizeParagraphs(app, doc, cfg);
                    pageNumResult = DocumentStandardizer.StandardizePageNumbers(doc, cfg);
                });

                MessageBox.Show(
                    $"Hoàn tất chuẩn hóa theo Nghị định 30/2020/NĐ-CP:\n" +
                    $"- Khổ A4 & lề chuẩn: {pageResult.TotalSections} Section\n" +
                    $"- Đoạn nội dung đã chuẩn hóa: {paraResult.UpdatedCount} (bảo vệ {paraResult.ProtectedCount} đoạn thể thức/bảng)\n" +
                    $"- Đánh số trang giữa lề trên (ẩn trang 1): {pageNumResult.TotalSections} Section",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ShowError("chuẩn hóa toàn bộ văn bản", ex);
            }
        }

        // 6. Chèn Quốc hiệu, Tiêu ngữ, Tên cơ quan & Chọn loại văn bản Phụ lục III
        private void btnChenQuocHieu_Click(object sender, RibbonControlEventArgs e)
        {
            if (!TryGetActiveDocument(out Word.Application app, out Word.Document doc))
            {
                return;
            }

            try
            {
                AddInConfig cfg = GetConfig();
                using (InsertHeaderForm dlg = new InsertHeaderForm(cfg))
                {
                    if (dlg.ShowDialog() != DialogResult.OK)
                    {
                        return;
                    }

                    DocumentStandardizer.RunInUndoTransaction(app, "Chèn Quốc hiệu & Tiêu đề (NĐ 30)", () =>
                    {
                        DocumentStandardizer.InsertVanBanHeader(
                            app,
                            doc,
                            cfg,
                            dlg.SelectedDocType,
                            dlg.SymbolText,
                            dlg.ExcerptText,
                            dlg.InsertTitleBlock,
                            dlg.InsertAtTop);
                    });
                }
            }
            catch (Exception ex)
            {
                ShowError("chèn Quốc hiệu, Tiêu ngữ", ex);
            }
        }

        // 7. Chèn khối Nơi nhận & Quyền hạn, chức vụ, họ tên người ký (Mục II.7 & II.9 Phụ lục I)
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
                ShowError("chèn khối Nơi nhận và Ký tên", ex);
            }
        }

        // 8. Kiểm tra lỗi thể thức văn bản theo Nghị định 30/2020/NĐ-CP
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
                using (AuditReportForm report = new AuditReportForm(issues))
                {
                    report.ShowDialog();
                }
            }
            catch (Exception ex)
            {
                ShowError("kiểm tra thể thức văn bản", ex);
            }
        }

        // 9. Cấu hình tên đơn vị, địa danh, người ký và bộ cỡ chữ NĐ 30
        private void btnCaiDat_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                AddInConfig cfg = GetConfig();
                using (SettingsForm dlg = new SettingsForm(cfg))
                {
                    if (dlg.ShowDialog() == DialogResult.OK && dlg.ResultConfig != null)
                    {
                        _config = dlg.ResultConfig;
                        MessageBox.Show(
                            "Đã lưu cấu hình đơn vị và thông số chuẩn hóa NĐ 30!",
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
