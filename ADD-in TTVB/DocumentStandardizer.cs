using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Chuẩn hóa, chèn thể thức và kiểm tra lỗi văn bản hành chính theo Nghị định 30/2020/NĐ-CP (Phụ lục I, II &amp; III).
    /// </summary>
    internal static class DocumentStandardizer
    {
        private const string FontName = "Times New Roman";

        private static readonly Regex RegexSectionHeading = new Regex(
            @"^(Phần|Chương)\s+([IVXLCDM]+|\d+)\.?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexSubSectionHeading = new Regex(
            @"^(Mục|Tiểu\s+mục)\s+\d+\.?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexAppendixHeading = new Regex(
            @"^Phụ\s+lục(\s+([IVXLCDM]+|\d+))?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexDateVietnam = new Regex(
            @"ngày\s+(?<day>\d{1,2})\s+tháng\s+(?<month>\d{1,2})\s+năm\s+(?<year>\d{4})",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly HashSet<string> ExactTitleHeadings = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "NGHỊ QUYẾT", "QUYẾT ĐỊNH", "CHỈ THỊ", "BÁO CÁO", "TỜ TRÌNH", "THÔNG BÁO",
            "KẾ HOẠCH", "CHƯƠNG TRÌNH", "QUY CHẾ", "QUY ĐỊNH", "HƯỚNG DẪN", "BIÊN BẢN",
            "GIẤY MỜI", "GIẤY GIỚI THIỆU", "CÔNG ĐIỆN", "THÔNG CÁO", "PHƯƠNG ÁN", "ĐỀ ÁN", "DỰ ÁN",
            "QUYẾT NGHỊ:", "QUYẾT ĐỊNH:", "QUY ĐỊNH CHUNG"
        };

        /// <summary>
        /// Chạy một thao tác Word trong 1 bước Undo duy nhất và tạm tắt ScreenUpdating.
        /// </summary>
        internal static void RunInUndoTransaction(Word.Application app, string actionName, Action action)
        {
            Word.UndoRecord undo = app.UndoRecord;
            bool previousScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord(actionName);
            try
            {
                action();
            }
            finally
            {
                if (undo.IsRecordingCustomRecord)
                {
                    undo.EndCustomRecord();
                }
                app.ScreenUpdating = previousScreenUpdating;
            }
        }

        /// <summary>
        /// 1. Chuẩn hóa khổ giấy A4 và lề trang cho toàn bộ các Section (Mục I.1-3 Phần I Phụ lục I).
        /// Giữ nguyên hướng trang ngang ở các Section bảng biểu rộng và xoay lề đóng gáy tương ứng.
        /// </summary>
        internal static PageSetupResult StandardizePageSetup(Word.Application app, Word.Document doc)
        {
            int totalSections = doc.Sections.Count;
            int landscapeKept = 0;

            for (int i = 1; i <= totalSections; i++)
            {
                Word.PageSetup ps = doc.Sections[i].PageSetup;
                ps.PaperSize = Word.WdPaperSize.wdPaperA4;

                if (ps.Orientation == Word.WdOrientation.wdOrientLandscape)
                {
                    landscapeKept++;
                    // Xoay lề phù hợp khi đóng tập chung quyển A4 đứng (gáy ở mép trên hoặc trái tùy in ấn).
                    ps.TopMargin = app.MillimetersToPoints(30f);
                    ps.BottomMargin = app.MillimetersToPoints(15f);
                    ps.LeftMargin = app.MillimetersToPoints(20f);
                    ps.RightMargin = app.MillimetersToPoints(20f);
                }
                else
                {
                    ps.TopMargin = app.MillimetersToPoints(20f);
                    ps.BottomMargin = app.MillimetersToPoints(20f);
                    ps.LeftMargin = app.MillimetersToPoints(30f);
                    ps.RightMargin = app.MillimetersToPoints(15f);
                }

                ps.HeaderDistance = app.MillimetersToPoints(10f);
                ps.FooterDistance = app.MillimetersToPoints(10f);
                ps.Gutter = 0f;
                ps.MirrorMargins = 0;
            }

            return new PageSetupResult(totalSections, landscapeKept);
        }

        /// <summary>
        /// 2. Chuẩn hóa đoạn văn nội dung theo cấu hình NĐ 30 (Mục I.4, II.6.e Phần I Phụ lục I).
        /// Bảo vệ bảng biểu, tiêu đề cấu trúc, khối Kính gửi, khối Nơi nhận (kể cả gạch đầu dòng en-dash/em-dash) và danh sách tự động.
        /// </summary>
        internal static ParagraphResult StandardizeParagraphs(Word.Application app, Word.Document doc, AddInConfig config)
        {
            bool hasSelection = app.Selection.Type != Word.WdSelectionType.wdSelectionIP;
            if (hasSelection)
            {
                int selectedUpdated = StandardizeExplicitSelection(app, app.Selection.Range, config);
                return new ParagraphResult(true, selectedUpdated, 0);
            }

            int bodyUpdated = 0;
            int protectedSkipped = 0;
            bool inNoiNhanBlock = false;
            bool inKinhGuiBlock = false;

            int count = doc.Paragraphs.Count;
            for (int i = 1; i <= count; i++)
            {
                Word.Paragraph p = doc.Paragraphs[i];
                Word.Range rng = p.Range;

                bool inTable = (bool)rng.get_Information(Word.WdInformation.wdWithInTable);
                if (inTable)
                {
                    inNoiNhanBlock = false;
                    inKinhGuiBlock = false;
                    rng.Font.Name = FontName;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    protectedSkipped++;
                    continue;
                }

                string text = CleanParagraphText(rng.Text);
                if (string.IsNullOrWhiteSpace(text))
                {
                    inNoiNhanBlock = false;
                    inKinhGuiBlock = false;
                    rng.Font.Name = FontName;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    continue;
                }

                if (IsNoiNhanHeader(text))
                {
                    inNoiNhanBlock = true;
                    inKinhGuiBlock = false;
                    ApplyNoiNhanHeaderFormat(rng);
                    protectedSkipped++;
                    continue;
                }

                if (inNoiNhanBlock)
                {
                    if (IsNoiNhanItem(text))
                    {
                        ApplyNoiNhanItemFormat(rng);
                        if (IsArchiveEndLine(text))
                        {
                            inNoiNhanBlock = false;
                        }
                        protectedSkipped++;
                        continue;
                    }
                    inNoiNhanBlock = false;
                }

                if (IsKinhGuiHeader(text))
                {
                    inKinhGuiBlock = true;
                    ApplyKinhGuiFormat(rng, config);
                    protectedSkipped++;
                    continue;
                }

                if (inKinhGuiBlock)
                {
                    if (StartsWithBulletDash(text) || text.EndsWith(";"))
                    {
                        ApplyKinhGuiFormat(rng, config);
                        protectedSkipped++;
                        continue;
                    }
                    inKinhGuiBlock = false;
                }

                if (text.StartsWith("V/v ", StringComparison.OrdinalIgnoreCase) ||
                    text.StartsWith("V/v:", StringComparison.OrdinalIgnoreCase))
                {
                    rng.Font.Name = FontName;
                    rng.Font.Size = config.AgencyFontSize;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    rng.ParagraphFormat.FirstLineIndent = 0f;
                    protectedSkipped++;
                    continue;
                }

                if (IsStructuralHeading(text))
                {
                    rng.Font.Name = FontName;
                    rng.Font.Size = config.BodyFontSize;
                    rng.Font.Bold = 1;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    Word.ParagraphFormat hpf = rng.ParagraphFormat;
                    hpf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    hpf.LeftIndent = 0f;
                    hpf.RightIndent = 0f;
                    hpf.FirstLineIndent = 0f;
                    hpf.SpaceBefore = 6f;
                    hpf.SpaceAfter = 3f;
                    protectedSkipped++;
                    continue;
                }

                Word.WdParagraphAlignment align = rng.ParagraphFormat.Alignment;
                if (align == Word.WdParagraphAlignment.wdAlignParagraphCenter ||
                    align == Word.WdParagraphAlignment.wdAlignParagraphRight)
                {
                    rng.Font.Name = FontName;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    rng.ParagraphFormat.FirstLineIndent = 0f;
                    protectedSkipped++;
                    continue;
                }

                if (rng.ListFormat.ListType != Word.WdListType.wdListNoNumbering)
                {
                    ApplyBodyTextStyle(app, rng, config, resetIndents: false);
                    bodyUpdated++;
                    continue;
                }

                ApplyBodyTextStyle(app, rng, config, resetIndents: true);
                bodyUpdated++;
            }

            return new ParagraphResult(false, bodyUpdated, protectedSkipped);
        }

        /// <summary>
        /// 3. Chèn khối Quốc hiệu, Tiêu ngữ, Tên cơ quan, Số/ký hiệu, Địa danh ngày tháng và Tên loại/Trích yếu (hoặc V/v Công văn).
        /// Tự động thoát khỏi bảng nếu con trỏ đang ở trong bảng để tránh tạo bảng lồng nhau.
        /// </summary>
        internal static void InsertVanBanHeader(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            DocumentTypeItem docType,
            string customSymbol,
            string excerpt,
            bool insertTitleBlock,
            bool insertAtTopOfDocument)
        {
            Word.Range rng = insertAtTopOfDocument
                ? doc.Range(0, 0)
                : GetSafeInsertionRangeOutsideTable(app, doc);

            float usableWidthPt = GetUsablePageWidthPoints(doc);
            float leftColPt = usableWidthPt * 0.45f;
            float rightColPt = usableWidthPt - leftColPt;
            float leftColCm = app.PointsToCentimeters(leftColPt);
            float rightColCm = app.PointsToCentimeters(rightColPt);

            Word.Table tbl = doc.Tables.Add(rng, 2, 2);
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.TopPadding = 0f;
            tbl.BottomPadding = 0f;
            tbl.LeftPadding = 0f;
            tbl.RightPadding = 0f;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            tbl.Columns[1].Width = leftColPt;
            tbl.Columns[2].Width = rightColPt;
            tbl.Rows[1].Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            tbl.Rows[2].Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;

            // Ô (1,1): Tên cơ quan chủ quản (nếu có) + Tên cơ quan ban hành + đường kẻ ngang 1/3 - 1/2 dòng
            Word.Cell cell11 = tbl.Cell(1, 1);
            bool hasParent = !string.IsNullOrWhiteSpace(config.ParentAgencyName);
            string issuerUpper = config.IssuerAgencyName.ToUpperInvariant();
            string parentUpper = config.ParentAgencyName.ToUpperInvariant();

            if (hasParent)
            {
                cell11.Range.Text = $"{parentUpper}\n{issuerUpper}\n";
                FormatCellBase(cell11, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell11.Range.Paragraphs[1].Range, config.AgencyFontSize, bold: false, italic: false);
                ApplyFont(cell11.Range.Paragraphs[2].Range, config.AgencyFontSize, bold: true, italic: false);

                float issuerWidthCm = MeasureTextWidthCm(issuerUpper, config.AgencyFontSize, bold: true);
                float barWidth = Clamp(issuerWidthCm * 0.45f, 1.5f, leftColCm * 0.85f);
                FormatHorizontalBar(app, cell11.Range.Paragraphs[3], barWidth, leftColCm);
            }
            else
            {
                cell11.Range.Text = $"{issuerUpper}\n";
                FormatCellBase(cell11, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell11.Range.Paragraphs[1].Range, config.AgencyFontSize, bold: true, italic: false);

                float issuerWidthCm = MeasureTextWidthCm(issuerUpper, config.AgencyFontSize, bold: true);
                float barWidth = Clamp(issuerWidthCm * 0.45f, 1.5f, leftColCm * 0.85f);
                FormatHorizontalBar(app, cell11.Range.Paragraphs[2], barWidth, leftColCm);
            }

            // Ô (1,2): Quốc hiệu & Tiêu ngữ + đường kẻ ngang bằng độ dài dòng Tiêu ngữ
            const string quocHieuText = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
            const string tieuNguText = "Độc lập - Tự do - Hạnh phúc";

            Word.Cell cell12 = tbl.Cell(1, 2);
            cell12.Range.Text = $"{quocHieuText}\n{tieuNguText}\n";
            FormatCellBase(cell12, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            ApplyFont(cell12.Range.Paragraphs[1].Range, config.QuocHieuFontSize, bold: true, italic: false);
            ApplyFont(cell12.Range.Paragraphs[2].Range, config.TieuNguFontSize, bold: true, italic: false);

            float tieuNguWidthCm = MeasureTextWidthCm(tieuNguText, config.TieuNguFontSize, bold: true);
            float tieuNguBarWidth = Clamp(tieuNguWidthCm, 2.5f, rightColCm * 0.92f);
            FormatHorizontalBar(app, cell12.Range.Paragraphs[3], tieuNguBarWidth, rightColCm);

            // Ô (2,1): Số, ký hiệu văn bản (và dòng V/v nếu là Công văn)
            Word.Cell cell21 = tbl.Cell(2, 1);
            string symbolLine = string.IsNullOrWhiteSpace(customSymbol)
                ? DocumentTypeCatalog.BuildNumberSymbol(docType, config.AgencyAbbreviation)
                : customSymbol.Trim();

            bool isDispatchWithExcerpt = insertTitleBlock && docType != null && docType.IsOfficialDispatch;
            if (isDispatchWithExcerpt)
            {
                string vvText = FormatCongVanExcerpt(excerpt);
                cell21.Range.Text = $"{symbolLine}\n{vvText}";
                FormatCellBase(cell21, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell21.Range.Paragraphs[1].Range, config.SoKyHieuFontSize, bold: false, italic: false);
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 4f;
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceAfter = 6f;

                ApplyFont(cell21.Range.Paragraphs[2].Range, config.AgencyFontSize, bold: false, italic: false);
            }
            else
            {
                cell21.Range.Text = symbolLine;
                FormatCellBase(cell21, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell21.Range.Paragraphs[1].Range, config.SoKyHieuFontSize, bold: false, italic: false);
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 4f;
            }

            // Ô (2,2): Địa danh và ngày tháng năm
            Word.Cell cell22 = tbl.Cell(2, 2);
            cell22.Range.Text = FormatDateLine(config.LocationName, DateTime.Now);
            FormatCellBase(cell22, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            ApplyFont(cell22.Range.Paragraphs[1].Range, config.DateFontSize, bold: false, italic: true);
            cell22.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 4f;

            // Di chuyển ra ngay sau bảng để chèn Tên loại + Trích yếu (hoặc Kính gửi cho Công văn)
            Word.Range afterRng = EnsureParagraphAfterTable(doc, tbl);
            if (!insertTitleBlock || docType == null)
            {
                afterRng.Select();
                return;
            }

            if (docType.IsOfficialDispatch)
            {
                afterRng.Text = "Kính gửi: ...\n";
                Word.Paragraph pKinhGui = afterRng.Paragraphs[1];
                ApplyKinhGuiFormat(pKinhGui.Range, config);
                pKinhGui.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                pKinhGui.Range.ParagraphFormat.SpaceBefore = 12f;
                pKinhGui.Range.ParagraphFormat.SpaceAfter = 6f;
                MoveCursorToParagraphEndOrNext(doc, afterRng);
                return;
            }

            string docTypeUpper = docType.Name.ToUpperInvariant();
            string cleanExcerpt = string.IsNullOrWhiteSpace(excerpt) ? "Về việc ..." : excerpt.Trim();
            float usableCm = app.PointsToCentimeters(usableWidthPt);

            afterRng.Text = $"{docTypeUpper}\r{cleanExcerpt}\r\r";
            Word.Paragraph pType = afterRng.Paragraphs[1];
            ApplyFont(pType.Range, config.ExcerptFontSize, bold: true, italic: false);
            pType.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pType.Format.FirstLineIndent = 0f;
            pType.Format.SpaceBefore = 12f;
            pType.Format.SpaceAfter = 0f;
            pType.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            Word.Paragraph pExcerpt = afterRng.Paragraphs[2];
            ApplyFont(pExcerpt.Range, config.ExcerptFontSize, bold: true, italic: false);
            pExcerpt.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pExcerpt.Format.FirstLineIndent = 0f;
            pExcerpt.Format.SpaceBefore = 0f;
            pExcerpt.Format.SpaceAfter = 0f;
            pExcerpt.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            float excerptWidthCm = MeasureTextWidthCm(cleanExcerpt, config.ExcerptFontSize, bold: true);
            float excerptBarCm = Clamp(excerptWidthCm * 0.45f, 2.0f, usableCm * 0.55f);
            FormatHorizontalBar(app, afterRng.Paragraphs[3], excerptBarCm, usableCm);
            afterRng.Paragraphs[3].Format.SpaceAfter = 10f;

            MoveCursorToParagraphEndOrNext(doc, afterRng);
        }

        /// <summary>
        /// 4. Đánh số trang chuẩn NĐ 30: số Ả Rập, đứng, canh giữa lề trên, ẩn trang đầu, tắt chẵn/lẻ khác nhau và dọn số trang cũ ở Footer.
        /// </summary>
        internal static PageNumberResult StandardizePageNumbers(Word.Document doc, AddInConfig config)
        {
            int totalSections = doc.Sections.Count;
            int footerFieldsRemoved = 0;

            for (int i = 1; i <= totalSections; i++)
            {
                Word.Section sec = doc.Sections[i];
                sec.PageSetup.OddAndEvenPagesHeaderFooter = 0;

                Word.HeaderFooter primaryHeader = sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                Word.HeaderFooter firstPageHeader = sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];

                if (i == 1)
                {
                    sec.PageSetup.DifferentFirstPageHeaderFooter = -1;
                    firstPageHeader.Range.Delete();
                    primaryHeader.Range.Delete();

                    Word.ParagraphFormat pf = primaryHeader.Range.ParagraphFormat;
                    pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                    pf.SpaceBefore = 0f;
                    pf.SpaceAfter = 0f;
                    pf.TabStops.ClearAll();

                    primaryHeader.PageNumbers.NumberStyle = Word.WdPageNumberStyle.wdPageNumberStyleArabic;
                    primaryHeader.PageNumbers.RestartNumberingAtSection = true;
                    primaryHeader.PageNumbers.StartingNumber = 1;
                    primaryHeader.PageNumbers.Add(Word.WdPageNumberAlignment.wdAlignPageNumberCenter, false);

                    ApplyPageNumberFont(primaryHeader.Range, config.PageNumberFontSize);
                    foreach (Word.Frame frame in primaryHeader.Range.Frames)
                    {
                        ApplyPageNumberFont(frame.Range, config.PageNumberFontSize);
                    }
                }
                else
                {
                    sec.PageSetup.DifferentFirstPageHeaderFooter = 0;
                    primaryHeader.Range.Delete();
                    firstPageHeader.Range.Delete();
                    primaryHeader.PageNumbers.RestartNumberingAtSection = false;
                    primaryHeader.LinkToPrevious = true;
                    firstPageHeader.LinkToPrevious = true;
                }

                if (config.ClearFooterPageNumbers)
                {
                    footerFieldsRemoved += ClearPageNumberFieldsInFooter(sec);
                }
            }

            return new PageNumberResult(totalSections, footerFieldsRemoved);
        }

        /// <summary>
        /// 5. Chèn khối Nơi nhận (Ô 9b) &amp; Quyền hạn, chức vụ, họ tên người ký (Ô 7a-c).
        /// </summary>
        internal static void InsertChuKyNoiNhan(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = GetSafeInsertionRangeOutsideTable(app, doc);

            float usableWidthPt = GetUsablePageWidthPoints(doc);
            float leftColPt = usableWidthPt * 0.45f;
            float rightColPt = usableWidthPt - leftColPt;

            Word.Table tbl = doc.Tables.Add(rng, 1, 2);
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.TopPadding = 0f;
            tbl.BottomPadding = 0f;
            tbl.LeftPadding = 0f;
            tbl.RightPadding = 0f;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            tbl.Columns[1].Width = leftColPt;
            tbl.Columns[2].Width = rightColPt;
            tbl.Rows[1].Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;

            Word.Cell cellLeft = tbl.Cell(1, 1);
            cellLeft.Range.Text = "Nơi nhận:\n- Như trên;\n- Lưu: VT.";
            FormatCellBase(cellLeft, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            ApplyNoiNhanHeaderFormat(cellLeft.Range.Paragraphs[1].Range);
            cellLeft.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 0f;
            ApplyNoiNhanItemFormat(cellLeft.Range.Paragraphs[2].Range);
            ApplyNoiNhanItemFormat(cellLeft.Range.Paragraphs[3].Range);

            Word.Cell cellRight = tbl.Cell(1, 2);
            cellRight.Range.Text = $"{config.SignerAuthority.ToUpperInvariant()}\n\n\n\n{config.SignerFullName}";
            FormatCellBase(cellRight, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            ApplyFont(cellRight.Range, config.BodyFontSize, bold: true, italic: false);

            MoveCursorAfterTable(doc, tbl);
        }

        /// <summary>
        /// 6. Chuẩn hóa Bảng biểu dữ liệu (bỏ qua các bảng bố cục Quốc hiệu / Ký tên không viền).
        /// </summary>
        internal static TableStandardizeResult StandardizeTables(Word.Application app, Word.Document doc, AddInConfig config)
        {
            int updated = 0;
            int skippedLayout = 0;
            float usableWidthPt = GetUsablePageWidthPoints(doc);

            bool cursorInTable = (bool)app.Selection.Range.get_Information(Word.WdInformation.wdWithInTable);
            if (cursorInTable && app.Selection.Range.Tables.Count > 0)
            {
                Word.Table selectedTable = app.Selection.Range.Tables[1];
                FormatDataTable(app, selectedTable, usableWidthPt, config);
                return new TableStandardizeResult(1, 0);
            }

            foreach (Word.Table tbl in doc.Tables)
            {
                if (IsLayoutTable(tbl))
                {
                    skippedLayout++;
                    continue;
                }

                FormatDataTable(app, tbl, usableWidthPt, config);
                updated++;
            }

            return new TableStandardizeResult(updated, skippedLayout);
        }

        /// <summary>
        /// 7. Kiểm tra lỗi thể thức văn bản theo Nghị định 30/2020/NĐ-CP (chỉ đọc, không sửa file).
        /// </summary>
        internal static List<AuditIssue> AuditDocument(Word.Application app, Word.Document doc, AddInConfig config)
        {
            List<AuditIssue> issues = new List<AuditIssue>();

            // 1. Kiểm tra khổ giấy & lề từng Section
            for (int i = 1; i <= doc.Sections.Count; i++)
            {
                Word.PageSetup ps = doc.Sections[i].PageSetup;
                float wMm = app.PointsToMillimeters(ps.PageWidth);
                float hMm = app.PointsToMillimeters(ps.PageHeight);
                bool isPortrait = ps.Orientation == Word.WdOrientation.wdOrientPortrait;

                float expectedW = isPortrait ? 210f : 297f;
                float expectedH = isPortrait ? 297f : 210f;
                if (Math.Abs(wMm - expectedW) > 2.5f || Math.Abs(hMm - expectedH) > 2.5f)
                {
                    issues.Add(new AuditIssue(AuditSeverity.Error, "Khổ giấy",
                        $"Section {i}: Kích thước trang hiện tại ({wMm:0.#}×{hMm:0.#} mm) không phải khổ A4."));
                }

                if (isPortrait)
                {
                    float topMm = app.PointsToMillimeters(ps.TopMargin);
                    float bottomMm = app.PointsToMillimeters(ps.BottomMargin);
                    float leftMm = app.PointsToMillimeters(ps.LeftMargin);
                    float rightMm = app.PointsToMillimeters(ps.RightMargin);

                    if (topMm < 19.5f || topMm > 25.5f || bottomMm < 19.5f || bottomMm > 25.5f ||
                        leftMm < 29.5f || leftMm > 35.5f || rightMm < 14.5f || rightMm > 20.5f)
                    {
                        issues.Add(new AuditIssue(AuditSeverity.Error, "Lề trang",
                            $"Section {i}: Lề (Trên {topMm:0.#}, Dưới {bottomMm:0.#}, Trái {leftMm:0.#}, Phải {rightMm:0.#} mm) ngoài chuẩn NĐ 30 (20–25 / 20–25 / 30–35 / 15–20 mm)."));
                    }
                }
            }

            // 2. Kiểm tra số trang
            Word.Section sec1 = doc.Sections[1];
            if (sec1.PageSetup.DifferentFirstPageHeaderFooter != -1)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Section 1 chưa bật 'Different First Page' để ẩn số trang thứ nhất theo Mục I.7 Phụ lục I."));
            }
            if (sec1.PageSetup.OddAndEvenPagesHeaderFooter == -1)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Đang bật 'Different Odd & Even Pages' có thể làm trang chẵn bị mất số trang."));
            }

            bool hasHeaderPageNum = HasPageField(sec1.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
            if (!hasHeaderPageNum)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Chưa thấy trường đánh số trang ở lề trên (Header) của Section 1."));
            }

            bool hasFooterPageNum = HasPageField(sec1.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range) ||
                                    HasPageField(sec1.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
            if (hasFooterPageNum)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Phát hiện số trang ở lề dưới (Footer) — NĐ 30 quy định đặt số trang giữa lề trên (Header)."));
            }

            // 3. Kiểm tra phông chữ, màu chữ, giãn dòng, ngày tháng và Tiêu ngữ
            int wrongFontParas = 0;
            int wrongColorParas = 0;
            int wrongLineSpacingParas = 0;
            bool foundTieuNgu = false;

            int pCount = doc.Paragraphs.Count;
            for (int i = 1; i <= pCount; i++)
            {
                Word.Range rng = doc.Paragraphs[i].Range;
                string text = CleanParagraphText(rng.Text);
                if (string.IsNullOrWhiteSpace(text))
                {
                    continue;
                }

                string fontName = rng.Font.Name;
                if (!string.IsNullOrEmpty(fontName) && !string.Equals(fontName, FontName, StringComparison.OrdinalIgnoreCase))
                {
                    wrongFontParas++;
                }

                int colorVal = (int)rng.Font.Color;
                if (colorVal != (int)Word.WdColor.wdColorBlack && colorVal != (int)Word.WdColor.wdColorAutomatic)
                {
                    wrongColorParas++;
                }

                if (text.IndexOf("Độc lập", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    text.IndexOf("Hạnh phúc", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    foundTieuNgu = true;
                    if (!string.Equals(text, "Độc lập - Tự do - Hạnh phúc", StringComparison.Ordinal))
                    {
                        issues.Add(new AuditIssue(AuditSeverity.Error, "Tiêu ngữ",
                            $"Tiêu ngữ \"{text}\" chưa chuẩn chính tả/gạch nối (chuẩn: \"Độc lập - Tự do - Hạnh phúc\")."));
                    }
                }

                Match dateMatch = RegexDateVietnam.Match(text);
                if (dateMatch.Success)
                {
                    string dayRaw = dateMatch.Groups["day"].Value;
                    string monthRaw = dateMatch.Groups["month"].Value;
                    if (int.TryParse(dayRaw, out int d) && int.TryParse(monthRaw, out int m))
                    {
                        if (d < 10 && dayRaw.Length == 1)
                        {
                            issues.Add(new AuditIssue(AuditSeverity.Error, "Ngày tháng",
                                $"\"{dateMatch.Value}\": Ngày nhỏ hơn 10 phải thêm số 0 phía trước (ví dụ ngày 0{d})."));
                        }
                        if ((m == 1 || m == 2) && monthRaw.Length == 1)
                        {
                            issues.Add(new AuditIssue(AuditSeverity.Error, "Ngày tháng",
                                $"\"{dateMatch.Value}\": Tháng 1 và tháng 2 phải thêm số 0 phía trước (tháng 0{m})."));
                        }
                        if (m >= 3 && monthRaw.StartsWith("0"))
                        {
                            issues.Add(new AuditIssue(AuditSeverity.Warning, "Ngày tháng",
                                $"\"{dateMatch.Value}\": Tháng {m} (từ tháng 3–12) không cần thêm số 0 phía trước theo Mục II.4.b."));
                        }
                    }
                }

                bool inTable = (bool)rng.get_Information(Word.WdInformation.wdWithInTable);
                if (!inTable &&
                    rng.ParagraphFormat.Alignment == Word.WdParagraphAlignment.wdAlignParagraphJustify &&
                    rng.ParagraphFormat.LineSpacingRule == Word.WdLineSpacing.wdLineSpaceMultiple)
                {
                    float lines = rng.ParagraphFormat.LineSpacing / 12f;
                    if (lines > 1.55f)
                    {
                        wrongLineSpacingParas++;
                    }
                }
            }

            if (wrongFontParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Error, "Phông chữ",
                    $"Có {wrongFontParas} đoạn chưa dùng thuần phông {FontName}."));
            }
            if (wrongColorParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Màu chữ",
                    $"Có {wrongColorParas} đoạn có màu chữ khác màu đen (hoặc màu hỗn hợp)."));
            }
            if (wrongLineSpacingParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Giãn dòng",
                    $"Có {wrongLineSpacingParas} đoạn nội dung giãn dòng vượt quá 1,5 lines (Mục II.6.e)."));
            }
            if (!foundTieuNgu)
            {
                issues.Add(new AuditIssue(AuditSeverity.Info, "Tiêu ngữ",
                    "Không tìm thấy dòng Tiêu ngữ \"Độc lập - Tự do - Hạnh phúc\" trong văn bản."));
            }

            if (issues.Count == 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Info, "Tổng kết",
                    "Văn bản đạt tất cả các tiêu chí kiểm tra cơ bản theo Nghị định 30/2020/NĐ-CP!"));
            }

            return issues;
        }

        private static Word.Range GetSafeInsertionRangeOutsideTable(Word.Application app, Word.Document doc)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            bool inTable = (bool)rng.get_Information(Word.WdInformation.wdWithInTable);
            if (inTable && rng.Tables.Count > 0)
            {
                return EnsureParagraphAfterTable(doc, rng.Tables[1]);
            }

            return rng;
        }

        private static Word.Range EnsureParagraphAfterTable(Word.Document doc, Word.Table tbl)
        {
            int pos = Math.Min(tbl.Range.End, Math.Max(0, doc.Content.End - 1));
            Word.Range afterRng = doc.Range(pos, pos);
            if ((bool)afterRng.get_Information(Word.WdInformation.wdWithInTable))
            {
                afterRng.InsertAfter("\r");
                afterRng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            }
            return afterRng;
        }

        private static void MoveCursorAfterTable(Word.Document doc, Word.Table tbl)
        {
            Word.Range afterRng = EnsureParagraphAfterTable(doc, tbl);
            afterRng.Select();
        }

        private static void MoveCursorToParagraphEndOrNext(Word.Document doc, Word.Range rng)
        {
            int pos = Math.Min(rng.End, Math.Max(0, doc.Content.End - 1));
            Word.Range target = doc.Range(pos, pos);
            target.Select();
        }

        private static int StandardizeExplicitSelection(Word.Application app, Word.Range selectionRange, AddInConfig config)
        {
            int updated = 0;
            bool spansAcrossTables = selectionRange.Tables.Count > 0 && selectionRange.Paragraphs.Count > 2;

            foreach (Word.Paragraph p in selectionRange.Paragraphs)
            {
                Word.Range rng = p.Range;
                bool inTable = (bool)rng.get_Information(Word.WdInformation.wdWithInTable);
                if (spansAcrossTables && inTable)
                {
                    rng.Font.Name = FontName;
                    rng.Font.Color = Word.WdColor.wdColorBlack;
                    continue;
                }

                string text = CleanParagraphText(rng.Text);
                if (string.IsNullOrWhiteSpace(text))
                {
                    continue;
                }

                bool resetIndents = !inTable && rng.ListFormat.ListType == Word.WdListType.wdListNoNumbering;
                ApplyBodyTextStyle(app, rng, config, resetIndents);
                updated++;
            }

            return updated;
        }

        private static void FormatDataTable(Word.Application app, Word.Table tbl, float usableWidthPt, AddInConfig config)
        {
            tbl.AllowAutoFit = true;
            tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;

            tbl.Borders.Enable = 1;
            tbl.Borders.InsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            tbl.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            tbl.Borders.InsideLineWidth = Word.WdLineWidth.wdLineWidth050pt;
            tbl.Borders.OutsideLineWidth = Word.WdLineWidth.wdLineWidth050pt;
            tbl.Borders.InsideColor = Word.WdColor.wdColorBlack;
            tbl.Borders.OutsideColor = Word.WdColor.wdColorBlack;

            tbl.TopPadding = 2f;
            tbl.BottomPadding = 2f;
            tbl.LeftPadding = app.MillimetersToPoints(1.5f);
            tbl.RightPadding = app.MillimetersToPoints(1.5f);

            float tableFontSize = tbl.Columns.Count >= 6 ? 12f : Math.Min(13f, config.BodyFontSize);

            tbl.Range.Font.Name = FontName;
            tbl.Range.Font.Size = tableFontSize;
            tbl.Range.Font.Color = Word.WdColor.wdColorBlack;

            Word.ParagraphFormat pf = tbl.Range.ParagraphFormat;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 2f;
            pf.SpaceAfter = 2f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            pf.LineSpacing = app.LinesToPoints(1.15f);

            foreach (Word.Row row in tbl.Rows)
            {
                row.AllowBreakAcrossPages = 0;
            }

            if (tbl.Rows.Count >= 1)
            {
                Word.Row headerRow = tbl.Rows[1];
                headerRow.HeadingFormat = -1;
                headerRow.Range.Font.Bold = 1;
                headerRow.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                headerRow.Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            }
        }

        private static bool IsLayoutTable(Word.Table tbl)
        {
            if (tbl.Borders.Enable == 0 && tbl.Columns.Count <= 2 && tbl.Rows.Count <= 2)
            {
                return true;
            }

            if (tbl.Columns.Count == 2 && tbl.Rows.Count <= 2)
            {
                string allText = tbl.Range.Text ?? string.Empty;
                if (allText.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    allText.IndexOf("Nơi nhận", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }

            return false;
        }

        private static int ClearPageNumberFieldsInFooter(Word.Section sec)
        {
            int removed = 0;
            Word.WdHeaderFooterIndex[] indices =
            {
                Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages
            };

            foreach (Word.WdHeaderFooterIndex idx in indices)
            {
                Word.HeaderFooter footer = sec.Footers[idx];
                if (!footer.Exists)
                {
                    continue;
                }

                for (int f = footer.Range.Frames.Count; f >= 1; f--)
                {
                    Word.Frame frame = footer.Range.Frames[f];
                    if (HasPageField(frame.Range))
                    {
                        frame.Delete();
                        removed++;
                    }
                }

                for (int i = footer.Range.Fields.Count; i >= 1; i--)
                {
                    Word.Field fld = footer.Range.Fields[i];
                    if (fld.Type == Word.WdFieldType.wdFieldPage || fld.Type == Word.WdFieldType.wdFieldNumPages)
                    {
                        fld.Delete();
                        removed++;
                    }
                }
            }

            return removed;
        }

        private static bool HasPageField(Word.Range rng)
        {
            foreach (Word.Field fld in rng.Fields)
            {
                if (fld.Type == Word.WdFieldType.wdFieldPage)
                {
                    return true;
                }
            }
            return false;
        }

        private static void ApplyBodyTextStyle(Word.Application app, Word.Range rng, AddInConfig config, bool resetIndents)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = config.BodyFontSize;
            rng.Font.Color = Word.WdColor.wdColorBlack;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
            if (resetIndents)
            {
                pf.LeftIndent = 0f;
                pf.RightIndent = 0f;
                pf.FirstLineIndent = app.CentimetersToPoints(1.27f);
            }
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 6f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            pf.LineSpacing = app.LinesToPoints(config.BodyLineSpacing);
        }

        private static void ApplyNoiNhanHeaderFormat(Word.Range rng)
        {
            ApplyFont(rng, 12f, bold: true, italic: true);

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 6f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        private static void ApplyNoiNhanItemFormat(Word.Range rng)
        {
            ApplyFont(rng, 11f, bold: false, italic: false);

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        private static void ApplyKinhGuiFormat(Word.Range rng, AddInConfig config)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = config.BodyFontSize;
            rng.Font.Color = Word.WdColor.wdColorBlack;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 3f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        private static void FormatCellBase(Word.Cell cell, Word.WdParagraphAlignment alignment)
        {
            Word.ParagraphFormat pf = cell.Range.ParagraphFormat;
            pf.Alignment = alignment;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        private static void FormatHorizontalBar(Word.Application app, Word.Paragraph barParagraph, float barWidthCm, float containerWidthCm)
        {
            barParagraph.Range.Font.Name = FontName;
            barParagraph.Range.Font.Size = 1f;

            float sideIndentCm = Math.Max(0f, (containerWidthCm - barWidthCm) / 2f);
            float sideIndentPt = app.CentimetersToPoints(sideIndentCm);

            Word.ParagraphFormat pf = barParagraph.Format;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pf.LeftIndent = sideIndentPt;
            pf.RightIndent = sideIndentPt;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 2f;
            pf.SpaceAfter = 2f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            pf.LineSpacing = 2f;

            Word.Border bottom = pf.Borders[Word.WdBorderType.wdBorderBottom];
            bottom.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            bottom.LineWidth = Word.WdLineWidth.wdLineWidth075pt;
            bottom.Color = Word.WdColor.wdColorBlack;
            pf.Borders.DistanceFromBottom = 0;
        }

        private static void ApplyFont(Word.Range rng, float sizePt, bool bold, bool italic)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = sizePt;
            rng.Font.Bold = bold ? 1 : 0;
            rng.Font.Italic = italic ? 1 : 0;
            rng.Font.Color = Word.WdColor.wdColorBlack;
        }

        private static void ApplyPageNumberFont(Word.Range rng, float fontSize)
        {
            ApplyFont(rng, fontSize, bold: false, italic: false);
        }

        private static float GetUsablePageWidthPoints(Word.Document doc)
        {
            Word.PageSetup ps = doc.Sections[1].PageSetup;
            return ps.PageWidth - ps.LeftMargin - ps.RightMargin;
        }

        private static float MeasureTextWidthCm(string text, float fontSizePt, bool bold)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return 3.0f;
            }

            using (Bitmap bmp = new Bitmap(1, 1))
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.PageUnit = GraphicsUnit.Point;
                FontStyle style = bold ? FontStyle.Bold : FontStyle.Regular;
                using (Font font = new Font(FontName, fontSizePt, style, GraphicsUnit.Point))
                {
                    SizeF sizePt = g.MeasureString(text, font, int.MaxValue, StringFormat.GenericTypographic);
                    return sizePt.Width / 28.3464567f;
                }
            }
        }

        private static float Clamp(float value, float min, float max)
        {
            if (max < min)
            {
                return min;
            }
            return value < min ? min : (value > max ? max : value);
        }

        private static string FormatDateLine(string location, DateTime date)
        {
            // Mục II.4.b Phụ lục I NĐ 30: ngày < 10 và tháng 1, 2 phải thêm số 0 phía trước.
            string dayStr = date.Day < 10 ? date.Day.ToString("00") : date.Day.ToString();
            string monthStr = (date.Month == 1 || date.Month == 2) ? date.Month.ToString("00") : date.Month.ToString();
            return $"{location}, ngày {dayStr} tháng {monthStr} năm {date.Year}";
        }

        private static string FormatCongVanExcerpt(string excerpt)
        {
            if (string.IsNullOrWhiteSpace(excerpt))
            {
                return "V/v ...";
            }

            string trimmed = excerpt.Trim();
            if (trimmed.StartsWith("V/v", StringComparison.OrdinalIgnoreCase))
            {
                return trimmed;
            }

            if (trimmed.StartsWith("Về việc ", StringComparison.OrdinalIgnoreCase))
            {
                return "V/v " + trimmed.Substring("Về việc ".Length).TrimStart();
            }

            return "V/v " + trimmed;
        }

        private static bool IsStructuralHeading(string text)
        {
            if (text.Length > 80)
            {
                return false;
            }

            return ExactTitleHeadings.Contains(text) ||
                   RegexSectionHeading.IsMatch(text) ||
                   RegexSubSectionHeading.IsMatch(text) ||
                   RegexAppendixHeading.IsMatch(text);
        }

        private static bool IsNoiNhanHeader(string text)
        {
            string normalized = Regex.Replace(text, @"\s+:", ":");
            return normalized.Equals("Nơi nhận:", StringComparison.OrdinalIgnoreCase) ||
                   normalized.Equals("Nơi nhận", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsNoiNhanItem(string text)
        {
            return StartsWithBulletDash(text) ||
                   text.StartsWith("Lưu:", StringComparison.OrdinalIgnoreCase) ||
                   text.StartsWith("Như trên", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsArchiveEndLine(string text)
        {
            string trimmed = text.TrimStart('-', '\u2013', '\u2014', '•', '*', '+', ' ');
            return trimmed.StartsWith("Lưu:", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsKinhGuiHeader(string text)
        {
            string normalized = Regex.Replace(text, @"\s+:", ":");
            return normalized.StartsWith("Kính gửi:", StringComparison.OrdinalIgnoreCase);
        }

        private static bool StartsWithBulletDash(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            char c = text[0];
            return c == '-' || c == '\u2013' || c == '\u2014' || c == '•' || c == '*' || c == '+';
        }

        private static string CleanParagraphText(string rawText)
        {
            if (string.IsNullOrEmpty(rawText))
            {
                return string.Empty;
            }
            return rawText.Trim('\r', '\a', ' ', '\t', '\v', '\f', '\u00A0');
        }
    }

    internal struct PageSetupResult
    {
        internal int TotalSections { get; }
        internal int LandscapeKept { get; }

        internal PageSetupResult(int totalSections, int landscapeKept)
        {
            TotalSections = totalSections;
            LandscapeKept = landscapeKept;
        }
    }

    internal struct ParagraphResult
    {
        internal bool WasSelection { get; }
        internal int UpdatedCount { get; }
        internal int ProtectedCount { get; }

        internal ParagraphResult(bool wasSelection, int updatedCount, int protectedCount)
        {
            WasSelection = wasSelection;
            UpdatedCount = updatedCount;
            ProtectedCount = protectedCount;
        }
    }

    internal struct PageNumberResult
    {
        internal int TotalSections { get; }
        internal int FooterFieldsRemoved { get; }

        internal PageNumberResult(int totalSections, int footerFieldsRemoved)
        {
            TotalSections = totalSections;
            FooterFieldsRemoved = footerFieldsRemoved;
        }
    }

    internal struct TableStandardizeResult
    {
        internal int UpdatedTables { get; }
        internal int SkippedLayoutTables { get; }

        internal TableStandardizeResult(int updatedTables, int skippedLayoutTables)
        {
            UpdatedTables = updatedTables;
            SkippedLayoutTables = skippedLayoutTables;
        }
    }

    internal enum AuditSeverity
    {
        Info,
        Warning,
        Error
    }

    internal sealed class AuditIssue
    {
        internal AuditSeverity Severity { get; }
        internal string Category { get; }
        internal string Message { get; }

        internal AuditIssue(AuditSeverity severity, string category, string message)
        {
            Severity = severity;
            Category = category;
            Message = message;
        }
    }
}
