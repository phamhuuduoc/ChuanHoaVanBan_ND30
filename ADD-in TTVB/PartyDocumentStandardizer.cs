using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Bộ chuẩn hóa, chèn thể thức và kiểm tra lỗi riêng cho văn bản của Đảng theo Hướng dẫn 36-HD/VPTW.
    /// Hoàn toàn tách biệt với chuẩn Nghị định 30/2020/NĐ-CP.
    /// </summary>
    internal static class PartyDocumentStandardizer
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

        private static readonly HashSet<string> ExactPartyTitleHeadings = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "NGHỊ QUYẾT", "QUYẾT ĐỊNH", "CHỈ THỊ", "KẾT LUẬN", "QUY ĐỊNH", "QUY CHẾ",
            "THÔNG TRI", "BÁO CÁO", "KẾ HOẠCH", "CHƯƠNG TRÌNH", "THÔNG BÁO",
            "TỜ TRÌNH", "HƯỚNG DẪN", "BIÊN BẢN", "GIẤY MỜI", "GIẤY GIỚI THIỆU",
            "QUYẾT NGHỊ:", "QUYẾT ĐỊNH:", "QUY ĐỊNH CHUNG"
        };

        /// <summary>
        /// 1. Chuẩn hóa khổ giấy A4 và lề trang văn bản Đảng (Mục 1.2 Hướng dẫn 36-HD/VPTW).
        /// </summary>
        internal static PageSetupResult StandardizePageSetup(Word.Application app, Word.Document doc, AddInConfig config = null)
        {
            float topMm = config != null ? config.PartyTopMarginMm : 20f;
            float bottomMm = config != null ? config.PartyBottomMarginMm : 20f;
            float leftMm = config != null ? config.PartyLeftMarginMm : 30f;
            float rightMm = config != null ? config.PartyRightMarginMm : 15f;
            bool mirror = config != null && config.PartyMirrorMargins;

            int totalSections = doc.Sections.Count;
            int landscapeKept = 0;

            for (int i = 1; i <= totalSections; i++)
            {
                Word.PageSetup ps = doc.Sections[i].PageSetup;
                ps.PaperSize = Word.WdPaperSize.wdPaperA4;

                if (ps.Orientation == Word.WdOrientation.wdOrientLandscape)
                {
                    landscapeKept++;
                    ps.TopMargin = app.MillimetersToPoints(leftMm);
                    ps.BottomMargin = app.MillimetersToPoints(rightMm);
                    ps.LeftMargin = app.MillimetersToPoints(topMm);
                    ps.RightMargin = app.MillimetersToPoints(bottomMm);
                }
                else
                {
                    ps.TopMargin = app.MillimetersToPoints(topMm);
                    ps.BottomMargin = app.MillimetersToPoints(bottomMm);
                    ps.LeftMargin = app.MillimetersToPoints(leftMm);
                    ps.RightMargin = app.MillimetersToPoints(rightMm);
                }

                ps.HeaderDistance = app.MillimetersToPoints(10f);
                ps.FooterDistance = app.MillimetersToPoints(10f);
                ps.Gutter = 0f;
                ps.MirrorMargins = mirror ? -1 : 0;
            }

            return new PageSetupResult(totalSections, landscapeKept);
        }

        /// <summary>
        /// 2. Chuẩn hóa đoạn văn nội dung văn bản Đảng (Mục 1.6.2 &amp; Phụ lục 3 - 36-HD/VPTW):
        /// Times New Roman 14–15pt, thụt đầu dòng 1.0cm, giãn dòng cố định >= 18pt (Exactly).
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
                    ApplyKinhGuiFormat(rng, isHeaderLine: true);
                    protectedSkipped++;
                    continue;
                }

                if (inKinhGuiBlock)
                {
                    if (StartsWithBulletDash(text) || text.EndsWith(";") || text.EndsWith(","))
                    {
                        ApplyKinhGuiFormat(rng, isHeaderLine: false);
                        protectedSkipped++;
                        continue;
                    }
                    inKinhGuiBlock = false;
                }

                if (IsDividerToken(text))
                {
                    ApplyFont(rng, 14f, bold: false, italic: false);
                    rng.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    rng.ParagraphFormat.FirstLineIndent = 0f;
                    protectedSkipped++;
                    continue;
                }

                if (IsStructuralHeading(text))
                {
                    ApplyFont(rng, config.PartyDocTypeTitleFontSize, bold: true, italic: false);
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
        /// 3. Chèn phần đầu văn bản của Đảng theo Hướng dẫn 36-HD/VPTW:
        /// - Ô (1,1): Tên cơ quan cấp trên (nếu có) + Cơ quan ban hành + dấu '*'
        /// - Ô (1,2): ĐẢNG CỘNG SẢN VIỆT NAM (15pt đậm) + đường kẻ ngang
        /// - Ô (2,1): Số     -LOẠI/CƠQUAN (không có dấu ':') + trích yếu công văn 12pt nghiêng (nếu là Công văn)
        /// - Ô (2,2): Địa danh, ngày ... tháng ... năm ... (14pt nghiêng)
        /// - Phần dưới: Tên loại (15pt đậm) + Trích yếu (14pt đậm) + '-----' (hoặc Kính gửi nếu là Công văn)
        /// </summary>
        internal static void InsertPartyHeader(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            DocumentTypeItem docType,
            string customSymbol,
            string excerpt,
            bool insertTitleBlock,
            bool insertAtTopOfDocument)
        {
            AgencyProfile profile = config.ActivePartyProfile;
            Word.Range rng = insertAtTopOfDocument
                ? doc.Range(0, 0)
                : DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);

            const string rightMainTitle = "ĐẢNG CỘNG SẢN VIỆT NAM";
            bool hasParent = !string.IsNullOrWhiteSpace(profile.ParentAgencyName);
            string issuerUpper = profile.IssuerAgencyName.ToUpperInvariant();
            string parentUpper = profile.ParentAgencyName.ToUpperInvariant();

            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(doc);
            float usableCm = app.PointsToCentimeters(usableWidthPt);

            float rightTitleSize = config.PartyTitleFontSize; // 15pt
            float agencySize = config.PartyAgencyFontSize;    // 14pt

            float rightNeededCm = MeasureTextWidthCm(rightMainTitle, rightTitleSize, bold: true) + 0.45f;
            float rightColCm = Clamp(rightNeededCm, usableCm * 0.50f, usableCm * 0.62f);
            float leftColCm = usableCm - rightColCm;

            float leftColPt = app.CentimetersToPoints(leftColCm);
            float rightColPt = usableWidthPt - leftColPt;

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

            // Ô (1,1): Cơ quan chủ quản + Cơ quan ban hành + dấu sao '*'
            Word.Cell cell11 = tbl.Cell(1, 1);
            if (hasParent)
            {
                cell11.Range.Text = $"{parentUpper}\n{issuerUpper}\n*";
                FormatCellBase(cell11, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell11.Range.Paragraphs[1].Range, agencySize, bold: false, italic: false);
                ApplyFont(cell11.Range.Paragraphs[2].Range, agencySize, bold: true, italic: false);
                ApplyFont(cell11.Range.Paragraphs[3].Range, 14f, bold: false, italic: false);
            }
            else
            {
                cell11.Range.Text = $"{issuerUpper}\n*";
                FormatCellBase(cell11, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell11.Range.Paragraphs[1].Range, agencySize, bold: true, italic: false);
                ApplyFont(cell11.Range.Paragraphs[2].Range, 14f, bold: false, italic: false);
            }

            // Ô (1,2): "ĐẢNG CỘNG SẢN VIỆT NAM" + gạch ngang
            Word.Cell cell12 = tbl.Cell(1, 2);
            cell12.Range.Text = $"{rightMainTitle}\n";
            FormatCellBase(cell12, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            ApplyFont(cell12.Range.Paragraphs[1].Range, rightTitleSize, bold: true, italic: false);

            float partyTitleWidthCm = MeasureTextWidthCm(rightMainTitle, rightTitleSize, bold: true);
            float partyBarWidth = Clamp(partyTitleWidthCm, 3.0f, rightColCm * 0.92f);
            FormatHorizontalBar(app, cell12.Range.Paragraphs[2], partyBarWidth, rightColCm);

            // Ô (2,1): Số, ký hiệu văn bản Đảng (không có ':') + trích yếu công văn nếu là Công văn
            Word.Cell cell21 = tbl.Cell(2, 1);
            string symbolLine = string.IsNullOrWhiteSpace(customSymbol)
                ? PartyDocumentCatalog.BuildNumberSymbol(docType, profile.AgencyAbbreviation)
                : customSymbol.Trim();

            bool isDispatchWithExcerpt = insertTitleBlock && docType != null && docType.IsOfficialDispatch;
            if (isDispatchWithExcerpt)
            {
                string excerptCellText = FormatPartyDispatchExcerpt(excerpt);
                cell21.Range.Text = $"{symbolLine}\n{excerptCellText}";
                FormatCellBase(cell21, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell21.Range.Paragraphs[1].Range, config.PartySoKyHieuFontSize, bold: false, italic: false);
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 2f;
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceAfter = 6f;

                ApplyFont(cell21.Range.Paragraphs[2].Range, 12f, bold: false, italic: true);
            }
            else
            {
                cell21.Range.Text = symbolLine;
                FormatCellBase(cell21, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cell21.Range.Paragraphs[1].Range, config.PartySoKyHieuFontSize, bold: false, italic: false);
                cell21.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 2f;
            }

            // Ô (2,2): Địa danh, ngày tháng năm
            Word.Cell cell22 = tbl.Cell(2, 2);
            cell22.Range.Text = FormatDateLine(profile.LocationName, DateTime.Now);
            FormatCellBase(cell22, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            ApplyFont(cell22.Range.Paragraphs[1].Range, config.PartyDateFontSize, bold: false, italic: true);
            cell22.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 2f;

            // Phần sau bảng: Tên loại + Trích yếu + ----- (hoặc Kính gửi cho Công văn)
            Word.Range afterRng = DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl);
            if (!insertTitleBlock || docType == null)
            {
                afterRng.Select();
                return;
            }

            if (docType.IsOfficialDispatch)
            {
                afterRng.Text = "Kính gửi: ...\r";
                Word.Paragraph pKinhGui = afterRng.Paragraphs[1];
                ApplyKinhGuiFormat(pKinhGui.Range, isHeaderLine: true);
                pKinhGui.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                pKinhGui.Range.ParagraphFormat.SpaceBefore = 12f;
                pKinhGui.Range.ParagraphFormat.SpaceAfter = 6f;
                MoveCursorToParagraphEndOrNext(doc, afterRng);
                return;
            }

            string docTypeUpper = docType.Name.ToUpperInvariant();
            string cleanExcerpt = string.IsNullOrWhiteSpace(excerpt) ? "về việc ..." : excerpt.Trim();

            afterRng.Text = $"{docTypeUpper}\r{cleanExcerpt}\r-----\r";
            Word.Paragraph pType = afterRng.Paragraphs[1];
            ApplyFont(pType.Range, config.PartyDocTypeTitleFontSize, bold: true, italic: false);
            pType.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pType.Format.FirstLineIndent = 0f;
            pType.Format.SpaceBefore = 12f;
            pType.Format.SpaceAfter = 0f;
            pType.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            Word.Paragraph pExcerpt = afterRng.Paragraphs[2];
            ApplyFont(pExcerpt.Range, config.PartyExcerptFontSize, bold: true, italic: false);
            pExcerpt.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pExcerpt.Format.FirstLineIndent = 0f;
            pExcerpt.Format.SpaceBefore = 0f;
            pExcerpt.Format.SpaceAfter = 0f;
            pExcerpt.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            Word.Paragraph pDash = afterRng.Paragraphs[3];
            ApplyFont(pDash.Range, 14f, bold: false, italic: false);
            pDash.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pDash.Format.FirstLineIndent = 0f;
            pDash.Format.SpaceBefore = 0f;
            pDash.Format.SpaceAfter = 10f;
            pDash.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            MoveCursorToParagraphEndOrNext(doc, afterRng);
        }

        /// <summary>
        /// 4. Đánh số trang chuẩn Đảng 36-HD/VPTW: số Ả Rập 14pt đứng, canh giữa lề trên, ẩn trang đầu (hoặc theo tùy chọn người dùng).
        /// </summary>
        internal static PageNumberResult StandardizePageNumbers(Word.Document doc, AddInConfig config)
        {
            PageNumberOptions opts = PageNumberOptions.CreateStandardDefault();
            opts.ClearOtherAreas = config == null || config.ClearFooterPageNumbers;
            float fontSize = config != null ? config.PartyPageNumberFontSize : 14f;
            return DocumentStandardizer.ApplyPageNumbersCore(doc, fontSize, opts);
        }

        internal static PageNumberResult StandardizePageNumbers(Word.Document doc, AddInConfig config, PageNumberOptions options)
        {
            float fontSize = config != null ? config.PartyPageNumberFontSize : 14f;
            return DocumentStandardizer.ApplyPageNumbersCore(doc, fontSize, options);
        }

        /// <summary>
        /// 5. Chèn khối Nơi nhận (14pt đứng gạch chân, các mục 12pt) &amp; Quyền hạn/Chức vụ/Họ tên người ký chuẩn Đảng.
        /// </summary>
        internal static void InsertChuKyNoiNhan(Word.Application app, Word.Document doc, AddInConfig config)
        {
            AgencyProfile profile = config.ActivePartyProfile;
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);

            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(doc);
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
            cellLeft.Range.Text = "Nơi nhận:\n- Như trên,\n- Lưu ... .";
            FormatCellBase(cellLeft, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            ApplyNoiNhanHeaderFormat(cellLeft.Range.Paragraphs[1].Range);
            cellLeft.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 0f;
            ApplyNoiNhanItemFormat(cellLeft.Range.Paragraphs[2].Range);
            ApplyNoiNhanItemFormat(cellLeft.Range.Paragraphs[3].Range);

            Word.Cell cellRight = tbl.Cell(1, 2);
            bool hasRole = !string.IsNullOrWhiteSpace(profile.SignerRole);
            if (hasRole)
            {
                cellRight.Range.Text = $"{profile.SignerAuthority.ToUpperInvariant()}\n{profile.SignerRole.ToUpperInvariant()}\n\n\n\n{profile.SignerFullName}";
                FormatCellBase(cellRight, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cellRight.Range.Paragraphs[1].Range, 14f, bold: true, italic: false);
                ApplyFont(cellRight.Range.Paragraphs[2].Range, 14f, bold: false, italic: false);
                ApplyFont(cellRight.Range.Paragraphs[cellRight.Range.Paragraphs.Count].Range, 14f, bold: true, italic: false);
            }
            else
            {
                cellRight.Range.Text = $"{profile.SignerAuthority.ToUpperInvariant()}\n\n\n\n{profile.SignerFullName}";
                FormatCellBase(cellRight, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                ApplyFont(cellRight.Range, 14f, bold: true, italic: false);
            }

            Word.Range after = DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl);
            after.Select();
        }

        /// <summary>
        /// 6. Chuẩn hóa Bảng biểu dữ liệu trong văn bản Đảng (bỏ qua bảng bố cục ĐẢNG CỘNG SẢN / Nơi nhận).
        /// </summary>
        internal static TableStandardizeResult StandardizeTables(Word.Application app, Word.Document doc, AddInConfig config)
        {
            int updated = 0;
            int skippedLayout = 0;

            bool cursorInTable = (bool)app.Selection.Range.get_Information(Word.WdInformation.wdWithInTable);
            if (cursorInTable && app.Selection.Range.Tables.Count > 0)
            {
                Word.Table selectedTable = app.Selection.Range.Tables[1];
                float tableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(selectedTable.Range.Sections[1]);
                FormatDataTable(app, selectedTable, tableWidthPt, config);
                return new TableStandardizeResult(1, 0);
            }

            foreach (Word.Table tbl in doc.Tables)
            {
                if (DocumentStandardizer.IsLayoutTable(tbl))
                {
                    skippedLayout++;
                    continue;
                }

                float tableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(tbl.Range.Sections[1]);
                FormatDataTable(app, tbl, tableWidthPt, config);
                updated++;
            }

            return new TableStandardizeResult(updated, skippedLayout);
        }

        internal static void FormatDataTable(Word.Application app, Word.Table tbl, float usableWidthPt, AddInConfig config)
        {
            float baseBodySize = config != null ? config.PartyBodyFontSize : 14f;
            DocumentStandardizer.FormatDataTableWithBodySize(app, tbl, usableWidthPt, baseBodySize);
        }

        /// <summary>
        /// 7. Kiểm tra lỗi thể thức văn bản của Đảng theo Hướng dẫn 36-HD/VPTW (tách riêng hoàn toàn khỏi NĐ 30).
        /// </summary>
        internal static List<AuditIssue> AuditDocument(Word.Application app, Word.Document doc, AddInConfig config)
        {
            List<AuditIssue> issues = new List<AuditIssue>();

            // 1. Kiểm tra khổ giấy & lề từng Section theo Mục 1.2 (36-HD/VPTW)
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
                        issues.Add(new AuditIssue(AuditSeverity.Error, "Lề trang (36-HD)",
                            $"Section {i}: Lề (Trên {topMm:0.#}, Dưới {bottomMm:0.#}, Trái {leftMm:0.#}, Phải {rightMm:0.#} mm) ngoài chuẩn 36-HD/VPTW (20–25 / 20–25 / 30–35 / 15–20 mm)."));
                    }
                }
            }

            // 2. Kiểm tra số trang (Mục 1.6.3 / Phụ lục 3 - 36-HD/VPTW)
            Word.Section sec1 = doc.Sections[1];
            if (sec1.PageSetup.DifferentFirstPageHeaderFooter != -1)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Section 1 chưa bật 'Different First Page' để ẩn số trang thứ nhất theo Hướng dẫn 36-HD/VPTW."));
            }
            if (sec1.PageSetup.OddAndEvenPagesHeaderFooter == -1)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Đang bật 'Different Odd & Even Pages' có thể làm trang chẵn bị mất số trang."));
            }

            bool hasHeaderPageNum = DocumentStandardizer.HasPageField(sec1.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
            if (!hasHeaderPageNum)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Chưa thấy trường đánh số trang ở giữa lề trên (Header) của Section 1."));
            }

            bool hasFooterPageNum = DocumentStandardizer.HasPageField(sec1.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range) ||
                                    DocumentStandardizer.HasPageField(sec1.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
            if (hasFooterPageNum)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Số trang",
                    "Phát hiện số trang ở lề dưới (Footer) — Hướng dẫn 36-HD/VPTW quy định đặt số trang giữa lề trên (Header)."));
            }

            // 3. Kiểm tra bảng tiêu đề Đảng (dấu '*')
            bool foundHeaderTable = false;
            bool foundStarInHeader = false;
            foreach (Word.Table tbl in doc.Tables)
            {
                if (tbl.Columns.Count == 2 && tbl.Rows.Count >= 1)
                {
                    string allText = tbl.Range.Text ?? string.Empty;
                    if (allText.IndexOf("ĐẢNG CỘNG SẢN", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        foundHeaderTable = true;
                        string c11 = CleanParagraphText(tbl.Cell(1, 1).Range.Text);
                        if (c11.Contains("*"))
                        {
                            foundStarInHeader = true;
                        }
                        break;
                    }
                }
            }
            if (foundHeaderTable && !foundStarInHeader)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Tiêu đề cơ quan",
                    "Ô tên cơ quan ban hành văn bản Đảng thiếu dấu sao (*) ở dưới cùng theo Mục 1.3.1 Hướng dẫn 36-HD/VPTW."));
            }

            // 4. Rà soát từng đoạn văn
            int wrongFontParas = 0;
            int wrongColorParas = 0;
            int wrongLineSpacingParas = 0;
            int firstWrongFontPara = 0;
            int firstWrongColorPara = 0;
            int firstWrongLineSpacingPara = 0;
            bool foundPartyTitle = false;
            bool foundGovTitle = false;
            bool foundDashDivider = false;

            string detectedSymbolAbbr = null;
            string detectedTypeName = null;
            int detectedTypePara = 0;

            List<int> canCuParaIndices = new List<int>();
            List<string> canCuTexts = new List<string>();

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
                    if (firstWrongFontPara == 0)
                    {
                        firstWrongFontPara = i;
                    }
                }

                int colorVal = (int)rng.Font.Color;
                if (colorVal != (int)Word.WdColor.wdColorBlack && colorVal != (int)Word.WdColor.wdColorAutomatic)
                {
                    wrongColorParas++;
                    if (firstWrongColorPara == 0)
                    {
                        firstWrongColorPara = i;
                    }
                }

                if (text.IndexOf("ĐẢNG CỘNG SẢN VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    foundPartyTitle = true;
                    if (!string.Equals(text, "ĐẢNG CỘNG SẢN VIỆT NAM", StringComparison.Ordinal))
                    {
                        issues.Add(new AuditIssue(AuditSeverity.Error, "Tiêu đề Đảng",
                            $"Tiêu đề \"{text}\" phải viết in hoa toàn bộ: \"ĐẢNG CỘNG SẢN VIỆT NAM\".", i));
                    }
                }

                if (text.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    text.IndexOf("CỘNG HOÀ XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    (text.IndexOf("Độc lập", StringComparison.OrdinalIgnoreCase) >= 0 &&
                     text.IndexOf("Hạnh phúc", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    foundGovTitle = true;
                }

                if (text == "-----" || text == "------" || text == "----")
                {
                    foundDashDivider = true;
                }

                if (Regex.IsMatch(text, @"^Số\s*:", RegexOptions.IgnoreCase))
                {
                    issues.Add(new AuditIssue(AuditSeverity.Error, "Số & Ký hiệu (36-HD)",
                        $"Văn bản Đảng không dùng dấu hai chấm sau chữ \"Số\" (chuẩn: \"Số ...-LOẠI/CƠQUAN\"): \"{text}\".", i));
                }

                Match pSym = Regex.Match(text, @"^Số\s+[^-\s]+-([A-Za-zĐđ]+)/", RegexOptions.IgnoreCase);
                if (pSym.Success && detectedSymbolAbbr == null)
                {
                    detectedSymbolAbbr = pSym.Groups[1].Value;
                }

                if (detectedTypeName == null && ExactPartyTitleHeadings.Contains(text) && !text.EndsWith(":"))
                {
                    detectedTypeName = text;
                    detectedTypePara = i;
                }

                if (text.StartsWith("Căn cứ ", StringComparison.OrdinalIgnoreCase))
                {
                    canCuParaIndices.Add(i);
                    canCuTexts.Add(text);
                }

                if (IsNoiNhanHeader(text) && rng.Font.Size > 0 && rng.Font.Size < 999)
                {
                    if (Math.Abs(rng.Font.Size - 14f) > 0.5f ||
                        rng.Font.Underline == Word.WdUnderline.wdUnderlineNone ||
                        rng.Font.Italic == -1 || rng.Font.Italic == 1)
                    {
                        issues.Add(new AuditIssue(AuditSeverity.Warning, "Nơi nhận (36-HD)",
                            "Văn bản Đảng quy định \"Nơi nhận:\" cỡ 14pt, kiểu chữ đứng, có gạch chân (Phụ lục 3 - 36-HD/VPTW).", i));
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
                                $"\"{dateMatch.Value}\": Ngày nhỏ hơn 10 phải thêm số 0 phía trước (ví dụ ngày 0{d}).", i));
                        }
                        if ((m == 1 || m == 2) && monthRaw.Length == 1)
                        {
                            issues.Add(new AuditIssue(AuditSeverity.Error, "Ngày tháng",
                                $"\"{dateMatch.Value}\": Tháng 1 và tháng 2 phải thêm số 0 phía trước (tháng 0{m}).", i));
                        }
                        if (m >= 3 && monthRaw.StartsWith("0"))
                        {
                            issues.Add(new AuditIssue(AuditSeverity.Warning, "Ngày tháng",
                                $"\"{dateMatch.Value}\": Tháng {m} (từ tháng 3–12) không cần thêm số 0 phía trước.", i));
                        }
                    }
                }

                bool inTable = (bool)rng.get_Information(Word.WdInformation.wdWithInTable);
                if (!inTable && rng.ParagraphFormat.Alignment == Word.WdParagraphAlignment.wdAlignParagraphJustify)
                {
                    if (rng.ParagraphFormat.LineSpacingRule == Word.WdLineSpacing.wdLineSpaceExactly)
                    {
                        if (rng.ParagraphFormat.LineSpacing < 17.5f)
                        {
                            wrongLineSpacingParas++;
                            if (firstWrongLineSpacingPara == 0)
                            {
                                firstWrongLineSpacingPara = i;
                            }
                        }
                    }
                    else if (rng.ParagraphFormat.LineSpacingRule == Word.WdLineSpacing.wdLineSpaceMultiple &&
                             rng.ParagraphFormat.LineSpacing <= 18f)
                    {
                        wrongLineSpacingParas++;
                        if (firstWrongLineSpacingPara == 0)
                        {
                            firstWrongLineSpacingPara = i;
                        }
                    }
                }
            }

            if (foundGovTitle)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Nhầm chuẩn văn bản",
                    "Văn bản có Quốc hiệu/Tiêu ngữ (NĐ 30). Nếu đây là văn bản hành chính nhà nước, hãy dùng tab \"Thể thức NĐ 30\"; nếu là văn bản Đảng, hãy thay bằng \"ĐẢNG CỘNG SẢN VIỆT NAM\"."));
            }

            if (detectedTypePara > 0 && !foundDashDivider)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Tên loại & Trích yếu",
                    $"Chưa thấy dòng 5 dấu gạch nối (-----) phân cách dưới tên loại \"{detectedTypeName}\" và trích yếu theo Mục 1.5.2 (36-HD/VPTW).",
                    detectedTypePara));
            }

            // Kiểm tra dấu câu cuối các dòng Căn cứ theo Mục 1.6.2 (36-HD/VPTW)
            for (int c = 0; c < canCuTexts.Count; c++)
            {
                string line = canCuTexts[c];
                int pIdx = canCuParaIndices[c];
                bool isLast = (c == canCuTexts.Count - 1);
                if (!isLast && !line.EndsWith(";"))
                {
                    issues.Add(new AuditIssue(AuditSeverity.Warning, "Căn cứ ban hành",
                        "Các dòng Căn cứ (trừ dòng cuối) phải kết thúc bằng dấu chấm phẩy (;).", pIdx));
                }
                else if (isLast && !line.EndsWith(","))
                {
                    issues.Add(new AuditIssue(AuditSeverity.Warning, "Căn cứ ban hành",
                        "Dòng Căn cứ cuối cùng trong văn bản Đảng phải kết thúc bằng dấu phẩy (,) theo Mục 1.6.2 (36-HD/VPTW).", pIdx));
                }
            }

            // Kiểm tra khớp ký hiệu viết tắt loại văn bản theo danh mục Đảng
            if (!string.IsNullOrEmpty(detectedSymbolAbbr) && !string.IsNullOrEmpty(detectedTypeName))
            {
                foreach (DocumentTypeItem item in PartyDocumentCatalog.GetAll())
                {
                    if (!item.IsOfficialDispatch &&
                        string.Equals(item.Name, detectedTypeName, StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(item.Abbreviation, detectedSymbolAbbr, StringComparison.OrdinalIgnoreCase))
                    {
                        issues.Add(new AuditIssue(AuditSeverity.Error, "Số & Ký hiệu (36-HD)",
                            $"Tên loại là \"{detectedTypeName}\" (viết tắt chuẩn Đảng \"{item.Abbreviation}\") nhưng ký hiệu đang ghi \"{detectedSymbolAbbr}\".",
                            detectedTypePara));
                        break;
                    }
                }
            }

            if (wrongFontParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Error, "Phông chữ",
                    $"Có {wrongFontParas} đoạn chưa dùng thuần phông {FontName}.", firstWrongFontPara));
            }
            if (wrongColorParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Màu chữ",
                    $"Có {wrongColorParas} đoạn có màu chữ khác màu đen (hoặc màu hỗn hợp).", firstWrongColorPara));
            }
            if (wrongLineSpacingParas > 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Warning, "Giãn dòng (36-HD)",
                    $"Có {wrongLineSpacingParas} đoạn nội dung chưa đặt giãn dòng cố định tối thiểu 18pt (Exactly) theo 36-HD/VPTW.",
                    firstWrongLineSpacingPara));
            }

            if (!foundPartyTitle)
            {
                issues.Add(new AuditIssue(AuditSeverity.Info, "Tiêu đề Đảng",
                    "Không tìm thấy dòng tiêu đề \"ĐẢNG CỘNG SẢN VIỆT NAM\" trong văn bản."));
            }

            if (issues.Count == 0)
            {
                issues.Add(new AuditIssue(AuditSeverity.Info, "Tổng kết",
                    "Văn bản đạt tất cả các tiêu chí kiểm tra cơ bản theo Hướng dẫn 36-HD/VPTW!"));
            }

            return issues;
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

        internal static void ApplyBodyTextStyle(Word.Application app, Word.Range rng, AddInConfig config, bool resetIndents)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = config.PartyBodyFontSize;
            rng.Font.Color = Word.WdColor.wdColorBlack;
            rng.LanguageID = Word.WdLanguageID.wdVietnamese;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
            if (resetIndents)
            {
                pf.LeftIndent = 0f;
                pf.RightIndent = 0f;
                pf.FirstLineIndent = app.CentimetersToPoints(1.0f);
            }
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 6f;
            // Mục 1.6.2 (trang 10 Hướng dẫn 36-HD/VPTW): Line spacing tối thiểu 18pt (Exactly).
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            pf.LineSpacing = config.PartyLineSpacingPt;
        }

        internal static void ApplyNoiNhanHeaderFormat(Word.Range rng)
        {
            // Phụ lục 3 (trang 24 Hướng dẫn 36-HD/VPTW): "Nơi nhận:" 14pt, đứng, có gạch chân.
            ApplyFont(rng, 14f, bold: false, italic: false);
            rng.Font.Underline = Word.WdUnderline.wdUnderlineSingle;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 6f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        internal static void ApplyNoiNhanItemFormat(Word.Range rng)
        {
            ApplyFont(rng, 12f, bold: false, italic: false);
            rng.Font.Underline = Word.WdUnderline.wdUnderlineNone;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        internal static void ApplyKinhGuiFormat(Word.Range rng, bool isHeaderLine = false)
        {
            ApplyFont(rng, 14f, bold: false, italic: isHeaderLine);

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
            rng.LanguageID = Word.WdLanguageID.wdVietnamese;
        }

        private static void MoveCursorToParagraphEndOrNext(Word.Document doc, Word.Range rng)
        {
            int pos = Math.Min(rng.End, Math.Max(0, doc.Content.End - 1));
            Word.Range target = doc.Range(pos, pos);
            target.Select();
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
            string dayStr = date.Day < 10 ? date.Day.ToString("00") : date.Day.ToString();
            string monthStr = (date.Month == 1 || date.Month == 2) ? date.Month.ToString("00") : date.Month.ToString();
            return $"{location}, ngày {dayStr} tháng {monthStr} năm {date.Year}";
        }

        private static string FormatPartyDispatchExcerpt(string excerpt)
        {
            if (string.IsNullOrWhiteSpace(excerpt))
            {
                return "Trích yếu nội dung công văn";
            }

            string trimmed = excerpt.Trim();
            if (trimmed.StartsWith("V/v ", StringComparison.OrdinalIgnoreCase))
            {
                trimmed = trimmed.Substring("V/v ".Length).TrimStart();
            }
            return trimmed;
        }

        private static bool IsDividerToken(string text)
        {
            return text == "*" || text == "-----" || text == "------" || text == "----";
        }

        private static bool IsStructuralHeading(string text)
        {
            if (text.Length > 80)
            {
                return false;
            }

            return ExactPartyTitleHeadings.Contains(text) ||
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
                   text.StartsWith("Lưu", StringComparison.OrdinalIgnoreCase) ||
                   text.StartsWith("Như trên", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsArchiveEndLine(string text)
        {
            string trimmed = text.TrimStart('-', '\u2013', '\u2014', '•', '*', '+', ' ');
            return trimmed.StartsWith("Lưu", StringComparison.OrdinalIgnoreCase);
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
}

