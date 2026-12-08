using System;
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    internal enum TemplateInsertMode
    {
        HeaderOnly,
        FullStandardTemplate,
        AppendixTemplate,
        CopyPaperTemplate
    }

    /// <summary>
    /// Sinh đầy đủ các mẫu văn bản hành chính chuẩn Phụ lục III NĐ 30/2020/NĐ-CP (Mẫu 1.1 – 3.1) và chân trang liên hệ Ô 13.
    /// </summary>
    internal static class DocumentTemplateService
    {
        private const string FontName = "Times New Roman";

        internal static void InsertTemplate(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            DocumentTypeItem docType,
            string customSymbol,
            string excerpt,
            TemplateInsertMode mode,
            bool insertTitleBlock,
            bool insertAtTopOfDocument,
            bool insertContactFooter)
        {
            if (mode == TemplateInsertMode.AppendixTemplate)
            {
                InsertAppendixBlock(app, doc, config, excerpt);
                return;
            }

            if (mode == TemplateInsertMode.CopyPaperTemplate)
            {
                string copyTitle = "SAO Y";
                if (docType != null)
                {
                    if (docType.Abbreviation == "TrS" ||
                        docType.Name.IndexOf("trích sao", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        copyTitle = "TRÍCH SAO";
                    }
                    else if (docType.Abbreviation == "SL" ||
                        docType.Name.IndexOf("sao lục", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        copyTitle = "SAO LỤC";
                    }
                }
                InsertCopyPaperBlock(app, doc, config, copyTitle, customSymbol);
                return;
            }

            // Chèn phần đầu (Quốc hiệu, Cơ quan, Số/ký hiệu, Ngày tháng, Tên loại + Trích yếu)
            DocumentStandardizer.InsertVanBanHeader(
                app,
                doc,
                config,
                docType,
                customSymbol,
                excerpt,
                insertTitleBlock,
                insertAtTopOfDocument);

            if (insertContactFooter)
            {
                InsertContactFooterOnFirstPage(doc, config);
            }

            if (mode != TemplateInsertMode.FullStandardTemplate || docType == null)
            {
                return;
            }

            string typeAbbr = docType.Abbreviation ?? string.Empty;
            if (typeAbbr == "QĐ" || typeAbbr == "QĐi")
            {
                AppendDecisionBody(app, doc, config);
            }
            else if (typeAbbr == "BB")
            {
                AppendMinutesBody(app, doc, config);
                return; // Biên bản có khối chữ ký Thư ký / Chủ tọa riêng theo Mẫu 1.9
            }
            else if (typeAbbr == "GM")
            {
                AppendInvitationBody(app, doc, config);
            }
            else if (typeAbbr == "GGT")
            {
                AppendIntroductionBody(app, doc, config);
            }
            else
            {
                AppendStandardBodyParagraph(app, doc, config);
            }

            AppendTrailingGapAndSignature(app, doc, config);
        }

        internal static void InsertContactFooterOnFirstPage(Word.Document doc, AddInConfig config)
        {
            AgencyProfile p = config.ActiveGovProfile;
            List<string> parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(p.Address))
            {
                parts.Add($"Địa chỉ: {p.Address}");
            }
            if (!string.IsNullOrWhiteSpace(p.Phone))
            {
                parts.Add($"ĐT: {p.Phone}");
            }
            if (!string.IsNullOrWhiteSpace(p.Email))
            {
                parts.Add($"Email: {p.Email}");
            }
            if (!string.IsNullOrWhiteSpace(p.Website))
            {
                parts.Add($"Website: {p.Website}");
            }

            if (parts.Count == 0)
            {
                return;
            }

            Word.Section sec1 = doc.Sections[1];
            sec1.PageSetup.DifferentFirstPageHeaderFooter = -1;
            Word.HeaderFooter footer = sec1.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];

            footer.Range.Delete();
            footer.Range.Text = string.Join(" | ", parts);
            footer.Range.Font.Name = FontName;
            footer.Range.Font.Size = 11f;
            footer.Range.Font.Bold = 0;
            footer.Range.Font.Italic = 0;
            footer.Range.Font.Color = Word.WdColor.wdColorBlack;
            footer.Range.LanguageID = Word.WdLanguageID.wdVietnamese;

            Word.ParagraphFormat pf = footer.Range.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 4f;
            pf.SpaceAfter = 0f;

            Word.Border topBorder = pf.Borders[Word.WdBorderType.wdBorderTop];
            topBorder.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            topBorder.LineWidth = Word.WdLineWidth.wdLineWidth050pt;
            topBorder.Color = Word.WdColor.wdColorBlack;
            pf.Borders.DistanceFromTop = 3;
        }

        private static void AppendDecisionBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            string authority = config.SignerAuthority.ToUpperInvariant();
            rng.Text =
                $"{authority}\r" +
                "Căn cứ ...\r" +
                "Căn cứ ...\r" +
                "Theo đề nghị của ...;\r" +
                "QUYẾT ĐỊNH:\r" +
                "Điều 1. ...\r" +
                "Điều 2. ...\r";

            FormatCenteredHeading(rng.Paragraphs[1].Range, config.ExcerptFontSize, bold: true, spaceBefore: 6f, spaceAfter: 8f);
            for (int i = 2; i <= 4; i++)
            {
                FormatBodyLine(app, rng.Paragraphs[i].Range, config, bold: false, italic: true);
            }
            FormatCenteredHeading(rng.Paragraphs[5].Range, config.ExcerptFontSize, bold: true, spaceBefore: 8f, spaceAfter: 6f);
            FormatBodyLine(app, rng.Paragraphs[6].Range, config, bold: false, italic: false);
            FormatBodyLine(app, rng.Paragraphs[7].Range, config, bold: false, italic: false);

            MoveCursorToEnd(doc, rng);
        }

        private static void AppendMinutesBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            rng.Text =
                "Thời gian bắt đầu: ...... giờ ......, ngày ...... tháng ...... năm ......\r" +
                "Địa điểm: ......................................................................................\r" +
                "Thành phần tham dự: ...........................................................................\r" +
                "Chủ trì (chủ tọa): ..............................................................................\r" +
                "Thư ký (người ghi biên bản): ..................................................................\r" +
                "Nội dung (theo diễn biến cuộc họp/hội nghị/hội thảo): ........................................\r" +
                "Cuộc họp kết thúc vào ...... giờ ......, ngày ...... tháng ...... năm ....../.\r";

            for (int i = 1; i <= 7; i++)
            {
                FormatBodyLine(app, rng.Paragraphs[i].Range, config, bold: false, italic: false);
            }

            MoveCursorToEnd(doc, rng);

            // Bảng chữ ký Thư ký / Chủ tọa theo Mẫu 1.9 trang 40 NĐ 30
            Word.Range tblRng = app.Selection.Range;
            tblRng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(doc);

            Word.Table tbl = doc.Tables.Add(tblRng, 1, 2);
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            tbl.Columns[1].Width = usableWidthPt * 0.45f;
            tbl.Columns[2].Width = usableWidthPt * 0.55f;

            Word.Cell cLeft = tbl.Cell(1, 1);
            cLeft.Range.Text = "THƯ KÝ\n(Chữ ký)\n\n\nHọ và tên";
            FormatSignCell(cLeft, config.BodyFontSize, italicLineIndex: 2);

            Word.Cell cRight = tbl.Cell(1, 2);
            cRight.Range.Text = "CHỦ TỌA\n(Chữ ký, dấu nếu có)\n\n\nHọ và tên";
            FormatSignCell(cRight, config.BodyFontSize, italicLineIndex: 2);

            Word.Range afterTbl = DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl);
            afterTbl.Text = "Nơi nhận:\r- ..................;\r- Lưu: VT, Hồ sơ.\r";

            afterTbl.Paragraphs[1].Range.Font.Name = FontName;
            afterTbl.Paragraphs[1].Range.Font.Size = 12f;
            afterTbl.Paragraphs[1].Range.Font.Bold = 1;
            afterTbl.Paragraphs[1].Range.Font.Italic = 1;
            afterTbl.Paragraphs[1].Range.Font.Underline = Word.WdUnderline.wdUnderlineNone;
            afterTbl.Paragraphs[1].Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            afterTbl.Paragraphs[1].Range.ParagraphFormat.FirstLineIndent = 0f;
            afterTbl.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 8f;
            afterTbl.Paragraphs[1].Range.ParagraphFormat.SpaceAfter = 0f;

            for (int i = 2; i <= 3; i++)
            {
                Word.Range itemRng = afterTbl.Paragraphs[i].Range;
                itemRng.Font.Name = FontName;
                itemRng.Font.Size = 11f;
                itemRng.Font.Bold = 0;
                itemRng.Font.Italic = 0;
                itemRng.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                itemRng.ParagraphFormat.FirstLineIndent = 0f;
                itemRng.ParagraphFormat.SpaceBefore = 0f;
                itemRng.ParagraphFormat.SpaceAfter = 0f;
            }
        }

        private static void AppendInvitationBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            rng.Text =
                $"{config.IssuerAgencyName} trân trọng kính mời: ................................................\r" +
                "Tới dự: .........................................................................................\r" +
                "Chủ trì: ........................................................................................\r" +
                "Thời gian: ......................................................................................\r" +
                "Địa điểm: ....................................................................................../.\r";

            for (int i = 1; i <= 5; i++)
            {
                FormatBodyLine(app, rng.Paragraphs[i].Range, config, bold: false, italic: false);
            }

            MoveCursorToEnd(doc, rng);
        }

        private static void AppendIntroductionBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            rng.Text =
                $"{config.IssuerAgencyName} trân trọng giới thiệu:\r" +
                "Ông (bà): ......................................................................................\r" +
                "Chức vụ: ........................................................................................\r" +
                "Được cử đến: ....................................................................................\r" +
                "Về việc: ........................................................................................\r" +
                "Đề nghị Quý cơ quan tạo điều kiện để ông (bà) có tên ở trên hoàn thành nhiệm vụ.\r" +
                "Giấy này có giá trị đến hết ngày ...... tháng ...... năm ....../.\r";

            for (int i = 1; i <= 7; i++)
            {
                FormatBodyLine(app, rng.Paragraphs[i].Range, config, bold: false, italic: false);
            }

            MoveCursorToEnd(doc, rng);
        }

        private static void AppendStandardBodyParagraph(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            rng.Text = "Nội dung văn bản...\r";
            FormatBodyLine(app, rng.Paragraphs[1].Range, config, bold: false, italic: false);
            MoveCursorToEnd(doc, rng);
        }

        private static void AppendTrailingGapAndSignature(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            rng.InsertAfter("\r");
            rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            rng.Select();

            DocumentStandardizer.InsertChuKyNoiNhan(app, doc, config);
        }

        private static void InsertAppendixBlock(Word.Application app, Word.Document doc, AddInConfig config, string title)
        {
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);
            string appendixTitle = string.IsNullOrWhiteSpace(title) ? "TIÊU ĐỀ PHỤ LỤC" : title.Trim().ToUpperInvariant();
            string refLine = $"(Kèm theo Văn bản số .../..., ngày ... tháng ... năm {DateTime.Now.Year} của {config.IssuerAgencyName})";

            rng.Text = $"Phụ lục I\r{appendixTitle}\r{refLine}\r\r";
            FormatCenteredHeading(rng.Paragraphs[1].Range, 14f, bold: true, spaceBefore: 6f, spaceAfter: 2f);
            FormatCenteredHeading(rng.Paragraphs[2].Range, config.ExcerptFontSize, bold: true, spaceBefore: 0f, spaceAfter: 2f);

            Word.Range refRng = rng.Paragraphs[3].Range;
            refRng.Font.Name = FontName;
            refRng.Font.Size = config.ExcerptFontSize;
            refRng.Font.Bold = 0;
            refRng.Font.Italic = 1;
            refRng.Font.Color = Word.WdColor.wdColorBlack;
            refRng.LanguageID = Word.WdLanguageID.wdVietnamese;
            refRng.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            refRng.ParagraphFormat.FirstLineIndent = 0f;
            refRng.ParagraphFormat.SpaceBefore = 0f;
            refRng.ParagraphFormat.SpaceAfter = 8f;

            MoveCursorToEnd(doc, rng);
        }

        private static void InsertCopyPaperBlock(Word.Application app, Word.Document doc, AddInConfig config, string copyTitle, string customSymbol)
        {
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);
            rng.Text = "\r";
            Word.Paragraph sep = rng.Paragraphs[1];
            sep.Range.Font.Name = FontName;
            sep.Range.Font.Size = 2f;
            sep.Format.SpaceBefore = 8f;
            sep.Format.SpaceAfter = 8f;
            sep.Format.Borders[Word.WdBorderType.wdBorderBottom].LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            sep.Format.Borders[Word.WdBorderType.wdBorderBottom].LineWidth = Word.WdLineWidth.wdLineWidth075pt;
            sep.Format.Borders[Word.WdBorderType.wdBorderBottom].Color = Word.WdColor.wdColorBlack;

            Word.Range tblRng = doc.Range(rng.End, rng.End);
            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(doc);
            Word.Table tbl = doc.Tables.Add(tblRng, 3, 2);
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            tbl.Columns[1].Width = usableWidthPt * 0.45f;
            tbl.Columns[2].Width = usableWidthPt * 0.55f;

            string symbol;
            if (!string.IsNullOrWhiteSpace(customSymbol))
            {
                symbol = customSymbol;
            }
            else
            {
                string abbrCopy = copyTitle == "TRÍCH SAO" ? "TrS" : (copyTitle == "SAO LỤC" ? "SL" : "SY");
                symbol = $"Số:     /{abbrCopy}-{config.AgencyAbbreviation}";
            }

            Word.Cell c11 = tbl.Cell(1, 1);
            c11.Range.Text = config.IssuerAgencyName.ToUpperInvariant();
            FormatCellSimple(c11, config.AgencyFontSize, bold: true, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);

            Word.Cell c12 = tbl.Cell(1, 2);
            c12.Range.Text = copyTitle;
            FormatCellSimple(c12, config.ExcerptFontSize, bold: true, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);

            Word.Cell c21 = tbl.Cell(2, 1);
            c21.Range.Text = symbol;
            FormatCellSimple(c21, config.SoKyHieuFontSize, bold: false, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);

            Word.Cell c22 = tbl.Cell(2, 2);
            c22.Range.Text = $"{config.LocationName}, ngày {(DateTime.Now.Day < 10 ? DateTime.Now.Day.ToString("00") : DateTime.Now.Day.ToString())} tháng {(DateTime.Now.Month <= 2 ? DateTime.Now.Month.ToString("00") : DateTime.Now.Month.ToString())} năm {DateTime.Now.Year}";
            FormatCellSimple(c22, config.DateFontSize, bold: false, italic: true, Word.WdParagraphAlignment.wdAlignParagraphCenter);

            Word.Cell c31 = tbl.Cell(3, 1);
            c31.Range.Text = "Nơi nhận:\n- Như trên;\n- Lưu: VT.";
            FormatCellSimple(c31, 11f, bold: false, italic: false, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            c31.Range.Paragraphs[1].Range.Font.Size = 12f;
            c31.Range.Paragraphs[1].Range.Font.Bold = 1;
            c31.Range.Paragraphs[1].Range.Font.Italic = 1;

            Word.Cell c32 = tbl.Cell(3, 2);
            AgencyProfile p = config.ActiveGovProfile;
            bool hasAuth = !string.IsNullOrWhiteSpace(p.SignerAuthority);
            bool hasRole = !string.IsNullOrWhiteSpace(p.SignerRole);
            if (hasAuth && hasRole)
            {
                c32.Range.Text = $"{p.SignerAuthority.ToUpperInvariant()}\n{p.SignerRole.ToUpperInvariant()}\n\n\n{p.SignerFullName}";
            }
            else if (hasRole)
            {
                c32.Range.Text = $"{p.SignerRole.ToUpperInvariant()}\n\n\n\n{p.SignerFullName}";
            }
            else
            {
                c32.Range.Text = $"{p.SignerAuthority.ToUpperInvariant()}\n\n\n\n{p.SignerFullName}";
            }
            FormatCellSimple(c32, config.BodyFontSize, bold: true, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);

            DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl).Select();
        }

        private static void FormatCenteredHeading(Word.Range rng, float sizePt, bool bold, float spaceBefore, float spaceAfter)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = sizePt;
            rng.Font.Bold = bold ? 1 : 0;
            rng.Font.Italic = 0;
            rng.Font.Color = Word.WdColor.wdColorBlack;
            rng.LanguageID = Word.WdLanguageID.wdVietnamese;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = spaceBefore;
            pf.SpaceAfter = spaceAfter;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        private static void FormatBodyLine(Word.Application app, Word.Range rng, AddInConfig config, bool bold, bool italic)
        {
            rng.Font.Name = FontName;
            rng.Font.Size = config.BodyFontSize;
            rng.Font.Bold = bold ? 1 : 0;
            rng.Font.Italic = italic ? 1 : 0;
            rng.Font.Color = Word.WdColor.wdColorBlack;
            rng.LanguageID = Word.WdLanguageID.wdVietnamese;

            Word.ParagraphFormat pf = rng.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = app.CentimetersToPoints(1.27f);
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 6f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            pf.LineSpacing = app.LinesToPoints(config.BodyLineSpacing);
        }

        private static void FormatSignCell(Word.Cell cell, float fontSize, int italicLineIndex)
        {
            cell.Range.Font.Name = FontName;
            cell.Range.Font.Size = fontSize;
            cell.Range.Font.Bold = 1;
            cell.Range.Font.Italic = 0;
            cell.Range.Font.Color = Word.WdColor.wdColorBlack;
            cell.Range.LanguageID = Word.WdLanguageID.wdVietnamese;
            cell.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            cell.Range.ParagraphFormat.FirstLineIndent = 0f;
            cell.Range.ParagraphFormat.SpaceBefore = 0f;
            cell.Range.ParagraphFormat.SpaceAfter = 0f;

            if (italicLineIndex >= 1 && cell.Range.Paragraphs.Count >= italicLineIndex)
            {
                cell.Range.Paragraphs[italicLineIndex].Range.Font.Bold = 0;
                cell.Range.Paragraphs[italicLineIndex].Range.Font.Italic = 1;
            }
        }

        private static void FormatCellSimple(Word.Cell cell, float sizePt, bool bold, bool italic, Word.WdParagraphAlignment align)
        {
            cell.Range.Font.Name = FontName;
            cell.Range.Font.Size = sizePt;
            cell.Range.Font.Bold = bold ? 1 : 0;
            cell.Range.Font.Italic = italic ? 1 : 0;
            cell.Range.Font.Color = Word.WdColor.wdColorBlack;
            cell.Range.LanguageID = Word.WdLanguageID.wdVietnamese;
            cell.Range.ParagraphFormat.Alignment = align;
            cell.Range.ParagraphFormat.FirstLineIndent = 0f;
            cell.Range.ParagraphFormat.SpaceBefore = 2f;
            cell.Range.ParagraphFormat.SpaceAfter = 2f;
        }

        private static void MoveCursorToEnd(Word.Document doc, Word.Range rng)
        {
            int pos = Math.Min(rng.End, Math.Max(0, doc.Content.End - 1));
            doc.Range(pos, pos).Select();
        }

        /// <summary>
        /// Chèn khối chữ ký dành cho Giáo viên (Mẫu 1: 3 cột ngang; Mẫu 2: 2 cột trên + BGH duyệt ở dưới).
        /// </summary>
        internal static void InsertTeacherSignatureBlock(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            TeacherSignatureSettings settings,
            int layoutIndex)
        {
            TeacherSignatureSettings s = (settings ?? new TeacherSignatureSettings()).Clone();
            s.Normalize();

            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);

            if (s.IncludeDateLineAbove)
            {
                AgencyProfile ap = config.ActiveGovProfile;
                DateTime now = DateTime.Now;
                string dayStr = now.Day < 10 ? now.Day.ToString("00") : now.Day.ToString();
                string monthStr = (now.Month == 1 || now.Month == 2) ? now.Month.ToString("00") : now.Month.ToString();
                rng.Text = $"{ap.LocationName}, ngày {dayStr} tháng {monthStr} năm {now.Year}\r";
                Word.Range dateRng = rng.Paragraphs[1].Range;
                dateRng.Font.Name = FontName;
                dateRng.Font.Size = s.FontSizePt;
                dateRng.Font.Bold = 0;
                dateRng.Font.Italic = 1;
                dateRng.Font.Color = Word.WdColor.wdColorBlack;
                dateRng.LanguageID = Word.WdLanguageID.wdVietnamese;
                dateRng.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                dateRng.ParagraphFormat.FirstLineIndent = 0f;
                dateRng.ParagraphFormat.SpaceBefore = 4f;
                dateRng.ParagraphFormat.SpaceAfter = 6f;

                int afterPos = Math.Min(rng.End, Math.Max(0, doc.Content.End - 1));
                rng = doc.Range(afterPos, afterPos);
            }

            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(doc);

            if (layoutIndex == 0)
            {
                // Mẫu 1: 3 cột ngang hàng (BGH Duyệt | Tổ Trưởng ký duyệt | Giáo viên Thực hiện)
                Word.Table tbl = doc.Tables.Add(rng, 1, 3);
                ConfigureBorderlessLayoutTable(tbl, usableWidthPt);
                float colW = usableWidthPt / 3f;
                tbl.Columns[1].Width = colW;
                tbl.Columns[2].Width = colW;
                tbl.Columns[3].Width = usableWidthPt - (colW * 2f);

                PopulateSignatureCell(tbl.Cell(1, 1), s.BghTitleLayout1, s.BghName, s.FontSizePt);
                PopulateSignatureCell(tbl.Cell(1, 2), s.LeaderTitleLayout1, s.LeaderName, s.FontSizePt);
                PopulateSignatureCell(tbl.Cell(1, 3), s.TeacherTitleLayout1, s.TeacherName, s.FontSizePt);

                DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl).Select();
            }
            else
            {
                // Mẫu 2: Hàng 1 gồm 2 cột (TỔ TRƯỞNG CHUYÊN MÔN | NGƯỜI LẬP KẾ HOẠCH), Hàng 2 gộp giữa (DUYỆT CỦA BAN GIÁM HIỆU)
                Word.Table tbl = doc.Tables.Add(rng, 2, 2);
                ConfigureBorderlessLayoutTable(tbl, usableWidthPt);
                float halfW = usableWidthPt * 0.5f;
                tbl.Columns[1].Width = halfW;
                tbl.Columns[2].Width = usableWidthPt - halfW;

                PopulateSignatureCell(tbl.Cell(1, 1), s.LeaderTitleLayout2, s.LeaderName, s.FontSizePt);
                PopulateSignatureCell(tbl.Cell(1, 2), s.TeacherTitleLayout2, s.TeacherName, s.FontSizePt);

                tbl.Cell(2, 1).Merge(tbl.Cell(2, 2));
                Word.Cell bghCell = tbl.Cell(2, 1);
                PopulateSignatureCell(bghCell, s.BghTitleLayout2, s.BghName, s.FontSizePt, topSpacingPt: 14f);

                DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl).Select();
            }
        }

        private static void ConfigureBorderlessLayoutTable(Word.Table tbl, float usableWidthPt)
        {
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.TopPadding = 0f;
            tbl.BottomPadding = 0f;
            tbl.LeftPadding = 2f;
            tbl.RightPadding = 2f;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            foreach (Word.Row r in tbl.Rows)
            {
                r.Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            }
        }

        private static void PopulateSignatureCell(
            Word.Cell cell,
            string titleText,
            string signerName,
            float fontSizePt,
            float topSpacingPt = 0f)
        {
            string cleanTitle = (titleText ?? string.Empty).Replace("\r\n", "\n").Trim();
            string cleanName = (signerName ?? string.Empty).Trim();

            cell.Range.Text = $"{cleanTitle}\n\n\n\n{cleanName}";

            cell.Range.Font.Name = FontName;
            cell.Range.Font.Size = fontSizePt;
            cell.Range.Font.Bold = 1;
            cell.Range.Font.Italic = 0;
            cell.Range.Font.Color = Word.WdColor.wdColorBlack;
            cell.Range.LanguageID = Word.WdLanguageID.wdVietnamese;

            Word.ParagraphFormat pf = cell.Range.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.SpaceBefore = 0f;
            pf.SpaceAfter = 0f;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            if (topSpacingPt > 0f && cell.Range.Paragraphs.Count >= 1)
            {
                cell.Range.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = topSpacingPt;
            }
        }
    }
}

