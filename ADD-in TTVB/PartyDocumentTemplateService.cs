using System;
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Sinh đầy đủ các biểu mẫu văn bản của Đảng theo Hướng dẫn số 05-HD/VPTW (27/5/2026) — tách riêng khỏi NĐ 30.
    /// </summary>
    internal static class PartyDocumentTemplateService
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
                string copyTitle = "SAO Y BẢN CHÍNH";
                if (docType != null)
                {
                    if (docType.Name.IndexOf("trích sao", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        copyTitle = "TRÍCH SAO";
                    }
                    else if (docType.Name.IndexOf("sao lục", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        copyTitle = "SAO LỤC";
                    }
                }
                InsertCopyPaperBlock(app, doc, config, copyTitle, customSymbol);
                return;
            }

            PartyDocumentStandardizer.InsertPartyHeader(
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
                return;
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
            AgencyProfile p = config.ActivePartyProfile;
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
            footer.Range.Font.Size = 10f;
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

            rng.Text =
                "- Căn cứ Điều lệ Đảng Cộng sản Việt Nam;\r" +
                "- Căn cứ ... .\r" +
                "QUYẾT ĐỊNH:\r" +
                "Điều 1. ...\r" +
                "Điều 2. ...\r";

            PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[1].Range, config, resetIndents: true);
            PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[2].Range, config, resetIndents: true);
            FormatCenteredHeading(rng.Paragraphs[3].Range, config.PartyDocTypeTitleFontSize, bold: true, spaceBefore: 6f, spaceAfter: 6f);
            PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[4].Range, config, resetIndents: true);
            PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[5].Range, config, resetIndents: true);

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
                "Chủ trì hội nghị: ...............................................................................\r" +
                "Thư ký ghi biên bản: ..........................................................................\r" +
                "Nội dung hội nghị: ............................................................................\r" +
                "Hội nghị kết thúc vào ...... giờ ......, ngày ...... tháng ...... năm ....../.\r";

            for (int i = 1; i <= 7; i++)
            {
                PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[i].Range, config, resetIndents: true);
            }

            MoveCursorToEnd(doc, rng);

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
            FormatSignCell(cLeft, config.PartyBodyFontSize, italicLineIndex: 2);

            Word.Cell cRight = tbl.Cell(1, 2);
            cRight.Range.Text = "CHỦ TRÌ HỘI NGHỊ\n(Chữ ký)\n\n\nHọ và tên";
            FormatSignCell(cRight, config.PartyBodyFontSize, italicLineIndex: 2);

            Word.Range afterTbl = DocumentStandardizer.EnsureParagraphAfterTable(doc, tbl);
            afterTbl.Text = "Nơi nhận:\r- ..................;\r- Lưu ... .\r";
            PartyDocumentStandardizer.ApplyNoiNhanHeaderFormat(afterTbl.Paragraphs[1].Range);
            afterTbl.Paragraphs[1].Range.ParagraphFormat.SpaceBefore = 8f;
            PartyDocumentStandardizer.ApplyNoiNhanItemFormat(afterTbl.Paragraphs[2].Range);
            PartyDocumentStandardizer.ApplyNoiNhanItemFormat(afterTbl.Paragraphs[3].Range);
        }

        private static void AppendInvitationBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            AgencyProfile p = config.ActivePartyProfile;
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            rng.Text =
                $"{p.IssuerAgencyName} trân trọng kính mời: ................................................\r" +
                "Tới dự: .........................................................................................\r" +
                "Chủ trì: ........................................................................................\r" +
                "Thời gian: ......................................................................................\r" +
                "Địa điểm: ....................................................................................../.\r";

            for (int i = 1; i <= 5; i++)
            {
                PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[i].Range, config, resetIndents: true);
            }

            MoveCursorToEnd(doc, rng);
        }

        private static void AppendIntroductionBody(Word.Application app, Word.Document doc, AddInConfig config)
        {
            AgencyProfile p = config.ActivePartyProfile;
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            rng.Text =
                $"{p.IssuerAgencyName} trân trọng giới thiệu:\r" +
                "Đồng chí: .......................................................................................\r" +
                "Chức vụ: ........................................................................................\r" +
                "Được cử đến: ....................................................................................\r" +
                "Về việc: ........................................................................................\r" +
                "Đề nghị các cơ quan, đơn vị tạo điều kiện để đồng chí có tên trên hoàn thành nhiệm vụ.\r" +
                "Giấy này có giá trị đến hết ngày ...... tháng ...... năm ....../.\r";

            for (int i = 1; i <= 7; i++)
            {
                PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[i].Range, config, resetIndents: true);
            }

            MoveCursorToEnd(doc, rng);
        }

        private static void AppendStandardBodyParagraph(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            rng.Text = "Nội dung văn bản...\r";
            PartyDocumentStandardizer.ApplyBodyTextStyle(app, rng.Paragraphs[1].Range, config, resetIndents: true);
            MoveCursorToEnd(doc, rng);
        }

        private static void AppendTrailingGapAndSignature(Word.Application app, Word.Document doc, AddInConfig config)
        {
            Word.Range rng = app.Selection.Range;
            rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            rng.InsertAfter("\r");
            rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            rng.Select();

            PartyDocumentStandardizer.InsertChuKyNoiNhan(app, doc, config);
        }

        private static void InsertAppendixBlock(Word.Application app, Word.Document doc, AddInConfig config, string title)
        {
            AgencyProfile p = config.ActivePartyProfile;
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);
            string appendixTitle = string.IsNullOrWhiteSpace(title) ? "TIÊU ĐỀ PHỤ LỤC" : title.Trim().ToUpperInvariant();
            string refLine = $"(Kèm theo văn bản số ...-.../{p.AgencyAbbreviation} ngày ... tháng ... năm {DateTime.Now.Year} của {p.IssuerAgencyName})";

            rng.Text = $"Phụ lục\r{appendixTitle}\r{refLine}\r\r";
            FormatCenteredHeading(rng.Paragraphs[1].Range, 14f, bold: true, spaceBefore: 6f, spaceAfter: 2f);
            FormatCenteredHeading(rng.Paragraphs[2].Range, config.PartyExcerptFontSize, bold: true, spaceBefore: 0f, spaceAfter: 2f);

            Word.Range refRng = rng.Paragraphs[3].Range;
            refRng.Font.Name = FontName;
            refRng.Font.Size = config.PartyExcerptFontSize;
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
            // Mục III.2 & Phụ lục 3 (trang 27, 35-36 Hướng dẫn 05-HD/VPTW):
            // Đặt cuối văn bản cần sao dưới đường kẻ nét liền: trái là khung dấu "BẢN SAO VĂN BẢN", phải là người có thẩm quyền sao.
            AgencyProfile p = config.ActivePartyProfile;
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
            Word.Table tbl = doc.Tables.Add(tblRng, 1, 2);
            tbl.Borders.Enable = 0;
            tbl.AllowAutoFit = false;
            tbl.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
            tbl.PreferredWidth = usableWidthPt;
            tbl.Columns[1].Width = usableWidthPt * 0.48f;
            tbl.Columns[2].Width = usableWidthPt * 0.52f;
            tbl.Rows[1].Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;

            string symbol = string.IsNullOrWhiteSpace(customSymbol)
                ? $"Số     -BS/{p.AgencyAbbreviation}"
                : customSymbol;
            string copyForm = copyTitle == "TRÍCH SAO"
                ? "trích sao"
                : (copyTitle == "SAO LỤC" ? "sao lục" : "sao y");
            string dateText = $"{p.LocationName}, ngày {(DateTime.Now.Day < 10 ? DateTime.Now.Day.ToString("00") : DateTime.Now.Day.ToString())} tháng {(DateTime.Now.Month <= 2 ? DateTime.Now.Month.ToString("00") : DateTime.Now.Month.ToString())} năm {DateTime.Now.Year}";

            Word.Cell cLeft = tbl.Cell(1, 1);
            cLeft.Range.Text =
                "BẢN SAO VĂN BẢN\n" +
                $"(1) Cơ quan sao: {p.IssuerAgencyName}\n" +
                $"(2) Số, ký hiệu bản sao: {symbol}\n" +
                $"(3) Hình thức sao: {copyForm}\n" +
                $"(4) Địa danh và ngày tháng năm sao: {dateText}\n" +
                "(5) Nơi nhận bản sao: Như trên; Lưu ... .";
            FormatCellSimple(cLeft, 11f, bold: false, italic: false, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            cLeft.Range.Paragraphs[1].Range.Font.Size = 13f;
            cLeft.Range.Paragraphs[1].Range.Font.Bold = 1;
            cLeft.Range.Paragraphs[1].Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            cLeft.Borders.Enable = 1;
            cLeft.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
            cLeft.Borders.OutsideLineWidth = Word.WdLineWidth.wdLineWidth075pt;
            cLeft.Borders.OutsideColor = Word.WdColor.wdColorBlack;
            cLeft.TopPadding = app.MillimetersToPoints(2.5f);
            cLeft.BottomPadding = app.MillimetersToPoints(2.5f);
            cLeft.LeftPadding = app.MillimetersToPoints(3f);
            cLeft.RightPadding = app.MillimetersToPoints(3f);

            Word.Cell cRight = tbl.Cell(1, 2);
            if (!string.IsNullOrWhiteSpace(p.SignerRole))
            {
                cRight.Range.Text = $"{p.SignerAuthority.ToUpperInvariant()}\n{p.SignerRole.ToUpperInvariant()}\n\n\n{p.SignerFullName}";
                FormatCellSimple(cRight, 14f, bold: true, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);
                cRight.Range.Paragraphs[2].Range.Font.Bold = 0;
            }
            else
            {
                cRight.Range.Text = $"{p.SignerAuthority.ToUpperInvariant()}\n\n\n\n{p.SignerFullName}";
                FormatCellSimple(cRight, 14f, bold: true, italic: false, Word.WdParagraphAlignment.wdAlignParagraphCenter);
            }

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
    }
}

