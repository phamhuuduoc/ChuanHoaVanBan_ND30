using System;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Tách trang, tách Section và lật riêng từng trang Đứng / Ngang độc lập theo chuẩn Nghị định 30/2020/NĐ-CP.
    /// </summary>
    internal static class PageLayoutService
    {
        /// <summary>
        /// 1. Chèn ngắt trang thường (Page Break) an toàn ngoài bảng.
        /// </summary>
        internal static void InsertPageBreak(Word.Application app, Word.Document doc)
        {
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);
            rng.InsertBreak(Word.WdBreakType.wdPageBreak);
            rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            rng.Select();
        }

        /// <summary>
        /// 2. Tách Section sang trang mới (Section Break Next Page), đồng thời bảo toàn đánh số trang liên tục NĐ 30.
        /// </summary>
        internal static void InsertSectionBreakNextPage(Word.Application app, Word.Document doc, AddInConfig config, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            Word.Range rng = DocumentStandardizer.GetSafeInsertionRangeOutsideTable(app, doc);
            rng.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
            rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

            EnsureContinuousPageNumbering(doc);
            rng.Select();
        }

        /// <summary>
        /// 3. Lật riêng trang / bảng / vùng chọn tại con trỏ chuột sang TRANG NGANG (Landscape), không ảnh hưởng các trang khác.
        /// </summary>
        internal static OrientationFlipResult FlipPageToLandscape(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            return IsolateAndSetOrientation(app, doc, config, Word.WdOrientation.wdOrientLandscape, mode);
        }

        /// <summary>
        /// 4. Lật riêng trang / bảng / vùng chọn tại con trỏ chuột sang TRANG ĐỨNG (Portrait), không ảnh hưởng các trang khác.
        /// </summary>
        internal static OrientationFlipResult FlipPageToPortrait(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            return IsolateAndSetOrientation(app, doc, config, Word.WdOrientation.wdOrientPortrait, mode);
        }

        private static OrientationFlipResult IsolateAndSetOrientation(
            Word.Application app,
            Word.Document doc,
            AddInConfig config,
            Word.WdOrientation targetOrientation,
            DocumentStandardMode mode)
        {
            Word.Range targetRng = ResolveTargetRange(app, doc);
            Word.Section curSec = targetRng.Sections[1];
            int curSecIndex = curSec.Index;

            // Nếu Section hiện tại đã đúng hướng mong muốn thì chỉ chuẩn hóa lề & bảng, không tách Section thừa.
            if (curSec.PageSetup.Orientation == targetOrientation)
            {
                ApplySectionOrientation(app, curSec, targetOrientation, config, mode);
                int tablesFixed = RefitTablesInSection(app, curSec, config, mode);
                EnsureContinuousPageNumbering(doc);
                return new OrientationFlipResult(
                    isolatedNewSection: false,
                    alreadyInTargetOrientation: true,
                    newOrientation: targetOrientation,
                    refittedTables: tablesFixed);
            }

            int startPos = targetRng.Start;
            int endPos = targetRng.End;

            // Đảm bảo ranh giới tách không cắt ngang vào trong một bảng.
            AdjustBoundsOutsideTables(doc, ref startPos, ref endPos);

            bool atSectionStart = startPos <= curSec.Range.Start + 1;
            bool atSectionEnd = endPos >= curSec.Range.End - 2;

            if (atSectionStart && atSectionEnd)
            {
                ApplySectionOrientation(app, curSec, targetOrientation, config, mode);
                int tablesUpdated = RefitTablesInSection(app, curSec, config, mode);
                EnsureContinuousPageNumbering(doc);
                return new OrientationFlipResult(false, false, targetOrientation, tablesUpdated);
            }

            // Chèn Section Break phía sau trước để không làm dịch chuyển vị trí startPos.
            if (!atSectionEnd)
            {
                InsertCleanSectionBreakAt(doc, endPos);
            }

            if (!atSectionStart)
            {
                InsertCleanSectionBreakAt(doc, startPos);
            }

            int midSecIndex = curSecIndex + (atSectionStart ? 0 : 1);
            Word.Section midSection = doc.Sections[midSecIndex];

            ApplySectionOrientation(app, midSection, targetOrientation, config, mode);
            int refitTables = RefitTablesInSection(app, midSection, config, mode);
            EnsureContinuousPageNumbering(doc);

            Word.Range focus = doc.Range(midSection.Range.Start, midSection.Range.Start);
            focus.Select();

            return new OrientationFlipResult(
                isolatedNewSection: true,
                alreadyInTargetOrientation: false,
                newOrientation: targetOrientation,
                refittedTables: refitTables);
        }

        private static Word.Range ResolveTargetRange(Word.Application app, Word.Document doc)
        {
            if (app.Selection.Type != Word.WdSelectionType.wdSelectionIP)
            {
                Word.Range sel = app.Selection.Range.Duplicate;
                bool inTable = (bool)sel.get_Information(Word.WdInformation.wdWithInTable);
                if (inTable && sel.Tables.Count > 0 && sel.End <= sel.Tables[1].Range.End)
                {
                    return sel.Tables[1].Range.Duplicate;
                }

                if (sel.Paragraphs.Count > 0)
                {
                    int pStart = sel.Paragraphs[1].Range.Start;
                    int pEnd = sel.Paragraphs[sel.Paragraphs.Count].Range.End;
                    return doc.Range(pStart, pEnd);
                }

                return sel;
            }

            if ((bool)app.Selection.Range.get_Information(Word.WdInformation.wdWithInTable) &&
                app.Selection.Range.Tables.Count > 0)
            {
                return app.Selection.Range.Tables[1].Range.Duplicate;
            }

            // Không bôi đen & ngoài bảng: lấy đúng trang đang chứa con trỏ chuột.
            return doc.Bookmarks["\\Page"].Range.Duplicate;
        }

        private static void AdjustBoundsOutsideTables(Word.Document doc, ref int startPos, ref int endPos)
        {
            int maxPos = Math.Max(0, doc.Content.End - 1);
            startPos = Math.Max(0, Math.Min(startPos, maxPos));
            endPos = Math.Max(startPos, Math.Min(endPos, doc.Content.End));

            Word.Range startProbe = doc.Range(startPos, startPos);
            if ((bool)startProbe.get_Information(Word.WdInformation.wdWithInTable) && startProbe.Tables.Count > 0)
            {
                startPos = startProbe.Tables[1].Range.Start;
            }

            int endCheck = Math.Max(0, Math.Min(endPos, maxPos));
            Word.Range endProbe = doc.Range(endCheck, endCheck);
            if ((bool)endProbe.get_Information(Word.WdInformation.wdWithInTable) && endProbe.Tables.Count > 0)
            {
                endPos = endProbe.Tables[1].Range.End;
            }
        }

        private static void InsertCleanSectionBreakAt(Word.Document doc, int position)
        {
            int maxPos = Math.Max(0, doc.Content.End - 1);
            int safePos = Math.Max(0, Math.Min(position, maxPos));

            if (safePos > 0)
            {
                Word.Range prevChar = doc.Range(safePos - 1, safePos);
                bool prevInTable = (bool)prevChar.get_Information(Word.WdInformation.wdWithInTable);
                if (!prevInTable && (prevChar.Text == "\r" || prevChar.Text == "\f"))
                {
                    // Thay thế ký tự ngắt dòng / ngắt trang trước đó bằng Section Break để không sinh trang trống thừa.
                    prevChar.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
                    return;
                }
            }

            Word.Range breakRng = doc.Range(safePos, safePos);
            breakRng.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
        }

        private static void ApplySectionOrientation(Word.Application app, Word.Section sec, Word.WdOrientation orientation, AddInConfig config, DocumentStandardMode mode)
        {
            bool isParty = mode == DocumentStandardMode.Dang36HD;
            float topMm = config != null ? (isParty ? config.PartyTopMarginMm : config.TopMarginMm) : 20f;
            float bottomMm = config != null ? (isParty ? config.PartyBottomMarginMm : config.BottomMarginMm) : 20f;
            float leftMm = config != null ? (isParty ? config.PartyLeftMarginMm : config.LeftMarginMm) : 30f;
            float rightMm = config != null ? (isParty ? config.PartyRightMarginMm : config.RightMarginMm) : 15f;
            bool mirror = isParty && config != null && config.PartyMirrorMargins;

            Word.PageSetup ps = sec.PageSetup;
            ps.PaperSize = Word.WdPaperSize.wdPaperA4;
            ps.Orientation = orientation;

            if (orientation == Word.WdOrientation.wdOrientLandscape)
            {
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

        private static int RefitTablesInSection(Word.Application app, Word.Section sec, AddInConfig config, DocumentStandardMode mode)
        {
            int count = 0;
            float usableWidthPt = DocumentStandardizer.GetUsablePageWidthPoints(sec);

            foreach (Word.Table tbl in sec.Range.Tables)
            {
                if (DocumentStandardizer.IsLayoutTable(tbl))
                {
                    continue;
                }

                if (mode == DocumentStandardMode.Dang36HD)
                {
                    PartyDocumentStandardizer.FormatDataTable(app, tbl, usableWidthPt, config);
                }
                else
                {
                    DocumentStandardizer.FormatDataTable(app, tbl, usableWidthPt, config);
                }
                count++;
            }

            return count;
        }

        private static void EnsureContinuousPageNumbering(Word.Document doc)
        {
            for (int i = 1; i <= doc.Sections.Count; i++)
            {
                Word.Section sec = doc.Sections[i];
                sec.PageSetup.OddAndEvenPagesHeaderFooter = 0;

                if (i == 1)
                {
                    sec.PageSetup.DifferentFirstPageHeaderFooter = -1;
                }
                else
                {
                    sec.PageSetup.DifferentFirstPageHeaderFooter = 0;
                    Word.HeaderFooter primaryHeader = sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                    Word.HeaderFooter firstHeader = sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                    primaryHeader.PageNumbers.RestartNumberingAtSection = false;
                    primaryHeader.LinkToPrevious = true;
                    firstHeader.LinkToPrevious = true;

                    sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].LinkToPrevious = true;
                    sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].LinkToPrevious = true;
                }
            }
        }
    }

    internal struct OrientationFlipResult
    {
        internal bool IsolatedNewSection { get; }
        internal bool AlreadyInTargetOrientation { get; }
        internal Word.WdOrientation NewOrientation { get; }
        internal int RefittedTables { get; }

        internal OrientationFlipResult(
            bool isolatedNewSection,
            bool alreadyInTargetOrientation,
            Word.WdOrientation newOrientation,
            int refittedTables)
        {
            IsolatedNewSection = isolatedNewSection;
            AlreadyInTargetOrientation = alreadyInTargetOrientation;
            NewOrientation = newOrientation;
            RefittedTables = refittedTables;
        }
    }
}
