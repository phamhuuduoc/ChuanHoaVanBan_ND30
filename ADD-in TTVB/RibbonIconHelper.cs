using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace ADD_in_TTVB
{
    internal enum RibbonIconKind
    {
        StandardizeAll,
        PageSetupA4,
        Paragraphs,
        PageNumbers,
        Tables,
        PortraitPage,
        LandscapePage,
        PageBreak,
        SectionBreak,
        InsertHeader,
        SignatureAndRecipients,
        TeacherSignature,
        TextTools,
        SpellCheck,
        AuditFormat,
        Settings,
        UpdateDefault,
        UpdateAvailableCloud
    }

    /// <summary>
    /// Tạo bộ icon vector sắc nét (32x32) phân biệt rõ từng chức năng và phân biệt màu sắc giữa NĐ 30 (Xanh dương) &amp; Đảng 36-HD (Đỏ - Vàng).
    /// </summary>
    internal static class RibbonIconHelper
    {
        private static readonly Dictionary<string, Image> Cache = new Dictionary<string, Image>();

        internal static Image GetIcon(RibbonIconKind kind, bool isParty)
        {
            string key = $"{kind}_{isParty}";
            if (Cache.TryGetValue(key, out Image existing))
            {
                return existing;
            }

            Bitmap bmp = RenderIcon(kind, isParty);
            Cache[key] = bmp;
            return bmp;
        }

        private static Bitmap RenderIcon(RibbonIconKind kind, bool isParty)
        {
            const int size = 32;
            Bitmap bmp = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                Color primary = isParty ? Color.FromArgb(185, 28, 28) : Color.FromArgb(29, 78, 216);
                Color primaryDark = isParty ? Color.FromArgb(127, 29, 29) : Color.FromArgb(30, 58, 138);
                Color accent = isParty ? Color.FromArgb(245, 158, 11) : Color.FromArgb(13, 148, 136);
                Color softBg = isParty ? Color.FromArgb(254, 242, 242) : Color.FromArgb(239, 246, 255);
                Color ink = Color.FromArgb(30, 41, 59);

                switch (kind)
                {
                    case RibbonIconKind.StandardizeAll:
                        DrawDocumentSheet(g, 4, 3, 19, 25, softBg, primaryDark);
                        DrawLines(g, 7, 9, 13, 3, 4, primary);
                        DrawCheckBadge(g, 17, 17, 12, isParty ? primary : Color.FromArgb(22, 163, 74));
                        if (isParty)
                        {
                            DrawStar(g, 13.5f, 8.5f, 3.2f, accent);
                        }
                        break;

                    case RibbonIconKind.PageSetupA4:
                        DrawDocumentSheet(g, 5, 3, 22, 26, Color.White, primaryDark);
                        using (Pen dashPen = new Pen(primary, 1.3f) { DashStyle = DashStyle.Dash })
                        {
                            g.DrawRectangle(dashPen, 9, 7, 14, 18);
                        }
                        using (Font f = new Font("Segoe UI", 6.5f, FontStyle.Bold, GraphicsUnit.Point))
                        using (Brush b = new SolidBrush(primary))
                        {
                            g.DrawString("A4", f, b, 9.5f, 11f);
                        }
                        break;

                    case RibbonIconKind.Paragraphs:
                        DrawDocumentSheet(g, 4, 3, 24, 26, Color.White, primaryDark);
                        using (Pen pIndent = new Pen(accent, 1.8f))
                        {
                            g.DrawLine(pIndent, 7, 9, 11, 9);
                        }
                        using (Pen pLine = new Pen(ink, 1.7f))
                        {
                            g.DrawLine(pLine, 13, 9, 24, 9);
                            g.DrawLine(pLine, 8, 14, 24, 14);
                            g.DrawLine(pLine, 8, 19, 24, 19);
                            g.DrawLine(pLine, 8, 24, 20, 24);
                        }
                        break;

                    case RibbonIconKind.PageNumbers:
                        DrawDocumentSheet(g, 5, 3, 22, 26, Color.White, primaryDark);
                        using (Brush hdr = new SolidBrush(primary))
                        {
                            g.FillRoundedRectangle(hdr, 10, 6, 12, 8, 2);
                        }
                        using (Font f = new Font("Segoe UI", 6.5f, FontStyle.Bold, GraphicsUnit.Point))
                        {
                            g.DrawString("1", f, Brushes.White, 13.2f, 5.8f);
                        }
                        DrawLines(g, 9, 18, 14, 2, 4, Color.FromArgb(148, 163, 184));
                        break;

                    case RibbonIconKind.Tables:
                        using (Brush bg = new SolidBrush(Color.White))
                        {
                            g.FillRectangle(bg, 4, 5, 24, 22);
                        }
                        using (Brush hdr = new SolidBrush(primary))
                        {
                            g.FillRectangle(hdr, 4, 5, 24, 6);
                        }
                        using (Pen border = new Pen(primaryDark, 1.5f))
                        {
                            g.DrawRectangle(border, 4, 5, 24, 22);
                            g.DrawLine(border, 4, 11, 28, 11);
                            g.DrawLine(border, 4, 16.5f, 28, 16.5f);
                            g.DrawLine(border, 4, 22, 28, 22);
                            g.DrawLine(border, 12, 5, 12, 27);
                            g.DrawLine(border, 20, 5, 20, 27);
                        }
                        break;

                    case RibbonIconKind.PortraitPage:
                        DrawDocumentSheet(g, 7, 3, 18, 26, softBg, primaryDark);
                        DrawLines(g, 10, 9, 12, 3, 4, primary);
                        break;

                    case RibbonIconKind.LandscapePage:
                        DrawDocumentSheet(g, 3, 7, 26, 18, softBg, primaryDark);
                        DrawLines(g, 6, 12, 20, 2, 5, primary);
                        break;

                    case RibbonIconKind.PageBreak:
                        DrawDocumentSheet(g, 6, 2, 20, 11, Color.White, primaryDark);
                        DrawDocumentSheet(g, 6, 19, 20, 11, Color.White, primaryDark);
                        using (Pen splitPen = new Pen(primary, 1.8f) { DashStyle = DashStyle.Dash })
                        {
                            g.DrawLine(splitPen, 3, 16, 29, 16);
                        }
                        break;

                    case RibbonIconKind.SectionBreak:
                        DrawDocumentSheet(g, 6, 2, 20, 11, softBg, primaryDark);
                        DrawDocumentSheet(g, 6, 19, 20, 11, softBg, primaryDark);
                        using (Pen splitPen = new Pen(accent, 2.0f))
                        {
                            g.DrawLine(splitPen, 3, 15, 29, 15);
                            g.DrawLine(splitPen, 3, 18, 29, 18);
                        }
                        break;

                    case RibbonIconKind.InsertHeader:
                        DrawDocumentSheet(g, 4, 3, 24, 26, Color.White, primaryDark);
                        using (Brush bTop = new SolidBrush(primary))
                        {
                            g.FillRectangle(bTop, 6, 6, 20, 7);
                        }
                        if (isParty)
                        {
                            DrawStar(g, 16f, 9.5f, 3.0f, accent);
                        }
                        else
                        {
                            using (Pen pWhite = new Pen(Color.White, 1.4f))
                            {
                                g.DrawLine(pWhite, 9, 8.5f, 23, 8.5f);
                                g.DrawLine(pWhite, 11, 11f, 21, 11f);
                            }
                        }
                        DrawLines(g, 8, 17, 16, 3, 4, ink);
                        break;

                    case RibbonIconKind.SignatureAndRecipients:
                        DrawDocumentSheet(g, 4, 3, 24, 26, Color.White, primaryDark);
                        using (Pen pLeft = new Pen(ink, 1.4f))
                        {
                            g.DrawLine(pLeft, 7, 18, 13, 18);
                            g.DrawLine(pLeft, 7, 21, 13, 21);
                            g.DrawLine(pLeft, 7, 24, 12, 24);
                        }
                        using (Pen pSign = new Pen(primary, 1.8f))
                        {
                            g.DrawLine(pSign, 16, 17, 25, 17);
                            g.DrawBezier(pSign, 16, 24, 19, 19, 22, 26, 25, 21);
                        }
                        break;

                    case RibbonIconKind.TeacherSignature:
                        DrawDocumentSheet(g, 3, 4, 26, 24, softBg, primaryDark);
                        using (Brush bHead = new SolidBrush(primary))
                        {
                            g.FillEllipse(bHead, 6, 8, 5, 5);
                            g.FillEllipse(bHead, 13.5f, 7, 5, 5);
                            g.FillEllipse(bHead, 21, 8, 5, 5);
                        }
                        using (Pen pCol = new Pen(primaryDark, 1.5f))
                        {
                            g.DrawLine(pCol, 5.5f, 15, 11.5f, 15);
                            g.DrawLine(pCol, 13f, 15, 19f, 15);
                            g.DrawLine(pCol, 20.5f, 15, 26.5f, 15);
                        }
                        using (Pen pSign = new Pen(accent, 1.7f))
                        {
                            g.DrawBezier(pSign, 6, 23, 10, 18, 14, 25, 18, 20);
                            g.DrawBezier(pSign, 18, 22, 21, 18, 24, 24, 27, 19);
                        }
                        break;

                    case RibbonIconKind.TextTools:
                        using (Brush bCard = new SolidBrush(softBg))
                        using (Pen pCard = new Pen(primaryDark, 1.5f))
                        {
                            g.FillRoundedRectangle(bCard, 3, 4, 26, 24, 4);
                            g.DrawRoundedRectangle(pCard, 3, 4, 26, 24, 4);
                        }
                        using (Font fAa = new Font("Times New Roman", 10.5f, FontStyle.Bold, GraphicsUnit.Point))
                        using (Font fNum = new Font("Segoe UI", 6.5f, FontStyle.Bold, GraphicsUnit.Point))
                        using (Brush bPrimary = new SolidBrush(primary))
                        using (Brush bAccent = new SolidBrush(accent))
                        {
                            g.DrawString("Aa", fAa, bPrimary, 5.5f, 5f);
                            g.DrawString("123", fNum, bAccent, 9f, 17.5f);
                        }
                        break;

                    case RibbonIconKind.SpellCheck:
                        using (Brush bCard = new SolidBrush(Color.White))
                        using (Pen pCard = new Pen(primaryDark, 1.5f))
                        {
                            g.FillRoundedRectangle(bCard, 3, 4, 24, 22, 4);
                            g.DrawRoundedRectangle(pCard, 3, 4, 24, 22, 4);
                        }
                        using (Font fAbc = new Font("Segoe UI", 8.5f, FontStyle.Bold, GraphicsUnit.Point))
                        using (Brush bInk = new SolidBrush(ink))
                        {
                            g.DrawString("TV", fAbc, bInk, 6f, 7f);
                        }
                        DrawCheckBadge(g, 16, 16, 13, Color.FromArgb(22, 163, 74));
                        break;

                    case RibbonIconKind.AuditFormat:
                        DrawDocumentSheet(g, 4, 3, 19, 24, Color.White, primaryDark);
                        DrawLines(g, 7, 8, 12, 3, 4, Color.FromArgb(148, 163, 184));
                        using (Brush bGlass = new SolidBrush(Color.FromArgb(230, 255, 255, 255)))
                        using (Pen pGlass = new Pen(primary, 2.2f))
                        {
                            g.FillEllipse(bGlass, 13, 12, 13, 13);
                            g.DrawEllipse(pGlass, 13, 12, 13, 13);
                            g.DrawLine(pGlass, 24, 23, 29, 28);
                        }
                        if (isParty)
                        {
                            DrawStar(g, 19.5f, 18.5f, 3.2f, primary);
                        }
                        else
                        {
                            using (Pen pOk = new Pen(Color.FromArgb(22, 163, 74), 2.0f))
                            {
                                g.DrawLines(pOk, new[] { new PointF(16.5f, 18.5f), new PointF(18.8f, 21f), new PointF(22.5f, 16f) });
                            }
                        }
                        break;

                    case RibbonIconKind.Settings:
                        DrawGear(g, 16f, 16f, 11.5f, 7.2f, 4.0f, primary, Color.White);
                        if (isParty)
                        {
                            DrawStar(g, 16f, 16f, 3.2f, accent);
                        }
                        break;

                    case RibbonIconKind.UpdateDefault:
                        DrawRefreshArrows(g, primary, primaryDark, softBg);
                        break;

                    case RibbonIconKind.UpdateAvailableCloud:
                        DrawCloudUpdateBadge(g, primary, accent);
                        break;
                }
            }
            return bmp;
        }

        private static void DrawRefreshArrows(Graphics g, Color primary, Color primaryDark, Color softBg)
        {
            using (Brush bg = new SolidBrush(softBg))
            using (Pen border = new Pen(primaryDark, 1.3f))
            {
                g.FillEllipse(bg, 3f, 3f, 26f, 26f);
                g.DrawEllipse(border, 3f, 3f, 26f, 26f);
            }

            RectangleF arcRect = new RectangleF(7.5f, 7.5f, 17f, 17f);
            using (Pen pArc = new Pen(primary, 2.5f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                // Cung trên phải
                g.DrawArc(pArc, arcRect, 200f, 130f);
                // Cung dưới trái
                g.DrawArc(pArc, arcRect, 20f, 130f);
            }

            // Đầu mũi tên phải (ở góc ~330°)
            using (Brush bArrow = new SolidBrush(primary))
            {
                g.FillPolygon(bArrow, new[]
                {
                    new PointF(25.2f, 13.8f),
                    new PointF(20.6f, 11.8f),
                    new PointF(24.0f, 8.2f)
                });
                // Đầu mũi tên trái (ở góc ~150°)
                g.FillPolygon(bArrow, new[]
                {
                    new PointF(6.8f, 18.2f),
                    new PointF(11.4f, 20.2f),
                    new PointF(8.0f, 23.8f)
                });
            }
        }

        private static void DrawCloudUpdateBadge(Graphics g, Color primary, Color accent)
        {
            Color cloudFill = Color.FromArgb(224, 242, 254);
            Color cloudBorder = Color.FromArgb(2, 132, 199);

            using (GraphicsPath cloud = new GraphicsPath())
            {
                // Vẽ hình đám mây mịn gồm 3 vòm + đáy bo tròn
                cloud.AddArc(3f, 13f, 10f, 10f, 90f, 180f);
                cloud.AddArc(6.5f, 7.5f, 10f, 10f, 185f, 135f);
                cloud.AddArc(12.5f, 5.5f, 12f, 12f, 210f, 165f);
                cloud.AddArc(19f, 12.5f, 10f, 10.5f, 275f, 175f);
                cloud.CloseFigure();

                using (Brush bFill = new SolidBrush(cloudFill))
                using (Pen pCloud = new Pen(cloudBorder, 1.8f) { LineJoin = LineJoin.Round })
                {
                    g.FillPath(bFill, cloud);
                    g.DrawPath(pCloud, cloud);
                }
            }

            // Mũi tên tải xuống màu xanh lá nổi bật giữa/dưới đám mây
            Color dlColor = Color.FromArgb(22, 163, 74);
            using (Pen pShaft = new Pen(dlColor, 2.6f) { StartCap = LineCap.Round })
            {
                g.DrawLine(pShaft, 16f, 14f, 16f, 24.5f);
            }
            using (Brush bTip = new SolidBrush(dlColor))
            {
                g.FillPolygon(bTip, new[]
                {
                    new PointF(11.2f, 22.0f),
                    new PointF(20.8f, 22.0f),
                    new PointF(16.0f, 28.0f)
                });
            }

            // Chấm thông báo đỏ-cam báo có bản mới ở góc trên phải
            using (Brush bDot = new SolidBrush(Color.FromArgb(234, 88, 12)))
            using (Pen pRing = new Pen(Color.White, 1.4f))
            {
                g.FillEllipse(bDot, 21.5f, 3.0f, 8.0f, 8.0f);
                g.DrawEllipse(pRing, 21.5f, 3.0f, 8.0f, 8.0f);
            }
            using (Brush bStar = new SolidBrush(accent))
            {
                // Viền nhỏ nhấn
                g.FillEllipse(bStar, 24.3f, 5.8f, 2.4f, 2.4f);
            }
        }

        private static void DrawDocumentSheet(Graphics g, float x, float y, float w, float h, Color fill, Color border)
        {
            using (Brush b = new SolidBrush(fill))
            using (Pen p = new Pen(border, 1.5f))
            {
                g.FillRoundedRectangle(b, x, y, w, h, 2.5f);
                g.DrawRoundedRectangle(p, x, y, w, h, 2.5f);
            }
        }

        private static void DrawLines(Graphics g, float x, float startY, float width, int count, float stepY, Color color)
        {
            using (Pen p = new Pen(color, 1.5f))
            {
                for (int i = 0; i < count; i++)
                {
                    float y = startY + i * stepY;
                    float w = i == count - 1 ? width * 0.72f : width;
                    g.DrawLine(p, x, y, x + w, y);
                }
            }
        }

        private static void DrawCheckBadge(Graphics g, float x, float y, float size, Color badgeColor)
        {
            using (Brush b = new SolidBrush(badgeColor))
            using (Pen pBorder = new Pen(Color.White, 1.3f))
            {
                g.FillEllipse(b, x, y, size, size);
                g.DrawEllipse(pBorder, x, y, size, size);
            }
            using (Pen pCheck = new Pen(Color.White, 1.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawLines(pCheck, new[]
                {
                    new PointF(x + size * 0.25f, y + size * 0.52f),
                    new PointF(x + size * 0.45f, y + size * 0.72f),
                    new PointF(x + size * 0.76f, y + size * 0.30f)
                });
            }
        }

        private static void DrawStar(Graphics g, float cx, float cy, float outerR, Color fill)
        {
            float innerR = outerR * 0.42f;
            PointF[] pts = new PointF[10];
            for (int i = 0; i < 10; i++)
            {
                double angle = -Math.PI / 2.0 + i * Math.PI / 5.0;
                float r = (i % 2 == 0) ? outerR : innerR;
                pts[i] = new PointF(cx + (float)(Math.Cos(angle) * r), cy + (float)(Math.Sin(angle) * r));
            }
            using (Brush b = new SolidBrush(fill))
            {
                g.FillPolygon(b, pts);
            }
        }

        private static void DrawGear(Graphics g, float cx, float cy, float outerR, float innerR, float holeR, Color fill, Color holeFill)
        {
            const int teeth = 8;
            List<PointF> pts = new List<PointF>(teeth * 4);
            for (int i = 0; i < teeth; i++)
            {
                double baseAngle = i * (2.0 * Math.PI / teeth);
                double a1 = baseAngle - 0.16;
                double a2 = baseAngle + 0.16;
                double a3 = baseAngle + (Math.PI / teeth) - 0.18;
                double a4 = baseAngle + (Math.PI / teeth) + 0.18;

                pts.Add(new PointF(cx + (float)(Math.Cos(a1) * outerR), cy + (float)(Math.Sin(a1) * outerR)));
                pts.Add(new PointF(cx + (float)(Math.Cos(a2) * outerR), cy + (float)(Math.Sin(a2) * outerR)));
                pts.Add(new PointF(cx + (float)(Math.Cos(a3) * innerR), cy + (float)(Math.Sin(a3) * innerR)));
                pts.Add(new PointF(cx + (float)(Math.Cos(a4) * innerR), cy + (float)(Math.Sin(a4) * innerR)));
            }

            using (Brush b = new SolidBrush(fill))
            using (Brush bHole = new SolidBrush(holeFill))
            {
                g.FillPolygon(b, pts.ToArray());
                g.FillEllipse(bHole, cx - holeR, cy - holeR, holeR * 2f, holeR * 2f);
            }
        }

        private static void FillRoundedRectangle(this Graphics g, Brush brush, float x, float y, float w, float h, float r)
        {
            using (GraphicsPath path = CreateRoundedRect(x, y, w, h, r))
            {
                g.FillPath(brush, path);
            }
        }

        private static void DrawRoundedRectangle(this Graphics g, Pen pen, float x, float y, float w, float h, float r)
        {
            using (GraphicsPath path = CreateRoundedRect(x, y, w, h, r))
            {
                g.DrawPath(pen, path);
            }
        }

        private static GraphicsPath CreateRoundedRect(float x, float y, float w, float h, float r)
        {
            float d = r * 2f;
            GraphicsPath path = new GraphicsPath();
            path.AddArc(x, y, d, d, 180, 90);
            path.AddArc(x + w - d, y, d, d, 270, 90);
            path.AddArc(x + w - d, y + h - d, d, d, 0, 90);
            path.AddArc(x, y + h - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}

