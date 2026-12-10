using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Quản lý logo cá nhân được nhúng trong tài nguyên để cá nhân hóa các hộp thoại và thanh Ribbon.
    /// </summary>
    internal static class BrandingHelper
    {
        internal const string AuthorDisplayName = "Dược Phạm • IT Engineer";
        private const string EmbeddedLogoIcoName = "ADD_in_TTVB.Resources.logo.ico";
        private const string EmbeddedLogoMarkPngName = "ADD_in_TTVB.Resources.logo-mark.png";
        private const string EmbeddedLogoFullPngName = "ADD_in_TTVB.Resources.logo.png";

        private static Icon _cachedIcon;
        private static Bitmap _cachedMarkBitmap;
        private static Bitmap _cachedFullBitmap;

        internal static Icon GetLogoIcon()
        {
            if (_cachedIcon != null)
            {
                return _cachedIcon;
            }

            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream stream = asm.GetManifestResourceStream(EmbeddedLogoIcoName))
                {
                    if (stream != null)
                    {
                        _cachedIcon = new Icon(stream);
                        return _cachedIcon;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không đọc được icon nhúng.
            }

            return SystemIcons.Application;
        }

        internal static Image GetFullLogoBitmap()
        {
            try
            {
                if (_cachedFullBitmap == null)
                {
                    Assembly asm = Assembly.GetExecutingAssembly();
                    using (Stream stream = asm.GetManifestResourceStream(EmbeddedLogoFullPngName))
                    {
                        if (stream != null)
                        {
                            using (Image raw = Image.FromStream(stream))
                            {
                                _cachedFullBitmap = new Bitmap(raw);
                            }
                        }
                    }
                }

                return _cachedFullBitmap != null ? new Bitmap(_cachedFullBitmap) : null;
            }
            catch
            {
                return null;
            }
        }

        internal static Image GetLogoBitmap(int sizePx)
        {
            try
            {
                if (_cachedMarkBitmap == null)
                {
                    Assembly asm = Assembly.GetExecutingAssembly();
                    using (Stream stream = asm.GetManifestResourceStream(EmbeddedLogoMarkPngName))
                    {
                        if (stream != null)
                        {
                            using (Image raw = Image.FromStream(stream))
                            {
                                _cachedMarkBitmap = new Bitmap(raw);
                            }
                        }
                    }

                    if (_cachedMarkBitmap == null)
                    {
                        Icon icon = GetLogoIcon();
                        using (Icon sized = new Icon(icon, new Size(64, 64)))
                        {
                            _cachedMarkBitmap = sized.ToBitmap();
                        }
                    }
                }

                Bitmap target = new Bitmap(sizePx, sizePx, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                using (Graphics g = Graphics.FromImage(target))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.Clear(Color.Transparent);
                    g.DrawImage(_cachedMarkBitmap, 0, 0, sizePx, sizePx);
                }
                return target;
            }
            catch
            {
                return null;
            }
        }

        internal static void ApplyFormBranding(Form form)
        {
            if (form == null)
            {
                return;
            }

            form.Icon = GetLogoIcon();
        }

        internal static Panel CreateHeaderBanner(string title, string subtitle)
        {
            Panel banner = new Panel
            {
                Dock = DockStyle.Top,
                Width = 600,
                Height = 60,
                BackColor = Color.FromArgb(241, 245, 253),
                Padding = new Padding(12, 8, 12, 8)
            };

            PictureBox picMark = new PictureBox
            {
                Width = 40,
                Height = 40,
                Location = new Point(12, 10),
                SizeMode = PictureBoxSizeMode.Zoom,
                Image = GetLogoBitmap(40)
            };

            PictureBox picFullBrand = new PictureBox
            {
                Width = 76,
                Height = 46,
                Location = new Point(banner.Width - 88, 7),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                SizeMode = PictureBoxSizeMode.Zoom,
                Image = GetFullLogoBitmap()
            };

            Label lblTitle = new Label
            {
                Text = title,
                UseMnemonic = false,
                Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 42, 86),
                AutoSize = false,
                AutoEllipsis = true,
                Location = new Point(62, 9),
                Size = new Size(banner.Width - 158, 22),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };

            Label lblSub = new Label
            {
                Text = subtitle,
                UseMnemonic = false,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(82, 98, 126),
                AutoSize = false,
                AutoEllipsis = true,
                Location = new Point(62, 33),
                Size = new Size(banner.Width - 158, 18),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };

            Panel divider = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 1,
                BackColor = Color.FromArgb(212, 222, 238)
            };

            banner.Controls.Add(picMark);
            banner.Controls.Add(lblTitle);
            banner.Controls.Add(lblSub);
            banner.Controls.Add(picFullBrand);
            banner.Controls.Add(divider);
            return banner;
        }
    }
}
