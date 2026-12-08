using System;
using System.Drawing;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    internal enum PageNumberPlacement
    {
        TopCenterStandard = 0,
        TopRight = 1,
        BottomCenter = 2,
        BottomRight = 3,
        RemoveAll = 4
    }

    internal enum PageNumberDisplayFormat
    {
        NumberOnly = 0,
        PagePrefix = 1,
        PageOfTotal = 2
    }

    internal sealed class PageNumberOptions
    {
        internal PageNumberPlacement Placement { get; set; } = PageNumberPlacement.TopCenterStandard;
        internal PageNumberDisplayFormat DisplayFormat { get; set; } = PageNumberDisplayFormat.NumberOnly;
        internal bool HideFirstPage { get; set; } = true;
        internal int StartingNumber { get; set; } = 1;
        internal bool ClearOtherAreas { get; set; } = true;

        internal static PageNumberOptions CreateStandardDefault()
        {
            return new PageNumberOptions
            {
                Placement = PageNumberPlacement.TopCenterStandard,
                DisplayFormat = PageNumberDisplayFormat.NumberOnly,
                HideFirstPage = true,
                StartingNumber = 1,
                ClearOtherAreas = true
            };
        }
    }

    /// <summary>
    /// Hộp thoại tùy chỉnh đánh số trang với 5 lựa chọn vị trí/kiểu &amp; xem trước trực quan.
    /// </summary>
    internal sealed class PageNumberForm : Form
    {
        private readonly DocumentStandardMode _mode;
        private readonly float _fontSize;
        private readonly RadioButton[] _rdoOptions = new RadioButton[5];
        private readonly ComboBox _cboDisplayFormat;
        private readonly CheckBox _chkHideFirstPage;
        private readonly CheckBox _chkClearOthers;
        private readonly NumericUpDown _numStart;
        private readonly Panel _previewPanel;

        internal PageNumberOptions ResultOptions { get; private set; }

        internal PageNumberForm(DocumentStandardMode mode, float fontSize)
        {
            _mode = mode;
            _fontSize = fontSize;

            bool isParty = mode == DocumentStandardMode.Dang36HD;
            string stdTitle = isParty ? "Đảng 36-HD/VPTW" : "Nghị định 30/2020/NĐ-CP";

            Text = $"Tùy chọn đánh số trang ({stdTitle})";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(640, 445);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                $"Chỉnh đánh số trang ({stdTitle})",
                $"Times New Roman {fontSize:0.#}pt đứng • Chọn 1 trong 5 kiểu vị trí & tùy chọn hiển thị");

            Panel main = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(14, 10, 14, 10),
                BackColor = Color.White
            };

            GroupBox grpPlacement = new GroupBox
            {
                Text = "Chọn kiểu đánh số trang (5 lựa chọn)",
                Location = new Point(14, 8),
                Size = new Size(405, 192)
            };

            string[] labels =
            {
                "1. Giữa lề trên (Header) — Chuẩn NĐ 30 & Đảng 36-HD",
                "2. Góc phải lề trên (Header phải)",
                "3. Giữa lề dưới (Footer giữa)",
                "4. Góc phải lề dưới (Footer phải)",
                "5. Gỡ bỏ toàn bộ số trang (xóa sạch Header & Footer)"
            };

            for (int i = 0; i < 5; i++)
            {
                RadioButton rdo = new RadioButton
                {
                    Text = labels[i],
                    Location = new Point(14, 24 + i * 32),
                    AutoSize = true,
                    Checked = (i == 0),
                    Font = i == 0 ? new Font("Segoe UI", 9.5f, FontStyle.Bold) : new Font("Segoe UI", 9.5f)
                };
                rdo.CheckedChanged += (s, e) => OnOptionChanged();
                _rdoOptions[i] = rdo;
                grpPlacement.Controls.Add(rdo);
            }

            GroupBox grpDetails = new GroupBox
            {
                Text = "Tùy chọn chi tiết",
                Location = new Point(14, 206),
                Size = new Size(405, 118)
            };

            Label lblFmt = new Label { Text = "Kiểu hiển thị:", Location = new Point(14, 26), AutoSize = true };
            _cboDisplayFormat = new ComboBox
            {
                Location = new Point(118, 23),
                Width = 175,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboDisplayFormat.Items.Add("Chỉ số (1, 2, 3...)");
            _cboDisplayFormat.Items.Add("Có chữ (Trang 1, Trang 2...)");
            _cboDisplayFormat.Items.Add("Trang / Tổng (Trang 1 / 5)");
            _cboDisplayFormat.SelectedIndex = 0;
            _cboDisplayFormat.SelectedIndexChanged += (s, e) => _previewPanel.Invalidate();

            Label lblStart = new Label { Text = "Bắt đầu từ số:", Location = new Point(302, 26), AutoSize = true };
            _numStart = new NumericUpDown
            {
                Location = new Point(305, 52),
                Width = 84,
                Minimum = 1,
                Maximum = 999,
                Value = 1
            };
            _numStart.ValueChanged += (s, e) => _previewPanel.Invalidate();

            _chkHideFirstPage = new CheckBox
            {
                Text = "Ẩn số trang ở trang đầu tiên (Trang 1)",
                Checked = true,
                Location = new Point(14, 56),
                AutoSize = true
            };
            _chkHideFirstPage.CheckedChanged += (s, e) => _previewPanel.Invalidate();

            _chkClearOthers = new CheckBox
            {
                Text = "Dọn sạch số trang cũ ở vùng đối diện (Footer / Header)",
                Checked = true,
                Location = new Point(14, 84),
                AutoSize = true
            };

            grpDetails.Controls.Add(lblFmt);
            grpDetails.Controls.Add(_cboDisplayFormat);
            grpDetails.Controls.Add(lblStart);
            grpDetails.Controls.Add(_numStart);
            grpDetails.Controls.Add(_chkHideFirstPage);
            grpDetails.Controls.Add(_chkClearOthers);

            GroupBox grpPreview = new GroupBox
            {
                Text = "XEM TRƯỚC VỊ TRÍ",
                Location = new Point(429, 8),
                Size = new Size(197, 316)
            };
            _previewPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(236, 240, 246)
            };
            _previewPanel.Paint += OnPaintPreview;
            grpPreview.Controls.Add(_previewPanel);

            main.Controls.Add(grpPlacement);
            main.Controls.Add(grpDetails);
            main.Controls.Add(grpPreview);

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(14, 6, 14, 14),
                Height = 52,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            Button btnCancel = new Button { Text = "Hủy", Width = 90, Height = 32, DialogResult = DialogResult.Cancel };
            Button btnApply = new Button
            {
                Text = "Áp dụng số trang",
                Width = 150,
                Height = 32,
                BackColor = isParty ? Color.FromArgb(185, 28, 28) : Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnApply.Click += (s, e) => OnApplyClicked();

            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(btnApply);

            AcceptButton = btnApply;
            CancelButton = btnCancel;

            Controls.Add(main);
            Controls.Add(buttons);
            Controls.Add(banner);
        }

        private PageNumberPlacement GetSelectedPlacement()
        {
            for (int i = 0; i < _rdoOptions.Length; i++)
            {
                if (_rdoOptions[i].Checked)
                {
                    return (PageNumberPlacement)i;
                }
            }
            return PageNumberPlacement.TopCenterStandard;
        }

        private void OnOptionChanged()
        {
            bool isRemove = GetSelectedPlacement() == PageNumberPlacement.RemoveAll;
            _cboDisplayFormat.Enabled = !isRemove;
            _chkHideFirstPage.Enabled = !isRemove;
            _numStart.Enabled = !isRemove;
            _chkClearOthers.Enabled = !isRemove;
            _previewPanel.Invalidate();
        }

        private void OnPaintPreview(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_previewPanel.BackColor);

            int pageW = 148;
            int pageH = 210;
            int x = (_previewPanel.Width - pageW) / 2;
            int y = (_previewPanel.Height - pageH) / 2;

            g.FillRectangle(Brushes.Silver, x + 3, y + 3, pageW, pageH);
            g.FillRectangle(Brushes.White, x, y, pageW, pageH);
            g.DrawRectangle(Pens.LightGray, x, y, pageW, pageH);

            for (int i = 0; i < 8; i++)
            {
                int ly = y + 38 + i * 16;
                g.DrawLine(Pens.Gainsboro, x + 16, ly, x + pageW - 16, ly);
            }

            PageNumberPlacement placement = GetSelectedPlacement();
            if (placement == PageNumberPlacement.RemoveAll)
            {
                using (Font fNote = new Font("Segoe UI", 8.5f, FontStyle.Italic))
                using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center })
                {
                    g.DrawString("Không có số trang", fNote, Brushes.DarkRed, new RectangleF(x, y + pageH / 2 - 10, pageW, 20), sf);
                }
                return;
            }

            int startNum = (int)_numStart.Value;
            int sampleNum = _chkHideFirstPage.Checked ? startNum + 1 : startNum;
            string sampleText;
            switch (_cboDisplayFormat.SelectedIndex)
            {
                case 1:
                    sampleText = $"Trang {sampleNum}";
                    break;
                case 2:
                    sampleText = $"Trang {sampleNum} / 5";
                    break;
                default:
                    sampleText = sampleNum.ToString();
                    break;
            }

            Color badgeColor = _mode == DocumentStandardMode.Dang36HD
                ? Color.FromArgb(185, 28, 28)
                : Color.FromArgb(29, 78, 216);

            using (Font fNum = new Font("Times New Roman", 9f, FontStyle.Bold))
            using (Brush bText = new SolidBrush(badgeColor))
            using (Brush bHilite = new SolidBrush(Color.FromArgb(254, 249, 195)))
            using (Font fSub = new Font("Segoe UI", 7.5f, FontStyle.Italic))
            {
                StringFormat sf = new StringFormat();
                RectangleF rect;
                switch (placement)
                {
                    case PageNumberPlacement.TopCenterStandard:
                        sf.Alignment = StringAlignment.Center;
                        rect = new RectangleF(x + 12, y + 10, pageW - 24, 18);
                        break;
                    case PageNumberPlacement.TopRight:
                        sf.Alignment = StringAlignment.Far;
                        rect = new RectangleF(x + 12, y + 10, pageW - 26, 18);
                        break;
                    case PageNumberPlacement.BottomCenter:
                        sf.Alignment = StringAlignment.Center;
                        rect = new RectangleF(x + 12, y + pageH - 26, pageW - 24, 18);
                        break;
                    default:
                        sf.Alignment = StringAlignment.Far;
                        rect = new RectangleF(x + 12, y + pageH - 26, pageW - 26, 18);
                        break;
                }

                g.FillRectangle(bHilite, rect);
                g.DrawString(sampleText, fNum, bText, rect, sf);

                if (_chkHideFirstPage.Checked)
                {
                    StringFormat center = new StringFormat { Alignment = StringAlignment.Center };
                    g.DrawString("(Trang 1 ẩn, hiện từ trang 2)", fSub, Brushes.DimGray,
                        new RectangleF(x + 4, y + pageH + 8, pageW - 8, 16), center);
                }
            }
        }

        private void OnApplyClicked()
        {
            ResultOptions = new PageNumberOptions
            {
                Placement = GetSelectedPlacement(),
                DisplayFormat = (PageNumberDisplayFormat)Math.Max(0, _cboDisplayFormat.SelectedIndex),
                HideFirstPage = _chkHideFirstPage.Checked,
                StartingNumber = (int)_numStart.Value,
                ClearOtherAreas = _chkClearOthers.Checked
            };
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}

