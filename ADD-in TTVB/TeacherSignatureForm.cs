using System;
using System.Drawing;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Hộp thoại chèn khối chữ ký dành cho Giáo viên (2 mẫu theo biểu mẫu trường học),
    /// cho phép sửa đổi tiêu đề, họ tên, cỡ chữ và lưu bền vững vào cấu hình.
    /// </summary>
    internal sealed class TeacherSignatureForm : Form
    {
        private readonly AddInConfig _config;
        private readonly TeacherSignatureSettings _working;

        private readonly RadioButton _rdoLayout1;
        private readonly RadioButton _rdoLayout2;
        private readonly ComboBox _cboFontSize;
        private readonly CheckBox _chkIncludeDate;

        private readonly TextBox _txtBghTitle1;
        private readonly TextBox _txtBghTitle2;
        private readonly TextBox _txtBghName;

        private readonly TextBox _txtLeaderTitle1;
        private readonly TextBox _txtLeaderTitle2;
        private readonly TextBox _txtLeaderName;

        private readonly TextBox _txtTeacherTitle1;
        private readonly TextBox _txtTeacherTitle2;
        private readonly TextBox _txtTeacherName;

        private readonly Panel _previewPanel;
        private bool _isLoading;

        internal TeacherSignatureSettings ResultSettings { get; private set; }
        internal int SelectedLayoutIndex => _rdoLayout2.Checked ? 1 : 0;

        internal TeacherSignatureForm(AddInConfig config)
        {
            _config = config ?? new AddInConfig();
            _working = (_config.TeacherSignature ?? new TeacherSignatureSettings()).Clone();
            _working.Normalize();

            Text = "Chèn khối Ký tên Giáo viên (Tùy chỉnh thông tin)";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(940, 540);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                "Chèn khối Ký tên cho Giáo viên (Giáo án / Kế hoạch)",
                "Chọn 1 trong 2 mẫu trình bày • Tự do sửa chức danh và họ tên (lưu tự động cho lần sau)");

            Panel main = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12),
                BackColor = Color.White
            };

            Panel leftCol = new Panel
            {
                Dock = DockStyle.Left,
                Width = 570
            };

            GroupBox grpLayout = new GroupBox
            {
                Text = "1. Chọn mẫu bố cục & hiển thị",
                Location = new Point(4, 4),
                Size = new Size(558, 102)
            };

            _rdoLayout1 = new RadioButton
            {
                Text = "Mẫu 1: 3 cột ngang (BGH Duyệt | Tổ Trưởng ký duyệt | Giáo viên Thực hiện)",
                Location = new Point(12, 24),
                AutoSize = true
            };
            _rdoLayout2 = new RadioButton
            {
                Text = "Mẫu 2: 2 cột trên (Tổ trưởng | Người lập KH) + BGH Duyệt căn giữa bên dưới",
                Location = new Point(12, 48),
                AutoSize = true
            };

            Label lblSize = new Label { Text = "Cỡ chữ:", Location = new Point(14, 74), AutoSize = true };
            _cboFontSize = new ComboBox
            {
                Location = new Point(74, 71),
                Width = 85,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboFontSize.Items.Add("12 pt");
            _cboFontSize.Items.Add("13 pt");
            _cboFontSize.Items.Add("14 pt");

            _chkIncludeDate = new CheckBox
            {
                Text = "Chèn thêm dòng \"Địa danh, ngày ... tháng ... năm ...\" phía trên",
                Location = new Point(176, 73),
                AutoSize = true
            };

            _rdoLayout1.CheckedChanged += (s, e) => OnLayoutOrFieldChanged();
            _rdoLayout2.CheckedChanged += (s, e) => OnLayoutOrFieldChanged();
            _cboFontSize.SelectedIndexChanged += (s, e) => OnLayoutOrFieldChanged();
            _chkIncludeDate.CheckedChanged += (s, e) => OnLayoutOrFieldChanged();

            grpLayout.Controls.Add(_rdoLayout1);
            grpLayout.Controls.Add(_rdoLayout2);
            grpLayout.Controls.Add(lblSize);
            grpLayout.Controls.Add(_cboFontSize);
            grpLayout.Controls.Add(_chkIncludeDate);

            GroupBox grpBgh = CreatePersonGroup(
                "2. Ban Giám hiệu duyệt (có thể đổi thông tin)",
                114,
                114,
                out _txtBghTitle1,
                out _txtBghTitle2,
                out _txtBghName,
                isBghMultiline: true);

            GroupBox grpLeader = CreatePersonGroup(
                "3. Tổ trưởng chuyên môn",
                234,
                84,
                out _txtLeaderTitle1,
                out _txtLeaderTitle2,
                out _txtLeaderName,
                isBghMultiline: false);

            GroupBox grpTeacher = CreatePersonGroup(
                "4. Giáo viên thực hiện / Người lập kế hoạch",
                324,
                84,
                out _txtTeacherTitle1,
                out _txtTeacherTitle2,
                out _txtTeacherName,
                isBghMultiline: false);

            leftCol.Controls.Add(grpTeacher);
            leftCol.Controls.Add(grpLeader);
            leftCol.Controls.Add(grpBgh);
            leftCol.Controls.Add(grpLayout);

            GroupBox grpPreview = new GroupBox
            {
                Text = "XEM TRƯỚC BỐ CỤC",
                Dock = DockStyle.Fill,
                Padding = new Padding(10)
            };
            _previewPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(241, 245, 249)
            };
            _previewPanel.Paint += OnPaintPreview;
            grpPreview.Controls.Add(_previewPanel);

            main.Controls.Add(grpPreview);
            main.Controls.Add(leftCol);

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 12, 12),
                Height = 52,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            Button btnCancel = new Button { Text = "Hủy", Width = 85, Height = 32, DialogResult = DialogResult.Cancel };
            Button btnReset = new Button { Text = "Khôi phục mặc định", Width = 145, Height = 32 };
            Button btnSaveOnly = new Button { Text = "Chỉ lưu thông tin", Width = 135, Height = 32 };
            Button btnInsert = new Button
            {
                Text = "Lưu & Chèn vào Word",
                Width = 175,
                Height = 32,
                BackColor = Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnReset.Click += (s, e) => OnResetClicked();
            btnSaveOnly.Click += (s, e) => OnSaveOnlyClicked();
            btnInsert.Click += (s, e) => OnInsertClicked();

            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(btnInsert);
            buttons.Controls.Add(btnSaveOnly);
            buttons.Controls.Add(btnReset);

            AcceptButton = btnInsert;
            CancelButton = btnCancel;

            Controls.Add(main);
            Controls.Add(buttons);
            Controls.Add(banner);

            BindWorkingToControls();
        }

        private GroupBox CreatePersonGroup(
            string title,
            int top,
            int height,
            out TextBox txtTitle1,
            out TextBox txtTitle2,
            out TextBox txtName,
            bool isBghMultiline)
        {
            GroupBox grp = new GroupBox
            {
                Text = title,
                Location = new Point(4, top),
                Size = new Size(558, height)
            };

            Label l1 = new Label { Text = "Tiêu đề Mẫu 1:", Location = new Point(12, 24), AutoSize = true };
            txtTitle1 = new TextBox { Location = new Point(112, 21), Width = 165 };

            Label lName = new Label { Text = "Họ và tên:", Location = new Point(288, 24), AutoSize = true };
            txtName = new TextBox { Location = new Point(362, 21), Width = 182 };

            Label l2 = new Label { Text = "Tiêu đề Mẫu 2:", Location = new Point(12, 52), AutoSize = true };
            txtTitle2 = new TextBox
            {
                Location = new Point(112, 49),
                Width = 432,
                Multiline = isBghMultiline,
                Height = isBghMultiline ? 52 : 23,
                ScrollBars = isBghMultiline ? ScrollBars.Vertical : ScrollBars.None
            };

            txtTitle1.TextChanged += (s, e) => OnLayoutOrFieldChanged();
            txtTitle2.TextChanged += (s, e) => OnLayoutOrFieldChanged();
            txtName.TextChanged += (s, e) => OnLayoutOrFieldChanged();

            grp.Controls.Add(l1);
            grp.Controls.Add(txtTitle1);
            grp.Controls.Add(lName);
            grp.Controls.Add(txtName);
            grp.Controls.Add(l2);
            grp.Controls.Add(txtTitle2);

            return grp;
        }

        private void BindWorkingToControls()
        {
            _isLoading = true;
            _rdoLayout1.Checked = (_working.PreferredLayout == 0);
            _rdoLayout2.Checked = (_working.PreferredLayout == 1);

            if (Math.Abs(_working.FontSizePt - 12f) < 0.2f)
            {
                _cboFontSize.SelectedIndex = 0;
            }
            else if (Math.Abs(_working.FontSizePt - 13f) < 0.2f)
            {
                _cboFontSize.SelectedIndex = 1;
            }
            else
            {
                _cboFontSize.SelectedIndex = 2;
            }

            _chkIncludeDate.Checked = _working.IncludeDateLineAbove;

            _txtBghTitle1.Text = _working.BghTitleLayout1;
            _txtBghTitle2.Text = _working.BghTitleLayout2;
            _txtBghName.Text = _working.BghName;

            _txtLeaderTitle1.Text = _working.LeaderTitleLayout1;
            _txtLeaderTitle2.Text = _working.LeaderTitleLayout2;
            _txtLeaderName.Text = _working.LeaderName;

            _txtTeacherTitle1.Text = _working.TeacherTitleLayout1;
            _txtTeacherTitle2.Text = _working.TeacherTitleLayout2;
            _txtTeacherName.Text = _working.TeacherName;
            _isLoading = false;

            _previewPanel.Invalidate();
        }

        private void ApplyControlsToWorking()
        {
            _working.PreferredLayout = SelectedLayoutIndex;
            _working.FontSizePt = _cboFontSize.SelectedIndex == 0 ? 12f : (_cboFontSize.SelectedIndex == 1 ? 13f : 14f);
            _working.IncludeDateLineAbove = _chkIncludeDate.Checked;

            _working.BghTitleLayout1 = _txtBghTitle1.Text;
            _working.BghTitleLayout2 = _txtBghTitle2.Text;
            _working.BghName = _txtBghName.Text;

            _working.LeaderTitleLayout1 = _txtLeaderTitle1.Text;
            _working.LeaderTitleLayout2 = _txtLeaderTitle2.Text;
            _working.LeaderName = _txtLeaderName.Text;

            _working.TeacherTitleLayout1 = _txtTeacherTitle1.Text;
            _working.TeacherTitleLayout2 = _txtTeacherTitle2.Text;
            _working.TeacherName = _txtTeacherName.Text;
        }

        private void OnLayoutOrFieldChanged()
        {
            if (_isLoading)
            {
                return;
            }
            ApplyControlsToWorking();
            _previewPanel.Invalidate();
        }

        private void OnPaintPreview(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_previewPanel.BackColor);

            int cardW = _previewPanel.Width - 18;
            int cardH = Math.Min(_previewPanel.Height - 20, 290);
            int x = 9;
            int y = (_previewPanel.Height - cardH) / 2;

            g.FillRectangle(Brushes.Silver, x + 3, y + 3, cardW, cardH);
            g.FillRectangle(Brushes.White, x, y, cardW, cardH);
            g.DrawRectangle(Pens.LightGray, x, y, cardW, cardH);

            using (Font fBold = new Font("Times New Roman", 8.2f, FontStyle.Bold))
            using (Font fItalic = new Font("Times New Roman", 8f, FontStyle.Italic))
            using (Font fHint = new Font("Segoe UI", 7.2f, FontStyle.Italic))
            {
                StringFormat center = new StringFormat { Alignment = StringAlignment.Center };
                int topY = y + 16;

                if (_chkIncludeDate.Checked)
                {
                    StringFormat right = new StringFormat { Alignment = StringAlignment.Far };
                    g.DrawString($"{_config.ActiveGovProfile.LocationName}, ngày ... tháng ... năm ...", fItalic, Brushes.Black,
                        new RectangleF(x + 10, topY, cardW - 22, 16), right);
                    topY += 22;
                }

                if (_rdoLayout1.Checked)
                {
                    float colW = (cardW - 16) / 3f;
                    DrawPreviewBlock(g, x + 8, topY + 8, colW, 130, _txtBghTitle1.Text, _txtBghName.Text, fBold, fHint, center);
                    DrawPreviewBlock(g, x + 8 + colW, topY + 8, colW, 130, _txtLeaderTitle1.Text, _txtLeaderName.Text, fBold, fHint, center);
                    DrawPreviewBlock(g, x + 8 + colW * 2, topY + 8, colW, 130, _txtTeacherTitle1.Text, _txtTeacherName.Text, fBold, fHint, center);
                }
                else
                {
                    float colW = (cardW - 16) / 2f;
                    DrawPreviewBlock(g, x + 8, topY + 4, colW, 95, _txtLeaderTitle2.Text, _txtLeaderName.Text, fBold, fHint, center);
                    DrawPreviewBlock(g, x + 8 + colW, topY + 4, colW, 95, _txtTeacherTitle2.Text, _txtTeacherName.Text, fBold, fHint, center);

                    DrawPreviewBlock(g, x + 8, topY + 112, cardW - 16, 125, _txtBghTitle2.Text, _txtBghName.Text, fBold, fHint, center);
                }
            }
        }

        private static void DrawPreviewBlock(
            Graphics g,
            float x,
            float y,
            float w,
            float h,
            string title,
            string name,
            Font fBold,
            Font fHint,
            StringFormat center)
        {
            string[] titleLines = (title ?? string.Empty).Replace("\r\n", "\n").Split('\n');
            float curY = y;
            foreach (string line in titleLines)
            {
                g.DrawString(line.Trim(), fBold, Brushes.Black, new RectangleF(x, curY, w, 15), center);
                curY += 13;
            }

            float imgAreaTop = curY + 4;
            float nameY = y + h - 18;
            float imgAreaH = Math.Max(20, nameY - imgAreaTop - 4);
            g.DrawString("(Khoảng trống ký)", fHint, Brushes.Silver, new RectangleF(x, imgAreaTop + imgAreaH / 2 - 7, w, 16), center);
            g.DrawString(name ?? string.Empty, fBold, Brushes.Black, new RectangleF(x, nameY, w, 16), center);
        }

        private void OnResetClicked()
        {
            TeacherSignatureSettings def = new TeacherSignatureSettings();
            _working.PreferredLayout = SelectedLayoutIndex;
            _working.FontSizePt = def.FontSizePt;
            _working.IncludeDateLineAbove = def.IncludeDateLineAbove;
            _working.BghTitleLayout1 = def.BghTitleLayout1;
            _working.BghTitleLayout2 = def.BghTitleLayout2;
            _working.BghName = def.BghName;
            _working.LeaderTitleLayout1 = def.LeaderTitleLayout1;
            _working.LeaderTitleLayout2 = def.LeaderTitleLayout2;
            _working.LeaderName = def.LeaderName;
            _working.TeacherTitleLayout1 = def.TeacherTitleLayout1;
            _working.TeacherTitleLayout2 = def.TeacherTitleLayout2;
            _working.TeacherName = def.TeacherName;
            BindWorkingToControls();
        }

        private void OnSaveOnlyClicked()
        {
            ApplyControlsToWorking();
            _working.Normalize();
            _config.TeacherSignature = _working.Clone();
            _config.Save();
            ResultSettings = _working.Clone();
            MessageBox.Show("Đã lưu thông tin mẫu Giáo viên!", "Thông báo",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OnInsertClicked()
        {
            ApplyControlsToWorking();
            _working.Normalize();
            _config.TeacherSignature = _working.Clone();
            _config.Save();
            ResultSettings = _working.Clone();
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
