using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    internal sealed class SettingsForm : Form
    {
        private readonly TextBox _txtParentAgency;
        private readonly TextBox _txtIssuerAgency;
        private readonly TextBox _txtAgencyAbbr;
        private readonly TextBox _txtLocation;
        private readonly TextBox _txtSignerAuthority;
        private readonly TextBox _txtSignerFullName;
        private readonly ComboBox _cboFontScale;
        private readonly ComboBox _cboLineSpacing;
        private readonly CheckBox _chkClearFooter;

        internal AddInConfig ResultConfig { get; private set; }

        internal SettingsForm(AddInConfig currentConfig)
        {
            Text = "Cấu hình đơn vị & chuẩn NĐ 30/2020/NĐ-CP";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(540, 420);

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                Padding = new Padding(14),
                AutoSize = true
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 195));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _txtParentAgency = AddTextRow(layout, 0, "Cơ quan chủ quản trực tiếp:", currentConfig.ParentAgencyName);
            _txtIssuerAgency = AddTextRow(layout, 1, "Cơ quan ban hành văn bản:", currentConfig.IssuerAgencyName);
            _txtAgencyAbbr = AddTextRow(layout, 2, "Chữ viết tắt cơ quan:", currentConfig.AgencyAbbreviation);
            _txtLocation = AddTextRow(layout, 3, "Địa danh ban hành:", currentConfig.LocationName);
            _txtSignerAuthority = AddTextRow(layout, 4, "Chức vụ người ký:", currentConfig.SignerAuthority);
            _txtSignerFullName = AddTextRow(layout, 5, "Họ và tên người ký:", currentConfig.SignerFullName);

            _cboFontScale = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboFontScale.Items.Add("Bộ 13/14 pt (Quốc hiệu 13, Tiêu ngữ & Nội dung 14)");
            _cboFontScale.Items.Add("Bộ 12/13 pt (Quốc hiệu 12, Tiêu ngữ & Nội dung 13)");
            _cboFontScale.SelectedIndex = currentConfig.UseLargeFontScale ? 0 : 1;
            AddControlRow(layout, 6, "Bộ cỡ chữ thống nhất (NĐ 30):", _cboFontScale);

            _cboLineSpacing = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            string[] spacingOptions = { "1.0", "1.15", "1.2", "1.3", "1.4", "1.5" };
            foreach (string opt in spacingOptions)
            {
                _cboLineSpacing.Items.Add(opt);
            }
            string currentSpacing = currentConfig.BodyLineSpacing.ToString("0.##", CultureInfo.InvariantCulture);
            int idx = _cboLineSpacing.Items.IndexOf(currentSpacing);
            _cboLineSpacing.SelectedIndex = idx >= 0 ? idx : 3;
            AddControlRow(layout, 7, "Giãn dòng nội dung (1.0–1.5):", _cboLineSpacing);

            _chkClearFooter = new CheckBox
            {
                Text = "Xóa số trang cũ ở lề dưới (Footer) khi đánh số trang chuẩn",
                Checked = currentConfig.ClearFooterPageNumbers,
                AutoSize = true,
                Margin = new Padding(3, 8, 3, 8)
            };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(_chkClearFooter, 0, 8);
            layout.SetColumnSpan(_chkClearFooter, 2);

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(14, 6, 14, 14),
                Height = 52
            };

            Button btnCancel = new Button { Text = "Hủy", Width = 90, Height = 30, DialogResult = DialogResult.Cancel };
            Button btnSave = new Button { Text = "Lưu cấu hình", Width = 115, Height = 30 };
            Button btnReset = new Button { Text = "Mặc định", Width = 95, Height = 30 };

            btnSave.Click += (s, e) => OnSaveClicked();
            btnReset.Click += (s, e) => OnResetClicked();

            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(btnSave);
            buttons.Controls.Add(btnReset);

            AcceptButton = btnSave;
            CancelButton = btnCancel;

            Controls.Add(layout);
            Controls.Add(buttons);
        }

        private static TextBox AddTextRow(TableLayoutPanel layout, int row, string labelText, string value)
        {
            TextBox tb = new TextBox { Dock = DockStyle.Fill, Text = value ?? string.Empty };
            AddControlRow(layout, row, labelText, tb);
            return tb;
        }

        private static void AddControlRow(TableLayoutPanel layout, int row, string labelText, Control control)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label lbl = new Label
            {
                Text = labelText,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 7, 8, 7)
            };
            control.Margin = new Padding(3, 4, 3, 4);
            layout.Controls.Add(lbl, 0, row);
            layout.Controls.Add(control, 1, row);
        }

        private void OnResetClicked()
        {
            AddInConfig def = new AddInConfig();
            _txtParentAgency.Text = def.ParentAgencyName;
            _txtIssuerAgency.Text = def.IssuerAgencyName;
            _txtAgencyAbbr.Text = def.AgencyAbbreviation;
            _txtLocation.Text = def.LocationName;
            _txtSignerAuthority.Text = def.SignerAuthority;
            _txtSignerFullName.Text = def.SignerFullName;
            _cboFontScale.SelectedIndex = 0;
            _cboLineSpacing.SelectedIndex = 3;
            _chkClearFooter.Checked = true;
        }

        private void OnSaveClicked()
        {
            if (string.IsNullOrWhiteSpace(_txtIssuerAgency.Text))
            {
                MessageBox.Show("Vui lòng nhập tên cơ quan ban hành văn bản.", "Thiếu thông tin",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtIssuerAgency.Focus();
                return;
            }

            float spacing = 1.3f;
            if (_cboLineSpacing.SelectedItem != null)
            {
                float.TryParse(_cboLineSpacing.SelectedItem.ToString(), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out spacing);
            }

            AddInConfig updated = new AddInConfig
            {
                ParentAgencyName = _txtParentAgency.Text,
                IssuerAgencyName = _txtIssuerAgency.Text,
                AgencyAbbreviation = _txtAgencyAbbr.Text,
                LocationName = _txtLocation.Text,
                SignerAuthority = _txtSignerAuthority.Text,
                SignerFullName = _txtSignerFullName.Text,
                UseLargeFontScale = _cboFontScale.SelectedIndex == 0,
                BodyLineSpacing = spacing,
                ClearFooterPageNumbers = _chkClearFooter.Checked
            };
            updated.Save();

            ResultConfig = updated;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}

