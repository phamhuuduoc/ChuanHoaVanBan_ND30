using System;
using System.Drawing;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    internal sealed class InsertHeaderForm : Form
    {
        private readonly AddInConfig _config;
        private readonly DocumentStandardMode _mode;
        private readonly ComboBox _cboMode;
        private readonly ComboBox _cboDocType;
        private readonly TextBox _txtSymbol;
        private readonly TextBox _txtExcerpt;
        private readonly CheckBox _chkInsertTitleBlock;
        private readonly CheckBox _chkInsertAtTop;
        private readonly CheckBox _chkContactFooter;

        internal TemplateInsertMode SelectedMode
        {
            get
            {
                switch (_cboMode.SelectedIndex)
                {
                    case 1: return TemplateInsertMode.FullStandardTemplate;
                    case 2: return TemplateInsertMode.AppendixTemplate;
                    case 3: return TemplateInsertMode.CopyPaperTemplate;
                    default: return TemplateInsertMode.HeaderOnly;
                }
            }
        }

        internal DocumentTypeItem SelectedDocType => _cboDocType.SelectedItem as DocumentTypeItem;
        internal string SymbolText => _txtSymbol.Text.Trim();
        internal string ExcerptText => _txtExcerpt.Text.Trim();
        internal bool InsertTitleBlock => _chkInsertTitleBlock.Checked;
        internal bool InsertAtTop => _chkInsertAtTop.Checked;
        internal bool InsertContactFooter => _chkContactFooter.Checked;

        internal InsertHeaderForm(AddInConfig config, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            _config = config;
            _mode = mode;

            bool isParty = _mode == DocumentStandardMode.Dang36HD;
            AgencyProfile ap = config.GetActiveProfile(_mode);

            Text = isParty
                ? "Chèn Tiêu đề & Tạo văn bản mẫu Đảng (05-HD/VPTW)"
                : "Chèn Quốc hiệu & Tạo văn bản mẫu (Phụ lục I & III NĐ 30)";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(585, 415);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                isParty
                    ? "Tạo phần đầu & Biểu mẫu văn bản Đảng (05-HD/VPTW)"
                    : "Tạo phần đầu & Biểu mẫu Nghị định 30/2020/NĐ-CP",
                $"Chuẩn: {(isParty ? "Đảng (05-HD/VPTW - 27/5/2026)" : "Chính quyền (NĐ 30)")} • Đơn vị: {ap.IssuerAgencyName} ({ap.AgencyAbbreviation})");

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                Padding = new Padding(14),
                BackColor = Color.White
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 175));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _cboMode = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            if (isParty)
            {
                _cboMode.Items.Add("Chỉ chèn phần đầu (ĐẢNG CỘNG SẢN VIỆT NAM, Số & Tên loại)");
                _cboMode.Items.Add("Tạo khung văn bản Đảng hoàn chỉnh (05-HD/VPTW)");
                _cboMode.Items.Add("Chèn khung Phụ lục văn bản Đảng");
                _cboMode.Items.Add("Chèn khung Bản sao văn bản (Mẫu dấu Phụ lục 3 - 05-HD/VPTW)");
            }
            else
            {
                _cboMode.Items.Add("Chỉ chèn phần đầu (Quốc hiệu, Số/Ngày & Tên loại)");
                _cboMode.Items.Add("Tạo khung văn bản hoàn chỉnh theo Mẫu Phụ lục III");
                _cboMode.Items.Add("Chèn khung Phụ lục văn bản (Mẫu 2.1)");
                _cboMode.Items.Add("Chèn khung Bản sao giấy (SAO Y / TRÍCH SAO / SAO LỤC - Mẫu 3.1)");
            }
            _cboMode.SelectedIndex = 0;

            _cboDocType = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            if (isParty)
            {
                foreach (DocumentTypeItem item in PartyDocumentCatalog.GetAll())
                {
                    _cboDocType.Items.Add(item);
                }
                _cboDocType.Items.Add(new DocumentTypeItem("Bản sao y bản chính", "BS"));
                _cboDocType.Items.Add(new DocumentTypeItem("Bản trích sao", "BS"));
                _cboDocType.Items.Add(new DocumentTypeItem("Bản sao lục", "BS"));
            }
            else
            {
                foreach (DocumentTypeItem item in DocumentTypeCatalog.GetAll())
                {
                    _cboDocType.Items.Add(item);
                }
                _cboDocType.Items.Add(new DocumentTypeItem("Bản sao y", "SY"));
                _cboDocType.Items.Add(new DocumentTypeItem("Bản trích sao", "TrS"));
                _cboDocType.Items.Add(new DocumentTypeItem("Bản sao lục", "SL"));
            }
            _cboDocType.SelectedIndex = 0;

            _txtSymbol = new TextBox { Dock = DockStyle.Fill };
            _txtExcerpt = new TextBox
            {
                Dock = DockStyle.Fill,
                Text = isParty ? "về việc ..." : "Về việc ..."
            };

            _chkInsertTitleBlock = new CheckBox
            {
                Text = "Chèn kèm Tên loại & Trích yếu (hoặc Kính gửi đối với Công văn)",
                Checked = true,
                AutoSize = true,
                Margin = new Padding(3, 8, 3, 3)
            };

            _chkInsertAtTop = new CheckBox
            {
                Text = "Chèn tại đầu văn bản (bỏ tích để chèn tại vị trí con trỏ)",
                Checked = false,
                AutoSize = true,
                Margin = new Padding(3, 3, 3, 3)
            };

            bool hasContact = !string.IsNullOrWhiteSpace(ap.Address) ||
                              !string.IsNullOrWhiteSpace(ap.Phone) ||
                              !string.IsNullOrWhiteSpace(ap.Email) ||
                              !string.IsNullOrWhiteSpace(ap.Website);

            _chkContactFooter = new CheckBox
            {
                Text = "Chèn kèm thông tin liên hệ ở chân trang 1",
                Checked = hasContact,
                Enabled = hasContact,
                AutoSize = true,
                Margin = new Padding(3, 3, 3, 6)
            };

            AddRow(layout, 0, "Chế độ chèn mẫu:", _cboMode);
            AddRow(layout, 1, isParty ? "Loại văn bản Đảng:" : "Loại văn bản (PL III):", _cboDocType);
            AddRow(layout, 2, "Số, ký hiệu:", _txtSymbol);
            AddRow(layout, 3, "Trích yếu / Tiêu đề:", _txtExcerpt);

            AddSpanRow(layout, 4, _chkInsertTitleBlock);
            AddSpanRow(layout, 5, _chkInsertAtTop);
            AddSpanRow(layout, 6, _chkContactFooter);

            _cboDocType.SelectedIndexChanged += (s, e) => UpdateSymbolPreview();
            _cboMode.SelectedIndexChanged += (s, e) => OnModeChanged();
            _chkInsertTitleBlock.CheckedChanged += (s, e) =>
            {
                _txtExcerpt.Enabled = _chkInsertTitleBlock.Checked || SelectedMode == TemplateInsertMode.AppendixTemplate;
            };
            UpdateSymbolPreview();

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(14, 6, 14, 14),
                Height = 52,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            Button btnCancel = new Button { Text = "Hủy", Width = 90, Height = 32, DialogResult = DialogResult.Cancel };
            Button btnInsert = new Button
            {
                Text = "Chèn vào văn bản",
                Width = 145,
                Height = 32,
                BackColor = Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                DialogResult = DialogResult.OK
            };

            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(btnInsert);

            AcceptButton = btnInsert;
            CancelButton = btnCancel;

            Controls.Add(layout);
            Controls.Add(buttons);
            Controls.Add(banner);
        }

        private void OnModeChanged()
        {
            TemplateInsertMode mode = SelectedMode;
            bool isHeaderOrFull = mode == TemplateInsertMode.HeaderOnly || mode == TemplateInsertMode.FullStandardTemplate;
            _chkInsertTitleBlock.Enabled = isHeaderOrFull;
            if (mode == TemplateInsertMode.FullStandardTemplate)
            {
                _chkInsertTitleBlock.Checked = true;
            }
            _txtExcerpt.Enabled = mode == TemplateInsertMode.AppendixTemplate || _chkInsertTitleBlock.Checked;
        }

        private void UpdateSymbolPreview()
        {
            AgencyProfile ap = _config.GetActiveProfile(_mode);
            _txtSymbol.Text = _mode == DocumentStandardMode.Dang36HD
                ? PartyDocumentCatalog.BuildNumberSymbol(SelectedDocType, ap.AgencyAbbreviation)
                : DocumentTypeCatalog.BuildNumberSymbol(SelectedDocType, ap.AgencyAbbreviation);
        }

        private static void AddRow(TableLayoutPanel layout, int row, string labelText, Control control)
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

        private static void AddSpanRow(TableLayoutPanel layout, int row, Control ctrl)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(ctrl, 0, row);
            layout.SetColumnSpan(ctrl, 2);
        }
    }
}
