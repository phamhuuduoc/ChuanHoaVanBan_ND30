using System;
using System.Drawing;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    internal sealed class InsertHeaderForm : Form
    {
        private readonly AddInConfig _config;
        private readonly ComboBox _cboDocType;
        private readonly TextBox _txtSymbol;
        private readonly TextBox _txtExcerpt;
        private readonly CheckBox _chkInsertTitleBlock;
        private readonly CheckBox _chkInsertAtTop;

        internal DocumentTypeItem SelectedDocType => _cboDocType.SelectedItem as DocumentTypeItem;
        internal string SymbolText => _txtSymbol.Text.Trim();
        internal string ExcerptText => _txtExcerpt.Text.Trim();
        internal bool InsertTitleBlock => _chkInsertTitleBlock.Checked;
        internal bool InsertAtTop => _chkInsertAtTop.Checked;

        internal InsertHeaderForm(AddInConfig config)
        {
            _config = config;

            Text = "Chèn Quốc hiệu, Tiêu ngữ & Tên loại (Phụ lục I & III NĐ 30)";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(540, 290);

            TableLayoutPanel layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                Padding = new Padding(14),
                AutoSize = true
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 165));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _cboDocType = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            foreach (DocumentTypeItem item in DocumentTypeCatalog.GetAll())
            {
                _cboDocType.Items.Add(item);
            }
            _cboDocType.SelectedIndex = 0;

            _txtSymbol = new TextBox { Dock = DockStyle.Fill };
            _txtExcerpt = new TextBox
            {
                Dock = DockStyle.Fill,
                Text = "Về việc ..."
            };

            _chkInsertTitleBlock = new CheckBox
            {
                Text = "Chèn kèm Tên loại & Trích yếu (hoặc V/v & Kính gửi đối với Công văn)",
                Checked = true,
                AutoSize = true,
                Margin = new Padding(3, 8, 3, 4)
            };

            _chkInsertAtTop = new CheckBox
            {
                Text = "Chèn tại đầu văn bản (bỏ tích để chèn tại vị trí con trỏ)",
                Checked = false,
                AutoSize = true,
                Margin = new Padding(3, 4, 3, 6)
            };

            AddRow(layout, 0, "Loại văn bản (PL III):", _cboDocType);
            AddRow(layout, 1, "Số, ký hiệu:", _txtSymbol);
            AddRow(layout, 2, "Trích yếu nội dung:", _txtExcerpt);

            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(_chkInsertTitleBlock, 0, 3);
            layout.SetColumnSpan(_chkInsertTitleBlock, 2);

            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(_chkInsertAtTop, 0, 4);
            layout.SetColumnSpan(_chkInsertAtTop, 2);

            _cboDocType.SelectedIndexChanged += (s, e) => UpdateSymbolPreview();
            _chkInsertTitleBlock.CheckedChanged += (s, e) =>
            {
                _txtExcerpt.Enabled = _chkInsertTitleBlock.Checked;
            };
            UpdateSymbolPreview();

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(14, 6, 14, 14),
                Height = 52
            };

            Button btnCancel = new Button { Text = "Hủy", Width = 90, Height = 30, DialogResult = DialogResult.Cancel };
            Button btnInsert = new Button { Text = "Chèn vào văn bản", Width = 140, Height = 30, DialogResult = DialogResult.OK };

            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(btnInsert);

            AcceptButton = btnInsert;
            CancelButton = btnCancel;

            Controls.Add(layout);
            Controls.Add(buttons);
        }

        private void UpdateSymbolPreview()
        {
            _txtSymbol.Text = DocumentTypeCatalog.BuildNumberSymbol(SelectedDocType, _config.AgencyAbbreviation);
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
    }
}

