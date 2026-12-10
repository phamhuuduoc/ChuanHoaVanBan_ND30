using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Cửa sổ Cấu hình tách biệt hoàn toàn theo từng chuẩn:
    /// - NĐ 30/2020/NĐ-CP: Dành riêng cho cán bộ, giáo viên, trường học, cơ quan hành chính.
    /// - Đảng 36-HD/VPTW: Dành riêng cho Chi bộ, Đảng ủy, tổ chức Đảng.
    /// </summary>
    internal sealed class SettingsForm : Form
    {
        private readonly Word.Application _app;
        private readonly AddInConfig _workingConfig;
        private readonly DocumentStandardMode _scopeMode;

        private bool IsPartyScope => _scopeMode == DocumentStandardMode.Dang36HD;

        // Tab 1: Đơn vị ban hành + Xem trước A4
        private ListView _lvProfiles;
        private TextBox _txtParent;
        private TextBox _txtIssuer;
        private TextBox _txtAbbr;
        private TextBox _txtLocation;
        private TextBox _txtAuthority;
        private TextBox _txtRole;
        private TextBox _txtSigner;
        private TextBox _txtAddress;
        private TextBox _txtPhone;
        private TextBox _txtEmail;
        private TextBox _txtWebsite;
        private Panel _previewPanel;
        private bool _isBindingFields;

        // Tab 2: Thông số NĐ 30 (chỉ hiện khi _scopeMode == NghiDinh30)
        private ComboBox _cboFontScale;
        private NumericUpDown _numTop;
        private NumericUpDown _numBottom;
        private NumericUpDown _numLeft;
        private NumericUpDown _numRight;
        private ComboBox _cboLineSpacing;
        private Label _lblMarginWarning;

        // Tab 2: Thông số Đảng 36-HD (chỉ hiện khi _scopeMode == Dang36HD)
        private ComboBox _cboPartyBodySize;
        private NumericUpDown _numPartyLineSpacing;
        private NumericUpDown _numPartyTop;
        private NumericUpDown _numPartyBottom;
        private NumericUpDown _numPartyLeft;
        private NumericUpDown _numPartyRight;
        private CheckBox _chkPartyMirrorMargins;
        private Label _lblPartyMarginWarning;

        // Tab 3: Chữ, Chính tả & Sao lưu
        private CheckBox _chkAutoLegacy;
        private CheckBox _chkAutoWhitespace;
        private CheckBox _chkClearFooter;
        private CheckBox _chkAutoAudit;
        private ListBox _lstIgnored;

        internal AddInConfig ResultConfig { get; private set; }

        internal SettingsForm(
            AddInConfig currentConfig,
            Word.Application app = null,
            DocumentStandardMode scopeMode = DocumentStandardMode.NghiDinh30)
        {
            _app = app;
            _scopeMode = scopeMode;
            _workingConfig = (currentConfig ?? new AddInConfig()).Clone();

            Text = IsPartyScope
                ? "Cấu hình Tổ chức Đảng & Thể thức 05-HD/VPTW (27/5/2026)"
                : "Cấu hình Đơn vị & Thể thức Nghị định 30 (Cán bộ / Giáo viên)";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(940, 650);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                IsPartyScope
                    ? "Cấu hình Tổ chức Đảng & Thể thức 05-HD/VPTW"
                    : "Cấu hình Đơn vị & Thể thức Nghị định 30/2020/NĐ-CP",
                IsPartyScope
                    ? "Dành riêng cho Chi bộ, Đảng ủy & tổ chức Đảng • Hướng dẫn 05-HD/VPTW ngày 27/5/2026"
                    : "Dành riêng cho cán bộ, giáo viên, trường học & cơ quan hành chính • Tách biệt hoàn toàn với văn bản Đảng");

            TabControl tabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Padding = new Point(12, 6)
            };

            TabPage tabUnits = new TabPage(IsPartyScope ? "Tổ chức Đảng (05-HD)" : "Đơn vị NĐ 30");
            TabPage tabFormat = new TabPage(IsPartyScope ? "Thông số Đảng 05-HD" : "Thông số NĐ 30");
            TabPage tabSpelling = new TabPage("Chữ, Chính tả & Sao lưu");

            BuildUnitsTab(tabUnits);
            BuildFormatTab(tabFormat);
            BuildSpellingTab(tabSpelling);

            tabs.TabPages.Add(tabUnits);
            tabs.TabPages.Add(tabFormat);
            tabs.TabPages.Add(tabSpelling);

            Panel footer = new Panel
            {
                Dock = DockStyle.Bottom,
                Width = ClientSize.Width,
                Height = 56,
                BackColor = Color.FromArgb(248, 250, 252),
                Padding = new Padding(14, 6, 14, 10)
            };

            PictureBox picBrandFooter = new PictureBox
            {
                Image = BrandingHelper.GetFullLogoBitmap(),
                SizeMode = PictureBoxSizeMode.Zoom,
                Location = new Point(14, 6),
                Size = new Size(64, 44)
            };
            Label lblBrandCredit = new Label
            {
                Text = $"Phát triển & Cá nhân hóa bởi {BrandingHelper.AuthorDisplayName}",
                Font = new Font("Segoe UI", 8.5f, FontStyle.Italic),
                ForeColor = Color.FromArgb(72, 90, 120),
                AutoSize = true,
                Location = new Point(84, 19)
            };

            Button btnCancel = new Button
            {
                Text = "Hủy",
                Width = 90,
                Height = 32,
                Location = new Point(ClientSize.Width - 104, 12),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                DialogResult = DialogResult.Cancel
            };
            Button btnSave = new Button
            {
                Text = "Lưu cài đặt",
                Width = 125,
                Height = 32,
                Location = new Point(ClientSize.Width - 237, 12),
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                BackColor = IsPartyScope ? Color.FromArgb(185, 28, 28) : Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnSave.Click += (s, e) => OnSaveClicked();

            footer.Controls.Add(picBrandFooter);
            footer.Controls.Add(lblBrandCredit);
            footer.Controls.Add(btnSave);
            footer.Controls.Add(btnCancel);

            AcceptButton = btnSave;
            CancelButton = btnCancel;

            Controls.Add(tabs);
            Controls.Add(footer);
            Controls.Add(banner);

            int activeIdx = IsPartyScope
                ? _workingConfig.ActivePartyProfileIndex
                : _workingConfig.ActiveGovProfileIndex;
            RefreshProfileList(activeIdx);
            LoadFormatAndSpellingFields();
        }

        private void BuildUnitsTab(TabPage page)
        {
            page.BackColor = Color.White;
            page.Padding = new Padding(10);

            Panel topBar = new Panel { Dock = DockStyle.Top, Height = 38 };
            Button btnAdd = new Button
            {
                Text = IsPartyScope ? "+ Thêm tổ chức Đảng" : "+ Thêm đơn vị",
                Location = new Point(0, 4),
                Size = new Size(145, 28)
            };
            Button btnUse = new Button
            {
                Text = IsPartyScope ? "Dùng tổ chức này" : "Dùng đơn vị này",
                Location = new Point(152, 4),
                Size = new Size(135, 28)
            };
            Button btnDelete = new Button
            {
                Text = IsPartyScope ? "Xóa tổ chức" : "Xóa đơn vị",
                Location = new Point(294, 4),
                Size = new Size(100, 28)
            };
            Button btnExtract = new Button
            {
                Text = "Lấy từ văn bản đang mở",
                Location = new Point(402, 4),
                Size = new Size(185, 28)
            };

            btnAdd.Click += (s, e) => OnAddProfile();
            btnUse.Click += (s, e) => OnSetActiveProfile();
            btnDelete.Click += (s, e) => OnDeleteProfile();
            btnExtract.Click += (s, e) => OnExtractFromOpenDoc();

            topBar.Controls.Add(btnAdd);
            topBar.Controls.Add(btnUse);
            topBar.Controls.Add(btnDelete);
            topBar.Controls.Add(btnExtract);

            _lvProfiles = new ListView
            {
                Dock = DockStyle.Top,
                Height = 120,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false
            };
            _lvProfiles.Columns.Add("#", 32);
            _lvProfiles.Columns.Add(IsPartyScope ? "Cấp ủy cấp trên" : "Cơ quan chủ quản", 180);
            _lvProfiles.Columns.Add(IsPartyScope ? "Tổ chức Đảng ban hành" : "Cơ quan / Trường học", 240);
            _lvProfiles.Columns.Add("Viết tắt", 95);
            _lvProfiles.Columns.Add("Người ký", 210);
            _lvProfiles.Columns.Add("Trạng thái", 110);
            _lvProfiles.SelectedIndexChanged += (s, e) => OnProfileSelectionChanged();

            Panel editorSplit = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 8, 0, 0) };

            Panel leftForm = new Panel { Dock = DockStyle.Left, Width = 575 };
            TableLayoutPanel tbl = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                ColumnCount = 4,
                AutoSize = true
            };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 128));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            if (IsPartyScope)
            {
                _txtParent = AddWideRow(tbl, 0, "Cấp ủy cấp trên:");
                _txtIssuer = AddWideRow(tbl, 1, "Tổ chức Đảng:");
                _txtAbbr = AddPair(tbl, 2, 0, "Viết tắt:");
                _txtLocation = AddPair(tbl, 2, 2, "Địa danh:");
                _txtAuthority = AddPair(tbl, 3, 0, "Quyền hạn ký:");
                _txtRole = AddPair(tbl, 3, 2, "Chức vụ Đảng:");
                _txtSigner = AddWideRow(tbl, 4, "Họ tên ký:");
                _txtAddress = AddWideRow(tbl, 5, "Địa chỉ (Ô 13):");
                _txtPhone = AddPair(tbl, 6, 0, "Điện thoại:");
                _txtEmail = AddPair(tbl, 6, 2, "Email (Ô 13):");
                _txtWebsite = AddWideRow(tbl, 7, "Website:");
            }
            else
            {
                _txtParent = AddWideRow(tbl, 0, "CQ chủ quản:");
                _txtIssuer = AddWideRow(tbl, 1, "CQ / Trường học:");
                _txtAbbr = AddPair(tbl, 2, 0, "Viết tắt:");
                _txtLocation = AddPair(tbl, 2, 2, "Địa danh:");
                _txtAuthority = AddPair(tbl, 3, 0, "Quyền hạn ký:");
                _txtRole = AddPair(tbl, 3, 2, "Chức vụ:");
                _txtSigner = AddWideRow(tbl, 4, "Họ tên ký:");
                _txtAddress = AddWideRow(tbl, 5, "Địa chỉ (Ô 13):");
                _txtPhone = AddPair(tbl, 6, 0, "Điện thoại:");
                _txtEmail = AddPair(tbl, 6, 2, "Email (Ô 13):");
                _txtWebsite = AddWideRow(tbl, 7, "Website:");
            }

            leftForm.Controls.Add(tbl);

            GroupBox grpPreview = new GroupBox
            {
                Text = IsPartyScope ? "XEM TRƯỚC TRANG A4 (ĐẢNG 05-HD)" : "XEM TRƯỚC TRANG A4 (NĐ 30)",
                Dock = DockStyle.Fill,
                Padding = new Padding(10)
            };
            _previewPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(236, 240, 246)
            };
            _previewPanel.Paint += OnPaintA4Preview;
            grpPreview.Controls.Add(_previewPanel);

            editorSplit.Controls.Add(grpPreview);
            editorSplit.Controls.Add(leftForm);

            page.Controls.Add(editorSplit);
            page.Controls.Add(_lvProfiles);
            page.Controls.Add(topBar);
        }

        private void BuildFormatTab(TabPage page)
        {
            page.BackColor = Color.White;
            page.Padding = new Padding(16);

            if (IsPartyScope)
            {
                BuildPartyFormatPanel(page);
            }
            else
            {
                BuildGovFormatPanel(page);
            }
        }

        private void BuildGovFormatPanel(TabPage page)
        {
            GroupBox grpGov = new GroupBox
            {
                Text = "Thông số chuẩn Nghị định 30/2020/NĐ-CP (Dành cho Cán bộ / Giáo viên / Cơ quan)",
                Dock = DockStyle.Top,
                Height = 290,
                Padding = new Padding(14, 10, 14, 10),
                ForeColor = Color.FromArgb(29, 78, 216),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };

            TableLayoutPanel tblGov = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                ColumnCount = 4,
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            tblGov.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 225));
            tblGov.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tblGov.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 175));
            tblGov.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            _cboFontScale = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
            _cboFontScale.Items.Add("Bộ 13/14 pt (Quốc hiệu 13, Nội dung 14)");
            _cboFontScale.Items.Add("Bộ 12/13 pt (Quốc hiệu 12, Nội dung 13)");

            _cboLineSpacing = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 110 };
            string[] spacings = { "1.0", "1.15", "1.2", "1.3", "1.4", "1.5" };
            foreach (string sp in spacings)
            {
                _cboLineSpacing.Items.Add(sp);
            }

            _numTop = CreateMarginBox(15, 30);
            _numBottom = CreateMarginBox(15, 30);
            _numLeft = CreateMarginBox(20, 40);
            _numRight = CreateMarginBox(10, 30);

            AddGridPair(tblGov, 0, 0, "Bộ cỡ chữ (Ghi chú 1 NĐ 30):", _cboFontScale);
            AddGridPair(tblGov, 0, 2, "Giãn dòng (1.0–1.5 lines):", _cboLineSpacing);
            AddGridPair(tblGov, 1, 0, "Lề trên (mm — chuẩn 20–25):", _numTop);
            AddGridPair(tblGov, 1, 2, "Lề dưới (mm — chuẩn 20–25):", _numBottom);
            AddGridPair(tblGov, 2, 0, "Lề trái (mm — chuẩn 30–35):", _numLeft);
            AddGridPair(tblGov, 2, 2, "Lề phải (mm — chuẩn 15–20):", _numRight);

            Panel govBottom = new Panel { Dock = DockStyle.Bottom, Height = 68 };
            _lblMarginWarning = new Label
            {
                ForeColor = Color.DarkRed,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(2, 6)
            };
            Button btnResetGov = new Button
            {
                Text = "Đặt lại mặc định NĐ 30 (20 / 20 / 30 / 15 mm)",
                Width = 330,
                Height = 30,
                Location = new Point(2, 32),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.Black
            };
            btnResetGov.Click += (s, e) =>
            {
                _cboFontScale.SelectedIndex = 0;
                _numTop.Value = 20;
                _numBottom.Value = 20;
                _numLeft.Value = 30;
                _numRight.Value = 15;
                _cboLineSpacing.SelectedItem = "1.3";
                ValidateMarginBounds();
            };
            govBottom.Controls.Add(_lblMarginWarning);
            govBottom.Controls.Add(btnResetGov);

            EventHandler onChanged = (s, e) => ValidateMarginBounds();
            _numTop.ValueChanged += onChanged;
            _numBottom.ValueChanged += onChanged;
            _numLeft.ValueChanged += onChanged;
            _numRight.ValueChanged += onChanged;

            grpGov.Controls.Add(tblGov);
            grpGov.Controls.Add(govBottom);
            page.Controls.Add(grpGov);
        }

        private void BuildPartyFormatPanel(TabPage page)
        {
            GroupBox grpParty = new GroupBox
            {
                Text = "Thông số chuẩn Văn bản của Đảng (Hướng dẫn 05-HD/VPTW - 27/5/2026)",
                Dock = DockStyle.Top,
                Height = 305,
                Padding = new Padding(14, 10, 14, 10),
                ForeColor = Color.FromArgb(185, 28, 28),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };

            TableLayoutPanel tblParty = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                ColumnCount = 4,
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            tblParty.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 225));
            tblParty.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tblParty.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 175));
            tblParty.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

            _cboPartyBodySize = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
            _cboPartyBodySize.Items.Add("14 pt (Khuyến nghị Hướng dẫn 05-HD/VPTW)");
            _cboPartyBodySize.Items.Add("15 pt (Văn bản cỡ lớn khối Đảng)");

            _numPartyLineSpacing = new NumericUpDown
            {
                Minimum = 18,
                Maximum = 22,
                DecimalPlaces = 0,
                Increment = 1m,
                Width = 90
            };

            _numPartyTop = CreateMarginBox(15, 30);
            _numPartyBottom = CreateMarginBox(15, 30);
            _numPartyLeft = CreateMarginBox(20, 40);
            _numPartyRight = CreateMarginBox(10, 30);

            _chkPartyMirrorMargins = new CheckBox
            {
                Text = "Bật lề đối xứng khi in 2 mặt (Mục IV.4.2 Hướng dẫn 05-HD/VPTW)",
                AutoSize = true,
                ForeColor = Color.Black,
                Margin = new Padding(2, 8, 2, 4)
            };

            AddGridPair(tblParty, 0, 0, "Cỡ chữ nội dung Đảng (14–15 pt):", _cboPartyBodySize);
            AddGridPair(tblParty, 0, 2, "Giãn dòng Exactly (18–22 pt):", _numPartyLineSpacing);
            AddGridPair(tblParty, 1, 0, "Lề trên Đảng (mm — 20–25):", _numPartyTop);
            AddGridPair(tblParty, 1, 2, "Lề dưới Đảng (mm — 20–25):", _numPartyBottom);
            AddGridPair(tblParty, 2, 0, "Lề trái Đảng (mm — 30–35):", _numPartyLeft);
            AddGridPair(tblParty, 2, 2, "Lề phải Đảng (mm — 15–20):", _numPartyRight);
            tblParty.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tblParty.Controls.Add(_chkPartyMirrorMargins, 0, 3);
            tblParty.SetColumnSpan(_chkPartyMirrorMargins, 4);

            Panel partyBottom = new Panel { Dock = DockStyle.Bottom, Height = 68 };
            _lblPartyMarginWarning = new Label
            {
                ForeColor = Color.DarkRed,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(2, 6)
            };
            Button btnResetParty = new Button
            {
                Text = "Đặt lại mặc định Đảng 05-HD (20 / 20 / 30 / 15 mm)",
                Width = 340,
                Height = 30,
                Location = new Point(2, 32),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.Black
            };
            btnResetParty.Click += (s, e) =>
            {
                _cboPartyBodySize.SelectedIndex = 0;
                _numPartyLineSpacing.Value = 18;
                _numPartyTop.Value = 20;
                _numPartyBottom.Value = 20;
                _numPartyLeft.Value = 30;
                _numPartyRight.Value = 15;
                _chkPartyMirrorMargins.Checked = false;
                ValidateMarginBounds();
            };
            partyBottom.Controls.Add(_lblPartyMarginWarning);
            partyBottom.Controls.Add(btnResetParty);

            EventHandler onChanged = (s, e) => ValidateMarginBounds();
            _numPartyTop.ValueChanged += onChanged;
            _numPartyBottom.ValueChanged += onChanged;
            _numPartyLeft.ValueChanged += onChanged;
            _numPartyRight.ValueChanged += onChanged;

            grpParty.Controls.Add(tblParty);
            grpParty.Controls.Add(partyBottom);
            page.Controls.Add(grpParty);
        }

        private void BuildSpellingTab(TabPage page)
        {
            page.BackColor = Color.White;
            page.Padding = new Padding(16);

            _chkAutoLegacy = new CheckBox
            {
                Text = "Tự động chuyển mã phông cũ (TCVN3 / VNI) sang Unicode khi bấm Chuẩn hóa toàn bộ",
                AutoSize = true,
                Location = new Point(16, 16)
            };
            _chkAutoWhitespace = new CheckBox
            {
                Text = "Tự động dọn khoảng trắng thừa & lỗi dấu câu khi bấm Chuẩn hóa toàn bộ",
                AutoSize = true,
                Location = new Point(16, 46)
            };
            _chkClearFooter = new CheckBox
            {
                Text = "Xóa trường số trang cũ ở lề dưới (Footer) khi đánh số trang chuẩn",
                AutoSize = true,
                Location = new Point(16, 76)
            };
            _chkAutoAudit = new CheckBox
            {
                Text = "Tự động mở rà soát thể thức ngay sau khi Chuẩn hóa toàn bộ",
                AutoSize = true,
                Location = new Point(16, 106)
            };

            GroupBox grpIgnore = new GroupBox
            {
                Text = "Từ điển bỏ qua khi kiểm tra chính tả (tên riêng, địa danh, thuật ngữ)",
                Location = new Point(16, 144),
                Size = new Size(520, 270)
            };
            _lstIgnored = new ListBox
            {
                Location = new Point(12, 24),
                Size = new Size(380, 230)
            };
            Button btnRemoveWord = new Button
            {
                Text = "Xóa từ chọn",
                Location = new Point(402, 24),
                Size = new Size(105, 30)
            };
            btnRemoveWord.Click += (s, e) =>
            {
                if (_lstIgnored.SelectedItem is string word)
                {
                    _workingConfig.IgnoredWords.Remove(word);
                    _lstIgnored.Items.Remove(word);
                }
            };
            grpIgnore.Controls.Add(_lstIgnored);
            grpIgnore.Controls.Add(btnRemoveWord);

            GroupBox grpBackup = new GroupBox
            {
                Text = "Sao lưu / Chia sẻ cấu hình sang máy khác",
                Location = new Point(550, 144),
                Size = new Size(305, 130)
            };
            Button btnExport = new Button { Text = "Xuất cấu hình (.xml)...", Location = new Point(16, 32), Size = new Size(270, 34) };
            Button btnImport = new Button { Text = "Nhập cấu hình (.xml)...", Location = new Point(16, 76), Size = new Size(270, 34) };

            btnExport.Click += (s, e) => OnExportConfig();
            btnImport.Click += (s, e) => OnImportConfig();

            grpBackup.Controls.Add(btnExport);
            grpBackup.Controls.Add(btnImport);

            page.Controls.Add(_chkAutoLegacy);
            page.Controls.Add(_chkAutoWhitespace);
            page.Controls.Add(_chkClearFooter);
            page.Controls.Add(_chkAutoAudit);
            page.Controls.Add(grpIgnore);
            page.Controls.Add(grpBackup);
        }

        private TextBox AddPair(TableLayoutPanel tbl, int row, int col, string label)
        {
            while (tbl.RowStyles.Count <= row)
            {
                tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            Label lbl = new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 4, 4) };
            TextBox tb = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(2, 3, 8, 3) };
            tb.TextChanged += (s, e) => OnEditorFieldChanged();
            tbl.Controls.Add(lbl, col, row);
            tbl.Controls.Add(tb, col + 1, row);
            return tb;
        }

        private TextBox AddWideRow(TableLayoutPanel tbl, int row, string label)
        {
            while (tbl.RowStyles.Count <= row)
            {
                tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            Label lbl = new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 4, 4) };
            TextBox tb = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(2, 3, 8, 3) };
            tb.TextChanged += (s, e) => OnEditorFieldChanged();
            tbl.Controls.Add(lbl, 0, row);
            tbl.Controls.Add(tb, 1, row);
            tbl.SetColumnSpan(tb, 3);
            return tb;
        }

        private static void AddGridPair(TableLayoutPanel tbl, int row, int col, string labelText, Control ctrl)
        {
            while (tbl.RowStyles.Count <= row)
            {
                tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            }
            Label lbl = new Label { Text = labelText, AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Color.Black, Margin = new Padding(0, 7, 6, 6) };
            ctrl.Margin = new Padding(2, 4, 12, 4);
            tbl.Controls.Add(lbl, col, row);
            tbl.Controls.Add(ctrl, col + 1, row);
        }

        private static NumericUpDown CreateMarginBox(decimal min, decimal max)
        {
            return new NumericUpDown
            {
                Minimum = min,
                Maximum = max,
                DecimalPlaces = 1,
                Increment = 1m,
                Width = 90
            };
        }

        private void RefreshProfileList(int selectGlobalIndex)
        {
            _lvProfiles.BeginUpdate();
            _lvProfiles.Items.Clear();

            int activeGlobalIdx = IsPartyScope
                ? _workingConfig.ActivePartyProfileIndex
                : _workingConfig.ActiveGovProfileIndex;

            int order = 0;
            ListViewItem itemToSelect = null;
            for (int i = 0; i < _workingConfig.Profiles.Count; i++)
            {
                AgencyProfile p = _workingConfig.Profiles[i];
                if (p.StandardMode != _scopeMode)
                {
                    continue;
                }

                order++;
                bool isActive = (i == activeGlobalIdx);
                ListViewItem lvi = new ListViewItem(order.ToString())
                {
                    Tag = i,
                    BackColor = isActive
                        ? (IsPartyScope ? Color.FromArgb(254, 242, 242) : Color.FromArgb(234, 244, 255))
                        : Color.White
                };
                lvi.SubItems.Add(p.ParentAgencyName);
                lvi.SubItems.Add(p.IssuerAgencyName);
                lvi.SubItems.Add(p.AgencyAbbreviation);
                string signerTitle = string.IsNullOrWhiteSpace(p.SignerRole)
                    ? p.SignerAuthority
                    : (string.IsNullOrWhiteSpace(p.SignerAuthority) ? p.SignerRole : $"{p.SignerAuthority} / {p.SignerRole}");
                string signerDesc = $"{signerTitle} - {p.SignerFullName}";
                lvi.SubItems.Add(signerDesc);
                lvi.SubItems.Add(isActive ? "Đang dùng" : string.Empty);
                _lvProfiles.Items.Add(lvi);

                if (i == selectGlobalIndex || (itemToSelect == null && isActive))
                {
                    itemToSelect = lvi;
                }
            }

            _lvProfiles.EndUpdate();

            if (itemToSelect == null && _lvProfiles.Items.Count > 0)
            {
                itemToSelect = _lvProfiles.Items[0];
            }
            if (itemToSelect != null)
            {
                itemToSelect.Selected = true;
            }
        }

        private int GetSelectedGlobalProfileIndex()
        {
            if (_lvProfiles.SelectedItems.Count == 0)
            {
                return IsPartyScope ? _workingConfig.ActivePartyProfileIndex : _workingConfig.ActiveGovProfileIndex;
            }
            return (int)_lvProfiles.SelectedItems[0].Tag;
        }

        private void OnProfileSelectionChanged()
        {
            if (_lvProfiles.SelectedItems.Count == 0)
            {
                return;
            }

            int idx = (int)_lvProfiles.SelectedItems[0].Tag;
            AgencyProfile p = _workingConfig.Profiles[idx];

            _isBindingFields = true;
            _txtParent.Text = p.ParentAgencyName;
            _txtIssuer.Text = p.IssuerAgencyName;
            _txtAbbr.Text = p.AgencyAbbreviation;
            _txtLocation.Text = p.LocationName;
            _txtAuthority.Text = p.SignerAuthority;
            if (_txtRole != null)
            {
                _txtRole.Text = p.SignerRole;
            }
            _txtSigner.Text = p.SignerFullName;
            _txtAddress.Text = p.Address;
            _txtPhone.Text = p.Phone;
            _txtEmail.Text = p.Email;
            _txtWebsite.Text = p.Website;
            _isBindingFields = false;

            _previewPanel.Invalidate();
        }

        private void OnEditorFieldChanged()
        {
            if (_isBindingFields || _lvProfiles.SelectedItems.Count == 0)
            {
                return;
            }

            int idx = GetSelectedGlobalProfileIndex();
            AgencyProfile p = _workingConfig.Profiles[idx];
            p.StandardMode = _scopeMode;
            p.ParentAgencyName = _txtParent.Text;
            p.IssuerAgencyName = _txtIssuer.Text;
            p.AgencyAbbreviation = _txtAbbr.Text;
            p.LocationName = _txtLocation.Text;
            p.SignerAuthority = _txtAuthority.Text;
            if (_txtRole != null)
            {
                p.SignerRole = _txtRole.Text;
            }
            p.SignerFullName = _txtSigner.Text;
            p.Address = _txtAddress.Text;
            p.Phone = _txtPhone.Text;
            p.Email = _txtEmail.Text;
            p.Website = _txtWebsite.Text;

            ListViewItem item = _lvProfiles.SelectedItems[0];
            item.SubItems[1].Text = p.ParentAgencyName;
            item.SubItems[2].Text = p.IssuerAgencyName;
            item.SubItems[3].Text = p.AgencyAbbreviation;
            string signerTitle = string.IsNullOrWhiteSpace(p.SignerRole)
                ? p.SignerAuthority
                : (string.IsNullOrWhiteSpace(p.SignerAuthority) ? p.SignerRole : $"{p.SignerAuthority} / {p.SignerRole}");
            item.SubItems[4].Text = $"{signerTitle} - {p.SignerFullName}";

            _previewPanel.Invalidate();
        }

        private void OnAddProfile()
        {
            if (_workingConfig.Profiles.Count >= AddInConfig.MaxProfiles)
            {
                MessageBox.Show($"Tổng danh sách cấu hình hỗ trợ tối đa {AddInConfig.MaxProfiles} hồ sơ.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            AgencyProfile seed = _workingConfig.GetActiveProfile(_scopeMode);
            AgencyProfile created = new AgencyProfile
            {
                StandardMode = _scopeMode,
                ParentAgencyName = seed.ParentAgencyName,
                IssuerAgencyName = IsPartyScope ? "CHI BỘ / ĐẢNG ỦY MỚI" : "ĐƠN VỊ / TRƯỜNG HỌC MỚI",
                AgencyAbbreviation = IsPartyScope ? "CB" : "DVM",
                LocationName = seed.LocationName,
                SignerAuthority = IsPartyScope ? "T/M CHI BỘ" : "HIỆU TRƯỞNG",
                SignerRole = IsPartyScope ? "BÍ THƯ" : string.Empty,
                SignerFullName = "Họ và tên"
            };
            _workingConfig.Profiles.Add(created);
            RefreshProfileList(_workingConfig.Profiles.Count - 1);
        }

        private void OnSetActiveProfile()
        {
            int idx = GetSelectedGlobalProfileIndex();
            _workingConfig.SetActiveProfileForMode(_scopeMode, idx);
            RefreshProfileList(idx);
        }

        private void OnDeleteProfile()
        {
            if (_lvProfiles.SelectedItems.Count == 0)
            {
                return;
            }

            if (_lvProfiles.Items.Count <= 1)
            {
                string label = IsPartyScope ? "Tổ chức Đảng (05-HD)" : "Đơn vị NĐ 30";
                MessageBox.Show($"Phải giữ lại ít nhất 1 mục trong danh sách {label}.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int idx = GetSelectedGlobalProfileIndex();
            string name = _workingConfig.Profiles[idx].IssuerAgencyName;
            if (MessageBox.Show($"Xác nhận xóa \"{name}\"?", "Xác nhận xóa",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            _workingConfig.Profiles.RemoveAt(idx);
            _workingConfig.Normalize();
            int nextIdx = IsPartyScope
                ? _workingConfig.ActivePartyProfileIndex
                : _workingConfig.ActiveGovProfileIndex;
            RefreshProfileList(nextIdx);
        }

        private void OnExtractFromOpenDoc()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                MessageBox.Show("Chưa có văn bản Word nào đang mở để trích xuất.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            AgencyProfile extracted = DocumentStandardizer.ExtractAgencyInfoFromDocument(_app.ActiveDocument);
            if (extracted == null)
            {
                MessageBox.Show("Không tìm thấy bảng Quốc hiệu NĐ 30 hoặc Tiêu đề Đảng 05-HD trong văn bản đang mở.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            if (extracted.StandardMode != _scopeMode)
            {
                string expected = IsPartyScope ? "văn bản Đảng (05-HD/VPTW)" : "văn bản hành chính (NĐ 30)";
                string actual = extracted.StandardMode == DocumentStandardMode.Dang36HD ? "Đảng 05-HD" : "NĐ 30";
                MessageBox.Show(
                    $"Văn bản đang mở thuộc chuẩn {actual}, không cùng loại với cửa sổ cấu hình {expected}.",
                    "Không đúng loại văn bản",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            _isBindingFields = true;
            _txtParent.Text = extracted.ParentAgencyName;
            _txtIssuer.Text = extracted.IssuerAgencyName;
            _txtAbbr.Text = extracted.AgencyAbbreviation;
            _txtLocation.Text = extracted.LocationName;
            _txtAuthority.Text = extracted.SignerAuthority;
            if (_txtRole != null)
            {
                _txtRole.Text = extracted.SignerRole;
            }
            _txtSigner.Text = extracted.SignerFullName;
            _isBindingFields = false;
            OnEditorFieldChanged();

            MessageBox.Show("Đã lấy thông tin đơn vị từ văn bản đang mở!", "Thành công",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OnPaintA4Preview(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_previewPanel.BackColor);

            int pageW = Math.Min(_previewPanel.Width - 24, 210);
            int pageH = (int)(pageW * 1.414f);
            if (pageH > _previewPanel.Height - 16)
            {
                pageH = _previewPanel.Height - 16;
                pageW = (int)(pageH / 1.414f);
            }
            int x = (_previewPanel.Width - pageW) / 2;
            int y = (_previewPanel.Height - pageH) / 2;

            g.FillRectangle(Brushes.Silver, x + 3, y + 3, pageW, pageH);
            g.FillRectangle(Brushes.White, x, y, pageW, pageH);
            g.DrawRectangle(Pens.LightGray, x, y, pageW, pageH);

            using (Font fTiny = new Font("Times New Roman", 6.2f, FontStyle.Regular))
            using (Font fBold = new Font("Times New Roman", 6.2f, FontStyle.Bold))
            using (Font fItalic = new Font("Times New Roman", 6.0f, FontStyle.Italic))
            using (Brush hl = new SolidBrush(Color.FromArgb(255, 248, 200)))
            {
                StringFormat center = new StringFormat { Alignment = StringAlignment.Center };
                int leftColW = (int)(pageW * 0.43f);
                int rightColX = x + leftColW;
                int rightColW = pageW - leftColW - 6;

                g.FillRectangle(hl, x + 6, y + 12, leftColW - 4, 34);
                g.DrawString((_txtParent.Text ?? string.Empty).ToUpperInvariant(), fTiny, Brushes.Black, new RectangleF(x + 6, y + 13, leftColW - 4, 10), center);
                g.DrawString((_txtIssuer.Text ?? string.Empty).ToUpperInvariant(), fBold, Brushes.Black, new RectangleF(x + 6, y + 22, leftColW - 4, 14), center);
                if (IsPartyScope)
                {
                    g.DrawString("*", fBold, Brushes.Black, new RectangleF(x + 6, y + 32, leftColW - 4, 10), center);
                    g.DrawString($"Số ...-CV/{_txtAbbr.Text}", fTiny, Brushes.Black, new RectangleF(x + 6, y + 40, leftColW - 4, 10), center);

                    g.DrawString("ĐẢNG CỘNG SẢN VIỆT NAM", fBold, Brushes.Black, new RectangleF(rightColX, y + 14, rightColW, 10), center);
                    g.DrawLine(Pens.Black, rightColX + 12, y + 26, rightColX + rightColW - 12, y + 26);
                }
                else
                {
                    g.DrawLine(Pens.Black, x + 22, y + 36, x + leftColW - 18, y + 36);
                    g.DrawString($"Số: .../BC-{_txtAbbr.Text}", fTiny, Brushes.Black, new RectangleF(x + 6, y + 38, leftColW - 4, 10), center);

                    g.DrawString("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", fBold, Brushes.Black, new RectangleF(rightColX, y + 13, rightColW, 10), center);
                    g.DrawString("Độc lập - Tự do - Hạnh phúc", fBold, Brushes.Black, new RectangleF(rightColX, y + 22, rightColW, 10), center);
                    g.DrawLine(Pens.Black, rightColX + 18, y + 33, rightColX + rightColW - 18, y + 33);
                }

                g.FillRectangle(hl, rightColX + 8, y + 37, rightColW - 16, 10);
                g.DrawString($"{_txtLocation.Text}, ngày ... tháng ... năm ...", fItalic, Brushes.Black, new RectangleF(rightColX, y + 38, rightColW, 10), center);

                g.DrawString(IsPartyScope ? "THÔNG BÁO" : "THÔNG BÁO / BÁO CÁO", fBold, Brushes.Black, new RectangleF(x + 12, y + 58, pageW - 24, 10), center);
                g.DrawString(IsPartyScope ? "về việc triển khai nhiệm vụ" : "Về việc triển khai nhiệm vụ", fBold, Brushes.Black, new RectangleF(x + 12, y + 67, pageW - 24, 10), center);
                if (IsPartyScope)
                {
                    g.DrawString("-----", fBold, Brushes.Black, new RectangleF(x + 12, y + 75, pageW - 24, 10), center);
                }
                else
                {
                    g.DrawLine(Pens.Black, x + pageW / 2 - 20, y + 78, x + pageW / 2 + 20, y + 78);
                }

                for (int line = 0; line < 7; line++)
                {
                    int ly = y + 90 + line * 10;
                    int indent = line == 0 || line == 4 ? 12 : 0;
                    g.DrawLine(Pens.LightGray, x + 16 + indent, ly, x + pageW - 14, ly);
                }

                using (Font fUnderline = new Font("Times New Roman", 6.2f, FontStyle.Underline))
                {
                    g.DrawString("Nơi nhận:", IsPartyScope ? fUnderline : fItalic, Brushes.Black, new RectangleF(x + 14, y + pageH - 64, leftColW, 10));
                    g.DrawString(IsPartyScope ? "- Như trên;\n- Lưu ... ." : "- Như trên;\n- Lưu: VT.", fTiny, Brushes.Black, new RectangleF(x + 14, y + pageH - 54, leftColW, 24));
                }
                g.FillRectangle(hl, rightColX + 10, y + pageH - 64, rightColW - 20, 42);
                g.DrawString((_txtAuthority.Text ?? string.Empty).ToUpperInvariant(), fBold, Brushes.Black, new RectangleF(rightColX, y + pageH - 62, rightColW, 10), center);
                if (_txtRole != null && !string.IsNullOrWhiteSpace(_txtRole.Text))
                {
                    g.DrawString(_txtRole.Text.ToUpperInvariant(), IsPartyScope ? fTiny : fBold, Brushes.Black, new RectangleF(rightColX, y + pageH - 53, rightColW, 10), center);
                }
                g.DrawString(_txtSigner.Text ?? string.Empty, fBold, Brushes.Black, new RectangleF(rightColX, y + pageH - 34, rightColW, 10), center);

                if (!string.IsNullOrWhiteSpace(_txtAddress.Text) || !string.IsNullOrWhiteSpace(_txtPhone.Text))
                {
                    g.DrawLine(Pens.Gray, x + 12, y + pageH - 18, x + pageW - 12, y + pageH - 18);
                    g.DrawString($"{_txtAddress.Text} {_txtPhone.Text}", fTiny, Brushes.DimGray, new RectangleF(x + 10, y + pageH - 15, pageW - 20, 10), center);
                }
            }
        }

        private void LoadFormatAndSpellingFields()
        {
            if (IsPartyScope)
            {
                _cboPartyBodySize.SelectedIndex = Math.Abs(_workingConfig.PartyBodyFontSize - 15f) < 0.1f ? 1 : 0;
                decimal partySp = (decimal)Math.Round(_workingConfig.PartyLineSpacingPt);
                _numPartyLineSpacing.Value = Math.Max(18, Math.Min(22, partySp));
                _numPartyTop.Value = (decimal)_workingConfig.PartyTopMarginMm;
                _numPartyBottom.Value = (decimal)_workingConfig.PartyBottomMarginMm;
                _numPartyLeft.Value = (decimal)_workingConfig.PartyLeftMarginMm;
                _numPartyRight.Value = (decimal)_workingConfig.PartyRightMarginMm;
                _chkPartyMirrorMargins.Checked = _workingConfig.PartyMirrorMargins;
            }
            else
            {
                _cboFontScale.SelectedIndex = _workingConfig.UseLargeFontScale ? 0 : 1;
                _numTop.Value = (decimal)_workingConfig.TopMarginMm;
                _numBottom.Value = (decimal)_workingConfig.BottomMarginMm;
                _numLeft.Value = (decimal)_workingConfig.LeftMarginMm;
                _numRight.Value = (decimal)_workingConfig.RightMarginMm;

                string sp = _workingConfig.BodyLineSpacing.ToString("0.##", CultureInfo.InvariantCulture);
                int spIdx = _cboLineSpacing.Items.IndexOf(sp);
                _cboLineSpacing.SelectedIndex = spIdx >= 0 ? spIdx : 3;
            }

            _chkAutoLegacy.Checked = _workingConfig.AutoConvertLegacyFontsOnStandardize;
            _chkAutoWhitespace.Checked = _workingConfig.AutoFixWhitespaceOnStandardize;
            _chkClearFooter.Checked = _workingConfig.ClearFooterPageNumbers;
            _chkAutoAudit.Checked = _workingConfig.RunAuditAfterStandardize;

            _lstIgnored.Items.Clear();
            foreach (string w in _workingConfig.IgnoredWords)
            {
                _lstIgnored.Items.Add(w);
            }

            ValidateMarginBounds();
        }

        private bool ValidateMarginBounds()
        {
            if (IsPartyScope)
            {
                bool validParty = _numPartyTop.Value >= 20 && _numPartyTop.Value <= 25 &&
                                  _numPartyBottom.Value >= 20 && _numPartyBottom.Value <= 25 &&
                                  _numPartyLeft.Value >= 30 && _numPartyLeft.Value <= 35 &&
                                  _numPartyRight.Value >= 15 && _numPartyRight.Value <= 20;

                _lblPartyMarginWarning.Text = validParty
                    ? "✓ Lề Đảng 05-HD hợp lệ (chuẩn 20/20/30/15 mm; trong biên 20–25 / 20–25 / 30–35 / 15–20 mm)."
                    : "⚠ Lề Đảng ngoài chuẩn 05-HD/VPTW (Trên/Dưới 20–25, Trái 30–35, Phải 15–20 mm).";
                _lblPartyMarginWarning.ForeColor = validParty ? Color.FromArgb(24, 128, 56) : Color.DarkRed;
                return validParty;
            }
            else
            {
                bool validGov = _numTop.Value >= 20 && _numTop.Value <= 25 &&
                                _numBottom.Value >= 20 && _numBottom.Value <= 25 &&
                                _numLeft.Value >= 30 && _numLeft.Value <= 35 &&
                                _numRight.Value >= 15 && _numRight.Value <= 20;

                _lblMarginWarning.Text = validGov
                    ? "✓ Lề NĐ 30 hợp lệ (Trên/Dưới 20–25mm, Trái 30–35mm, Phải 15–20mm)."
                    : "⚠ Lề NĐ 30 ngoài chuẩn (20–25 / 20–25 / 30–35 / 15–20 mm).";
                _lblMarginWarning.ForeColor = validGov ? Color.FromArgb(24, 128, 56) : Color.DarkRed;
                return validGov;
            }
        }

        private void OnExportConfig()
        {
            using (SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Cấu hình ADD-in TTVB (*.xml)|*.xml",
                FileName = IsPartyScope ? "CauHinh_Dang_05HD.xml" : "CauHinh_ND30.xml"
            })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    ApplyControlsToWorkingConfig();
                    _workingConfig.SaveToFile(sfd.FileName);
                    MessageBox.Show("Đã xuất file cấu hình thành công!", "Thông báo",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void OnImportConfig()
        {
            using (OpenFileDialog ofd = new OpenFileDialog
            {
                Filter = "Cấu hình ADD-in TTVB (*.xml)|*.xml"
            })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    AddInConfig imported = AddInConfig.LoadFromFile(ofd.FileName);
                    _workingConfig.Profiles = imported.Profiles;
                    _workingConfig.ActiveProfileIndex = imported.ActiveProfileIndex;
                    _workingConfig.ActiveGovProfileIndex = imported.ActiveGovProfileIndex;
                    _workingConfig.ActivePartyProfileIndex = imported.ActivePartyProfileIndex;
                    _workingConfig.UseLargeFontScale = imported.UseLargeFontScale;
                    _workingConfig.PartyBodyFontSize = imported.PartyBodyFontSize;
                    _workingConfig.PartyLineSpacingPt = imported.PartyLineSpacingPt;
                    _workingConfig.TopMarginMm = imported.TopMarginMm;
                    _workingConfig.BottomMarginMm = imported.BottomMarginMm;
                    _workingConfig.LeftMarginMm = imported.LeftMarginMm;
                    _workingConfig.RightMarginMm = imported.RightMarginMm;
                    _workingConfig.PartyTopMarginMm = imported.PartyTopMarginMm;
                    _workingConfig.PartyBottomMarginMm = imported.PartyBottomMarginMm;
                    _workingConfig.PartyLeftMarginMm = imported.PartyLeftMarginMm;
                    _workingConfig.PartyRightMarginMm = imported.PartyRightMarginMm;
                    _workingConfig.PartyMirrorMargins = imported.PartyMirrorMargins;
                    _workingConfig.MirrorMargins = imported.MirrorMargins;
                    _workingConfig.BodyLineSpacing = imported.BodyLineSpacing;
                    _workingConfig.ClearFooterPageNumbers = imported.ClearFooterPageNumbers;
                    _workingConfig.AutoConvertLegacyFontsOnStandardize = imported.AutoConvertLegacyFontsOnStandardize;
                    _workingConfig.AutoFixWhitespaceOnStandardize = imported.AutoFixWhitespaceOnStandardize;
                    _workingConfig.RunAuditAfterStandardize = imported.RunAuditAfterStandardize;
                    _workingConfig.IgnoredWords = imported.IgnoredWords;
                    _workingConfig.TeacherSignature = imported.TeacherSignature;

                    int idx = IsPartyScope
                        ? _workingConfig.ActivePartyProfileIndex
                        : _workingConfig.ActiveGovProfileIndex;
                    RefreshProfileList(idx);
                    LoadFormatAndSpellingFields();
                    MessageBox.Show("Đã nhập cấu hình từ file!", "Thông báo",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void ApplyControlsToWorkingConfig()
        {
            if (IsPartyScope)
            {
                _workingConfig.PartyBodyFontSize = _cboPartyBodySize.SelectedIndex == 1 ? 15f : 14f;
                _workingConfig.PartyLineSpacingPt = (float)_numPartyLineSpacing.Value;
                _workingConfig.PartyTopMarginMm = (float)_numPartyTop.Value;
                _workingConfig.PartyBottomMarginMm = (float)_numPartyBottom.Value;
                _workingConfig.PartyLeftMarginMm = (float)_numPartyLeft.Value;
                _workingConfig.PartyRightMarginMm = (float)_numPartyRight.Value;
                _workingConfig.PartyMirrorMargins = _chkPartyMirrorMargins.Checked;
                _workingConfig.MirrorMargins = _chkPartyMirrorMargins.Checked;
            }
            else
            {
                _workingConfig.UseLargeFontScale = _cboFontScale.SelectedIndex == 0;
                _workingConfig.TopMarginMm = (float)_numTop.Value;
                _workingConfig.BottomMarginMm = (float)_numBottom.Value;
                _workingConfig.LeftMarginMm = (float)_numLeft.Value;
                _workingConfig.RightMarginMm = (float)_numRight.Value;

                if (_cboLineSpacing.SelectedItem != null &&
                    float.TryParse(_cboLineSpacing.SelectedItem.ToString(), NumberStyles.Float,
                        CultureInfo.InvariantCulture, out float sp))
                {
                    _workingConfig.BodyLineSpacing = sp;
                }
            }

            _workingConfig.AutoConvertLegacyFontsOnStandardize = _chkAutoLegacy.Checked;
            _workingConfig.AutoFixWhitespaceOnStandardize = _chkAutoWhitespace.Checked;
            _workingConfig.ClearFooterPageNumbers = _chkClearFooter.Checked;
            _workingConfig.RunAuditAfterStandardize = _chkAutoAudit.Checked;
        }

        private void OnSaveClicked()
        {
            if (!ValidateMarginBounds())
            {
                string stdLabel = IsPartyScope ? "Hướng dẫn 05-HD/VPTW" : "Nghị định 30/2020/NĐ-CP";
                MessageBox.Show($"Lề trang đang nằm ngoài khoảng quy định của {stdLabel}. Vui lòng chỉnh lại hoặc nhấn Đặt lại mặc định.",
                    "Sai quy định lề trang", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            foreach (AgencyProfile p in _workingConfig.Profiles)
            {
                if (p.StandardMode == _scopeMode && string.IsNullOrWhiteSpace(p.IssuerAgencyName))
                {
                    MessageBox.Show("Tên cơ quan / tổ chức ban hành không được để trống.", "Thiếu thông tin",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            ApplyControlsToWorkingConfig();
            _workingConfig.Save();
            ResultConfig = _workingConfig;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
