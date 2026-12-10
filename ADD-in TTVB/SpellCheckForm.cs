using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    internal sealed class SpellCheckForm : Form
    {
        private readonly Word.Application _app;
        private readonly AddInConfig _config;
        internal DocumentStandardMode StandardMode { get; }
        private readonly ListView _listView;
        private readonly Label _lblSummary;
        private readonly ComboBox _cboFilter;
        private readonly TextBox _txtBefore;
        private readonly TextBox _txtAfter;
        private readonly Button _btnFixChecked;
        private readonly Button _btnFixSelected;
        private readonly Button _btnIgnoreWord;
        private List<SpellingIssue> _allIssues = new List<SpellingIssue>();

        internal SpellCheckForm(Word.Application app, AddInConfig config, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            _app = app;
            _config = config;
            StandardMode = mode;

            bool isParty = StandardMode == DocumentStandardMode.Dang36HD;
            string stdLabel = isParty ? "Đảng 05-HD" : "NĐ 30";

            Text = $"Kiểm tra chính tả tiếng Việt & Viết hoa ({stdLabel})";
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(880, 590);
            MinimumSize = new Size(740, 460);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                $"Soát chính tả tiếng Việt & Quy tắc viết hoa ({stdLabel})",
                "So sánh Trước/Sau • Nhấp lỗi để nhảy tới vị trí trong Word • Tích chọn sửa nhiều mục");

            Panel topBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40,
                BackColor = Color.White,
                Padding = new Padding(12, 6, 12, 4)
            };
            _lblSummary = new Label
            {
                Location = new Point(12, 10),
                Size = new Size(570, 22),
                Text = "Đang quét văn bản..."
            };
            _cboFilter = new ComboBox
            {
                Location = new Point(660, 7),
                Width = 204,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboFilter.Items.Add("Tất cả vấn đề");
            _cboFilter.Items.Add("Chính tả, Âm tiết & Dính chữ");
            _cboFilter.Items.Add("Dấu câu & Khoảng trắng");
            _cboFilter.Items.Add("Viết hoa chuẩn & Unicode");
            _cboFilter.SelectedIndex = 0;
            _cboFilter.SelectedIndexChanged += (s, e) => PopulateFilteredList();

            topBar.Controls.Add(_lblSummary);
            topBar.Controls.Add(_cboFilter);

            _listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                CheckBoxes = true,
                HideSelection = false
            };
            _listView.Columns.Add("Chọn", 48);
            _listView.Columns.Add("Đoạn", 52);
            _listView.Columns.Add("Nhóm lỗi", 115);
            _listView.Columns.Add("Từ / Cụm lỗi", 145);
            _listView.Columns.Add("Gợi ý sửa", 145);
            _listView.Columns.Add("Mô tả", 345);

            _listView.DoubleClick += (s, e) => GoToSelectedIssue();
            _listView.SelectedIndexChanged += (s, e) => OnSelectionChanged();

            // Khung so sánh Trước / Sau lấy cảm hứng từ giao diện soát chính tả hiện đại
            Panel diffPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 104,
                BackColor = Color.FromArgb(248, 250, 253),
                Padding = new Padding(12, 8, 12, 8)
            };
            Label lblBefore = new Label { Text = "Trước:", ForeColor = Color.DarkRed, Font = new Font("Segoe UI", 9f, FontStyle.Bold), Location = new Point(12, 12), AutoSize = true };
            _txtBefore = new TextBox { Location = new Point(72, 9), Width = 788, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right, ReadOnly = true, BackColor = Color.FromArgb(255, 242, 242) };
            Label lblAfter = new Label { Text = "Sau:", ForeColor = Color.FromArgb(24, 128, 56), Font = new Font("Segoe UI", 9f, FontStyle.Bold), Location = new Point(12, 46), AutoSize = true };
            _txtAfter = new TextBox { Location = new Point(72, 43), Width = 788, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right, ReadOnly = true, BackColor = Color.FromArgb(240, 253, 244) };
            Label lblTip = new Label { Text = "Mẹo: Nhấp đúp vào một dòng để nhảy thẳng tới lỗi trong Word.", ForeColor = Color.Gray, Font = new Font("Segoe UI", 8.5f, FontStyle.Italic), Location = new Point(72, 76), AutoSize = true };

            diffPanel.Controls.Add(lblBefore);
            diffPanel.Controls.Add(_txtBefore);
            diffPanel.Controls.Add(lblAfter);
            diffPanel.Controls.Add(_txtAfter);
            diffPanel.Controls.Add(lblTip);

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 12, 12),
                Height = 52,
                BackColor = Color.White
            };

            Button btnClose = new Button { Text = "Đóng", Width = 76, Height = 30 };
            Button btnWordF7 = new Button { Text = "Word F7", Width = 88, Height = 30 };
            Button btnRescan = new Button { Text = "Quét lại", Width = 86, Height = 30 };
            Button btnGoTo = new Button { Text = "Đi tới lỗi", Width = 86, Height = 30 };
            _btnIgnoreWord = new Button { Text = "Bỏ qua từ này", Width = 112, Height = 30 };
            _btnFixSelected = new Button { Text = "Sửa lỗi chọn", Width = 104, Height = 30 };
            _btnFixChecked = new Button
            {
                Text = "Sửa tự động",
                Width = 140,
                Height = 30,
                BackColor = Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnClose.Click += (s, e) => Close();
            btnWordF7.Click += (s, e) => RunBuiltInWordSpellCheck();
            btnRescan.Click += (s, e) => ReloadIssues();
            btnGoTo.Click += (s, e) => GoToSelectedIssue();
            _btnIgnoreWord.Click += (s, e) => IgnoreSelectedWord();
            _btnFixSelected.Click += (s, e) => FixSelectedIssue();
            _btnFixChecked.Click += (s, e) => FixCheckedIssues();

            buttons.Controls.Add(btnClose);
            buttons.Controls.Add(btnWordF7);
            buttons.Controls.Add(btnRescan);
            buttons.Controls.Add(btnGoTo);
            buttons.Controls.Add(_btnIgnoreWord);
            buttons.Controls.Add(_btnFixSelected);
            buttons.Controls.Add(_btnFixChecked);

            CancelButton = btnClose;

            Controls.Add(_listView);
            Controls.Add(diffPanel);
            Controls.Add(buttons);
            Controls.Add(topBar);
            Controls.Add(banner);

            ReloadIssues();
        }

        internal void ReloadIssues()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                _allIssues = new List<SpellingIssue>();
                _listView.Items.Clear();
                _lblSummary.Text = "Không có văn bản Word nào đang mở.";
                UpdateButtonsState();
                return;
            }

            _allIssues = VietnameseSpellChecker.ScanDocument(_app.ActiveDocument, _config, StandardMode);
            PopulateFilteredList();
        }

        private void PopulateFilteredList()
        {
            _listView.BeginUpdate();
            _listView.Items.Clear();

            int filterIdx = _cboFilter.SelectedIndex;
            int shownCount = 0;
            int autoFixCount = 0;

            foreach (SpellingIssue issue in _allIssues)
            {
                if (!MatchesFilter(issue, filterIdx))
                {
                    continue;
                }

                shownCount++;
                if (issue.CanAutoFix)
                {
                    autoFixCount++;
                }

                ListViewItem lvi = new ListViewItem(string.Empty)
                {
                    Tag = issue,
                    Checked = issue.CanAutoFix,
                    ForeColor = issue.CanAutoFix ? Color.DarkRed : Color.DarkGoldenrod
                };
                lvi.SubItems.Add(issue.ParagraphIndex.ToString());
                lvi.SubItems.Add(issue.Category);
                lvi.SubItems.Add(issue.OriginalText);
                lvi.SubItems.Add(string.IsNullOrEmpty(issue.SuggestedText) ? "(Sửa tay)" : issue.SuggestedText);
                lvi.SubItems.Add(issue.Message);
                _listView.Items.Add(lvi);
            }
            _listView.EndUpdate();

            _lblSummary.Text = _allIssues.Count == 0
                ? "✓ Không phát hiện lỗi chính tả, dấu câu hay viết hoa!"
                : $"Hiển thị {shownCount}/{_allIssues.Count} vấn đề ({autoFixCount} lỗi có thể sửa tự động).";

            _txtBefore.Text = string.Empty;
            _txtAfter.Text = string.Empty;
            UpdateButtonsState();
        }

        private static bool MatchesFilter(SpellingIssue issue, int filterIdx)
        {
            switch (filterIdx)
            {
                case 1:
                    return issue.Category == "Chính tả" || issue.Category == "Sai âm tiết TV" ||
                           issue.Category == "Dính chữ" || issue.Category == "Word Proofing";
                case 2:
                    return issue.Category == "Dấu câu" || issue.Category == "Khoảng trắng";
                case 3:
                    return issue.Category == "Viết hoa NĐ 30" || issue.Category == "Viết hoa Đảng" ||
                           issue.Category == "Viết hoa đầu câu" ||
                           issue.Category == "Mã Unicode" || issue.Category == "Bảng mã cũ";
                default:
                    return true;
            }
        }

        private void OnSelectionChanged()
        {
            SpellingIssue issue = GetSelectedIssue();
            if (issue == null)
            {
                _txtBefore.Text = string.Empty;
                _txtAfter.Text = string.Empty;
            }
            else
            {
                _txtBefore.Text = issue.Excerpt;
                if (issue.CanAutoFix && !issue.IsUnicodeNormalize && !string.IsNullOrEmpty(issue.OriginalText))
                {
                    _txtAfter.Text = issue.Excerpt.Replace(issue.OriginalText, issue.SuggestedText);
                }
                else
                {
                    _txtAfter.Text = string.IsNullOrEmpty(issue.SuggestedText)
                        ? "(Sửa thủ công trực tiếp trên văn bản Word)"
                        : issue.SuggestedText;
                }
            }
            UpdateButtonsState();
        }

        private void UpdateButtonsState()
        {
            SpellingIssue selected = GetSelectedIssue();
            _btnFixSelected.Enabled = selected != null && selected.CanAutoFix;
            _btnIgnoreWord.Enabled = selected != null &&
                                     (selected.Category == "Chính tả" || selected.Category == "Sai âm tiết TV" || selected.Category == "Word Proofing");

            bool anyAutoFix = false;
            foreach (ListViewItem item in _listView.Items)
            {
                if (item.Tag is SpellingIssue iss && iss.CanAutoFix)
                {
                    anyAutoFix = true;
                    break;
                }
            }
            _btnFixChecked.Enabled = anyAutoFix;
        }

        private SpellingIssue GetSelectedIssue()
        {
            return _listView.SelectedItems.Count == 0 ? null : _listView.SelectedItems[0].Tag as SpellingIssue;
        }

        private void GoToSelectedIssue()
        {
            SpellingIssue issue = GetSelectedIssue();
            if (issue == null || _app == null || _app.Documents.Count == 0)
            {
                return;
            }

            VietnameseSpellChecker.NavigateToIssue(_app, _app.ActiveDocument, issue);
        }

        private void IgnoreSelectedWord()
        {
            SpellingIssue issue = GetSelectedIssue();
            if (issue == null || string.IsNullOrWhiteSpace(issue.OriginalText))
            {
                return;
            }

            _config.AddIgnoreWord(issue.OriginalText);
            _config.Save();
            ReloadIssues();
        }

        private void FixSelectedIssue()
        {
            SpellingIssue issue = GetSelectedIssue();
            if (issue == null || !issue.CanAutoFix || _app == null || _app.Documents.Count == 0)
            {
                return;
            }

            Word.Document doc = _app.ActiveDocument;
            bool fixedOk = false;
            DocumentStandardizer.RunInUndoTransaction(_app, "Sửa lỗi chính tả", () =>
            {
                fixedOk = VietnameseSpellChecker.ApplyFix(doc, issue);
            });

            if (fixedOk)
            {
                ReloadIssues();
            }
        }

        private void FixCheckedIssues()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                return;
            }

            List<SpellingIssue> selectedList = new List<SpellingIssue>();
            foreach (ListViewItem item in _listView.Items)
            {
                if (item.Checked && item.Tag is SpellingIssue issue && issue.CanAutoFix)
                {
                    selectedList.Add(issue);
                }
            }

            if (selectedList.Count == 0)
            {
                foreach (ListViewItem item in _listView.Items)
                {
                    if (item.Tag is SpellingIssue issue && issue.CanAutoFix)
                    {
                        selectedList.Add(issue);
                    }
                }
            }

            if (selectedList.Count == 0)
            {
                MessageBox.Show("Không có mục lỗi nào có gợi ý sửa tự động.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            int count = VietnameseSpellChecker.ApplyAllAutoFixes(_app, _app.ActiveDocument, selectedList, StandardMode);
            MessageBox.Show(
                $"Đã tự động sửa {count} lỗi chính tả (nhấn Ctrl + Z để hoàn tác).",
                "Hoàn tất",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            ReloadIssues();
        }

        private void RunBuiltInWordSpellCheck()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                return;
            }

            try
            {
                _app.ActiveDocument.CheckSpelling();
                ReloadIssues();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Không thể mở trình kiểm tra chính tả Word.\nChi tiết: {ex.Message}",
                    "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
