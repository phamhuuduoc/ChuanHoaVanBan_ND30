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
        internal DocumentStandardMode StandardMode { get; private set; }
        private readonly ListView _listView;
        private readonly Label _lblSummary;
        private readonly ComboBox _cboMode;
        private readonly ComboBox _cboFilter;
        private readonly CheckBox _chkSelectionOnly;
        private readonly TextBox _txtBefore;
        private readonly TextBox _txtAfter;
        private readonly Button _btnHighlight;
        private readonly Button _btnFixChecked;
        private readonly Button _btnFixSelected;
        private readonly Button _btnIgnoreWord;
        private List<SpellingIssue> _allIssues = new List<SpellingIssue>();
        private List<Word.Range> _highlightedRanges = new List<Word.Range>();
        private bool _isHighlightingActive;
        private bool _isUpdatingMode;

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
            ClientSize = new Size(960, 620);
            MinimumSize = new Size(800, 480);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                $"Soát chính tả tiếng Việt & Quy tắc viết hoa ({stdLabel})",
                "Quét cả bảng biểu • Bắt lỗi từ ghép/vùng miền, chuẩn dấu mới (hòa, thủy, kỹ), viết hoa & bôi màu Word");

            Panel topBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = Color.White,
                Padding = new Padding(12, 6, 12, 4)
            };

            Label lblStd = new Label
            {
                Location = new Point(12, 10),
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Text = "Quy chuẩn:"
            };

            _cboMode = new ComboBox
            {
                Location = new Point(90, 7),
                Width = 195,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboMode.Items.Add("Nghị định 30/2020/NĐ-CP");
            _cboMode.Items.Add("Đảng 05-HD/VPTW");
            _isUpdatingMode = true;
            _cboMode.SelectedIndex = isParty ? 1 : 0;
            _isUpdatingMode = false;
            _cboMode.SelectedIndexChanged += (s, e) =>
            {
                if (_isUpdatingMode) return;
                StandardMode = _cboMode.SelectedIndex == 1 ? DocumentStandardMode.Dang36HD : DocumentStandardMode.NghiDinh30;
                string newLabel = StandardMode == DocumentStandardMode.Dang36HD ? "Đảng 05-HD" : "NĐ 30";
                Text = $"Kiểm tra chính tả tiếng Việt & Viết hoa ({newLabel})";
                ReloadIssues();
            };

            bool hasSelection = HasActiveTextSelection();
            _chkSelectionOnly = new CheckBox
            {
                Location = new Point(300, 9),
                AutoSize = true,
                Text = "Chỉ quét vùng đang chọn",
                Enabled = hasSelection,
                Checked = hasSelection
            };
            _chkSelectionOnly.CheckedChanged += (s, e) => ReloadIssues();

            _cboFilter = new ComboBox
            {
                Location = new Point(724, 7),
                Width = 220,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboFilter.Items.Add("Tất cả vấn đề");
            _cboFilter.Items.Add("Chỉ lỗi chắc chắn (tự sửa)");
            _cboFilter.Items.Add("Chính tả, Từ ghép & Âm tiết");
            _cboFilter.Items.Add("Chuẩn dấu thanh & i/y");
            _cboFilter.Items.Add("Dấu câu & Khoảng trắng");
            _cboFilter.Items.Add("Viết hoa chuẩn & Unicode");
            _cboFilter.SelectedIndex = 0;
            _cboFilter.SelectedIndexChanged += (s, e) => PopulateFilteredList();

            _lblSummary = new Label
            {
                Location = new Point(12, 40),
                Size = new Size(930, 22),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Text = "Đang quét văn bản..."
            };

            topBar.Controls.Add(lblStd);
            topBar.Controls.Add(_cboMode);
            topBar.Controls.Add(_chkSelectionOnly);
            topBar.Controls.Add(_cboFilter);
            topBar.Controls.Add(_lblSummary);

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
            _listView.Columns.Add("Mức độ", 96);
            _listView.Columns.Add("Đoạn", 50);
            _listView.Columns.Add("Nhóm lỗi", 112);
            _listView.Columns.Add("Từ / Cụm lỗi", 142);
            _listView.Columns.Add("Gợi ý sửa", 142);
            _listView.Columns.Add("Mô tả chi tiết", 340);

            _listView.DoubleClick += (s, e) => GoToSelectedIssue();
            _listView.SelectedIndexChanged += (s, e) => OnSelectionChanged();

            Panel diffPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 104,
                BackColor = Color.FromArgb(248, 250, 253),
                Padding = new Padding(12, 8, 12, 8)
            };
            Label lblBefore = new Label { Text = "Trước:", ForeColor = Color.DarkRed, Font = new Font("Segoe UI", 9f, FontStyle.Bold), Location = new Point(12, 12), AutoSize = true };
            _txtBefore = new TextBox { Location = new Point(72, 9), Width = 868, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right, ReadOnly = true, BackColor = Color.FromArgb(255, 242, 242) };
            Label lblAfter = new Label { Text = "Sau:", ForeColor = Color.FromArgb(24, 128, 56), Font = new Font("Segoe UI", 9f, FontStyle.Bold), Location = new Point(12, 46), AutoSize = true };
            _txtAfter = new TextBox { Location = new Point(72, 43), Width = 868, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right, ReadOnly = true, BackColor = Color.FromArgb(240, 253, 244) };
            Label lblTip = new Label { Text = "Mẹo: Nhấp đúp dòng lỗi để nhảy tới đúng vị trí trong Word • Bấm 'Đánh dấu Word' để tô màu trực tiếp trên trang.", ForeColor = Color.Gray, Font = new Font("Segoe UI", 8.5f, FontStyle.Italic), Location = new Point(72, 76), AutoSize = true };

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

            Button btnClose = new Button { Text = "Đóng", Width = 72, Height = 30 };
            Button btnWordF7 = new Button { Text = "Word F7", Width = 80, Height = 30 };
            Button btnRescan = new Button { Text = "Quét lại", Width = 80, Height = 30 };
            Button btnGoTo = new Button { Text = "Đi tới lỗi", Width = 82, Height = 30 };
            _btnHighlight = new Button { Text = "Đánh dấu Word", Width = 118, Height = 30 };
            _btnIgnoreWord = new Button { Text = "Thêm từ điển", Width = 108, Height = 30 };
            _btnFixSelected = new Button { Text = "Sửa lỗi chọn", Width = 102, Height = 30 };
            _btnFixChecked = new Button
            {
                Text = "Sửa tự động",
                Width = 128,
                Height = 30,
                BackColor = Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnClose.Click += (s, e) => Close();
            btnWordF7.Click += (s, e) => RunBuiltInWordSpellCheck();
            btnRescan.Click += (s, e) => ReloadIssues();
            btnGoTo.Click += (s, e) => GoToSelectedIssue();
            _btnHighlight.Click += (s, e) => ToggleHighlightInDocument();
            _btnIgnoreWord.Click += (s, e) => IgnoreSelectedWord();
            _btnFixSelected.Click += (s, e) => FixSelectedIssue();
            _btnFixChecked.Click += (s, e) => FixCheckedIssues();

            buttons.Controls.Add(btnClose);
            buttons.Controls.Add(btnWordF7);
            buttons.Controls.Add(btnRescan);
            buttons.Controls.Add(btnGoTo);
            buttons.Controls.Add(_btnHighlight);
            buttons.Controls.Add(_btnIgnoreWord);
            buttons.Controls.Add(_btnFixSelected);
            buttons.Controls.Add(_btnFixChecked);

            CancelButton = btnClose;
            FormClosing += (s, e) => ClearHighlightsIfAny();

            Controls.Add(_listView);
            Controls.Add(diffPanel);
            Controls.Add(buttons);
            Controls.Add(topBar);
            Controls.Add(banner);

            ReloadIssues();
        }

        private bool HasActiveTextSelection()
        {
            try
            {
                return _app != null &&
                       _app.Documents.Count > 0 &&
                       _app.Selection != null &&
                       _app.Selection.Type != Word.WdSelectionType.wdSelectionIP &&
                       !string.IsNullOrWhiteSpace(_app.Selection.Range.Text);
            }
            catch
            {
                return false;
            }
        }

        internal void ReloadIssues()
        {
            ClearHighlightsIfAny();

            if (_app == null || _app.Documents.Count == 0)
            {
                _allIssues = new List<SpellingIssue>();
                _listView.Items.Clear();
                _lblSummary.Text = "Không có văn bản Word nào đang mở.";
                UpdateButtonsState();
                return;
            }

            Word.Range scope = (_chkSelectionOnly != null && _chkSelectionOnly.Checked && HasActiveTextSelection())
                ? _app.Selection.Range
                : null;

            _allIssues = VietnameseSpellChecker.ScanDocument(_app.ActiveDocument, _config, StandardMode, scope);
            PopulateFilteredList();
        }

        private void PopulateFilteredList()
        {
            _listView.BeginUpdate();
            _listView.Items.Clear();

            int filterIdx = _cboFilter.SelectedIndex;
            int shownCount = 0;
            int certainCount = 0;
            int suspectCount = 0;

            foreach (SpellingIssue issue in _allIssues)
            {
                if (!MatchesFilter(issue, filterIdx))
                {
                    continue;
                }

                shownCount++;
                bool isCertain = issue.Severity == SpellingSeverity.CertainError;
                if (isCertain) certainCount++;
                else suspectCount++;

                ListViewItem lvi = new ListViewItem(string.Empty)
                {
                    Tag = issue,
                    Checked = isCertain && issue.CanAutoFix,
                    ForeColor = isCertain ? Color.DarkRed : Color.DarkGoldenrod
                };
                lvi.SubItems.Add(isCertain ? "Lỗi chắc chắn" : "Nghi vấn");
                lvi.SubItems.Add(issue.ParagraphIndex.ToString());
                lvi.SubItems.Add(issue.Category);
                lvi.SubItems.Add(issue.OriginalText);
                lvi.SubItems.Add(string.IsNullOrEmpty(issue.SuggestedText) ? "(Kiểm tra tay)" : issue.SuggestedText);
                lvi.SubItems.Add(issue.Message);
                _listView.Items.Add(lvi);
            }
            _listView.EndUpdate();

            string scopeText = (_chkSelectionOnly != null && _chkSelectionOnly.Checked) ? "Vùng chọn" : "Toàn văn bản + bảng";
            _lblSummary.Text = _allIssues.Count == 0
                ? $"✓ [{scopeText}] Không phát hiện lỗi chính tả, dấu thanh, dấu câu hay viết hoa!"
                : $"[{scopeText}] {shownCount}/{_allIssues.Count} mục • {certainCount} lỗi chắc chắn (tự sửa), {suspectCount} từ nghi vấn.";

            _txtBefore.Text = string.Empty;
            _txtAfter.Text = string.Empty;
            UpdateButtonsState();
        }

        private static bool MatchesFilter(SpellingIssue issue, int filterIdx)
        {
            switch (filterIdx)
            {
                case 1:
                    return issue.Severity == SpellingSeverity.CertainError && issue.CanAutoFix;
                case 2:
                    return issue.Category == "Chính tả" || issue.Category == "Sai âm tiết TV" ||
                           issue.Category == "Dính chữ" || issue.Category == "Word Proofing";
                case 3:
                    return issue.Category == "Chuẩn dấu / i-y";
                case 4:
                    return issue.Category == "Dấu câu" || issue.Category == "Khoảng trắng";
                case 5:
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
                        ? "(Nghi vấn hoặc bảng mã cũ: vui lòng kiểm tra thủ công trên Word)"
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
                                     (selected.Category == "Chính tả" ||
                                      selected.Category == "Sai âm tiết TV" ||
                                      selected.Category == "Chuẩn dấu / i-y" ||
                                      selected.Category == "Word Proofing");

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
            _btnHighlight.Enabled = _app != null && _app.Documents.Count > 0 && _allIssues.Count > 0;
        }

        private void ToggleHighlightInDocument()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                return;
            }

            if (_isHighlightingActive)
            {
                ClearHighlightsIfAny();
                return;
            }

            DocumentStandardizer.RunInUndoTransaction(_app, "Đánh dấu màu lỗi chính tả", () =>
            {
                VietnameseSpellChecker.HighlightIssuesInDocument(_app.ActiveDocument, _allIssues, out _highlightedRanges);
            });

            _isHighlightingActive = _highlightedRanges.Count > 0;
            _btnHighlight.Text = _isHighlightingActive ? "Xóa màu đánh dấu" : "Đánh dấu Word";
        }

        private void ClearHighlightsIfAny()
        {
            if (_highlightedRanges != null && _highlightedRanges.Count > 0)
            {
                VietnameseSpellChecker.ClearTrackedHighlights(_highlightedRanges);
            }
            _isHighlightingActive = false;
            if (_btnHighlight != null)
            {
                _btnHighlight.Text = "Đánh dấu Word";
            }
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

            ClearHighlightsIfAny();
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
                MessageBox.Show("Chưa có mục lỗi nào được tích chọn để sửa tự động.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            ClearHighlightsIfAny();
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
                ClearHighlightsIfAny();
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
