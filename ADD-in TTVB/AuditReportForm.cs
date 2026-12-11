using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    internal sealed class AuditReportForm : Form
    {
        private readonly Word.Application _app;
        private readonly AddInConfig _config;
        private readonly DocumentStandardMode _mode;
        private readonly ListView _listView;
        private readonly Label _lblSummary;
        private IReadOnlyList<AuditIssue> _issues;

        internal AuditReportForm(
            Word.Application app,
            AddInConfig config,
            IReadOnlyList<AuditIssue> issues,
            DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            _app = app;
            _config = config;
            _issues = issues ?? new List<AuditIssue>();
            _mode = mode;

            bool isParty = _mode == DocumentStandardMode.Dang36HD;
            string stdTitle = isParty ? "Hướng dẫn 05-HD/VPTW (Đảng)" : "Nghị định 30/2020/NĐ-CP";

            Text = $"Kiểm tra thể thức văn bản theo {stdTitle}";
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(820, 510);
            MinimumSize = new Size(680, 380);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                $"Báo cáo rà soát thể thức {stdTitle}",
                "Nhấp đúp vào dòng lỗi có số đoạn để nhảy tới vị trí trên Word • Có nút tự động khắc phục");

            _lblSummary = new Label
            {
                Dock = DockStyle.Top,
                Height = 32,
                Padding = new Padding(12, 8, 12, 4),
                BackColor = Color.White
            };

            _listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true
            };
            _listView.Columns.Add("Mức độ", 90);
            _listView.Columns.Add("Đoạn", 55);
            _listView.Columns.Add("Hạng mục", 125);
            _listView.Columns.Add("Chi tiết kiểm tra", 525);
            _listView.DoubleClick += (s, e) => JumpToSelectedIssue();

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 12, 12),
                Height = 52,
                BackColor = Color.FromArgb(248, 250, 252)
            };

            Button btnClose = new Button { Text = "Đóng", Width = 85, Height = 32, DialogResult = DialogResult.OK };
            Button btnCopy = new Button { Text = "Sao chép báo cáo", Width = 140, Height = 32 };
            Button btnJump = new Button { Text = "Đi tới vị trí", Width = 100, Height = 32 };
            Button btnAutoFix = new Button
            {
                Text = "Tự động chuẩn hóa khắc phục",
                Width = 205,
                Height = 32,
                BackColor = Color.FromArgb(26, 86, 219),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnCopy.Click += (s, e) => CopyIssuesToClipboard();
            btnJump.Click += (s, e) => JumpToSelectedIssue();
            btnAutoFix.Click += (s, e) => OnAutoFixClicked();

            buttons.Controls.Add(btnClose);
            buttons.Controls.Add(btnCopy);
            buttons.Controls.Add(btnJump);
            buttons.Controls.Add(btnAutoFix);

            AcceptButton = btnClose;
            CancelButton = btnClose;

            Controls.Add(_listView);
            Controls.Add(_lblSummary);
            Controls.Add(buttons);
            Controls.Add(banner);

            BindIssues();
        }

        private void BindIssues()
        {
            _listView.BeginUpdate();
            _listView.Items.Clear();

            int errors = 0;
            int warnings = 0;
            foreach (AuditIssue issue in _issues)
            {
                string levelText;
                Color foreColor;
                switch (issue.Severity)
                {
                    case AuditSeverity.Error:
                        levelText = "Lỗi";
                        foreColor = Color.DarkRed;
                        errors++;
                        break;
                    case AuditSeverity.Warning:
                        levelText = "Cảnh báo";
                        foreColor = Color.DarkGoldenrod;
                        warnings++;
                        break;
                    default:
                        levelText = "Thông tin";
                        foreColor = Color.DarkGreen;
                        break;
                }

                ListViewItem lvi = new ListViewItem(levelText)
                {
                    Tag = issue,
                    ForeColor = foreColor
                };
                lvi.SubItems.Add(issue.ParagraphIndex > 0 ? issue.ParagraphIndex.ToString() : "-");
                lvi.SubItems.Add(issue.Category);
                lvi.SubItems.Add(issue.Message);
                _listView.Items.Add(lvi);
            }
            _listView.EndUpdate();

            string stdShort = _mode == DocumentStandardMode.Dang36HD ? "Đảng 05-HD/VPTW" : "NĐ 30/2020/NĐ-CP";
            _lblSummary.Text = errors == 0 && warnings == 0
                ? $"✓ Văn bản đạt tất cả tiêu chí kiểm tra thể thức {stdShort}."
                : $"Tìm thấy {errors} lỗi, {warnings} cảnh báo. Nhấp đúp vào dòng có số đoạn để xem trên Word.";
        }

        private void JumpToSelectedIssue()
        {
            if (_listView.SelectedItems.Count == 0 || _app == null || _app.Documents.Count == 0)
            {
                return;
            }

            if (_listView.SelectedItems[0].Tag is AuditIssue issue &&
                issue.ParagraphIndex >= 1 &&
                issue.ParagraphIndex <= _app.ActiveDocument.Paragraphs.Count)
            {
                Word.Range rng = _app.ActiveDocument.Paragraphs[issue.ParagraphIndex].Range;
                rng.Select();
                _app.ActiveWindow.ScrollIntoView(rng, true);
            }
        }

        private void OnAutoFixClicked()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                return;
            }

            Word.Document doc = _app.ActiveDocument;
            bool isParty = _mode == DocumentStandardMode.Dang36HD;
            string stdLabel = isParty ? "Đảng 05-HD" : "NĐ 30";
            DocumentStandardizer.RunInUndoTransaction(_app, $"Khắc phục lỗi thể thức {stdLabel}", () =>
            {
                if (isParty)
                {
                    PartyDocumentStandardizer.StandardizePageSetup(_app, doc, _config);
                    PartyDocumentStandardizer.StandardizeParagraphs(_app, doc, _config);
                    PartyDocumentStandardizer.StandardizePageNumbers(doc, _config);
                }
                else
                {
                    DocumentStandardizer.StandardizePageSetup(_app, doc, _config);
                    DocumentStandardizer.StandardizeParagraphs(_app, doc, _config);
                    DocumentStandardizer.StandardizePageNumbers(doc, _config);
                }
            });

            _issues = isParty
                ? PartyDocumentStandardizer.AuditDocument(_app, doc, _config)
                : DocumentStandardizer.AuditDocument(_app, doc, _config);
            BindIssues();
            MessageBox.Show("Đã chuẩn hóa khổ trang, đoạn văn & số trang (có thể nhấn Ctrl + Z để hoàn tác).",
                "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void CopyIssuesToClipboard()
        {
            StringBuilder sb = new StringBuilder();
            string stdHeader = _mode == DocumentStandardMode.Dang36HD
                ? "HƯỚNG DẪN 05-HD/VPTW (ĐẢNG)"
                : "NĐ 30/2020/NĐ-CP";
            sb.AppendLine($"BÁO CÁO KIỂM TRA THỂ THỨC {stdHeader}:");
            foreach (AuditIssue issue in _issues)
            {
                string pText = issue.ParagraphIndex > 0 ? $" [Đoạn {issue.ParagraphIndex}]" : string.Empty;
                sb.AppendLine($"- [{issue.Severity}]{pText} ({issue.Category}): {issue.Message}");
            }
            Clipboard.SetText(sb.ToString());
            MessageBox.Show("Đã sao chép kết quả kiểm tra vào Clipboard.", "Thông báo",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
