using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    internal sealed class AuditReportForm : Form
    {
        private readonly IReadOnlyList<AuditIssue> _issues;

        internal AuditReportForm(IReadOnlyList<AuditIssue> issues)
        {
            _issues = issues;

            Text = "Kết quả kiểm tra thể thức Nghị định 30/2020/NĐ-CP";
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(760, 440);
            MinimumSize = new Size(620, 340);

            ListView listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true
            };
            listView.Columns.Add("Mức độ", 95);
            listView.Columns.Add("Hạng mục", 120);
            listView.Columns.Add("Chi tiết kiểm tra", 520);

            foreach (AuditIssue issue in issues)
            {
                string levelText;
                Color foreColor;
                switch (issue.Severity)
                {
                    case AuditSeverity.Error:
                        levelText = "Lỗi";
                        foreColor = Color.DarkRed;
                        break;
                    case AuditSeverity.Warning:
                        levelText = "Cảnh báo";
                        foreColor = Color.DarkGoldenrod;
                        break;
                    default:
                        levelText = "Thông tin";
                        foreColor = Color.DarkGreen;
                        break;
                }

                ListViewItem lvi = new ListViewItem(levelText)
                {
                    ForeColor = foreColor
                };
                lvi.SubItems.Add(issue.Category);
                lvi.SubItems.Add(issue.Message);
                listView.Items.Add(lvi);
            }

            FlowLayoutPanel buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 12, 12),
                Height = 50
            };

            Button btnClose = new Button { Text = "Đóng", Width = 90, Height = 30, DialogResult = DialogResult.OK };
            Button btnCopy = new Button { Text = "Sao chép báo cáo", Width = 140, Height = 30 };
            btnCopy.Click += (s, e) => CopyIssuesToClipboard();

            buttons.Controls.Add(btnClose);
            buttons.Controls.Add(btnCopy);

            AcceptButton = btnClose;
            CancelButton = btnClose;

            Controls.Add(listView);
            Controls.Add(buttons);
        }

        private void CopyIssuesToClipboard()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("BÁO CÁO KIỂM TRA THỂ THỨC NĐ 30/2020/NĐ-CP:");
            foreach (AuditIssue issue in _issues)
            {
                sb.AppendLine($"- [{issue.Severity}] ({issue.Category}): {issue.Message}");
            }
            Clipboard.SetText(sb.ToString());
            MessageBox.Show("Đã sao chép kết quả kiểm tra vào Clipboard.", "Thông báo",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}

