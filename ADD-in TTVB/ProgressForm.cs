using System;
using System.Drawing;
using System.Windows.Forms;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Hộp thoại tiến trình từng bước khi thực hiện "Chuẩn hóa toàn bộ" theo NĐ 30 hoặc Đảng 05-HD/VPTW.
    /// </summary>
    internal sealed class ProgressForm : Form
    {
        private readonly ProgressBar _progressBar;
        private readonly Label _lblStep;
        private readonly Label _lblPercent;
        private readonly Label[] _stepLabels;
        private readonly string[] _stepTitles;

        internal ProgressForm(string documentTitle, DocumentStandardMode mode = DocumentStandardMode.NghiDinh30)
        {
            bool isParty = mode == DocumentStandardMode.Dang36HD;
            _stepTitles = new[]
            {
                "1. Dọn phông chữ cũ & khoảng trắng",
                isParty ? "2. Khổ A4 & lề trang Đảng 05-HD" : "2. Khổ giấy A4 & lề trang NĐ 30",
                "3. Bảng biểu dữ liệu",
                "4. Kính gửi, Nơi nhận & Tiêu đề",
                "5. Nội dung văn bản chính",
                "6. Đánh số trang & Rà soát thể thức"
            };

            Text = isParty
                ? "Đang chuẩn hóa thể thức văn bản Đảng (05-HD/VPTW)"
                : "Đang chuẩn hóa thể thức văn bản (NĐ 30)";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ControlBox = false;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(490, 270);
            BrandingHelper.ApplyFormBranding(this);

            string defaultSubtitle = isParty
                ? "Áp dụng quy chuẩn Hướng dẫn 05-HD/VPTW ngày 27/5/2026 (Văn bản của Đảng)"
                : "Áp dụng quy chuẩn Nghị định 30/2020/NĐ-CP";
            Panel banner = BrandingHelper.CreateHeaderBanner(
                isParty ? "Đang chuẩn hóa văn bản Đảng (05-HD/VPTW)" : "Đang chuẩn hóa văn bản (NĐ 30)",
                string.IsNullOrWhiteSpace(documentTitle) ? defaultSubtitle : documentTitle);

            Panel body = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(16, 12, 16, 12),
                BackColor = Color.White
            };

            _lblStep = new Label
            {
                Text = "Đang khởi tạo...",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 56, 110),
                Location = new Point(16, 12),
                AutoSize = true
            };

            _lblPercent = new Label
            {
                Text = "0%",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 95, 200),
                Location = new Point(430, 12),
                AutoSize = true
            };

            _progressBar = new ProgressBar
            {
                Location = new Point(16, 38),
                Size = new Size(454, 18),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };

            _stepLabels = new Label[_stepTitles.Length];
            for (int i = 0; i < _stepTitles.Length; i++)
            {
                int col = i < 3 ? 0 : 1;
                int row = i % 3;
                Label lbl = new Label
                {
                    Text = "○ " + _stepTitles[i],
                    ForeColor = Color.DimGray,
                    Font = new Font("Segoe UI", 9f),
                    AutoSize = true,
                    Location = new Point(16 + col * 228, 72 + row * 28)
                };
                _stepLabels[i] = lbl;
                body.Controls.Add(lbl);
            }

            Label lblNote = new Label
            {
                Text = "Mọi thay đổi được gom trong 1 bước Hoàn tác (Ctrl + Z).",
                ForeColor = Color.Gray,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Italic),
                AutoSize = true,
                Location = new Point(16, 168)
            };

            body.Controls.Add(_lblStep);
            body.Controls.Add(_lblPercent);
            body.Controls.Add(_progressBar);
            body.Controls.Add(lblNote);

            Controls.Add(body);
            Controls.Add(banner);
        }

        internal void SetStep(int activeStepIndex, int percent, string statusText)
        {
            _progressBar.Value = Math.Max(0, Math.Min(100, percent));
            _lblPercent.Text = $"{_progressBar.Value}%";
            _lblStep.Text = statusText;

            for (int i = 0; i < _stepLabels.Length; i++)
            {
                if (i < activeStepIndex)
                {
                    _stepLabels[i].Text = "✓ " + _stepTitles[i];
                    _stepLabels[i].ForeColor = Color.FromArgb(24, 128, 56);
                    _stepLabels[i].Font = new Font("Segoe UI", 9f, FontStyle.Regular);
                }
                else if (i == activeStepIndex)
                {
                    _stepLabels[i].Text = "● " + _stepTitles[i];
                    _stepLabels[i].ForeColor = Color.FromArgb(26, 86, 219);
                    _stepLabels[i].Font = new Font("Segoe UI", 9f, FontStyle.Bold);
                }
                else
                {
                    _stepLabels[i].Text = "○ " + _stepTitles[i];
                    _stepLabels[i].ForeColor = Color.DimGray;
                    _stepLabels[i].Font = new Font("Segoe UI", 9f, FontStyle.Regular);
                }
            }

            Refresh();
            Application.DoEvents();
        }
    }
}
