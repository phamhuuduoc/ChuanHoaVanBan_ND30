using System;
using System.Drawing;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    /// <summary>
    /// Bộ công cụ chữ Việt: Chuyển mã TCVN3/VNI sang Unicode, đổi HOA/thường và đọc số thành chữ tiếng Việt.
    /// </summary>
    internal sealed class TextToolsForm : Form
    {
        private readonly Word.Application _app;
        private readonly RadioButton _rdoAutoFont;
        private readonly RadioButton _rdoTcvn3;
        private readonly RadioButton _rdoVni;
        private readonly TextBox _txtNumberInput;
        private readonly TextBox _txtNumberWords;
        private readonly CheckBox _chkDong;

        internal TextToolsForm(Word.Application app)
        {
            _app = app;

            Text = "Công cụ chữ Việt: Chuyển mã Font, Hoa/thường & Đọc số";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(580, 490);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                "Tiện ích xử lý chữ Việt & Đọc số",
                "Chuyển TCVN3/VNI sang Unicode giữ định dạng • Đổi HOA/thường • Đổi số thành chữ");

            Panel main = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(14),
                BackColor = Color.White
            };

            // 1. Chuyển mã font
            GroupBox grpFont = new GroupBox
            {
                Text = "1. Chuyển mã font cũ (TCVN3 / VNI) → Unicode Times New Roman",
                Location = new Point(14, 10),
                Size = new Size(550, 125)
            };

            _rdoAutoFont = new RadioButton
            {
                Text = "Tự động nhận diện theo tên font (.Vn* → TCVN3, VNI-* → VNI)",
                Checked = true,
                Location = new Point(14, 24),
                AutoSize = true
            };
            _rdoTcvn3 = new RadioButton
            {
                Text = "Ép chuyển từ TCVN3 (.VnTime, .VnArial...)",
                Location = new Point(14, 50),
                AutoSize = true
            };
            _rdoVni = new RadioButton
            {
                Text = "Ép chuyển từ VNI Windows (VNI-Times...)",
                Location = new Point(290, 50),
                AutoSize = true
            };

            Button btnConvertFont = new Button
            {
                Text = "Chuyển sang Unicode (giữ định dạng)",
                Location = new Point(14, 80),
                Size = new Size(270, 32)
            };
            btnConvertFont.Click += (s, e) => OnConvertFontClicked();

            Label lblFontHint = new Label
            {
                Text = "(Áp dụng vùng chọn hoặc toàn file)",
                ForeColor = Color.Gray,
                Location = new Point(294, 88),
                AutoSize = true
            };

            grpFont.Controls.Add(_rdoAutoFont);
            grpFont.Controls.Add(_rdoTcvn3);
            grpFont.Controls.Add(_rdoVni);
            grpFont.Controls.Add(btnConvertFont);
            grpFont.Controls.Add(lblFontHint);

            // 2. Đổi HOA / thường
            GroupBox grpCase = new GroupBox
            {
                Text = "2. Đổi kiểu chữ tiếng Việt (trên vùng đang bôi đen)",
                Location = new Point(14, 144),
                Size = new Size(550, 80)
            };

            Button btnUpper = new Button { Text = "CHỮ IN HOA", Location = new Point(14, 30), Size = new Size(122, 34) };
            Button btnLower = new Button { Text = "chữ in thường", Location = new Point(146, 30), Size = new Size(122, 34) };
            Button btnSentence = new Button { Text = "Hoa đầu câu", Location = new Point(278, 30), Size = new Size(124, 34) };
            Button btnTitle = new Button { Text = "Hoa Đầu Từ", Location = new Point(412, 30), Size = new Size(124, 34) };

            btnUpper.Click += (s, e) => OnChangeCaseClicked(VietnameseCaseMode.UpperCase);
            btnLower.Click += (s, e) => OnChangeCaseClicked(VietnameseCaseMode.LowerCase);
            btnSentence.Click += (s, e) => OnChangeCaseClicked(VietnameseCaseMode.SentenceCase);
            btnTitle.Click += (s, e) => OnChangeCaseClicked(VietnameseCaseMode.TitleCase);

            grpCase.Controls.Add(btnUpper);
            grpCase.Controls.Add(btnLower);
            grpCase.Controls.Add(btnSentence);
            grpCase.Controls.Add(btnTitle);

            // 3. Đổi số thành chữ
            GroupBox grpNumber = new GroupBox
            {
                Text = "3. Đổi số thành chữ tiếng Việt (dùng cho Quyết định, Biên bản, Hợp đồng)",
                Location = new Point(14, 234),
                Size = new Size(550, 145)
            };

            Label lblNum = new Label { Text = "Số cần đọc:", Location = new Point(14, 28), AutoSize = true };
            _txtNumberInput = new TextBox { Location = new Point(98, 25), Size = new Size(210, 25) };
            _chkDong = new CheckBox { Text = "Thêm \"đồng\"", Checked = true, Location = new Point(322, 27), AutoSize = true };

            _txtNumberWords = new TextBox
            {
                Location = new Point(14, 60),
                Size = new Size(522, 36),
                ReadOnly = true,
                BackColor = Color.FromArgb(248, 250, 253)
            };

            Button btnInsertAfter = new Button { Text = "Chèn sau số trong Word", Location = new Point(14, 104), Size = new Size(175, 30) };
            Button btnReplaceSel = new Button { Text = "Thay vùng chọn", Location = new Point(198, 104), Size = new Size(135, 30) };
            Button btnCopyWords = new Button { Text = "Sao chép chữ", Location = new Point(342, 104), Size = new Size(115, 30) };

            _txtNumberInput.TextChanged += (s, e) => UpdateNumberPreview();
            _chkDong.CheckedChanged += (s, e) => UpdateNumberPreview();
            btnInsertAfter.Click += (s, e) => InsertWordsIntoWord(replaceSelection: false);
            btnReplaceSel.Click += (s, e) => InsertWordsIntoWord(replaceSelection: true);
            btnCopyWords.Click += (s, e) =>
            {
                if (!string.IsNullOrWhiteSpace(_txtNumberWords.Text))
                {
                    Clipboard.SetText(_txtNumberWords.Text);
                    MessageBox.Show("Đã sao chép chữ vào Clipboard.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            grpNumber.Controls.Add(lblNum);
            grpNumber.Controls.Add(_txtNumberInput);
            grpNumber.Controls.Add(_chkDong);
            grpNumber.Controls.Add(_txtNumberWords);
            grpNumber.Controls.Add(btnInsertAfter);
            grpNumber.Controls.Add(btnReplaceSel);
            grpNumber.Controls.Add(btnCopyWords);

            Button btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(474, 390),
                Size = new Size(90, 30),
                DialogResult = DialogResult.Cancel
            };
            CancelButton = btnClose;

            main.Controls.Add(grpFont);
            main.Controls.Add(grpCase);
            main.Controls.Add(grpNumber);
            main.Controls.Add(btnClose);

            Controls.Add(main);
            Controls.Add(banner);

            PrefillSelectedNumber();
        }

        private void PrefillSelectedNumber()
        {
            try
            {
                if (_app != null && _app.Documents.Count > 0 && _app.Selection.Type != Word.WdSelectionType.wdSelectionIP)
                {
                    string selected = (_app.Selection.Text ?? string.Empty).Trim();
                    if (!string.IsNullOrEmpty(selected) && selected.Length <= 30)
                    {
                        _txtNumberInput.Text = selected;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không đọc được vùng chọn.
            }

            if (string.IsNullOrWhiteSpace(_txtNumberInput.Text))
            {
                _txtNumberInput.Text = "15.500.000";
            }
            UpdateNumberPreview();
        }

        private void UpdateNumberPreview()
        {
            _txtNumberWords.Text = VietnameseConverterService.NumberToVietnameseWords(_txtNumberInput.Text, _chkDong.Checked);
        }

        private void OnConvertFontClicked()
        {
            if (_app == null || _app.Documents.Count == 0)
            {
                MessageBox.Show("Vui lòng mở một văn bản Word trước.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            LegacyEncodingMode mode = _rdoTcvn3.Checked
                ? LegacyEncodingMode.Tcvn3
                : (_rdoVni.Checked ? LegacyEncodingMode.VniWindows : LegacyEncodingMode.AutoDetectByFont);

            int converted = 0;
            DocumentStandardizer.RunInUndoTransaction(_app, "Chuyển mã sang Unicode", () =>
            {
                converted = VietnameseConverterService.ConvertLegacyToUnicodeInDocument(_app, _app.ActiveDocument, mode);
            });

            MessageBox.Show(
                converted == 0
                    ? "Không tìm thấy đoạn văn bản dùng bảng mã TCVN3/VNI cần chuyển."
                    : $"Đã chuyển đổi {converted} cụm từ sang Unicode Times New Roman (giữ nguyên định dạng).",
                "Hoàn tất",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }

        private void OnChangeCaseClicked(VietnameseCaseMode mode)
        {
            if (_app == null || _app.Documents.Count == 0 || _app.Selection.Type == Word.WdSelectionType.wdSelectionIP)
            {
                MessageBox.Show("Vui lòng bôi đen đoạn văn bản cần đổi kiểu chữ trong Word.", "Thông báo",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int updated = 0;
            DocumentStandardizer.RunInUndoTransaction(_app, "Đổi chữ HOA/thường", () =>
            {
                updated = VietnameseConverterService.ChangeCaseInSelection(_app, mode);
            });

            MessageBox.Show($"Đã đổi kiểu chữ cho {updated} từ trong vùng chọn.", "Thông báo",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void InsertWordsIntoWord(bool replaceSelection)
        {
            if (_app == null || _app.Documents.Count == 0 || string.IsNullOrWhiteSpace(_txtNumberWords.Text))
            {
                return;
            }

            DocumentStandardizer.RunInUndoTransaction(_app, "Chèn số đọc thành chữ", () =>
            {
                Word.Range rng = _app.Selection.Range;
                if (replaceSelection)
                {
                    rng.Text = _txtNumberWords.Text;
                }
                else
                {
                    rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    rng.Text = $" ({_txtNumberWords.Text})";
                }
            });
        }
    }
}

