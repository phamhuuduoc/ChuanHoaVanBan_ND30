using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    internal sealed class UpdateForm : Form
    {
        private readonly AddInConfig _config;
        private readonly Word.Application _wordApp;

        private PictureBox _picStatus;
        private Label _lblHeadline;
        private Label _lblVersionSummary;
        private Label _lblInstallLocation;
        private TextBox _txtReleaseNotes;
        private ProgressBar _progressBar;
        private Label _lblProgressStatus;

        private CheckBox _chkAutoCheck;
        private TextBox _txtFeedUrl;
        private Button _btnBrowseFolder;
        private Button _btnSaveFeed;
        private Button _btnResetFeed;

        private Button _btnCheckNow;
        private Button _btnUpdateNow;
        private Button _btnInstallFromFile;
        private Button _btnClose;

        private CancellationTokenSource _downloadCts;
        private bool _isBusy;

        public UpdateCheckResult LatestCheckResult { get; private set; }
        public bool ConfigChanged { get; private set; }
        public bool ShouldQuitWordForUpdate { get; private set; }

        public UpdateForm(AddInConfig config, UpdateCheckResult initialResult, Word.Application wordApp)
        {
            _config = config ?? AddInConfig.Load();
            _wordApp = wordApp;
            LatestCheckResult = initialResult;

            BuildUi();
            BindCurrentState(initialResult);
            Shown += UpdateForm_Shown;
        }

        private void BuildUi()
        {
            Text = "Kiểm tra & Cập nhật Add-in Chuẩn hóa Văn bản";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ClientSize = new Size(650, 520);
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            BrandingHelper.ApplyFormBranding(this);

            Panel banner = BrandingHelper.CreateHeaderBanner(
                "Cập nhật Add-in TTVB (Nghị định 30 & Đảng 05-HD)",
                $"Phiên bản hiện đang cài đặt: v{AddInUpdaterService.GetCurrentVersionDisplay()}");

            // Khung trạng thái chính
            Panel statusCard = new Panel
            {
                Location = new Point(16, 72),
                Size = new Size(618, 92),
                BackColor = Color.FromArgb(248, 250, 252),
                BorderStyle = BorderStyle.FixedSingle
            };

            _picStatus = new PictureBox
            {
                Location = new Point(14, 18),
                Size = new Size(40, 40),
                SizeMode = PictureBoxSizeMode.CenterImage,
                BackColor = Color.Transparent
            };

            _lblHeadline = new Label
            {
                Location = new Point(66, 12),
                Size = new Size(538, 24),
                Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Text = "Đang kiểm tra phiên bản mới..."
            };

            _lblVersionSummary = new Label
            {
                Location = new Point(66, 38),
                Size = new Size(538, 20),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular),
                ForeColor = Color.FromArgb(71, 85, 105)
            };

            _lblInstallLocation = new Label
            {
                Location = new Point(66, 60),
                Size = new Size(538, 22),
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular),
                ForeColor = Color.FromArgb(100, 116, 139),
                AutoEllipsis = true,
                Text = $"Thư mục cài đặt: {AddInUpdaterService.GetTargetInstallDirectory()}"
            };

            statusCard.Controls.Add(_picStatus);
            statusCard.Controls.Add(_lblHeadline);
            statusCard.Controls.Add(_lblVersionSummary);
            statusCard.Controls.Add(_lblInstallLocation);

            // Nội dung thay đổi / Release Notes
            Label lblNotes = new Label
            {
                Location = new Point(16, 174),
                Size = new Size(320, 20),
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Text = "Chi tiết phiên bản / Ghi chú nâng cấp:"
            };

            _txtReleaseNotes = new TextBox
            {
                Location = new Point(16, 196),
                Size = new Size(618, 124),
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(249, 250, 251),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular)
            };

            // Tiến độ tải
            _progressBar = new ProgressBar
            {
                Location = new Point(16, 328),
                Size = new Size(618, 18),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };

            _lblProgressStatus = new Label
            {
                Location = new Point(16, 350),
                Size = new Size(618, 20),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.FromArgb(71, 85, 105),
                Text = "Sẵn sàng kiểm tra và tải bản cập nhật tự động."
            };

            // Cấu hình nguồn cập nhật
            GroupBox grpSource = new GroupBox
            {
                Location = new Point(16, 374),
                Size = new Size(618, 92),
                Text = "Tùy chọn & Nguồn phát hành bản cập nhật (GitHub Releases / version.json / Thư mục LAN)",
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85)
            };

            _chkAutoCheck = new CheckBox
            {
                Location = new Point(12, 22),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.Black,
                Text = "Tự động kiểm tra bản mới khi mở Word (hiện biểu tượng đám mây khi có nâng cấp)",
                Checked = _config.AutoCheckUpdatesOnStartup
            };
            _chkAutoCheck.CheckedChanged += (s, e) =>
            {
                _config.AutoCheckUpdatesOnStartup = _chkAutoCheck.Checked;
                _config.Save();
                ConfigChanged = true;
            };

            Label lblUrl = new Label
            {
                Location = new Point(12, 54),
                Size = new Size(88, 20),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.Black,
                Text = "Nguồn URL:"
            };

            _txtFeedUrl = new TextBox
            {
                Location = new Point(98, 50),
                Size = new Size(276, 24),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                Text = string.IsNullOrWhiteSpace(_config.UpdateFeedUrl)
                    ? AddInConfig.DefaultUpdateFeedUrl
                    : _config.UpdateFeedUrl
            };

            _btnBrowseFolder = new Button
            {
                Location = new Point(380, 49),
                Size = new Size(80, 26),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.Black,
                Text = "Thư mục..."
            };
            _btnBrowseFolder.Click += async (s, e) =>
            {
                using (FolderBrowserDialog fbd = new FolderBrowserDialog())
                {
                    fbd.Description = "Chọn thư mục chứa file version.json và gói cập nhật (.zip) (ví dụ thư mục Deploy\\ReleasePackages hoặc thư mục chia sẻ LAN)";
                    string localDir = FindNearestReleasePackagesDirectory();
                    if (!string.IsNullOrEmpty(localDir))
                    {
                        fbd.SelectedPath = localDir;
                    }
                    if (fbd.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(fbd.SelectedPath))
                    {
                        _txtFeedUrl.Text = fbd.SelectedPath;
                        _config.UpdateFeedUrl = fbd.SelectedPath;
                        _config.Save();
                        ConfigChanged = true;
                        await RunCheckAsync();
                    }
                }
            };

            _btnSaveFeed = new Button
            {
                Location = new Point(464, 49),
                Size = new Size(72, 26),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.Black,
                Text = "Lưu nguồn"
            };
            _btnSaveFeed.Click += async (s, e) =>
            {
                _config.UpdateFeedUrl = string.IsNullOrWhiteSpace(_txtFeedUrl.Text)
                    ? AddInConfig.DefaultUpdateFeedUrl
                    : _txtFeedUrl.Text.Trim();
                _txtFeedUrl.Text = _config.UpdateFeedUrl;
                _config.Save();
                ConfigChanged = true;
                await RunCheckAsync();
            };

            _btnResetFeed = new Button
            {
                Location = new Point(540, 49),
                Size = new Size(68, 26),
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                ForeColor = Color.Black,
                Text = "Mặc định"
            };
            _btnResetFeed.Click += (s, e) =>
            {
                _txtFeedUrl.Text = AddInConfig.DefaultUpdateFeedUrl;
                _config.UpdateFeedUrl = AddInConfig.DefaultUpdateFeedUrl;
                _config.Save();
                ConfigChanged = true;
            };

            grpSource.Controls.Add(_chkAutoCheck);
            grpSource.Controls.Add(lblUrl);
            grpSource.Controls.Add(_txtFeedUrl);
            grpSource.Controls.Add(_btnBrowseFolder);
            grpSource.Controls.Add(_btnSaveFeed);
            grpSource.Controls.Add(_btnResetFeed);

            // Thanh nút hành động dưới cùng
            _btnCheckNow = new Button
            {
                Location = new Point(16, 476),
                Size = new Size(122, 32),
                Text = "Kiểm tra lại"
            };
            _btnCheckNow.Click += async (s, e) => await RunCheckAsync();

            _btnInstallFromFile = new Button
            {
                Location = new Point(146, 476),
                Size = new Size(146, 32),
                Text = "Cài từ tệp (.zip/.exe)..."
            };
            _btnInstallFromFile.Click += BtnInstallFromFile_Click;

            _btnUpdateNow = new Button
            {
                Location = new Point(348, 476),
                Size = new Size(194, 32),
                Text = "Tải về && Cập nhật ngay",
                BackColor = Color.FromArgb(29, 78, 216),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Enabled = false
            };
            _btnUpdateNow.FlatAppearance.BorderSize = 0;
            _btnUpdateNow.Click += async (s, e) => await BtnUpdateNow_ClickAsync();

            _btnClose = new Button
            {
                Location = new Point(550, 476),
                Size = new Size(84, 32),
                Text = "Đóng"
            };
            _btnClose.Click += (s, e) =>
            {
                if (_isBusy && _downloadCts != null && !_downloadCts.IsCancellationRequested)
                {
                    _downloadCts.Cancel();
                    return;
                }
                Close();
            };

            Controls.Add(banner);
            Controls.Add(statusCard);
            Controls.Add(lblNotes);
            Controls.Add(_txtReleaseNotes);
            Controls.Add(_progressBar);
            Controls.Add(_lblProgressStatus);
            Controls.Add(grpSource);
            Controls.Add(_btnCheckNow);
            Controls.Add(_btnInstallFromFile);
            Controls.Add(_btnUpdateNow);
            Controls.Add(_btnClose);
        }

        private async void UpdateForm_Shown(object sender, EventArgs e)
        {
            bool isStale = LatestCheckResult == null ||
                           !LatestCheckResult.Success ||
                           !LatestCheckResult.IsUpdateAvailable ||
                           (DateTime.Now - LatestCheckResult.CheckedAt).TotalMinutes >= 2.0;
            if (isStale)
            {
                await RunCheckAsync();
            }
        }

        private async Task RunCheckAsync()
        {
            if (_isBusy)
            {
                return;
            }

            SetBusyState(true, "Đang kết nối máy chủ để kiểm tra bản cập nhật...");
            _progressBar.Style = ProgressBarStyle.Marquee;
            _picStatus.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: false);
            _lblHeadline.ForeColor = Color.FromArgb(15, 23, 42);
            _lblHeadline.Text = "Đang kiểm tra phiên bản mới...";
            _lblVersionSummary.Text = $"Nguồn đang kiểm tra: {_txtFeedUrl.Text.Trim()}";

            try
            {
                string feed = string.IsNullOrWhiteSpace(_txtFeedUrl.Text)
                    ? _config.UpdateFeedUrl
                    : _txtFeedUrl.Text.Trim();

                UpdateCheckResult res = await AddInUpdaterService.CheckForUpdatesAsync(feed);
                LatestCheckResult = res;
                BindCurrentState(res);
            }
            catch (Exception ex)
            {
                _lblHeadline.ForeColor = Color.DarkRed;
                _lblHeadline.Text = "Không thể kiểm tra cập nhật";
                _lblVersionSummary.Text = ex.Message;
            }
            finally
            {
                _progressBar.Style = ProgressBarStyle.Blocks;
                _progressBar.Value = 0;
                SetBusyState(false, _lblProgressStatus.Text);
            }
        }

        private void BindCurrentState(UpdateCheckResult res)
        {
            string currentVer = AddInUpdaterService.GetCurrentVersionDisplay();
            if (res == null)
            {
                _picStatus.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: false);
                _lblHeadline.ForeColor = Color.FromArgb(15, 23, 42);
                _lblHeadline.Text = "Chưa kiểm tra cập nhật";
                _lblVersionSummary.Text = $"Phiên bản hiện tại: v{currentVer}";
                _txtReleaseNotes.Text = "Nhấn 'Kiểm tra lại' để quét phiên bản mới nhất trên máy chủ.";
                _btnUpdateNow.Enabled = false;
                return;
            }

            if (!res.Success)
            {
                _picStatus.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: false);
                _lblHeadline.ForeColor = Color.FromArgb(180, 83, 9);
                _lblHeadline.Text = "Chưa kết nối được tới máy chủ cập nhật";
                _lblVersionSummary.Text = $"Hiện tại: v{currentVer} | Lỗi: {res.ErrorMessage}";
                _txtReleaseNotes.Text =
                    $"Chi tiết: {res.ErrorMessage}\r\n\r\n" +
                    $"Nguồn kiểm tra: {res.CheckedFeedUrl}\r\n\r\n" +
                    "Cách xử lý nhanh:\r\n" +
                    "1. Nếu cập nhật online qua GitHub: bảo đảm repo GitHub đã để Public, đã push code và tạo ít nhất 1 Release (hoặc có file Deploy\\version.json trên nhánh main/master).\r\n" +
                    "2. Nếu cập nhật nội bộ / LAN: bấm 'Thư mục...' để trỏ vào thư mục chứa version.json & file .zip (ví dụ: Deploy\\ReleasePackages).\r\n" +
                    "3. Hoặc bấm 'Cài từ tệp (.zip/.exe)...' bên dưới để chọn trực tiếp file gói cập nhật trên máy.";
                _btnUpdateNow.Enabled = false;
                _lblProgressStatus.Text = "Không kiểm tra được bản mới lúc này.";
                return;
            }

            if (res.IsUpdateAvailable)
            {
                _picStatus.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateAvailableCloud, isParty: false);
                _lblHeadline.ForeColor = Color.FromArgb(2, 132, 199);
                _lblHeadline.Text = $"Có phiên bản nâng cấp mới: v{res.LatestVersion} ({res.ReleaseTitle})";

                string sizeText = res.PackageSizeBytes > 0
                    ? $" • Dung lượng: {FormatBytes(res.PackageSizeBytes)}"
                    : string.Empty;
                _lblVersionSummary.Text = $"Đang cài: v{currentVer}  →  Bản mới: v{res.LatestVersion}{sizeText}";
                _txtReleaseNotes.Text = string.IsNullOrWhiteSpace(res.ReleaseNotes)
                    ? "Bản nâng cấp mới đã sẵn sàng. Nhấn 'Tải về & Cập nhật ngay' để tự động cập nhật."
                    : res.ReleaseNotes.Replace("\n", "\r\n").Replace("\r\r\n", "\r\n");

                bool hasPackage = !string.IsNullOrWhiteSpace(res.DownloadUrl);
                _btnUpdateNow.Enabled = hasPackage;
                _lblProgressStatus.Text = hasPackage
                    ? $"Gói cài đặt sẵn sàng: {res.PackageFileName}"
                    : "Đã phát hiện bản mới nhưng bản phát hành này chưa đính kèm tệp .zip/.exe/.msi/.vsto.";
            }
            else
            {
                _picStatus.Image = RibbonIconHelper.GetIcon(RibbonIconKind.UpdateDefault, isParty: false);
                _lblHeadline.ForeColor = Color.FromArgb(22, 163, 74);
                _lblHeadline.Text = $"Bạn đang dùng phiên bản mới nhất (v{currentVer})";
                _lblVersionSummary.Text = $"Bản mới nhất trên máy chủ: v{res.LatestVersion} (kiểm tra lúc {res.CheckedAt:HH:mm:ss})";
                _txtReleaseNotes.Text = string.IsNullOrWhiteSpace(res.ReleaseNotes)
                    ? "Không có thay đổi mới hơn phiên bản hiện tại."
                    : res.ReleaseNotes.Replace("\n", "\r\n").Replace("\r\r\n", "\r\n");
                _btnUpdateNow.Enabled = false;
                _lblProgressStatus.Text = "Hệ thống đã cập nhật mới nhất.";
            }
        }

        private async Task BtnUpdateNow_ClickAsync()
        {
            if (_isBusy || LatestCheckResult == null || !LatestCheckResult.IsUpdateAvailable)
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(LatestCheckResult.DownloadUrl))
            {
                if (!string.IsNullOrWhiteSpace(LatestCheckResult.ReleasePageUrl))
                {
                    Process.Start(new ProcessStartInfo(LatestCheckResult.ReleasePageUrl) { UseShellExecute = true });
                }
                return;
            }

            _downloadCts = new CancellationTokenSource();
            SetBusyState(true, "Đang khởi tạo tải xuống bản cập nhật...");
            _progressBar.Style = ProgressBarStyle.Blocks;
            _progressBar.Value = 0;

            try
            {
                string downloadedPath = await AddInUpdaterService.DownloadUpdatePackageAsync(
                    LatestCheckResult,
                    (percent, received, total) =>
                    {
                        if (IsDisposed)
                        {
                            return;
                        }
                        BeginInvoke(new Action(() =>
                        {
                            _progressBar.Value = Math.Max(0, Math.Min(100, percent));
                            _lblProgressStatus.Text = total > 0
                                ? $"Đang tải bản v{LatestCheckResult.LatestVersion}: {percent}% ({FormatBytes(received)} / {FormatBytes(total)})"
                                : $"Đang tải bản v{LatestCheckResult.LatestVersion}: {FormatBytes(received)}...";
                        }));
                    },
                    _downloadCts.Token);

                _progressBar.Value = 100;
                _lblProgressStatus.Text = "Tải xuống hoàn tất! Chuẩn bị cài đặt bản mới...";

                ApplyDownloadedPackage(downloadedPath, LatestCheckResult.LatestVersion?.ToString() ?? "mới nhất");
            }
            catch (OperationCanceledException)
            {
                _progressBar.Value = 0;
                _lblProgressStatus.Text = "Đã hủy tải bản cập nhật.";
            }
            catch (Exception ex)
            {
                _progressBar.Value = 0;
                _lblProgressStatus.Text = "Tải xuống thất bại.";
                MessageBox.Show(
                    $"Không thể tải hoặc cài đặt bản cập nhật.\nChi tiết: {ex.Message}",
                    "Lỗi cập nhật",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                _downloadCts?.Dispose();
                _downloadCts = null;
                if (!IsDisposed)
                {
                    SetBusyState(false, _lblProgressStatus.Text);
                }
            }
        }

        private void BtnInstallFromFile_Click(object sender, EventArgs e)
        {
            if (_isBusy)
            {
                return;
            }

            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "Chọn gói cập nhật Add-in (.zip, .exe, .msi, .vsto)";
                dlg.Filter = "Gói cập nhật Add-in (*.zip;*.exe;*.msi;*.vsto)|*.zip;*.exe;*.msi;*.vsto|Tất cả tệp (*.*)|*.*";
                string releaseDir = FindNearestReleasePackagesDirectory();
                if (!string.IsNullOrEmpty(releaseDir))
                {
                    dlg.InitialDirectory = releaseDir;
                }
                if (dlg.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }

                try
                {
                    string stagedDir = Path.Combine(
                        Path.GetTempPath(),
                        "ADDinTTVB_LocalUpdate_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + Guid.NewGuid().ToString("N").Substring(0, 8));
                    Directory.CreateDirectory(stagedDir);
                    string stagedPath = Path.Combine(stagedDir, Path.GetFileName(dlg.FileName));
                    File.Copy(dlg.FileName, stagedPath, true);
                    ApplyDownloadedPackage(stagedPath, Path.GetFileName(dlg.FileName));
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        $"Không thể chuẩn bị gói cập nhật từ tệp.\nChi tiết: {ex.Message}",
                        "Lỗi cập nhật",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
            }
        }

        private void ApplyDownloadedPackage(string packagePath, string versionLabel)
        {
            DialogResult confirm = MessageBox.Show(
                $"Đã sẵn sàng nâng cấp Add-in lên phiên bản {versionLabel}.\n\n" +
                "Microsoft Word cần được đóng tạm thời để cập nhật tệp hệ thống và sẽ tự động mở lại ngay sau khi hoàn tất.\n" +
                "(Nếu còn văn bản chưa lưu, Word sẽ hỏi lưu trước khi đóng.)\n\n" +
                "Tiếp tục cập nhật ngay bây giờ?",
                "Xác nhận cập nhật",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Information);

            if (confirm != DialogResult.Yes)
            {
                _lblProgressStatus.Text = "Đã tải gói cập nhật. Bạn có thể bấm Cập nhật lại bất kỳ lúc nào.";
                return;
            }

            Process currentProc = Process.GetCurrentProcess();
            string wordExe = string.Empty;
            try
            {
                wordExe = currentProc.MainModule?.FileName ?? "WINWORD.EXE";
            }
            catch
            {
                wordExe = "WINWORD.EXE";
            }

            AddInUpdaterService.PrepareAndLaunchUpdater(packagePath, wordExe, currentProc.Id);

            ShouldQuitWordForUpdate = true;
            DialogResult = DialogResult.OK;
            Close();
        }

        private void SetBusyState(bool busy, string statusText)
        {
            _isBusy = busy;
            _lblProgressStatus.Text = statusText;
            _btnCheckNow.Enabled = !busy;
            _btnInstallFromFile.Enabled = !busy;
            _btnBrowseFolder.Enabled = !busy;
            _btnSaveFeed.Enabled = !busy;
            _btnResetFeed.Enabled = !busy;
            _txtFeedUrl.Enabled = !busy;
            _btnUpdateNow.Enabled = !busy && LatestCheckResult != null && LatestCheckResult.IsUpdateAvailable && !string.IsNullOrWhiteSpace(LatestCheckResult.DownloadUrl);
            _btnClose.Text = busy && _downloadCts != null ? "Hủy tải" : "Đóng";
        }

        private static string FindNearestReleasePackagesDirectory()
        {
            try
            {
                string probe = AddInUpdaterService.GetTargetInstallDirectory();
                for (int i = 0; i < 6 && !string.IsNullOrEmpty(probe); i++)
                {
                    string candidate = Path.Combine(probe, "Deploy", "ReleasePackages");
                    if (Directory.Exists(candidate))
                    {
                        return candidate;
                    }
                    probe = Path.GetDirectoryName(probe);
                }
            }
            catch
            {
                // Bỏ qua nếu không tìm thấy thư mục dự án cục bộ
            }
            return null;
        }

        private static string FormatBytes(long bytes)
        {
            if (bytes < 1024)
            {
                return $"{bytes} B";
            }
            double kb = bytes / 1024.0;
            if (kb < 1024.0)
            {
                return $"{kb:0.0} KB";
            }
            double mb = kb / 1024.0;
            return $"{mb:0.00} MB";
        }
    }
}

