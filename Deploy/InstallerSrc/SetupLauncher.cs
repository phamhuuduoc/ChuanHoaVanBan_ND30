using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Security.Principal;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using Microsoft.Win32;

namespace ADDinTTVB.Installer
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool silent = false;
            int waitPid = 0;
#if !UNINSTALLER
            bool relaunchWord = false;
            string relaunchWordPath = string.Empty;
#endif

            if (args != null)
            {
                foreach (string a in args)
                {
                    if (string.Equals(a, "/silent", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(a, "/s", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(a, "-silent", StringComparison.OrdinalIgnoreCase))
                    {
                        silent = true;
                    }
                    else if (a != null && a.StartsWith("/waitpid:", StringComparison.OrdinalIgnoreCase))
                    {
                        int.TryParse(a.Substring("/waitpid:".Length), out waitPid);
                    }
#if !UNINSTALLER
                    else if (a != null && a.StartsWith("/relaunch:", StringComparison.OrdinalIgnoreCase))
                    {
                        relaunchWord = true;
                        relaunchWordPath = a.Substring("/relaunch:".Length).Trim('"');
                    }
                    else if (string.Equals(a, "/relaunch", StringComparison.OrdinalIgnoreCase))
                    {
                        relaunchWord = true;
                    }
#endif
                }
            }

            if (silent)
            {
                try
                {
                    if (waitPid > 0)
                    {
                        InstallerCore.WaitForProcessExit(waitPid, 90000);
                        System.Threading.Thread.Sleep(600);
                    }
#if UNINSTALLER
                    InstallerCore.RunUninstall(null);
#else
                    InstallerCore.RunInstall(null);
                    if (relaunchWord)
                    {
                        string launchWord = !string.IsNullOrWhiteSpace(relaunchWordPath) && File.Exists(relaunchWordPath)
                            ? relaunchWordPath
                            : "WINWORD.EXE";
                        try
                        {
                            ProcessStartInfo psi = new ProcessStartInfo(launchWord);
                            psi.UseShellExecute = true;
                            Process.Start(psi);
                        }
                        catch { }
                    }
#endif
                    return 0;
                }
                catch
                {
                    return 1;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new InstallerForm());
            return 0;
        }
    }

    internal static class InstallerCore
    {
        private const string AddInName = "ADD-in TTVB";
        private const string ExpectedCertThumbprint = "B74DDA8ACC33CA09C8D579CF58A187DD61BADA61";
        private const string RegAddInSubKey = @"Software\Microsoft\Office\Word\Addins\ADD-in TTVB";
        private const string RegVstoInclusionKey = @"Software\Microsoft\VSTO\Security\Inclusion";

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteFile(string lpFileName);

        internal static string GetTargetDirectory()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                AddInName);
        }

        internal static void WaitForProcessExit(int pid, int timeoutMs)
        {
            DateTime deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
            while (DateTime.UtcNow < deadline)
            {
                bool running = false;
                try
                {
                    Process p = Process.GetProcessById(pid);
                    running = p != null && !p.HasExited;
                }
                catch
                {
                    running = false;
                }
                if (!running) return;
                System.Threading.Thread.Sleep(400);
            }
        }

        internal static bool IsWordRunning()
        {
            Process[] procs = Process.GetProcessesByName("WINWORD");
            return procs != null && procs.Length > 0;
        }

        internal static void CloseWordProcesses()
        {
            Process[] procs = Process.GetProcessesByName("WINWORD");
            if (procs == null) return;

            foreach (Process p in procs)
            {
                try
                {
                    if (!p.HasExited)
                    {
                        p.CloseMainWindow();
                        if (!p.WaitForExit(4000))
                        {
                            p.Kill();
                            p.WaitForExit(3000);
                        }
                    }
                }
                catch
                {
                }
            }
        }

        internal static bool IsAdministrator()
        {
            try
            {
                WindowsIdentity id = WindowsIdentity.GetCurrent();
                WindowsPrincipal principal = new WindowsPrincipal(id);
                return principal.IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch
            {
                return false;
            }
        }

        internal static bool IsVstoRuntimeInstalled()
        {
            try
            {
                using (RegistryKey hklm64 = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey k64 = hklm64.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R"))
                {
                    if (k64 != null) return true;
                }
            }
            catch { }

            try
            {
                using (RegistryKey hklm32 = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32))
                using (RegistryKey k32 = hklm32.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\v4R"))
                {
                    if (k32 != null) return true;
                }
            }
            catch { }

            return false;
        }

        internal static void RunInstall(Action<int, string> report)
        {
            Report(report, 10, "Đang giải nén tệp Add-in vào thư mục cài đặt...");
            string targetDir = GetTargetDirectory();
            if (!Directory.Exists(targetDir))
            {
                Directory.CreateDirectory(targetDir);
            }

            ExtractEmbeddedPayload(targetDir);

            Report(report, 35, "Đang gỡ cờ chặn bảo mật Windows (Unblock)...");
            UnblockDirectoryFiles(targetDir);

            string vstoPath = Path.Combine(targetDir, "ADD-in TTVB.vsto");
            if (!File.Exists(vstoPath))
            {
                throw new FileNotFoundException("Không tìm thấy tệp ADD-in TTVB.vsto sau khi giải nén.", vstoPath);
            }

            Report(report, 55, "Đang cài đặt chứng chỉ tin cậy (Root & TrustedPublisher)...");
            TrustVstoManifestCertificate(vstoPath);

            Report(report, 70, "Đang đăng ký VSTO Security Inclusion List...");
            RegisterVstoInclusion(vstoPath);

            Report(report, 85, "Đang dọn danh sách chặn cũ và đăng ký Add-in với Word...");
            ClearWordDisabledItems();

            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RegAddInSubKey))
            {
                if (key == null)
                {
                    throw new InvalidOperationException("Không thể tạo khóa Registry đăng ký Add-in Word.");
                }
                string manifestUri = new Uri(vstoPath).AbsoluteUri + "|vstolocal";
                key.SetValue("Manifest", manifestUri, RegistryValueKind.String);
                key.SetValue("FriendlyName", AddInName, RegistryValueKind.String);
                key.SetValue("Description", "ADD-in TTVB - Chuẩn hóa văn bản NĐ 30 & Đảng 05-HD/VPTW (Được Phạm)", RegistryValueKind.String);
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
            }

            Report(report, 100, "Cài đặt ADD-in TTVB hoàn tất!");
        }

        internal static void RunUninstall(Action<int, string> report)
        {
            Report(report, 20, "Đang xóa đăng ký Add-in khỏi Microsoft Word...");
            try
            {
                Registry.CurrentUser.DeleteSubKeyTree(RegAddInSubKey, false);
            }
            catch { }

            Report(report, 50, "Đang dọn danh sách tin cậy VSTO Security Inclusion...");
            try
            {
                using (RegistryKey inc = Registry.CurrentUser.OpenSubKey(RegVstoInclusionKey, true))
                {
                    if (inc != null)
                    {
                        string[] subNames = inc.GetSubKeyNames();
                        foreach (string sub in subNames)
                        {
                            using (RegistryKey sk = inc.OpenSubKey(sub))
                            {
                                string url = sk != null ? sk.GetValue("Url") as string : null;
                                if (!string.IsNullOrEmpty(url) &&
                                    (url.IndexOf("ADD-in%20TTVB.vsto", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     url.IndexOf("ADD-in TTVB.vsto", StringComparison.OrdinalIgnoreCase) >= 0))
                                {
                                    inc.DeleteSubKeyTree(sub, false);
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            Report(report, 80, "Đang xóa thư mục chương trình...");
            string targetDir = GetTargetDirectory();
            if (Directory.Exists(targetDir))
            {
                for (int i = 0; i < 6; i++)
                {
                    try
                    {
                        Directory.Delete(targetDir, true);
                        break;
                    }
                    catch
                    {
                        System.Threading.Thread.Sleep(400);
                    }
                }
            }

            Report(report, 100, "Đã gỡ cài đặt ADD-in TTVB hoàn toàn!");
        }

        private static void ExtractEmbeddedPayload(string targetDir)
        {
            string rootFull = Path.GetFullPath(targetDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;

            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream stream = asm.GetManifestResourceStream("Payload.zip"))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("Gói cài đặt thiếu dữ liệu tài nguyên Payload.zip.");
                }

                using (ZipArchive archive = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name))
                        {
                            continue;
                        }

                        string destPath = Path.GetFullPath(Path.Combine(targetDir, entry.FullName));
                        if (!destPath.StartsWith(rootFull, StringComparison.OrdinalIgnoreCase))
                        {
                            throw new InvalidOperationException("Phát hiện đường dẫn tệp nén không hợp lệ (Zip-Slip): " + entry.FullName);
                        }

                        string destDir = Path.GetDirectoryName(destPath);
                        if (!string.IsNullOrEmpty(destDir) && !Directory.Exists(destDir))
                        {
                            Directory.CreateDirectory(destDir);
                        }

                        for (int attempt = 0; attempt < 10; attempt++)
                        {
                            try
                            {
                                entry.ExtractToFile(destPath, true);
                                break;
                            }
                            catch
                            {
                                if (attempt == 9) throw;
                                System.Threading.Thread.Sleep(350);
                            }
                        }
                    }
                }
            }
        }

        private static void UnblockDirectoryFiles(string rootDir)
        {
            try
            {
                string[] files = Directory.GetFiles(rootDir, "*", SearchOption.AllDirectories);
                foreach (string f in files)
                {
                    try
                    {
                        DeleteFile(f + ":Zone.Identifier");
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static void TrustVstoManifestCertificate(string vstoPath)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            XmlReaderSettings readerSettings = new XmlReaderSettings();
            readerSettings.DtdProcessing = DtdProcessing.Prohibit;
            readerSettings.XmlResolver = null;
            using (XmlReader xr = XmlReader.Create(vstoPath, readerSettings))
            {
                doc.Load(xr);
            }

            XmlNode certNode = doc.SelectSingleNode("//*[local-name()='X509Certificate']");
            if (certNode == null || string.IsNullOrWhiteSpace(certNode.InnerText))
            {
                throw new InvalidOperationException("Tệp manifest VSTO không chứa chứng chỉ chữ ký số.");
            }

            byte[] rawBytes = Convert.FromBase64String(certNode.InnerText.Trim());
            X509Certificate2 cert = new X509Certificate2(rawBytes);
            string actualThumbprint = (cert.Thumbprint ?? string.Empty).Replace(" ", string.Empty);
            if (!string.Equals(actualThumbprint, ExpectedCertThumbprint, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException(
                    "Chứng chỉ chữ ký số trong gói cài đặt không khớp tác giả phát hành (" + actualThumbprint + ").");
            }

            bool machineOk = false;
            if (IsAdministrator())
            {
                try
                {
                    AddCertIfMissing(cert, StoreName.Root, StoreLocation.LocalMachine);
                    AddCertIfMissing(cert, StoreName.TrustedPublisher, StoreLocation.LocalMachine);
                    AddCertIfMissing(cert, StoreName.TrustedPublisher, StoreLocation.CurrentUser);
                    machineOk = true;
                }
                catch
                {
                    machineOk = false;
                }
            }

            if (!machineOk)
            {
                if (!HasCert(cert.Thumbprint, StoreName.Root, StoreLocation.LocalMachine) &&
                    !HasCert(cert.Thumbprint, StoreName.Root, StoreLocation.CurrentUser))
                {
                    AddCertIfMissing(cert, StoreName.Root, StoreLocation.CurrentUser);
                }
                AddCertIfMissing(cert, StoreName.TrustedPublisher, StoreLocation.CurrentUser);
            }
        }

        private static bool HasCert(string thumbprint, StoreName name, StoreLocation location)
        {
            try
            {
                X509Store store = new X509Store(name, location);
                store.Open(OpenFlags.ReadOnly);
                try
                {
                    return store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, false).Count > 0;
                }
                finally
                {
                    store.Close();
                }
            }
            catch
            {
                return false;
            }
        }

        private static void AddCertIfMissing(X509Certificate2 cert, StoreName name, StoreLocation location)
        {
            if (HasCert(cert.Thumbprint, name, location))
            {
                return;
            }

            X509Store store = new X509Store(name, location);
            store.Open(OpenFlags.ReadWrite);
            try
            {
                store.Add(cert);
            }
            finally
            {
                store.Close();
            }
        }

        private static void RegisterVstoInclusion(string vstoPath)
        {
            try
            {
                XmlDocument doc = new XmlDocument();
                doc.Load(vstoPath);
                XmlNode rsaNode = doc.SelectSingleNode("//*[local-name()='KeyInfo' and @Id='StrongNameKeyInfo']//*[local-name()='RSAKeyValue']")
                                  ?? doc.SelectSingleNode("//*[local-name()='RSAKeyValue']");
                if (rsaNode == null) return;

                string vstoUri = new Uri(vstoPath).AbsoluteUri;
                using (RegistryKey baseKey = Registry.CurrentUser.CreateSubKey(RegVstoInclusionKey))
                {
                    if (baseKey == null) return;

                    foreach (string sub in baseKey.GetSubKeyNames())
                    {
                        using (RegistryKey sk = baseKey.OpenSubKey(sub))
                        {
                            string existingUrl = sk != null ? sk.GetValue("Url") as string : null;
                            if (string.Equals(existingUrl, vstoUri, StringComparison.OrdinalIgnoreCase))
                            {
                                baseKey.DeleteSubKeyTree(sub, false);
                            }
                        }
                    }

                    using (RegistryKey entry = baseKey.CreateSubKey(Guid.NewGuid().ToString()))
                    {
                        if (entry != null)
                        {
                            entry.SetValue("Url", vstoUri, RegistryValueKind.String);
                            entry.SetValue("PublicKey", rsaNode.OuterXml, RegistryValueKind.String);
                        }
                    }
                }
            }
            catch { }
        }

        private static void ClearWordDisabledItems()
        {
            try
            {
                using (RegistryKey office = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office"))
                {
                    if (office == null) return;
                    foreach (string ver in office.GetSubKeyNames())
                    {
                        using (RegistryKey disabled = office.OpenSubKey(ver + @"\Word\Resiliency\DisabledItems", true))
                        {
                            if (disabled == null) continue;
                            foreach (string valName in disabled.GetValueNames())
                            {
                                byte[] raw = disabled.GetValue(valName) as byte[];
                                if (raw == null) continue;
                                string decoded = Encoding.Unicode.GetString(raw);
                                if (decoded.IndexOf(AddInName, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    disabled.DeleteValue(valName, false);
                                }
                            }
                        }
                    }
                }
            }
            catch { }
        }

        private static void Report(Action<int, string> report, int percent, string message)
        {
            if (report != null)
            {
                report(percent, message);
            }
        }
    }

    internal sealed class InstallerForm : Form
    {
        private readonly Label _lblStatus;
        private readonly ProgressBar _progress;
        private readonly TextBox _txtInfo;
        private readonly Button _btnPrimary;
        private readonly Button _btnClose;
#if !UNINSTALLER
        private bool _completed;
#endif

        internal InstallerForm()
        {
            string appVer = Application.ProductVersion;
#if UNINSTALLER
            Text = "Gỡ cài đặt ADD-in TTVB";
#else
            Text = "Cài đặt ADD-in TTVB v" + appVer;
#endif
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            ClientSize = new Size(540, 340);
            BackColor = Color.White;

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch { }

            Panel banner = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = Color.FromArgb(241, 245, 253)
            };

            PictureBox picLogo = new PictureBox
            {
                Location = new Point(14, 10),
                Size = new Size(64, 48),
                SizeMode = PictureBoxSizeMode.Zoom,
                Image = LoadEmbeddedLogo()
            };

            Label lblTitle = new Label
            {
#if UNINSTALLER
                Text = "Gỡ cài đặt Add-in Chuẩn hóa Văn bản",
#else
                Text = "Cài đặt Add-in Chuẩn hóa Văn bản v" + appVer,
#endif
                UseMnemonic = false,
                Font = new Font("Segoe UI", 11f, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 42, 86),
                Location = new Point(88, 12),
                Size = new Size(436, 24)
            };

            Label lblSub = new Label
            {
                Text = "Nghị định 30/2020/NĐ-CP & Đảng 05-HD/VPTW • Được Phạm (IT Engineer)",
                UseMnemonic = false,
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(82, 98, 126),
                Location = new Point(88, 38),
                Size = new Size(436, 18)
            };

            Panel div = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 1,
                BackColor = Color.FromArgb(212, 222, 238)
            };

            banner.Controls.Add(picLogo);
            banner.Controls.Add(lblTitle);
            banner.Controls.Add(lblSub);
            banner.Controls.Add(div);

            _lblStatus = new Label
            {
                Location = new Point(18, 84),
                Size = new Size(504, 24),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
#if UNINSTALLER
                Text = "Sẵn sàng gỡ bỏ ADD-in TTVB khỏi Microsoft Word."
#else
                Text = "Sẵn sàng cài đặt ADD-in TTVB vào Microsoft Word."
#endif
            };

            _progress = new ProgressBar
            {
                Location = new Point(18, 114),
                Size = new Size(504, 20),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };

            _txtInfo = new TextBox
            {
                Location = new Point(18, 146),
                Size = new Size(504, 122),
                Multiline = true,
                ReadOnly = true,
                BackColor = Color.FromArgb(248, 250, 252),
                BorderStyle = BorderStyle.FixedSingle,
                ScrollBars = ScrollBars.Vertical,
#if UNINSTALLER
                Text =
                    "Thao tác sẽ thực hiện:\r\n" +
                    "• Xóa đăng ký Add-in khỏi Microsoft Word.\r\n" +
                    "• Dọn khóa tin cậy VSTO Security Inclusion.\r\n" +
                    "• Xóa thư mục cài đặt tại: " + InstallerCore.GetTargetDirectory()
#else
                Text =
                    "Thư mục cài đặt: " + InstallerCore.GetTargetDirectory() + "\r\n\r\n" +
                    "Quá trình cài đặt sẽ tự động:\r\n" +
                    "• Gỡ cờ chặn bảo mật tệp tải về từ Internet/Zalo.\r\n" +
                    "• Nạp chứng chỉ tin cậy (Root & TrustedPublisher) + VSTO Inclusion.\r\n" +
                    "• Đăng ký 2 tab 'Thể thức NĐ 30' & 'Thể thức Đảng (05-HD)' vào Word.\r\n" +
                    "(Nếu Windows hiện hộp thoại Security Warning hỏi cài chứng chỉ, hãy bấm YES.)"
#endif
            };

            _btnPrimary = new Button
            {
                Location = new Point(256, 286),
                Size = new Size(168, 34),
#if UNINSTALLER
                Text = "Gỡ cài đặt ngay",
                BackColor = Color.FromArgb(185, 28, 28),
#else
                Text = "Cài đặt ngay",
                BackColor = Color.FromArgb(26, 86, 219),
#endif
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };
            _btnPrimary.FlatAppearance.BorderSize = 0;
            _btnPrimary.Click += OnPrimaryClicked;

            _btnClose = new Button
            {
                Location = new Point(432, 286),
                Size = new Size(90, 34),
                Text = "Đóng"
            };
            _btnClose.Click += delegate { Close(); };

            AcceptButton = _btnPrimary;
            CancelButton = _btnClose;

            Controls.Add(banner);
            Controls.Add(_lblStatus);
            Controls.Add(_progress);
            Controls.Add(_txtInfo);
            Controls.Add(_btnPrimary);
            Controls.Add(_btnClose);
        }

        private void OnPrimaryClicked(object sender, EventArgs e)
        {
#if !UNINSTALLER
            if (_completed)
            {
                try
                {
                    Process.Start("WINWORD.EXE");
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Không mở được Word tự động: " + ex.Message, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                Close();
                return;
            }
#endif

            if (InstallerCore.IsWordRunning())
            {
                DialogResult ask = MessageBox.Show(
                    "Microsoft Word đang mở. Cần đóng Word trước khi tiếp tục.\r\n\r\nBấm YES để tự động đóng Word ngay (hãy lưu tài liệu trước nếu cần), hoặc NO để tự đóng thủ công.",
                    "Đóng Microsoft Word",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);
                if (ask != DialogResult.Yes)
                {
                    return;
                }
                InstallerCore.CloseWordProcesses();
                if (InstallerCore.IsWordRunning())
                {
                    MessageBox.Show("Microsoft Word vẫn đang chạy. Vui lòng lưu tài liệu và đóng hết cửa sổ Word rồi thử lại.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            _btnPrimary.Enabled = false;
            _btnClose.Enabled = false;
            _txtInfo.Clear();

            try
            {
                Action<int, string> progressCallback = delegate(int pct, string msg)
                {
                    _progress.Value = Math.Max(0, Math.Min(100, pct));
                    _lblStatus.Text = msg;
                    _txtInfo.AppendText("• " + msg + "\r\n");
                    Application.DoEvents();
                };

#if UNINSTALLER
                InstallerCore.RunUninstall(progressCallback);
                _lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
                _txtInfo.AppendText("\r\nHoàn tất gỡ cài đặt. Có thể đóng cửa sổ này.");
                _btnPrimary.Visible = false;
#else
                InstallerCore.RunInstall(progressCallback);
                _lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
                _completed = true;
                _btnPrimary.Text = "Mở Microsoft Word";
                _btnPrimary.BackColor = Color.FromArgb(22, 163, 74);
                _btnPrimary.Enabled = true;

                if (!InstallerCore.IsVstoRuntimeInstalled())
                {
                    _txtInfo.AppendText("\r\n[LƯU Ý] Máy chưa phát hiện Visual Studio 2010 Tools for Office Runtime.\r\nNếu mở Word chưa thấy tab Add-in, hãy tải và cài VSTO Runtime tại: https://www.microsoft.com/en-us/download/details.aspx?id=105522\r\n");
                }
                else
                {
                    _txtInfo.AppendText("\r\nSẵn sàng! Bấm 'Mở Microsoft Word' và xem 2 tab: 'Thể thức NĐ 30' & 'Thể thức Đảng (05-HD)'.");
                }
#endif
            }
            catch (Exception ex)
            {
                _lblStatus.ForeColor = Color.DarkRed;
                _lblStatus.Text = "Quá trình gặp lỗi!";
                _txtInfo.AppendText("\r\n[LỖI] " + ex.Message + "\r\n");
                _btnPrimary.Enabled = true;
            }
            finally
            {
                _btnClose.Enabled = true;
            }
        }

        private static Image LoadEmbeddedLogo()
        {
            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream s = asm.GetManifestResourceStream("logo.png"))
                {
                    if (s != null)
                    {
                        using (Image raw = Image.FromStream(s))
                        {
                            return new Bitmap(raw);
                        }
                    }
                }
            }
            catch { }
            return null;
        }
    }
}
