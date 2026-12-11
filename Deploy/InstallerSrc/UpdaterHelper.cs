using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using System.Xml;
using Microsoft.Win32;

namespace ADDinTTVB.Updater
{
    internal static class Program
    {
        private const string AddInName = "ADD-in TTVB";
        private const string ExpectedCertThumbprint = "B74DDA8ACC33CA09C8D579CF58A187DD61BADA61";
        private const string RegAddInSubKey = @"Software\Microsoft\Office\Word\Addins\ADD-in TTVB";
        private const string RegVstoInclusionKey = @"Software\Microsoft\VSTO\Security\Inclusion";

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteFile(string lpFileName);

        [STAThread]
        private static int Main(string[] args)
        {
            if (args == null || args.Length < 3)
            {
                return 2;
            }

            int wordPid = 0;
            int.TryParse(args[0], out wordPid);
            string sourceDir = args[1];
            string targetDir = args[2];
            string wordExe = args.Length >= 4 ? args[3] : string.Empty;

            StringBuilder log = new StringBuilder();
            log.AppendLine("=== ADD-in TTVB Auto-Updater " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " ===");
            log.AppendLine("wordPid=" + wordPid);
            log.AppendLine("sourceDir=" + sourceDir);
            log.AppendLine("targetDir=" + targetDir);
            log.AppendLine("wordExe=" + wordExe);

            try
            {
                if (wordPid > 0)
                {
                    WaitForProcessExit(wordPid, 90000);
                }
                Thread.Sleep(700);

                if (string.IsNullOrWhiteSpace(sourceDir) || !Directory.Exists(sourceDir))
                {
                    throw new DirectoryNotFoundException("Không tìm thấy thư mục nguồn cập nhật: " + sourceDir);
                }

                if (!Directory.Exists(targetDir))
                {
                    Directory.CreateDirectory(targetDir);
                }

                CopyDirectoryWithRetry(sourceDir, targetDir);
                log.AppendLine("Copied files to targetDir.");

                UnblockDirectoryFiles(targetDir);

                string vstoPath = Path.Combine(targetDir, "ADD-in TTVB.vsto");
                if (!File.Exists(vstoPath))
                {
                    throw new FileNotFoundException("Không tìm thấy tệp ADD-in TTVB.vsto sau khi cập nhật.", vstoPath);
                }

                TrustVstoAndRegisterInclusion(vstoPath);
                log.AppendLine("Verified certificate and registered VSTO inclusion.");

                ClearWordDisabledItems();
                RegisterWordAddinManifest(vstoPath);
                log.AppendLine("Registered Word Add-in manifest.");

                string launchWord = ResolveWordExecutable(wordExe);
                log.AppendLine("Launching Word: " + launchWord);
                WriteLogSafe(log.ToString());

                if (!string.IsNullOrWhiteSpace(launchWord))
                {
                    try
                    {
                        ProcessStartInfo psi = new ProcessStartInfo(launchWord);
                        psi.UseShellExecute = true;
                        Process.Start(psi);
                    }
                    catch { }
                }

                return 0;
            }
            catch (Exception ex)
            {
                log.AppendLine("ERROR: " + ex.ToString());
                WriteLogSafe(log.ToString());
                MessageBox.Show(
                    "Không thể hoàn tất tự động cập nhật Add-in TTVB.\nChi tiết: " + ex.Message +
                    "\n\nBạn có thể chạy tệp Setup_ADD-in_TTVB.exe để cập nhật trực tiếp.",
                    "Lỗi cập nhật ADD-in TTVB",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return 1;
            }
        }

        private static void WaitForProcessExit(int pid, int timeoutMs)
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

                if (!running)
                {
                    return;
                }
                Thread.Sleep(400);
            }

            throw new TimeoutException("Microsoft Word chưa đóng trong thời gian chờ để thay thế tệp cập nhật.");
        }

        private static void CopyDirectoryWithRetry(string sourceDir, string targetDir)
        {
            string[] files = Directory.GetFiles(sourceDir, "*", SearchOption.AllDirectories);
            string sourceRoot = Path.GetFullPath(sourceDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;

            for (int attempt = 0; attempt < 25; attempt++)
            {
                try
                {
                    foreach (string srcFile in files)
                    {
                        string fullSrc = Path.GetFullPath(srcFile);
                        string relPath = fullSrc.Substring(sourceRoot.Length);
                        string destFile = Path.Combine(targetDir, relPath);
                        string destParent = Path.GetDirectoryName(destFile);
                        if (!string.IsNullOrEmpty(destParent) && !Directory.Exists(destParent))
                        {
                            Directory.CreateDirectory(destParent);
                        }
                        File.Copy(fullSrc, destFile, true);
                    }
                    return;
                }
                catch
                {
                    if (attempt == 24)
                    {
                        throw;
                    }
                    Thread.Sleep(500);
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
                    try { DeleteFile(f + ":Zone.Identifier"); } catch { }
                }
            }
            catch { }
        }

        private static void TrustVstoAndRegisterInclusion(string vstoPath)
        {
            XmlDocument doc = new XmlDocument();
            doc.XmlResolver = null;
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            using (XmlReader xr = XmlReader.Create(vstoPath, settings))
            {
                doc.Load(xr);
            }

            XmlNode certNode = doc.SelectSingleNode("//*[local-name()='X509Certificate']");
            if (certNode == null || string.IsNullOrWhiteSpace(certNode.InnerText))
            {
                throw new InvalidOperationException("Tệp VSTO cập nhật không chứa chứng chỉ chữ ký số.");
            }

            byte[] rawBytes = Convert.FromBase64String(certNode.InnerText.Trim());
            X509Certificate2 cert = new X509Certificate2(rawBytes);
            string thumb = (cert.Thumbprint ?? string.Empty).Replace(" ", string.Empty);
            if (!string.Equals(thumb, ExpectedCertThumbprint, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Chứng chỉ cập nhật không khớp tác giả phát hành (" + thumb + ").");
            }

            if (!HasCert(cert.Thumbprint, StoreName.Root, StoreLocation.LocalMachine) &&
                !HasCert(cert.Thumbprint, StoreName.Root, StoreLocation.CurrentUser))
            {
                AddCertIfMissing(cert, StoreName.Root, StoreLocation.CurrentUser);
            }
            AddCertIfMissing(cert, StoreName.TrustedPublisher, StoreLocation.CurrentUser);

            XmlNode rsaNode = doc.SelectSingleNode("//*[local-name()='KeyInfo' and @Id='StrongNameKeyInfo']//*[local-name()='RSAKeyValue']");
            if (rsaNode == null)
            {
                rsaNode = doc.SelectSingleNode("//*[local-name()='RSAKeyValue']");
            }
            if (rsaNode != null)
            {
                string vstoUri = new Uri(vstoPath).AbsoluteUri;
                using (RegistryKey baseKey = Registry.CurrentUser.CreateSubKey(RegVstoInclusionKey))
                {
                    if (baseKey != null)
                    {
                        foreach (string sub in baseKey.GetSubKeyNames())
                        {
                            using (RegistryKey sk = baseKey.OpenSubKey(sub))
                            {
                                string existingUrl = sk != null ? sk.GetValue("Url") as string : null;
                                if (!string.IsNullOrEmpty(existingUrl) &&
                                    (string.Equals(existingUrl, vstoUri, StringComparison.OrdinalIgnoreCase) ||
                                     existingUrl.IndexOf("ADD-in%20TTVB.vsto", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     existingUrl.IndexOf("ADD-in TTVB.vsto", StringComparison.OrdinalIgnoreCase) >= 0))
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

        private static void RegisterWordAddinManifest(string vstoPath)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RegAddInSubKey))
            {
                if (key == null)
                {
                    throw new InvalidOperationException("Không thể ghi khóa Registry đăng ký Add-in Word.");
                }
                string manifestUri = new Uri(vstoPath).AbsoluteUri + "|vstolocal";
                key.SetValue("Manifest", manifestUri, RegistryValueKind.String);
                key.SetValue("FriendlyName", AddInName, RegistryValueKind.String);
                key.SetValue("Description", "ADD-in TTVB - Chuẩn hóa văn bản NĐ 30 & Đảng 05-HD/VPTW (Được Phạm)", RegistryValueKind.String);
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
            }
        }

        private static string ResolveWordExecutable(string candidate)
        {
            if (!string.IsNullOrWhiteSpace(candidate) && File.Exists(candidate))
            {
                return candidate;
            }

            string[] regPaths =
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"
            };
            foreach (string rp in regPaths)
            {
                try
                {
                    using (RegistryKey k = Registry.LocalMachine.OpenSubKey(rp))
                    {
                        string val = k != null ? k.GetValue(null) as string : null;
                        if (!string.IsNullOrWhiteSpace(val) && File.Exists(val.Trim('"')))
                        {
                            return val.Trim('"');
                        }
                    }
                }
                catch { }
            }

            return "WINWORD.EXE";
        }

        private static void WriteLogSafe(string content)
        {
            try
            {
                string logDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "ADD-in_TTVB");
                if (!Directory.Exists(logDir))
                {
                    Directory.CreateDirectory(logDir);
                }
                File.WriteAllText(Path.Combine(logDir, "updater.log"), content, Encoding.UTF8);
            }
            catch { }
        }
    }
}
