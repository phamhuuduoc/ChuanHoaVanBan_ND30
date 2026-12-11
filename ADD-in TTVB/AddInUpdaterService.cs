using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using Microsoft.Win32;

namespace ADD_in_TTVB
{
    internal enum UpdatePackageKind
    {
        Unknown = 0,
        ZipPackage = 1,
        ExeInstaller = 2,
        MsiInstaller = 3,
        VstoManifest = 4
    }

    internal sealed class UpdateCheckResult
    {
        public bool Success { get; set; }
        public bool IsUpdateAvailable { get; set; }
        public Version CurrentVersion { get; set; }
        public Version LatestVersion { get; set; }
        public string LatestVersionTag { get; set; } = string.Empty;
        public string ReleaseTitle { get; set; } = string.Empty;
        public string ReleaseNotes { get; set; } = string.Empty;
        public string DownloadUrl { get; set; } = string.Empty;
        public string PackageFileName { get; set; } = string.Empty;
        public long PackageSizeBytes { get; set; }
        public string ExpectedSha256 { get; set; } = string.Empty;
        public string ReleasePageUrl { get; set; } = string.Empty;
        public string CheckedFeedUrl { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
        public DateTime CheckedAt { get; set; } = DateTime.Now;

        public UpdatePackageKind PackageKind => AddInUpdaterService.DetectPackageKind(PackageFileName, DownloadUrl);
    }

    internal static class AddInUpdaterService
    {
        private const string WordAddinRegSubKey = @"Software\Microsoft\Office\Word\Addins\ADD-in TTVB";
        private const string GitHubAcceptHeader = "application/vnd.github+json";
        private const string UserAgentHeader = "ADD-in-TTVB-Updater/1.0";
        private const string TrustedPublisherThumbprint = "B74DDA8ACC33CA09C8D579CF58A187DD61BADA61";

        public static Version GetCurrentVersion()
        {
            Version ver = typeof(AddInUpdaterService).Assembly.GetName().Version;
            return NormalizeVersion(ver ?? new Version(1, 0, 0, 0));
        }

        public static string GetCurrentVersionDisplay()
        {
            Version v = GetCurrentVersion();
            return $"{v.Major}.{v.Minor}.{v.Build}.{v.Revision}";
        }

        public static Version NormalizeVersion(Version v)
        {
            if (v == null)
            {
                return new Version(1, 0, 0, 0);
            }
            return new Version(
                Math.Max(0, v.Major),
                Math.Max(0, v.Minor),
                Math.Max(0, v.Build),
                Math.Max(0, v.Revision));
        }

        public static bool TryParseVersion(string raw, out Version version)
        {
            version = null;
            if (string.IsNullOrWhiteSpace(raw))
            {
                return false;
            }

            string clean = raw.Trim();
            if (clean.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                clean = clean.Substring(1).Trim();
            }

            int dashIdx = clean.IndexOfAny(new[] { '-', '+' });
            if (dashIdx > 0)
            {
                clean = clean.Substring(0, dashIdx).Trim();
            }

            string[] parts = clean.Split('.');
            if (parts.Length < 2 || parts.Length > 4)
            {
                return false;
            }

            int[] nums = new int[4];
            for (int i = 0; i < parts.Length; i++)
            {
                if (!int.TryParse(parts[i], out int val) || val < 0)
                {
                    return false;
                }
                nums[i] = val;
            }

            version = new Version(nums[0], nums[1], nums[2], nums[3]);
            return true;
        }

        public static UpdatePackageKind DetectPackageKind(string fileName, string url)
        {
            string probe = !string.IsNullOrWhiteSpace(fileName) ? fileName : url;
            if (string.IsNullOrWhiteSpace(probe))
            {
                return UpdatePackageKind.Unknown;
            }

            string clean = probe.Split('?', '#')[0].Trim();
            if (clean.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            {
                return UpdatePackageKind.ZipPackage;
            }
            if (clean.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            {
                return UpdatePackageKind.ExeInstaller;
            }
            if (clean.EndsWith(".msi", StringComparison.OrdinalIgnoreCase))
            {
                return UpdatePackageKind.MsiInstaller;
            }
            if (clean.EndsWith(".vsto", StringComparison.OrdinalIgnoreCase))
            {
                return UpdatePackageKind.VstoManifest;
            }
            return UpdatePackageKind.Unknown;
        }

        public static Task<UpdateCheckResult> CheckForUpdatesAsync(string feedUrl)
        {
            return Task.Run(() => CheckForUpdatesSync(feedUrl));
        }

        public static UpdateCheckResult CheckForUpdatesSync(string feedUrl)
        {
            Version currentVersion = GetCurrentVersion();
            string resolvedFeed = ResolveFeedUrl(feedUrl);

            UpdateCheckResult result = new UpdateCheckResult
            {
                CurrentVersion = currentVersion,
                CheckedFeedUrl = resolvedFeed,
                CheckedAt = DateTime.Now
            };

            try
            {
                EnsureTlsSupport();

                List<string> candidateUrls = BuildCandidateUrls(resolvedFeed);
                string rawJson = null;
                string succeededUrl = resolvedFeed;
                Exception lastEx = null;

                foreach (string candidate in candidateUrls)
                {
                    try
                    {
                        rawJson = FetchManifestContent(candidate);
                        if (!string.IsNullOrWhiteSpace(rawJson))
                        {
                            succeededUrl = candidate;
                            break;
                        }
                    }
                    catch (Exception ex)
                    {
                        lastEx = ex;
                    }
                }

                if (string.IsNullOrWhiteSpace(rawJson))
                {
                    result.Success = false;
                    result.ErrorMessage = lastEx != null
                        ? FormatNetworkError(lastEx, resolvedFeed)
                        : "Không đọc được thông tin phiên bản từ nguồn cập nhật.";
                    return result;
                }

                result.CheckedFeedUrl = succeededUrl;
                if (!TryParseUpdateManifest(rawJson, succeededUrl, out ParsedRelease parsed, out string parseError))
                {
                    result.Success = false;
                    result.ErrorMessage = parseError;
                    return result;
                }

                Version normalizedRemote = NormalizeVersion(parsed.Version);
                result.Success = true;
                result.LatestVersion = normalizedRemote;
                result.LatestVersionTag = string.IsNullOrWhiteSpace(parsed.TagName)
                    ? normalizedRemote.ToString()
                    : parsed.TagName;
                result.ReleaseTitle = string.IsNullOrWhiteSpace(parsed.Title)
                    ? $"Phiên bản {normalizedRemote}"
                    : parsed.Title;
                result.ReleaseNotes = parsed.Notes ?? string.Empty;
                result.DownloadUrl = parsed.DownloadUrl ?? string.Empty;
                result.PackageFileName = parsed.FileName ?? string.Empty;
                result.PackageSizeBytes = parsed.SizeBytes;
                result.ExpectedSha256 = parsed.Sha256 ?? string.Empty;
                result.ReleasePageUrl = parsed.HtmlUrl ?? string.Empty;
                result.IsUpdateAvailable = normalizedRemote > currentVersion;

                return result;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.ErrorMessage = FormatNetworkError(ex, resolvedFeed);
                return result;
            }
        }

        public static async Task<string> DownloadUpdatePackageAsync(
            UpdateCheckResult release,
            Action<int, long, long> onProgress,
            CancellationToken cancellationToken)
        {
            if (release == null || string.IsNullOrWhiteSpace(release.DownloadUrl))
            {
                throw new InvalidOperationException("Phiên bản mới chưa có tệp cài đặt để tải về.");
            }

            EnsureTlsSupport();
            EnsureSafeSourceUrl(release.DownloadUrl);

            string stagingRoot = CreateStagingDirectory();
            string fileName = !string.IsNullOrWhiteSpace(release.PackageFileName)
                ? Path.GetFileName(release.PackageFileName)
                : ExtractFileNameFromUrl(release.DownloadUrl);

            if (string.IsNullOrWhiteSpace(fileName))
            {
                fileName = "ADD-in_TTVB_Update.zip";
            }

            string destinationPath = Path.Combine(stagingRoot, fileName);

            // Hỗ trợ nguồn nội bộ / mạng LAN (file://, UNC \\server\..., hoặc đường dẫn ổ đĩa)
            if (TryGetLocalPath(release.DownloadUrl, out string localSourcePath))
            {
                if (!File.Exists(localSourcePath))
                {
                    throw new FileNotFoundException("Không tìm thấy gói cập nhật tại nguồn nội bộ.", localSourcePath);
                }

                long totalLen = new FileInfo(localSourcePath).Length;
                onProgress?.Invoke(10, 0, totalLen);
                await Task.Run(() => File.Copy(localSourcePath, destinationPath, overwrite: true), cancellationToken);
                onProgress?.Invoke(100, totalLen, totalLen);
            }
            else
            {
                await DownloadWithRetryAsync(release.DownloadUrl, destinationPath, onProgress, cancellationToken);
            }

            FileInfo fi = new FileInfo(destinationPath);
            if (!fi.Exists || fi.Length == 0)
            {
                throw new InvalidDataException("Tệp tải về bị rỗng hoặc bị gián đoạn.");
            }

            if (!string.IsNullOrWhiteSpace(release.ExpectedSha256))
            {
                string expectedClean = release.ExpectedSha256.Trim();
                if (!Regex.IsMatch(expectedClean, "^[0-9a-fA-F]{64}$"))
                {
                    TryDeleteFile(destinationPath);
                    throw new InvalidDataException("Mã kiểm tra SHA-256 từ máy chủ không đúng định dạng hợp lệ.");
                }

                string actualHash = ComputeSha256Hex(destinationPath);
                if (!string.Equals(actualHash, expectedClean, StringComparison.OrdinalIgnoreCase))
                {
                    TryDeleteFile(destinationPath);
                    throw new InvalidDataException(
                        "Mã kiểm tra toàn vẹn SHA-256 không khớp. Tệp có thể bị chỉnh sửa hoặc tải lỗi.");
                }
            }

            return destinationPath;
        }

        public static string GetTargetInstallDirectory()
        {
            string standardDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ADD-in TTVB");

            string registryDir = TryGetManifestDirectoryFromRegistry();
            if (IsUsableInstallDirectory(registryDir))
            {
                return registryDir;
            }

            string currentAsmDir = Path.GetDirectoryName(typeof(AddInUpdaterService).Assembly.Location);
            if (IsUsableInstallDirectory(currentAsmDir))
            {
                return currentAsmDir;
            }

            return standardDir;
        }

        private static bool IsUsableInstallDirectory(string dir)
        {
            if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir))
            {
                return false;
            }

            if (dir.IndexOf(@"\Apps\2.0\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                dir.IndexOf(@"\Downloads\", StringComparison.OrdinalIgnoreCase) >= 0 ||
                dir.IndexOf(@"\AppData\Local\Temp\", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return false;
            }

            return CanWriteDirectory(dir);
        }

        private static bool CanWriteDirectory(string dir)
        {
            try
            {
                string probe = Path.Combine(dir, ".write_test_" + Guid.NewGuid().ToString("N"));
                using (FileStream fs = File.Create(probe))
                {
                }
                File.Delete(probe);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public static void PrepareAndLaunchUpdater(string downloadedPackagePath, string wordExePath, int wordProcessId)
        {
            if (string.IsNullOrWhiteSpace(downloadedPackagePath) || !File.Exists(downloadedPackagePath))
            {
                throw new FileNotFoundException("Không tìm thấy tệp gói cập nhật đã tải.", downloadedPackagePath);
            }

            string workDir = Path.GetDirectoryName(downloadedPackagePath);
            string targetDir = GetTargetInstallDirectory();
            string effectiveWordExe = string.IsNullOrWhiteSpace(wordExePath) ? "WINWORD.EXE" : wordExePath;
            UpdatePackageKind kind = DetectPackageKind(downloadedPackagePath, downloadedPackagePath);
            string scriptPath = Path.Combine(workDir, "apply_update.ps1");

            string psScript;
            if (kind == UpdatePackageKind.ZipPackage)
            {
                string extractDir = Path.Combine(workDir, "extracted");
                if (Directory.Exists(extractDir))
                {
                    Directory.Delete(extractDir, true);
                }

                SafeExtractZip(downloadedPackagePath, extractDir);
                string payloadRoot = ResolveExtractedPayloadDirectory(extractDir);
                if (File.Exists(Path.Combine(payloadRoot, "ADD-in TTVB.vsto")) &&
                    File.Exists(Path.Combine(payloadRoot, "ADD-in TTVB.dll")))
                {
                    VerifyPackagePublisherTrust(kind, payloadRoot);

                    string helperExe = FindFileRecursive(payloadRoot, "ADD-in_TTVB_Updater.exe")
                                       ?? FindFileRecursive(extractDir, "ADD-in_TTVB_Updater.exe");
                    if (!string.IsNullOrEmpty(helperExe))
                    {
                        VerifyExePublisherTrust(helperExe);
                        string stagedHelper = Path.Combine(workDir, "ADD-in_TTVB_Updater.exe");
                        File.Copy(helperExe, stagedHelper, overwrite: true);
                        LaunchProcess(
                            stagedHelper,
                            $"{wordProcessId} \"{payloadRoot}\" \"{targetDir}\" \"{effectiveWordExe}\"",
                            workDir);
                        return;
                    }

                    psScript = BuildZipUpdaterScript(wordProcessId, payloadRoot, targetDir, effectiveWordExe, workDir);
                }
                else
                {
                    string setupExe = FindFileRecursive(extractDir, "Setup_ADD-in_TTVB.exe");
                    if (!string.IsNullOrEmpty(setupExe))
                    {
                        VerifyExePublisherTrust(setupExe);
                        LaunchProcess(
                            setupExe,
                            $"/silent /waitpid:{wordProcessId} \"/relaunch:{effectiveWordExe}\"",
                            Path.GetDirectoryName(setupExe));
                        return;
                    }

                    throw new InvalidDataException("Gói ZIP cập nhật thiếu ADD-in TTVB.vsto hoặc ADD-in TTVB.dll.");
                }
            }
            else if (kind == UpdatePackageKind.ExeInstaller || kind == UpdatePackageKind.MsiInstaller)
            {
                VerifyPackagePublisherTrust(kind, downloadedPackagePath);
                if (kind == UpdatePackageKind.ExeInstaller &&
                    string.Equals(Path.GetFileName(downloadedPackagePath), "Setup_ADD-in_TTVB.exe", StringComparison.OrdinalIgnoreCase))
                {
                    LaunchProcess(
                        downloadedPackagePath,
                        $"/silent /waitpid:{wordProcessId} \"/relaunch:{effectiveWordExe}\"",
                        workDir);
                    return;
                }
                psScript = BuildInstallerUpdaterScript(wordProcessId, downloadedPackagePath, kind, effectiveWordExe, workDir);
            }
            else if (kind == UpdatePackageKind.VstoManifest)
            {
                VerifyPackagePublisherTrust(kind, downloadedPackagePath);
                psScript = BuildVstoUpdaterScript(wordProcessId, downloadedPackagePath, effectiveWordExe, workDir);
            }
            else
            {
                throw new NotSupportedException(
                    $"Định dạng gói cập nhật '{Path.GetExtension(downloadedPackagePath)}' chưa được hỗ trợ tự động cài đặt.");
            }

            // Fallback: Ghi UTF-8 có BOM để Windows PowerShell 5.1 đọc đúng đường dẫn tiếng Việt
            File.WriteAllText(scriptPath, psScript, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            LaunchProcess(
                "powershell.exe",
                $"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"{scriptPath}\"",
                workDir);
        }

        private static string ResolveExtractedPayloadDirectory(string extractRoot)
        {
            string directDll = Path.Combine(extractRoot, "ADD-in TTVB.dll");
            if (File.Exists(directDll))
            {
                return extractRoot;
            }

            string[] vstoMatches = Directory.GetFiles(extractRoot, "ADD-in TTVB.vsto", SearchOption.AllDirectories);
            if (vstoMatches != null)
            {
                foreach (string vstoPath in vstoMatches)
                {
                    string candidateDir = Path.GetDirectoryName(vstoPath);
                    if (!string.IsNullOrEmpty(candidateDir) &&
                        File.Exists(Path.Combine(candidateDir, "ADD-in TTVB.dll")))
                    {
                        return candidateDir;
                    }
                }
            }

            string[] nested = Directory.GetFiles(extractRoot, "ADD-in TTVB.dll", SearchOption.AllDirectories);
            if (nested != null && nested.Length > 0)
            {
                return Path.GetDirectoryName(nested[0]);
            }

            string[] subDirs = Directory.GetDirectories(extractRoot);
            if (subDirs.Length == 1 && Directory.GetFiles(extractRoot).Length == 0)
            {
                return subDirs[0];
            }

            return extractRoot;
        }

        private static string BuildZipUpdaterScript(
            int wordPid,
            string sourceDir,
            string targetDir,
            string wordExePath,
            string workDir)
        {
            string sSrc = EscapePsSingleQuoted(sourceDir);
            string sTarget = EscapePsSingleQuoted(targetDir);
            string sWordExe = EscapePsSingleQuoted(string.IsNullOrWhiteSpace(wordExePath) ? "WINWORD.EXE" : wordExePath);
            string sWork = EscapePsSingleQuoted(workDir);

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("$ErrorActionPreference = 'SilentlyContinue'");
            sb.AppendLine($"$wordPid = {wordPid}");
            sb.AppendLine($"$sourceDir = '{sSrc}'");
            sb.AppendLine($"$targetDir = '{sTarget}'");
            sb.AppendLine($"$wordExe = '{sWordExe}'");
            sb.AppendLine($"$workDir = '{sWork}'");
            sb.AppendLine();
            AppendWaitForWordExit(sb);
            sb.AppendLine("Start-Sleep -Milliseconds 700");
            sb.AppendLine("if (-not (Test-Path -LiteralPath $targetDir)) { New-Item -ItemType Directory -Path $targetDir -Force | Out-Null }");
            sb.AppendLine("$copied = $false");
            sb.AppendLine("for ($i = 0; $i -lt 25; $i++) {");
            sb.AppendLine("    try {");
            sb.AppendLine("        Copy-Item -Path (Join-Path $sourceDir '*') -Destination $targetDir -Recurse -Force -ErrorAction Stop");
            sb.AppendLine("        $copied = $true");
            sb.AppendLine("        break");
            sb.AppendLine("    } catch {");
            sb.AppendLine("        Start-Sleep -Milliseconds 500");
            sb.AppendLine("    }");
            sb.AppendLine("}");
            sb.AppendLine("if ($copied) {");
            sb.AppendLine("    Get-ChildItem -LiteralPath $targetDir -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue");
            sb.AppendLine("    try {");
            sb.AppendLine("        Get-ChildItem -Path 'HKCU:\\Software\\Microsoft\\Office' -ErrorAction SilentlyContinue | ForEach-Object {");
            sb.AppendLine("            $dk = Join-Path $_.PSPath 'Word\\Resiliency\\DisabledItems'");
            sb.AppendLine("            if (Test-Path $dk) {");
            sb.AppendLine("                $props = Get-ItemProperty -Path $dk -ErrorAction SilentlyContinue");
            sb.AppendLine("                foreach ($p in $props.PSObject.Properties) {");
            sb.AppendLine("                    if ($p.Value -is [byte[]] -and ([System.Text.Encoding]::Unicode.GetString($p.Value) -match 'ADD-in TTVB')) {");
            sb.AppendLine("                        Remove-ItemProperty -Path $dk -Name $p.Name -ErrorAction SilentlyContinue");
            sb.AppendLine("                    }");
            sb.AppendLine("                }");
            sb.AppendLine("            }");
            sb.AppendLine("        }");
            sb.AppendLine("    } catch {}");
            sb.AppendLine("    $vstoPath = Join-Path $targetDir 'ADD-in TTVB.vsto'");
            sb.AppendLine("    if (Test-Path -LiteralPath $vstoPath) {");
            AppendTrustVstoScriptBlock(sb, "$vstoPath");
            sb.AppendLine("        $regPath = 'HKCU:\\Software\\Microsoft\\Office\\Word\\Addins\\ADD-in TTVB'");
            sb.AppendLine("        if (-not (Test-Path $regPath)) { New-Item -Path $regPath -Force | Out-Null }");
            sb.AppendLine("        $uri = ([System.Uri]$vstoPath).AbsoluteUri + '|vstolocal'");
            sb.AppendLine("        Set-ItemProperty -Path $regPath -Name 'Manifest' -Value $uri");
            sb.AppendLine("        Set-ItemProperty -Path $regPath -Name 'Description' -Value 'ADD-in TTVB'");
            sb.AppendLine("        Set-ItemProperty -Path $regPath -Name 'FriendlyName' -Value 'ADD-in TTVB'");
            sb.AppendLine("        Set-ItemProperty -Path $regPath -Name 'LoadBehavior' -Type DWord -Value 3");
            sb.AppendLine("    }");
            sb.AppendLine("}");
            sb.AppendLine("try { Start-Process -FilePath $wordExe } catch {}");
            sb.AppendLine("Start-Sleep -Seconds 2");
            sb.AppendLine("Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue");
            return sb.ToString();
        }

        private static string BuildInstallerUpdaterScript(
            int wordPid,
            string installerPath,
            UpdatePackageKind kind,
            string wordExePath,
            string workDir)
        {
            string sInst = EscapePsSingleQuoted(installerPath);
            string sWordExe = EscapePsSingleQuoted(string.IsNullOrWhiteSpace(wordExePath) ? "WINWORD.EXE" : wordExePath);
            string sWork = EscapePsSingleQuoted(workDir);

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("$ErrorActionPreference = 'SilentlyContinue'");
            sb.AppendLine($"$wordPid = {wordPid}");
            sb.AppendLine($"$installer = '{sInst}'");
            sb.AppendLine($"$wordExe = '{sWordExe}'");
            sb.AppendLine($"$workDir = '{sWork}'");
            sb.AppendLine();
            AppendWaitForWordExit(sb);
            sb.AppendLine("Start-Sleep -Milliseconds 600");
            if (kind == UpdatePackageKind.MsiInstaller)
            {
                sb.AppendLine("$p = Start-Process -FilePath 'msiexec.exe' -ArgumentList \"/i `\"$installer`\"\" -PassThru -Wait");
            }
            else
            {
                sb.AppendLine("$p = Start-Process -FilePath $installer -PassThru -Wait");
            }
            sb.AppendLine("try { Start-Process -FilePath $wordExe } catch {}");
            sb.AppendLine("Start-Sleep -Seconds 2");
            sb.AppendLine("Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue");
            return sb.ToString();
        }

        private static string BuildVstoUpdaterScript(
            int wordPid,
            string vstoPath,
            string wordExePath,
            string workDir)
        {
            string sVsto = EscapePsSingleQuoted(vstoPath);
            string sWordExe = EscapePsSingleQuoted(string.IsNullOrWhiteSpace(wordExePath) ? "WINWORD.EXE" : wordExePath);
            string sWork = EscapePsSingleQuoted(workDir);

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("$ErrorActionPreference = 'SilentlyContinue'");
            sb.AppendLine($"$wordPid = {wordPid}");
            sb.AppendLine($"$vsto = '{sVsto}'");
            sb.AppendLine($"$wordExe = '{sWordExe}'");
            sb.AppendLine($"$workDir = '{sWork}'");
            sb.AppendLine();
            AppendWaitForWordExit(sb);
            sb.AppendLine("Unblock-File -LiteralPath $vsto -ErrorAction SilentlyContinue");
            AppendTrustVstoScriptBlock(sb, "$vsto");
            sb.AppendLine("$vstoInstaller = Join-Path ${env:CommonProgramFiles} 'Microsoft Shared\\VSTO\\10.0\\VSTOInstaller.exe'");
            sb.AppendLine("if (-not (Test-Path -LiteralPath $vstoInstaller)) { $vstoInstaller = Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\\VSTO\\10.0\\VSTOInstaller.exe' }");
            sb.AppendLine("if (Test-Path -LiteralPath $vstoInstaller) {");
            sb.AppendLine("    Start-Process -FilePath $vstoInstaller -ArgumentList \"/i `\"$vsto`\"\" -Wait");
            sb.AppendLine("} else {");
            sb.AppendLine("    Start-Process -FilePath $vsto -Wait");
            sb.AppendLine("}");
            sb.AppendLine("try { Start-Process -FilePath $wordExe } catch {}");
            sb.AppendLine("Start-Sleep -Seconds 2");
            sb.AppendLine("Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue");
            return sb.ToString();
        }

        private static void AppendTrustVstoScriptBlock(StringBuilder sb, string vstoVarName)
        {
            sb.AppendLine("    try {");
            sb.AppendLine($"        [xml]$vXml = Get-Content -LiteralPath {vstoVarName} -Encoding UTF8");
            sb.AppendLine("        $cNode = $vXml.SelectSingleNode('//*[local-name()=\"X509Certificate\"]')");
            sb.AppendLine("        if ($cNode -and -not [string]::IsNullOrWhiteSpace($cNode.InnerText)) {");
            sb.AppendLine("            $cb = [Convert]::FromBase64String($cNode.InnerText.Trim())");
            sb.AppendLine("            $x509 = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $cb)");
            sb.AppendLine($"            if ($x509.Thumbprint -ne '{TrustedPublisherThumbprint}') {{ throw 'Untrusted update certificate.' }}");
            sb.AppendLine("            foreach ($sn in @('Root', 'TrustedPublisher')) {");
            sb.AppendLine("                $st = New-Object System.Security.Cryptography.X509Certificates.X509Store($sn, 'CurrentUser')");
            sb.AppendLine("                $st.Open('ReadWrite')");
            sb.AppendLine("                if (-not ($st.Certificates | Where-Object { $_.Thumbprint -eq $x509.Thumbprint })) { $st.Add($x509) }");
            sb.AppendLine("                $st.Close()");
            sb.AppendLine("            }");
            sb.AppendLine("        }");
            sb.AppendLine("        $rsaNode = $vXml.SelectSingleNode('//*[local-name()=\"KeyInfo\" and @Id=\"StrongNameKeyInfo\"]//*[local-name()=\"RSAKeyValue\"]')");
            sb.AppendLine("        if ($rsaNode) {");
            sb.AppendLine($"            $u = ([System.Uri]{vstoVarName}).AbsoluteUri");
            sb.AppendLine("            $incBase = 'HKCU:\\Software\\Microsoft\\VSTO\\Security\\Inclusion'");
            sb.AppendLine("            if (-not (Test-Path $incBase)) { New-Item -Path $incBase -Force | Out-Null }");
            sb.AppendLine("            $incKey = Join-Path $incBase ([Guid]::NewGuid().ToString())");
            sb.AppendLine("            New-Item -Path $incKey -Force | Out-Null");
            sb.AppendLine("            Set-ItemProperty -Path $incKey -Name 'Url' -Value $u");
            sb.AppendLine("            Set-ItemProperty -Path $incKey -Name 'PublicKey' -Value $rsaNode.OuterXml");
            sb.AppendLine("        }");
            sb.AppendLine("    } catch {}");
        }

        private static void AppendWaitForWordExit(StringBuilder sb)
        {
            sb.AppendLine("$deadline = (Get-Date).AddSeconds(90)");
            sb.AppendLine("while ((Get-Date) -lt $deadline) {");
            sb.AppendLine("    $proc = Get-Process -Id $wordPid -ErrorAction SilentlyContinue");
            sb.AppendLine("    if (-not $proc) { break }");
            sb.AppendLine("    Start-Sleep -Milliseconds 400");
            sb.AppendLine("}");
            sb.AppendLine("if (Get-Process -Id $wordPid -ErrorAction SilentlyContinue) { exit 1 }");
        }

        private static string EscapePsSingleQuoted(string value)
        {
            return (value ?? string.Empty).Replace("'", "''");
        }

        private static string TryGetManifestDirectoryFromRegistry()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(WordAddinRegSubKey, writable: false))
                {
                    if (key == null)
                    {
                        return null;
                    }

                    string manifest = key.GetValue("Manifest") as string;
                    if (string.IsNullOrWhiteSpace(manifest))
                    {
                        return null;
                    }

                    int pipeIdx = manifest.IndexOf('|');
                    if (pipeIdx > 0)
                    {
                        manifest = manifest.Substring(0, pipeIdx);
                    }

                    if (Uri.TryCreate(manifest, UriKind.Absolute, out Uri uri) && uri.IsFile)
                    {
                        return Path.GetDirectoryName(uri.LocalPath);
                    }
                    if (File.Exists(manifest))
                    {
                        return Path.GetDirectoryName(manifest);
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không đọc được registry
            }
            return null;
        }

        private static string ResolveFeedUrl(string configuredUrl)
        {
            string url = string.IsNullOrWhiteSpace(configuredUrl)
                ? AddInConfig.DefaultUpdateFeedUrl
                : configuredUrl.Trim();

            if (Uri.TryCreate(url, UriKind.Absolute, out Uri uri) &&
                string.Equals(uri.Host, "github.com", StringComparison.OrdinalIgnoreCase))
            {
                string[] segments = uri.AbsolutePath.Trim('/').Split('/');
                if (segments.Length >= 2)
                {
                    string owner = segments[0];
                    string repo = segments[1];
                    if (repo.EndsWith(".git", StringComparison.OrdinalIgnoreCase))
                    {
                        repo = repo.Substring(0, repo.Length - 4);
                    }
                    if (segments.Length == 2 || string.Equals(segments[2], "releases", StringComparison.OrdinalIgnoreCase))
                    {
                        return $"https://api.github.com/repos/{owner}/{repo}/releases/latest";
                    }
                }
            }

            return url;
        }

        private static List<string> BuildCandidateUrls(string primaryUrl)
        {
            List<string> list = new List<string>();
            if (string.IsNullOrWhiteSpace(primaryUrl))
            {
                return list;
            }

            if (Directory.Exists(primaryUrl))
            {
                list.Add(Path.Combine(primaryUrl, "version.json"));
                return list;
            }

            list.Add(primaryUrl);

            // Nếu là GitHub Releases API của repo, bổ sung fallback sang version.json trên GitHub raw nếu chưa tạo Release tag
            if (Uri.TryCreate(primaryUrl, UriKind.Absolute, out Uri uri) &&
                string.Equals(uri.Host, "api.github.com", StringComparison.OrdinalIgnoreCase))
            {
                string[] segs = uri.AbsolutePath.Trim('/').Split('/');
                if (segs.Length >= 4 &&
                    string.Equals(segs[0], "repos", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(segs[3], "releases", StringComparison.OrdinalIgnoreCase))
                {
                    string owner = segs[1];
                    string repo = segs[2];
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/master/Deploy/ReleasePackages/version.json");
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/main/Deploy/ReleasePackages/version.json");
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/master/Deploy/version.json");
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/main/Deploy/version.json");
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/master/version.json");
                    list.Add($"https://raw.githubusercontent.com/{owner}/{repo}/main/version.json");
                }
            }

            return list;
        }

        private static string FetchManifestContent(string source)
        {
            EnsureSafeSourceUrl(source);

            if (TryGetLocalPath(source, out string localPath))
            {
                if (Directory.Exists(localPath))
                {
                    localPath = Path.Combine(localPath, "version.json");
                }
                if (!File.Exists(localPath))
                {
                    throw new FileNotFoundException("Không tìm thấy file version.json tại nguồn đã cấu hình.", localPath);
                }
                return File.ReadAllText(localPath, Encoding.UTF8);
            }

            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(source);
            req.Method = "GET";
            req.UserAgent = UserAgentHeader;
            req.Accept = GitHubAcceptHeader;
            req.Timeout = 15000;
            req.ReadWriteTimeout = 15000;
            req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
            ConfigureDefaultProxy(req);

            using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
            {
                if (resp.ResponseUri != null &&
                    !string.Equals(resp.ResponseUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                {
                    throw new SecurityException("Từ chối chuyển hướng sang giao thức HTTP không mã hóa.");
                }

                using (Stream stream = resp.GetResponseStream())
                using (StreamReader reader = new StreamReader(stream ?? Stream.Null, Encoding.UTF8))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static bool TryParseUpdateManifest(
            string json,
            string sourceUrl,
            out ParsedRelease parsed,
            out string error)
        {
            parsed = null;
            error = null;

            string trimmed = (json ?? string.Empty).Trim('\uFEFF', ' ', '\t', '\r', '\n');
            if (string.IsNullOrWhiteSpace(trimmed))
            {
                error = "Dữ liệu kiểm tra phiên bản bị rỗng.";
                return false;
            }

            try
            {
                byte[] bytes = Encoding.UTF8.GetBytes(trimmed);

                if (trimmed.StartsWith("[", StringComparison.Ordinal))
                {
                    DataContractJsonSerializer arrSer = new DataContractJsonSerializer(typeof(GitHubReleaseDto[]));
                    using (MemoryStream ms = new MemoryStream(bytes))
                    {
                        if (arrSer.ReadObject(ms) is GitHubReleaseDto[] releases && releases.Length > 0)
                        {
                            GitHubReleaseDto chosen = null;
                            foreach (GitHubReleaseDto item in releases)
                            {
                                if (item != null && !item.draft && !item.prerelease)
                                {
                                    chosen = item;
                                    break;
                                }
                            }
                            return ConvertDto(chosen ?? releases[0], sourceUrl, out parsed, out error);
                        }
                    }
                }
                else
                {
                    DataContractJsonSerializer objSer = new DataContractJsonSerializer(typeof(GitHubReleaseDto));
                    using (MemoryStream ms = new MemoryStream(bytes))
                    {
                        if (objSer.ReadObject(ms) is GitHubReleaseDto dto)
                        {
                            return ConvertDto(dto, sourceUrl, out parsed, out error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                error = $"Định dạng JSON nguồn cập nhật không hợp lệ: {ex.Message}";
                return false;
            }

            error = "Không phân tích được thông tin phiên bản từ nguồn cập nhật.";
            return false;
        }

        private static bool ConvertDto(
            GitHubReleaseDto dto,
            string sourceUrl,
            out ParsedRelease parsed,
            out string error)
        {
            parsed = null;
            error = null;
            if (dto == null)
            {
                error = "Chưa có bản phát hành nào trên máy chủ cập nhật.";
                return false;
            }

            string versionText = FirstNonEmpty(dto.version, dto.latestVersion, dto.tag_name);
            if (!TryParseVersion(versionText, out Version version))
            {
                error = $"Không đọc được số phiên bản hợp lệ từ '{versionText}'.";
                return false;
            }

            string dlUrl = FirstNonEmpty(dto.downloadUrl, dto.packageUrl);
            string fileName = FirstNonEmpty(dto.fileName, string.Empty);
            long size = dto.sizeBytes;
            string assetDigestSha256 = string.Empty;

            if (string.IsNullOrWhiteSpace(dlUrl) && dto.assets != null && dto.assets.Count > 0)
            {
                GitHubAssetDto bestAsset = PickBestAsset(dto.assets);
                if (bestAsset != null)
                {
                    dlUrl = bestAsset.browser_download_url;
                    fileName = bestAsset.name;
                    size = bestAsset.size;
                    assetDigestSha256 = ExtractSha256FromDigest(bestAsset.digest);
                }
            }

            // Chỉ dùng dto.url cho custom version.json khi nó là tệp gói cài đặt; bỏ qua URL API metadata (/releases/{id}) của GitHub
            if (string.IsNullOrWhiteSpace(dlUrl) &&
                !string.IsNullOrWhiteSpace(dto.url) &&
                DetectPackageKind(fileName, dto.url) != UpdatePackageKind.Unknown)
            {
                dlUrl = dto.url;
            }

            if (!string.IsNullOrWhiteSpace(dlUrl))
            {
                dlUrl = ResolveDownloadUrl(dlUrl, sourceUrl, fileName);
                if (string.IsNullOrWhiteSpace(fileName))
                {
                    fileName = ExtractFileNameFromUrl(dlUrl);
                }
            }

            parsed = new ParsedRelease
            {
                Version = version,
                TagName = versionText,
                Title = FirstNonEmpty(dto.name, dto.title, $"Phiên bản {version}"),
                Notes = FirstNonEmpty(dto.releaseNotes, dto.notes, dto.changelog, dto.body),
                DownloadUrl = dlUrl,
                FileName = fileName,
                SizeBytes = size,
                Sha256 = FirstNonEmpty(dto.sha256, assetDigestSha256, string.Empty),
                HtmlUrl = FirstNonEmpty(dto.html_url, sourceUrl)
            };
            return true;
        }

        private static GitHubAssetDto PickBestAsset(List<GitHubAssetDto> assets)
        {
            GitHubAssetDto best = null;
            int bestScore = -1;

            foreach (GitHubAssetDto a in assets)
            {
                if (a == null || string.IsNullOrWhiteSpace(a.browser_download_url))
                {
                    continue;
                }

                string name = (a.name ?? string.Empty).ToLowerInvariant();
                int score = 0;
                if (name.EndsWith(".exe"))
                {
                    score = name.Contains("setup") || name.Contains("install") ? 100 : 90;
                }
                else if (name.EndsWith(".msi"))
                {
                    score = 80;
                }
                else if (name.EndsWith(".zip"))
                {
                    score = name.StartsWith("add-in_ttvb_", StringComparison.OrdinalIgnoreCase) ? 75 : 70;
                }
                else if (name.EndsWith(".vsto"))
                {
                    score = 60;
                }

                if (score > bestScore)
                {
                    bestScore = score;
                    best = a;
                }
            }

            return best;
        }

        private static string ResolveDownloadUrl(string rawDownloadUrl, string sourceUrl, string manifestFileName = null)
        {
            // Nếu version.json nằm ở thư mục cục bộ/LAN và gói ZIP cài đặt nằm cùng thư mục, ưu tiên dùng tệp nội bộ đó
            if (TryGetLocalPath(sourceUrl, out string localManifestPath))
            {
                string dir = Directory.Exists(localManifestPath)
                    ? localManifestPath
                    : Path.GetDirectoryName(localManifestPath);
                if (!string.IsNullOrEmpty(dir))
                {
                    string candidateName = !string.IsNullOrWhiteSpace(manifestFileName)
                        ? Path.GetFileName(manifestFileName)
                        : ExtractFileNameFromUrl(rawDownloadUrl);
                    if (!string.IsNullOrWhiteSpace(candidateName))
                    {
                        string localSibling = Path.Combine(dir, candidateName);
                        if (File.Exists(localSibling))
                        {
                            return localSibling;
                        }
                    }
                }
            }

            if (Uri.TryCreate(rawDownloadUrl, UriKind.Absolute, out Uri abs) &&
                (abs.Scheme == Uri.UriSchemeHttps || abs.IsFile))
            {
                return rawDownloadUrl;
            }

            if (Path.IsPathRooted(rawDownloadUrl))
            {
                return rawDownloadUrl;
            }

            if (!string.IsNullOrEmpty(localManifestPath))
            {
                string dir = Directory.Exists(localManifestPath)
                    ? localManifestPath
                    : Path.GetDirectoryName(localManifestPath);
                if (!string.IsNullOrEmpty(dir))
                {
                    return Path.Combine(dir, rawDownloadUrl);
                }
            }

            if (Uri.TryCreate(sourceUrl, UriKind.Absolute, out Uri baseUri) &&
                Uri.TryCreate(baseUri, rawDownloadUrl, out Uri combined))
            {
                return combined.AbsoluteUri;
            }

            return rawDownloadUrl;
        }

        private static bool TryGetLocalPath(string input, out string localPath)
        {
            localPath = null;
            if (string.IsNullOrWhiteSpace(input))
            {
                return false;
            }

            if (Uri.TryCreate(input, UriKind.Absolute, out Uri uri))
            {
                if (uri.IsFile)
                {
                    localPath = uri.LocalPath;
                    return true;
                }
                return false;
            }

            if (Path.IsPathRooted(input))
            {
                localPath = input;
                return true;
            }

            return false;
        }

        private static string ExtractFileNameFromUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return string.Empty;
            }
            string noQuery = url.Split('?', '#')[0];
            try
            {
                return Path.GetFileName(noQuery);
            }
            catch
            {
                return string.Empty;
            }
        }

        private static string CreateStagingDirectory()
        {
            CleanupStaleStagingDirectories();
            string randomToken = Guid.NewGuid().ToString("N").Substring(0, 8);
            string dir = Path.Combine(
                Path.GetTempPath(),
                "ADDinTTVB_Update_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "_" + randomToken);
            Directory.CreateDirectory(dir);
            return dir;
        }

        private static void CleanupStaleStagingDirectories()
        {
            try
            {
                string tempRoot = Path.GetTempPath();
                string[] patterns = { "ADDinTTVB_Update_*", "ADDinTTVB_LocalUpdate_*" };
                DateTime cutoff = DateTime.Now.AddHours(-24);
                foreach (string pattern in patterns)
                {
                    foreach (string d in Directory.GetDirectories(tempRoot, pattern))
                    {
                        try
                        {
                            if (Directory.GetCreationTime(d) < cutoff)
                            {
                                Directory.Delete(d, true);
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        private static async Task DownloadWithRetryAsync(
            string url,
            string destinationPath,
            Action<int, long, long> onProgress,
            CancellationToken cancellationToken)
        {
            Exception lastError = null;
            for (int attempt = 1; attempt <= 2; attempt++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                TryDeleteFile(destinationPath);

                try
                {
                    using (SecureHttpsWebClient client = new SecureHttpsWebClient())
                    {
                        client.Headers[HttpRequestHeader.UserAgent] = UserAgentHeader;
                        client.DownloadProgressChanged += (s, e) =>
                        {
                            onProgress?.Invoke(e.ProgressPercentage, e.BytesReceived, e.TotalBytesToReceive);
                        };

                        using (cancellationToken.Register(() => client.CancelAsync()))
                        {
                            await client.DownloadFileTaskAsync(new Uri(url), destinationPath);
                        }
                    }
                    return;
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (SecurityException)
                {
                    throw;
                }
                catch (Exception ex) when (attempt < 2 && !cancellationToken.IsCancellationRequested)
                {
                    lastError = ex;
                    await Task.Delay(800, cancellationToken);
                }
            }

            if (lastError != null)
            {
                throw lastError;
            }
        }

        private static string FindFileRecursive(string rootDir, string fileName)
        {
            try
            {
                string[] matches = Directory.GetFiles(rootDir, fileName, SearchOption.AllDirectories);
                if (matches != null && matches.Length > 0)
                {
                    return matches[0];
                }
            }
            catch { }
            return null;
        }

        private static void LaunchProcess(string fileName, string arguments, string workingDirectory)
        {
            ProcessStartInfo psi = new ProcessStartInfo
            {
                FileName = fileName,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = workingDirectory
            };
            Process.Start(psi);
        }

        private static void ConfigureDefaultProxy(WebRequest req)
        {
            try
            {
                if (req.Proxy != null && req.Proxy.Credentials == null)
                {
                    req.Proxy.Credentials = CredentialCache.DefaultCredentials;
                }
            }
            catch { }
        }

        private static void EnsureSafeSourceUrl(string source)
        {
            if (string.IsNullOrWhiteSpace(source))
            {
                throw new ArgumentException("Đường dẫn nguồn cập nhật bị rỗng.");
            }

            if (TryGetLocalPath(source, out _))
            {
                return;
            }

            if (Uri.TryCreate(source, UriKind.Absolute, out Uri uri))
            {
                if (string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                throw new SecurityException(
                    $"Từ chối kết nối không mã hóa ({uri.Scheme}://). Vui lòng dùng đường dẫn HTTPS hoặc thư mục nội bộ.");
            }

            throw new ArgumentException($"Nguồn cập nhật không hợp lệ: {source}");
        }

        private static void SafeExtractZip(string zipPath, string extractDir)
        {
            Directory.CreateDirectory(extractDir);
            string rootFull = Path.GetFullPath(extractDir)
                .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;

            using (ZipArchive archive = ZipFile.OpenRead(zipPath))
            {
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    if (string.IsNullOrEmpty(entry.Name))
                    {
                        continue;
                    }

                    string destPath = Path.GetFullPath(Path.Combine(extractDir, entry.FullName));
                    if (!destPath.StartsWith(rootFull, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new SecurityException($"Phát hiện đường dẫn giải nén không an toàn (Zip-Slip): {entry.FullName}");
                    }

                    string destParent = Path.GetDirectoryName(destPath);
                    if (!string.IsNullOrEmpty(destParent) && !Directory.Exists(destParent))
                    {
                        Directory.CreateDirectory(destParent);
                    }

                    entry.ExtractToFile(destPath, overwrite: true);
                }
            }
        }

        private static void VerifyPackagePublisherTrust(UpdatePackageKind kind, string targetPath)
        {
            if (kind == UpdatePackageKind.ZipPackage)
            {
                string vstoPath = Path.Combine(targetPath, "ADD-in TTVB.vsto");
                string dllPath = Path.Combine(targetPath, "ADD-in TTVB.dll");
                if (!File.Exists(vstoPath) || !File.Exists(dllPath))
                {
                    throw new InvalidDataException("Gói ZIP cập nhật thiếu ADD-in TTVB.vsto hoặc ADD-in TTVB.dll.");
                }

                VerifyVstoEmbeddedCertificate(vstoPath);

                string manifestPath = Path.Combine(targetPath, "ADD-in TTVB.dll.manifest");
                if (File.Exists(manifestPath))
                {
                    VerifyVstoEmbeddedCertificate(manifestPath);
                }
                return;
            }

            if (kind == UpdatePackageKind.VstoManifest)
            {
                VerifyVstoEmbeddedCertificate(targetPath);
                return;
            }

            if (kind == UpdatePackageKind.ExeInstaller || kind == UpdatePackageKind.MsiInstaller)
            {
                VerifyExePublisherTrust(targetPath);
            }
        }

        private static void VerifyExePublisherTrust(string binaryPath)
        {
            X509Certificate baseCert;
            try
            {
                baseCert = X509Certificate.CreateFromSignedFile(binaryPath);
            }
            catch
            {
                TryDeleteFile(binaryPath);
                throw new SecurityException("Tệp cài đặt cập nhật chưa được ký số Authenticode hợp lệ.");
            }

            using (X509Certificate2 cert2 = new X509Certificate2(baseCert))
            {
                string thumb = (cert2.Thumbprint ?? string.Empty).Replace(" ", string.Empty);
                if (!string.Equals(thumb, TrustedPublisherThumbprint, StringComparison.OrdinalIgnoreCase))
                {
                    TryDeleteFile(binaryPath);
                    throw new SecurityException(
                        $"Chữ ký số tệp cài đặt không khớp tác giả phát hành ({thumb}).");
                }
            }
        }

        private static void VerifyVstoEmbeddedCertificate(string xmlManifestPath)
        {
            XmlDocument doc = new XmlDocument { XmlResolver = null };
            XmlReaderSettings settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            };
            using (XmlReader reader = XmlReader.Create(xmlManifestPath, settings))
            {
                doc.Load(reader);
            }

            XmlNode certNode = doc.SelectSingleNode("//*[local-name()='X509Certificate']");
            if (certNode == null || string.IsNullOrWhiteSpace(certNode.InnerText))
            {
                throw new SecurityException(
                    $"Tệp {Path.GetFileName(xmlManifestPath)} không chứa chứng chỉ chữ ký số.");
            }

            byte[] rawBytes = Convert.FromBase64String(certNode.InnerText.Trim());
            using (X509Certificate2 cert = new X509Certificate2(rawBytes))
            {
                string thumb = (cert.Thumbprint ?? string.Empty).Replace(" ", string.Empty);
                if (!string.Equals(thumb, TrustedPublisherThumbprint, StringComparison.OrdinalIgnoreCase))
                {
                    throw new SecurityException(
                        $"Chứng chỉ trong {Path.GetFileName(xmlManifestPath)} không khớp tác giả phát hành ({thumb}).");
                }
            }
        }

        private static string ExtractSha256FromDigest(string digest)
        {
            if (string.IsNullOrWhiteSpace(digest))
            {
                return string.Empty;
            }

            string clean = digest.Trim();
            if (clean.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase))
            {
                clean = clean.Substring("sha256:".Length).Trim();
            }

            return Regex.IsMatch(clean, "^[0-9a-fA-F]{64}$") ? clean : string.Empty;
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
            }
        }

        private sealed class SecureHttpsWebClient : WebClient
        {
            protected override WebRequest GetWebRequest(Uri address)
            {
                WebRequest request = base.GetWebRequest(address);
                if (request is HttpWebRequest httpReq)
                {
                    httpReq.Timeout = 30000;
                    httpReq.ReadWriteTimeout = 30000;
                    httpReq.AllowAutoRedirect = true;
                    httpReq.MaximumAutomaticRedirections = 10;
                    httpReq.UserAgent = UserAgentHeader;
                }
                ConfigureDefaultProxy(request);
                return request;
            }

            protected override WebResponse GetWebResponse(WebRequest request)
            {
                WebResponse response = base.GetWebResponse(request);
                ValidateHttpsResponse(response);
                return response;
            }

            protected override WebResponse GetWebResponse(WebRequest request, IAsyncResult result)
            {
                WebResponse response = base.GetWebResponse(request, result);
                ValidateHttpsResponse(response);
                return response;
            }

            private static void ValidateHttpsResponse(WebResponse response)
            {
                if (response?.ResponseUri != null &&
                    !string.Equals(response.ResponseUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                {
                    throw new SecurityException("Từ chối chuyển hướng tải gói cập nhật sang giao thức HTTP không mã hóa.");
                }
            }
        }

        private static string ComputeSha256Hex(string filePath)
        {
            using (SHA256 sha = SHA256.Create())
            using (FileStream fs = File.OpenRead(filePath))
            {
                byte[] hash = sha.ComputeHash(fs);
                StringBuilder sb = new StringBuilder(hash.Length * 2);
                foreach (byte b in hash)
                {
                    sb.Append(b.ToString("x2"));
                }
                return sb.ToString();
            }
        }

        private static void EnsureTlsSupport()
        {
            try
            {
                ServicePointManager.Expect100Continue = false;
                if (ServicePointManager.DefaultConnectionLimit < 12)
                {
                    ServicePointManager.DefaultConnectionLimit = 12;
                }

                // Chỉ bật TLS 1.2 (và TLS 1.3 nếu hệ điều hành hỗ trợ), tránh TLS 1.0/1.1 yếu
                SecurityProtocolType secure = SecurityProtocolType.Tls12;
                try
                {
                    secure |= (SecurityProtocolType)12288; // SecurityProtocolType.Tls13
                }
                catch
                {
                }
                ServicePointManager.SecurityProtocol = secure;
            }
            catch
            {
                try
                {
                    ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
                }
                catch
                {
                }
            }
        }

        private static string FormatNetworkError(Exception ex, string feedUrl = null)
        {
            if (ex is FileNotFoundException fnf)
            {
                return $"Không tìm thấy tệp cấu hình cập nhật: {fnf.FileName}";
            }

            if (ex is WebException wex && wex.Response is HttpWebResponse httpResp)
            {
                if (httpResp.StatusCode == HttpStatusCode.NotFound)
                {
                    if (!string.IsNullOrWhiteSpace(feedUrl) &&
                        feedUrl.IndexOf("github.com", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return "Kho GitHub trả về HTTP 404 (chưa tìm thấy bản phát hành hoặc kho GitHub đang ở chế độ Private / chưa đẩy code lên GitHub).";
                    }
                    return "Chưa tìm thấy gói phát hành tại nguồn đã cấu hình (HTTP 404).";
                }
                return $"Máy chủ cập nhật phản hồi lỗi HTTP {(int)httpResp.StatusCode} ({httpResp.StatusDescription}).";
            }
            return ex?.Message ?? "Lỗi không xác định khi kiểm tra cập nhật.";
        }

        private static string FirstNonEmpty(params string[] candidates)
        {
            if (candidates == null)
            {
                return string.Empty;
            }
            foreach (string c in candidates)
            {
                if (!string.IsNullOrWhiteSpace(c))
                {
                    return c.Trim();
                }
            }
            return string.Empty;
        }

        private sealed class ParsedRelease
        {
            public Version Version { get; set; }
            public string TagName { get; set; }
            public string Title { get; set; }
            public string Notes { get; set; }
            public string DownloadUrl { get; set; }
            public string FileName { get; set; }
            public long SizeBytes { get; set; }
            public string Sha256 { get; set; }
            public string HtmlUrl { get; set; }
        }

        [DataContract]
        private sealed class GitHubReleaseDto
        {
            [DataMember] public string tag_name { get; set; }
            [DataMember] public string name { get; set; }
            [DataMember] public string body { get; set; }
            [DataMember] public string html_url { get; set; }
            [DataMember] public bool draft { get; set; }
            [DataMember] public bool prerelease { get; set; }
            [DataMember] public List<GitHubAssetDto> assets { get; set; }

            // Trường mở rộng cho file version.json tự host (GitHub raw / NAS / LAN / Hosting)
            [DataMember] public string version { get; set; }
            [DataMember] public string latestVersion { get; set; }
            [DataMember] public string title { get; set; }
            [DataMember] public string releaseNotes { get; set; }
            [DataMember] public string notes { get; set; }
            [DataMember] public string changelog { get; set; }
            [DataMember] public string downloadUrl { get; set; }
            [DataMember] public string url { get; set; }
            [DataMember] public string packageUrl { get; set; }
            [DataMember] public string fileName { get; set; }
            [DataMember] public long sizeBytes { get; set; }
            [DataMember] public string sha256 { get; set; }
        }

        [DataContract]
        private sealed class GitHubAssetDto
        {
            [DataMember] public string name { get; set; }
            [DataMember] public string browser_download_url { get; set; }
            [DataMember] public long size { get; set; }
            [DataMember] public string digest { get; set; }
        }
    }
}

