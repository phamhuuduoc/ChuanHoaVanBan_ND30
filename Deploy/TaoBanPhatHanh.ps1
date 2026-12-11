param(
    [string]$Version = "",
    [string]$ReleaseNotes = "Phát hành gói cài đặt Add-in TTVB (Nghị định 30/2020/NĐ-CP & Đảng 05-HD/VPTW ngày 27/5/2026) - Được Phạm • IT Engineer.",
    [string]$DownloadBaseUrl = "https://github.com/phamhuuduoc/ChuanHoaVanBan_ND30/releases/download"
)

$ErrorActionPreference = 'Stop'

$deployDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent $deployDir
$projDir = Join-Path $repoRoot 'ADD-in TTVB'
$assemblyInfoPath = Join-Path $projDir 'Properties\AssemblyInfo.cs'
$csprojPath = Join-Path $projDir 'ADD-in TTVB.csproj'

# 1. Doc hoac cap nhat AssemblyVersion / AssemblyFileVersion
$asmContent = Get-Content -LiteralPath $assemblyInfoPath -Raw -Encoding UTF8
if ([string]::IsNullOrWhiteSpace($Version)) {
    if ($asmContent -match 'AssemblyVersion\("(\d+\.\d+\.\d+\.\d+)"\)') {
        $Version = $Matches[1]
    }
    else {
        $Version = '1.0.1.0'
    }
}
else {
    if ($Version -notmatch '^\d+\.\d+\.\d+\.\d+$') {
        Write-Error "Version phai co dang x.y.z.w (vi du: 1.0.1.0)."
    }
    $asmContent = $asmContent -replace 'AssemblyVersion\("[^"]+"\)', "AssemblyVersion(`"$Version`")"
    $asmContent = $asmContent -replace 'AssemblyFileVersion\("[^"]+"\)', "AssemblyFileVersion(`"$Version`")"
    [System.IO.File]::WriteAllText($assemblyInfoPath, $asmContent, (New-Object System.Text.UTF8Encoding($true)))
}

# Dong bo ApplicationVersion trong .csproj de ClickOnce khop phien ban
$csprojRaw = Get-Content -LiteralPath $csprojPath -Raw -Encoding UTF8
$csprojUpdated = $csprojRaw -replace '<ApplicationVersion>[^<]+</ApplicationVersion>', "<ApplicationVersion>$Version</ApplicationVersion>"
if ($csprojUpdated -ne $csprojRaw) {
    [System.IO.File]::WriteAllText($csprojPath, $csprojUpdated, (New-Object System.Text.UTF8Encoding($true)))
}

# 2. Tim MSBuild
$msbuildCandidates = @(
    'C:\Program Files\Microsoft Visual Studio\18\Insiders\MSBuild\Current\Bin\MSBuild.exe',
    'C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe',
    'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe'
)
$msbuild = $msbuildCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $msbuild) {
    Write-Error "Khong tim thay MSBuild.exe"
}

# 3. Don truoc thu muc app.publish / publish tranh loi lock MSB3231 roi Build + Publish Release
$releaseAppPublish = Join-Path $projDir 'bin\Release\app.publish'
if (Test-Path -LiteralPath $releaseAppPublish) {
    cmd.exe /c "rmdir /s /q `"$releaseAppPublish`"" 2>$null | Out-Null
}
$publishDir = Join-Path $projDir 'publish'
if (Test-Path -LiteralPath $publishDir) {
    cmd.exe /c "rmdir /s /q `"$publishDir`"" 2>$null | Out-Null
}

Push-Location $projDir
try {
    & $msbuild 'ADD-in TTVB.csproj' /p:Configuration=Release /t:Publish "/p:ApplicationVersion=$Version" /v:minimal
    if ($LASTEXITCODE -ne 0) {
        Write-Error "Publish ClickOnce that bai."
    }
}
finally {
    Pop-Location
}

# 4. Dong goi thu muc va ZIP
$releaseBin = Join-Path $projDir 'bin\Release'
$outDir = Join-Path $deployDir 'ReleasePackages'
if (-not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

Add-Type -AssemblyName System.IO.Compression.FileSystem

function Compress-FolderWithRetry([string]$SourceFolder, [string]$DestinationZip) {
    for ($attempt = 1; $attempt -le 6; $attempt++) {
        try {
            if (Test-Path -LiteralPath $DestinationZip) {
                Remove-Item -LiteralPath $DestinationZip -Force -ErrorAction Stop
            }
            [System.IO.Compression.ZipFile]::CreateFromDirectory($SourceFolder, $DestinationZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)
            return
        }
        catch {
            if ($attempt -eq 6) { throw }
            Start-Sleep -Milliseconds 800
        }
    }
}

$cscCandidates = @(
    'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe',
    'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
)
$cscExe = $cscCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $cscExe) {
    Write-Error "Khong tim thay trinh bien dich csc.exe (.NET Framework 4.0)."
}

$launcherCs = Join-Path $deployDir 'InstallerSrc\SetupLauncher.cs'
if (-not (Test-Path -LiteralPath $launcherCs)) {
    Write-Error "Khong tim thay ma nguon trinh cai dat: $launcherCs"
}
$updaterHelperCs = Join-Path $deployDir 'InstallerSrc\UpdaterHelper.cs'
if (-not (Test-Path -LiteralPath $updaterHelperCs)) {
    Write-Error "Khong tim thay ma nguon trinh cap nhat: $updaterHelperCs"
}

$logoIco = Join-Path $projDir 'Resources\logo.ico'
$logoPng = Join-Path $projDir 'Resources\logo.png'
$pfxFile = Join-Path $projDir 'ADD-in TTVB_CodeSign.pfx'
if (-not (Test-Path -LiteralPath $pfxFile)) {
    Write-Error "Khong tim thay chung chi PFX ky so: $pfxFile"
}
$signCert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($pfxFile)

$verAsmCs = Join-Path $outDir "_SetupAsmVer_$Version.cs"
$verAsmCode = @"
using System.Reflection;
[assembly: AssemblyTitle("ADD-in TTVB Installer")]
[assembly: AssemblyProduct("ADD-in TTVB")]
[assembly: AssemblyCompany("Được Phạm • IT Engineer")]
[assembly: AssemblyCopyright("Copyright © 2026 Được Phạm")]
[assembly: AssemblyVersion("$Version")]
[assembly: AssemblyFileVersion("$Version")]
"@
[System.IO.File]::WriteAllText($verAsmCs, $verAsmCode, (New-Object System.Text.UTF8Encoding($true)))

$netFxDir = Split-Path -Parent $cscExe
$refComp = Join-Path $netFxDir 'System.IO.Compression.dll'
$refCompFs = Join-Path $netFxDir 'System.IO.Compression.FileSystem.dll'

# 4a. Bien dich va ky so ADD-in_TTVB_Updater.exe de nhung vao goi auto-update (tranh PowerShell ExecutionPolicy/ASR chan tren may nguoi dung)
$stageDir = Join-Path $outDir "_stage_$Version"
if (Test-Path $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

$updaterExePath = Join-Path $stageDir 'ADD-in_TTVB_Updater.exe'
& $cscExe /nologo /target:winexe /platform:anycpu /optimize+ /utf8output `
    "/out:$updaterExePath" `
    "/win32icon:$logoIco" `
    "/r:System.dll" "/r:System.Windows.Forms.dll" "/r:System.Xml.dll" `
    "$updaterHelperCs" "$verAsmCs"
if ($LASTEXITCODE -ne 0) {
    Write-Error "Bien dich ADD-in_TTVB_Updater.exe that bai."
}
$sigUpdater = Set-AuthenticodeSignature -FilePath $updaterExePath -Certificate $signCert -HashAlgorithm SHA256
if ($sigUpdater.Status -eq 'NotSigned') {
    Write-Error "Ky so Authenticode that bai cho ADD-in_TTVB_Updater.exe."
}

# 4b. Goi ZIP cap nhat tu dong (cho nut Cap nhat / GitHub Releases)
$zipName = "ADD-in_TTVB_v$Version.zip"
$zipPath = Join-Path $outDir $zipName
if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }

$filesToPack = @(
    'ADD-in TTVB.dll',
    'ADD-in TTVB.dll.manifest',
    'ADD-in TTVB.vsto',
    'Microsoft.Office.Tools.Common.v4.0.Utilities.dll'
)
foreach ($f in $filesToPack) {
    $srcFile = Join-Path $releaseBin $f
    if (Test-Path $srcFile) {
        Copy-Item -LiteralPath $srcFile -Destination $stageDir -Force
    }
}

Compress-FolderWithRetry -SourceFolder $stageDir -DestinationZip $zipPath
Remove-Item -LiteralPath $stageDir -Recurse -Force

# 4c. Goi cai dat gon 3 file duy nhat (Setup EXE + Huong dan TXT + Go cai dat EXE)
$installerDirName = "GoiCaiDat_ADD-in_TTVB_v$Version"
$installerDir = Join-Path $outDir $installerDirName
if (Test-Path $installerDir) { Remove-Item -LiteralPath $installerDir -Recurse -Force }
New-Item -ItemType Directory -Path $installerDir -Force | Out-Null

$setupExePath = Join-Path $installerDir 'Setup_ADD-in_TTVB.exe'
$uninstallExePath = Join-Path $installerDir 'GoCaiDat_ADD-in_TTVB.exe'

# Bien dich Setup_ADD-in_TTVB.exe (nhung san ZIP + logo)
& $cscExe /nologo /target:winexe /platform:anycpu /optimize+ /utf8output `
    "/out:$setupExePath" `
    "/win32icon:$logoIco" `
    "/resource:$zipPath,Payload.zip" `
    "/resource:$logoPng,logo.png" `
    "/r:System.dll" "/r:System.Drawing.dll" "/r:System.Windows.Forms.dll" "/r:System.Xml.dll" `
    "/r:$refComp" "/r:$refCompFs" `
    "$launcherCs" "$verAsmCs"
if ($LASTEXITCODE -ne 0) {
    Write-Error "Bien dich Setup_ADD-in_TTVB.exe that bai."
}

# Bien dich GoCaiDat_ADD-in_TTVB.exe
& $cscExe /nologo /target:winexe /platform:anycpu /optimize+ /utf8output /define:UNINSTALLER `
    "/out:$uninstallExePath" `
    "/win32icon:$logoIco" `
    "/resource:$logoPng,logo.png" `
    "/r:System.dll" "/r:System.Drawing.dll" "/r:System.Windows.Forms.dll" "/r:System.Xml.dll" `
    "/r:$refComp" "/r:$refCompFs" `
    "$launcherCs" "$verAsmCs"
if ($LASTEXITCODE -ne 0) {
    Write-Error "Bien dich GoCaiDat_ADD-in_TTVB.exe that bai."
}

Remove-Item -LiteralPath $verAsmCs -Force -ErrorAction SilentlyContinue

# Ky so Authenticode cho ca 2 file EXE bang chung chi ca nhan
$sig1 = Set-AuthenticodeSignature -FilePath $setupExePath -Certificate $signCert -HashAlgorithm SHA256
$sig2 = Set-AuthenticodeSignature -FilePath $uninstallExePath -Certificate $signCert -HashAlgorithm SHA256
if ($sig1.Status -eq 'NotSigned' -or $sig2.Status -eq 'NotSigned') {
    Write-Error "Ky so Authenticode that bai cho Setup/GoCaiDat EXE."
}

$readmeText = @"
HƯỚNG DẪN CÀI ĐẶT ADD-IN CHUẨN HÓA VĂN BẢN (ADD-IN TTVB v$Version)
Tác giả: Được Phạm • IT Engineer
========================================================================

Bộ cài đặt gồm đúng 3 tệp duy nhất:
  1. Setup_ADD-in_TTVB.exe     : Chạy tệp này để CÀI ĐẶT / NÂNG CẤP.
  2. HuongDan_CaiDat.txt       : Tệp hướng dẫn bạn đang đọc.
  3. GoCaiDat_ADD-in_TTVB.exe  : Chạy tệp này khi cần GỠ CÀI ĐẶT.

CÁCH CÀI ĐẶT (30 GIÂY):
1. Đóng toàn bộ cửa sổ Microsoft Word đang mở.
2. Nhấp đúp chạy file: Setup_ADD-in_TTVB.exe rồi bấm "Cài đặt ngay".
   - Nếu Windows Defender SmartScreen hiện bảng xanh, bấm "More info" -> "Run anyway".
   - Nếu Windows hiện hộp thoại "Security Warning" hỏi cài chứng chỉ tin cậy, bấm YES.
3. Bấm "Mở Microsoft Word" -> dùng 2 tab:
   - Thể thức NĐ 30 (Văn bản hành chính nhà nước, trường học)
   - Thể thức Đảng (05-HD) (Văn bản của Đảng theo Hướng dẫn 05-HD/VPTW)

GỠ CÀI ĐẶT:
- Đóng Word và nhấp đúp chạy: GoCaiDat_ADD-in_TTVB.exe -> bấm "Gỡ cài đặt ngay".

CẬP NHẬT TỰ ĐỘNG SAU NÀY:
- Bấm nút "Cập nhật" trên thanh Ribbon Word -> "Tải về & Cập nhật ngay".
"@
[System.IO.File]::WriteAllText((Join-Path $installerDir 'HuongDan_CaiDat.txt'), $readmeText, (New-Object System.Text.UTF8Encoding($true)))

# Nen noi dung ben trong $installerDir (chi 3 file)
$installerZipPath = Join-Path $outDir "$installerDirName.zip"
if (Test-Path $installerZipPath) { Remove-Item -LiteralPath $installerZipPath -Force }
Compress-FolderWithRetry -SourceFolder $installerDir -DestinationZip $installerZipPath

# 5. Xuat file version.json cho tinh nang tu dong cap nhat
$sha256 = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
$sizeBytes = (Get-Item -LiteralPath $zipPath).Length
$tag = "v$Version"
$downloadUrl = "$($DownloadBaseUrl.TrimEnd('/'))/$tag/$zipName"

$manifestObj = [ordered]@{
    version = $Version
    tag_name = $tag
    name = "ADD-in TTVB $tag"
    releaseNotes = $ReleaseNotes
    downloadUrl = $downloadUrl
    fileName = $zipName
    sizeBytes = $sizeBytes
    sha256 = $sha256
}

$json = $manifestObj | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText((Join-Path $deployDir 'version.json'), $json, (New-Object System.Text.UTF8Encoding($true)))
[System.IO.File]::WriteAllText((Join-Path $outDir 'version.json'), $json, (New-Object System.Text.UTF8Encoding($true)))

Write-Host ""
Write-Host "Hoan tat publish & dong goi v$Version!" -ForegroundColor Green
Write-Host "- Goi cai dat may ca nhan (thu muc): $installerDir" -ForegroundColor Cyan
Write-Host "- Goi cai dat may ca nhan (ZIP)    : $installerZipPath" -ForegroundColor Cyan
Write-Host "- Goi ZIP auto-update               : $zipPath" -ForegroundColor Cyan
Write-Host "- Manifest cap nhat (version.json)  : $(Join-Path $outDir 'version.json')" -ForegroundColor Cyan
