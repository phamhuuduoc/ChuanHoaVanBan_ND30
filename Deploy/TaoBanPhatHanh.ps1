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

# 4a. Goi ZIP cap nhat tu dong (cho nut Cap nhat / GitHub Releases)
$zipName = "ADD-in_TTVB_v$Version.zip"
$zipPath = Join-Path $outDir $zipName
if (Test-Path $zipPath) { Remove-Item -LiteralPath $zipPath -Force }

$stageDir = Join-Path $outDir "_stage_$Version"
if (Test-Path $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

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

Compress-FolderWithRetry -SourceFolder $stageDir -DestinationZip $zipPath
Remove-Item -LiteralPath $stageDir -Recurse -Force

# 4b. Goi cai dat hoan chinh cho may nguoi dung ca nhan
$installerDirName = "GoiCaiDat_ADD-in_TTVB_v$Version"
$installerDir = Join-Path $outDir $installerDirName
if (Test-Path $installerDir) { Remove-Item -LiteralPath $installerDir -Recurse -Force }
New-Item -ItemType Directory -Path $installerDir -Force | Out-Null

$addInFilesDir = Join-Path $installerDir 'AddInFiles'
New-Item -ItemType Directory -Path $addInFilesDir -Force | Out-Null
foreach ($f in $filesToPack) {
    $srcFile = Join-Path $releaseBin $f
    if (Test-Path $srcFile) {
        Copy-Item -LiteralPath $srcFile -Destination $addInFilesDir -Force
    }
}

# Trich xuat chung chi cong khai (.cer) tu manifest .vsto de dinh kem vao goi cai dat
$vstoForCert = Join-Path $addInFilesDir 'ADD-in TTVB.vsto'
$cerDest = Join-Path $installerDir 'ADD-in_TTVB_ChungChi.cer'
if (Test-Path -LiteralPath $vstoForCert) {
    [xml]$vXml = Get-Content -LiteralPath $vstoForCert -Encoding UTF8
    $cNode = $vXml.SelectSingleNode('//*[local-name()="X509Certificate"]')
    if ($cNode -and -not [string]::IsNullOrWhiteSpace($cNode.InnerText)) {
        $cerBytes = [Convert]::FromBase64String($cNode.InnerText.Trim())
        [System.IO.File]::WriteAllBytes($cerDest, $cerBytes)
    }
}

# Kem ban ClickOnce Publish (setup.exe + .vsto + Application Files + script cai dat tin cay)
$clickOnceDir = Join-Path $installerDir 'ClickOnce_Setup'
New-Item -ItemType Directory -Path $clickOnceDir -Force | Out-Null
$appPublishFallback = Join-Path $releaseBin 'app.publish'
if (Test-Path (Join-Path $publishDir 'ADD-in TTVB.vsto')) {
    Copy-Item -Path (Join-Path $publishDir '*') -Destination $clickOnceDir -Recurse -Force
}
elseif (Test-Path (Join-Path $appPublishFallback 'ADD-in TTVB.vsto')) {
    Copy-Item -Path (Join-Path $appPublishFallback '*') -Destination $clickOnceDir -Recurse -Force
}

if (Test-Path -LiteralPath $cerDest) {
    Copy-Item -LiteralPath $cerDest -Destination (Join-Path $clickOnceDir 'ADD-in_TTVB_ChungChi.cer') -Force
}

$clickOnceBat = @"
@echo off
title Cai dat ADD-in TTVB (ClickOnce Tin cay)
chcp 65001 >nul
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\Install-Addin.ps1" -UseClickOnce
pause
"@
[System.IO.File]::WriteAllText((Join-Path $clickOnceDir 'CaiDat_ClickOnce_TinCay.bat'), $clickOnceBat, [System.Text.Encoding]::ASCII)

Copy-Item -LiteralPath (Join-Path $deployDir 'CaiDat_AddIn.bat') -Destination $installerDir -Force
Copy-Item -LiteralPath (Join-Path $deployDir 'Install-Addin.ps1') -Destination $installerDir -Force
Copy-Item -LiteralPath (Join-Path $deployDir 'GoCaiDat_AddIn.bat') -Destination $installerDir -Force
Copy-Item -LiteralPath (Join-Path $deployDir 'Uninstall-Addin.ps1') -Destination $installerDir -Force

$readmeText = @"
HƯỚNG DẪN CÀI ĐẶT ADD-IN CHUẨN HÓA VĂN BẢN (ADD-IN TTVB v$Version)
Tác giả: Được Phạm • IT Engineer
========================================================================

CÁCH 1 (KHUYÊN DÙNG - CÀI ĐẶT NHANH VÀ TỰ TIN CẬY CHỨNG CHỈ):
1. Đóng toàn bộ cửa sổ Microsoft Word đang mở.
2. Giải nén toàn bộ file .zip ra một thư mục trên máy (ví dụ: C:\ADD-in_TTVB).
3. Nhấp đúp chạy file: CaiDat_AddIn.bat
   (Hoặc nhấp chuột phải -> "Run as administrator" để không hiện hộp thoại hỏi chứng chỉ).
   Nếu Windows có hỏi xác nhận cài chứng chỉ tin cậy ("Security Warning"), bấm YES / CÓ.
4. Mở Microsoft Word lên, trên thanh công cụ sẽ xuất hiện 2 tab:
   - Thể thức NĐ 30 (Dành cho văn bản hành chính, cơ quan, trường học)
   - Thể thức Đảng (05-HD) (Dành cho văn bản của Đảng theo Hướng dẫn 05-HD/VPTW)

LƯU Ý QUAN TRỌNG VỀ LỖI "...certificate or its location is not trusted":
- Không nhấp đúp trực tiếp vào ClickOnce_Setup\ADD-in TTVB.vsto khi máy chưa cài chứng chỉ tin cậy!
- Nếu vẫn muốn cài theo kiểu ClickOnce của Microsoft, hãy chạy:
  ClickOnce_Setup\CaiDat_ClickOnce_TinCay.bat (script sẽ tự gỡ chặn file tải về & cài chứng chỉ trước khi chạy .vsto).

GỠ CÀI ĐẶT:
- Đóng Microsoft Word và chạy file: GoCaiDat_AddIn.bat

CẬP NHẬT PHIÊN BẢN MỚI:
- Sau khi cài, khi có bản mới, bấm nút "Cập nhật" trên thanh Ribbon Word để tải và nâng cấp tự động.
"@
[System.IO.File]::WriteAllText((Join-Path $installerDir 'HuongDan_CaiDat.txt'), $readmeText, (New-Object System.Text.UTF8Encoding($true)))

# Nen noi dung ben trong $installerDir de tranh tao thu muc long nhau khi user chon Extract All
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
