$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$sourceDir = Join-Path $scriptDir 'AddInFiles'
if (-not (Test-Path (Join-Path $sourceDir 'ADD-in TTVB.dll'))) {
    $fallbackRelease = Join-Path (Split-Path -Parent $scriptDir) 'ADD-in TTVB\bin\Release'
    if (Test-Path (Join-Path $fallbackRelease 'ADD-in TTVB.dll')) {
        $sourceDir = $fallbackRelease
    }
    elseif (Test-Path (Join-Path $scriptDir 'ADD-in TTVB.dll')) {
        $sourceDir = $scriptDir
    }
    else {
        Write-Error "Khong tim thay ADD-in TTVB.dll de cai dat."
    }
}

$runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
if ($runningWord) {
    Write-Host "Vui long dong tat ca cua so Microsoft Word truoc khi cai dat Add-in." -ForegroundColor Yellow
    pause
    $runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
    if ($runningWord) {
        Write-Error "Microsoft Word van dang chay. Huy cai dat."
    }
}

$targetDir = Join-Path $env:LocalAppData 'ADD-in TTVB'
if (-not (Test-Path $targetDir)) {
    New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
}

Copy-Item -Path (Join-Path $sourceDir '*') -Destination $targetDir -Recurse -Force

$vstoPath = Join-Path $targetDir 'ADD-in TTVB.vsto'
if (-not (Test-Path $vstoPath)) {
    Write-Error "Khong tim thay tep ADD-in TTVB.vsto trong $targetDir"
}

# Them chung chi cong khai (TrustedPublisher) tu manifest .vsto de han che canh bao bao mat
try {
    [xml]$vstoXml = Get-Content -LiteralPath $vstoPath -Encoding UTF8
    $certNode = $vstoXml.SelectSingleNode('//*[local-name()="X509Certificate"]')
    if ($certNode -and -not [string]::IsNullOrWhiteSpace($certNode.InnerText)) {
        $certBytes = [Convert]::FromBase64String($certNode.InnerText.Trim())
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $certBytes)
        $store = New-Object System.Security.Cryptography.X509Certificates.X509Store('TrustedPublisher', 'CurrentUser')
        $store.Open('ReadWrite')
        $exists = $store.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint }
        if (-not $exists) {
            $store.Add($cert)
        }
        $store.Close()
    }
}
catch {
    Write-Host "Luu y: Khong tu them duoc TrustedPublisher ($($_.Exception.Message)). Neu Word hoi xac nhan lan dau, hay bam Install." -ForegroundColor Yellow
}

$regPath = 'HKCU:\Software\Microsoft\Office\Word\Addins\ADD-in TTVB'
if (-not (Test-Path $regPath)) {
    New-Item -Path $regPath -Force | Out-Null
}

$manifestUri = ([System.Uri]$vstoPath).AbsoluteUri + '|vstolocal'
Set-ItemProperty -Path $regPath -Name 'Manifest' -Value $manifestUri
Set-ItemProperty -Path $regPath -Name 'Description' -Value 'ADD-in TTVB - Chuan hoa van ban ND 30 & Dang 36-HD (Duoc Pham)'
Set-ItemProperty -Path $regPath -Name 'FriendlyName' -Value 'ADD-in TTVB'
Set-ItemProperty -Path $regPath -Name 'LoadBehavior' -Type DWord -Value 3

$vstoRuntimeOk = (Test-Path 'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R') -or
                 (Test-Path 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R')

Write-Host ""
Write-Host "==================================================================" -ForegroundColor Green
Write-Host "  DA CAI DAT THANH CONG ADD-IN TTVB (DUOC PHAM - IT ENGINEER)" -ForegroundColor Green
Write-Host "==================================================================" -ForegroundColor Green
Write-Host "Thu muc cai dat : $targetDir"
Write-Host "Registry Add-in : $regPath"
if (-not $vstoRuntimeOk) {
    Write-Host "Canh bao: May chua thay VSTO 2010 Runtime. Neu mo Word khong thay tab Add-in, hay chay ClickOnce_Setup\setup.exe." -ForegroundColor Yellow
}
Write-Host "Hay mo Microsoft Word -> xem 2 tab: 'The thuc ND 30' va 'The thuc Dang (36-HD)'." -ForegroundColor Cyan
Write-Host "Tu lan sau chi can bam nut 'Cap nhat' tren Ribbon de tu dong nang cap." -ForegroundColor Cyan
