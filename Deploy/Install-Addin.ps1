param(
    [switch]$UseClickOnce,
    [switch]$Silent
)

$ErrorActionPreference = 'Stop'

function Test-IsAdministrator {
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        return $false
    }
}

function Unblock-FolderSafely([string]$FolderPath) {
    if ([string]::IsNullOrWhiteSpace($FolderPath) -or -not (Test-Path -LiteralPath $FolderPath)) {
        return
    }
    try {
        Get-ChildItem -LiteralPath $FolderPath -Recurse -File -ErrorAction SilentlyContinue |
            Unblock-File -ErrorAction SilentlyContinue
    }
    catch {
        # Bo qua neu he thong khong ho tro ADS Zone.Identifier
    }
}

function Add-CertToStore([System.Security.Cryptography.X509Certificates.X509Certificate2]$Cert, [string]$StoreName, [string]$StoreLocation) {
    $store = New-Object System.Security.Cryptography.X509Certificates.X509Store($StoreName, $StoreLocation)
    $store.Open('ReadWrite')
    try {
        $exists = $store.Certificates | Where-Object { $_.Thumbprint -eq $Cert.Thumbprint }
        if (-not $exists) {
            $store.Add($Cert)
            return $true
        }
        return $false
    }
    finally {
        $store.Close()
    }
}

function Trust-ManifestCertificate([string]$VstoFilePath, [string]$FallbackCerPath) {
    $cert = $null

    if (-not [string]::IsNullOrWhiteSpace($FallbackCerPath) -and (Test-Path -LiteralPath $FallbackCerPath)) {
        try {
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($FallbackCerPath)
        }
        catch {
            $cert = $null
        }
    }

    if (-not $cert -and (Test-Path -LiteralPath $VstoFilePath)) {
        [xml]$vstoXml = Get-Content -LiteralPath $VstoFilePath -Encoding UTF8
        $certNode = $vstoXml.SelectSingleNode('//*[local-name()="X509Certificate"]')
        if ($certNode -and -not [string]::IsNullOrWhiteSpace($certNode.InnerText)) {
            $certBytes = [Convert]::FromBase64String($certNode.InnerText.Trim())
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $certBytes)
        }
    }

    if (-not $cert) {
        Write-Host "Canh bao: Khong doc duoc chung chi so tu manifest .vsto." -ForegroundColor Yellow
        return $false
    }

    $isAdmin = Test-IsAdministrator
    $trustedOk = $false

    if ($isAdmin) {
        try {
            Add-CertToStore -Cert $cert -StoreName 'Root' -StoreLocation 'LocalMachine' | Out-Null
            Add-CertToStore -Cert $cert -StoreName 'TrustedPublisher' -StoreLocation 'LocalMachine' | Out-Null
            Add-CertToStore -Cert $cert -StoreName 'TrustedPublisher' -StoreLocation 'CurrentUser' | Out-Null
            Write-Host "Da cai chung chi tin cay toan may (Root + TrustedPublisher): $($cert.Subject)" -ForegroundColor Green
            $trustedOk = $true
        }
        catch {
            Write-Host "Khong ghi duoc vao kho LocalMachine ($($_.Exception.Message)). Chuyen sang CurrentUser..." -ForegroundColor Yellow
        }
    }

    if (-not $trustedOk) {
        # Kiem tra xem Root da co chung chi nay chua de tranh hoi lai khong can thiet
        $inCurrentRoot = $false
        $inMachineRoot = $false
        try {
            $r1 = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'CurrentUser')
            $r1.Open('ReadOnly')
            $inCurrentRoot = [bool]($r1.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint })
            $r1.Close()

            $r2 = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'LocalMachine')
            $r2.Open('ReadOnly')
            $inMachineRoot = [bool]($r2.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint })
            $r2.Close()
        }
        catch {}

        if (-not $inCurrentRoot -and -not $inMachineRoot) {
            Write-Host ""
            Write-Host "[QUAN TRONG] Windows co the hien hop thoai 'Security Warning' hoi cai chung chi:" -ForegroundColor Yellow
            Write-Host "  '$($cert.Subject)'" -ForegroundColor Cyan
            Write-Host "  Hay bam nut YES / CO de tin cay Add-in tren may nay." -ForegroundColor Yellow
            Add-CertToStore -Cert $cert -StoreName 'Root' -StoreLocation 'CurrentUser' | Out-Null
        }

        Add-CertToStore -Cert $cert -StoreName 'TrustedPublisher' -StoreLocation 'CurrentUser' | Out-Null
        Write-Host "Da tin cay chung chi cho tai khoan hien tai (Root + TrustedPublisher)." -ForegroundColor Green
    }

    return $true
}

function Register-VstoInclusionEntry([string]$VstoFilePath) {
    if (-not (Test-Path -LiteralPath $VstoFilePath)) {
        return
    }

    try {
        [xml]$vstoXml = Get-Content -LiteralPath $VstoFilePath -Encoding UTF8
        $rsaNode = $vstoXml.SelectSingleNode('//*[local-name()="KeyInfo" and @Id="StrongNameKeyInfo"]//*[local-name()="RSAKeyValue"]')
        if (-not $rsaNode) {
            $rsaNode = $vstoXml.SelectSingleNode('//*[local-name()="RSAKeyValue"]')
        }
        if (-not $rsaNode) {
            return
        }

        $publicKeyXml = $rsaNode.OuterXml
        $vstoUri = ([System.Uri]$VstoFilePath).AbsoluteUri
        $baseReg = 'HKCU:\Software\Microsoft\VSTO\Security\Inclusion'
        if (-not (Test-Path $baseReg)) {
            New-Item -Path $baseReg -Force | Out-Null
        }

        # Xoa entry trung URL cu (neu co) roi tao entry sach
        Get-ChildItem -Path $baseReg -ErrorAction SilentlyContinue | ForEach-Object {
            $existingUrl = (Get-ItemProperty -Path $_.PSPath -Name 'Url' -ErrorAction SilentlyContinue).Url
            if ($existingUrl -eq $vstoUri) {
                Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        $guidName = [Guid]::NewGuid().ToString()
        $entryPath = Join-Path $baseReg $guidName
        New-Item -Path $entryPath -Force | Out-Null
        Set-ItemProperty -Path $entryPath -Name 'Url' -Value $vstoUri
        Set-ItemProperty -Path $entryPath -Name 'PublicKey' -Value $publicKeyXml
    }
    catch {
        Write-Host "Luu y: Khong ghi duoc VSTO Security Inclusion ($($_.Exception.Message))." -ForegroundColor Yellow
    }
}

function Clear-WordDisabledAddinEntries {
    try {
        Get-ChildItem -Path 'HKCU:\Software\Microsoft\Office' -ErrorAction SilentlyContinue | ForEach-Object {
            $disabledKey = Join-Path $_.PSPath 'Word\Resiliency\DisabledItems'
            if (Test-Path $disabledKey) {
                $props = Get-ItemProperty -Path $disabledKey -ErrorAction SilentlyContinue
                foreach ($p in $props.PSObject.Properties) {
                    if ($p.Name -in @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')) { continue }
                    if ($p.Value -is [byte[]]) {
                        $decoded = [System.Text.Encoding]::Unicode.GetString($p.Value)
                        if ($decoded -match 'ADD-in TTVB') {
                            Remove-ItemProperty -Path $disabledKey -Name $p.Name -ErrorAction SilentlyContinue
                            Write-Host "Da go ADD-in TTVB khoi danh sach bi Word vo hieu hoa (DisabledItems)." -ForegroundColor Cyan
                        }
                    }
                }
            }
        }
    }
    catch {
        # Bo qua neu khong truy cap duoc Resiliency
    }
}

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Write-Host "Dang chuan bi tep cai dat & go chan bao mat Windows (Unblock-File)..." -ForegroundColor Cyan
Unblock-FolderSafely -FolderPath $scriptDir

# Tim thu muc goc cua goi (phong truong hop script dat trong ClickOnce_Setup)
$packageRoot = $scriptDir
if ((Split-Path -Leaf $scriptDir) -ieq 'ClickOnce_Setup') {
    $packageRoot = Split-Path -Parent $scriptDir
}

$sourceDir = Join-Path $packageRoot 'AddInFiles'
if (-not (Test-Path (Join-Path $sourceDir 'ADD-in TTVB.dll'))) {
    $fallbackRelease = Join-Path (Split-Path -Parent $packageRoot) 'ADD-in TTVB\bin\Release'
    if (Test-Path (Join-Path $fallbackRelease 'ADD-in TTVB.dll')) {
        $sourceDir = $fallbackRelease
    }
    elseif (Test-Path (Join-Path $packageRoot 'ADD-in TTVB.dll')) {
        $sourceDir = $packageRoot
    }
    elseif (-not $UseClickOnce) {
        Write-Error "Khong tim thay ADD-in TTVB.dll de cai dat."
    }
}

$cerCandidate = Join-Path $packageRoot 'ADD-in_TTVB_ChungChi.cer'
if (-not (Test-Path $cerCandidate)) {
    $cerCandidate = Join-Path $scriptDir 'ADD-in_TTVB_ChungChi.cer'
}

$runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
if ($runningWord -and -not $Silent) {
    Write-Host "Vui long dong tat ca cua so Microsoft Word truoc khi cai dat Add-in." -ForegroundColor Yellow
    pause
    $runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
    if ($runningWord) {
        Write-Error "Microsoft Word van dang chay. Huy cai dat."
    }
}

Clear-WordDisabledAddinEntries

$clickOnceVsto = Join-Path $packageRoot 'ClickOnce_Setup\ADD-in TTVB.vsto'
if ((Split-Path -Leaf $scriptDir) -ieq 'ClickOnce_Setup') {
    $clickOnceVsto = Join-Path $scriptDir 'ADD-in TTVB.vsto'
}

if ($UseClickOnce) {
    if (-not (Test-Path -LiteralPath $clickOnceVsto)) {
        Write-Error "Khong tim thay tep ClickOnce: $clickOnceVsto"
    }

    Trust-ManifestCertificate -VstoFilePath $clickOnceVsto -FallbackCerPath $cerCandidate | Out-Null
    Register-VstoInclusionEntry -VstoFilePath $clickOnceVsto

    $vstoInstaller = Join-Path ${env:CommonProgramFiles} 'Microsoft Shared\VSTO\10.0\VSTOInstaller.exe'
    if (-not (Test-Path -LiteralPath $vstoInstaller)) {
        $vstoInstaller = Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\VSTO\10.0\VSTOInstaller.exe'
    }

    if (Test-Path -LiteralPath $vstoInstaller) {
        Write-Host "Dang chay Microsoft VSTOInstaller cho ClickOnce..." -ForegroundColor Cyan
        $proc = Start-Process -FilePath $vstoInstaller -ArgumentList "/i `"$clickOnceVsto`"" -PassThru -Wait
        if ($proc.ExitCode -ne 0) {
            Write-Host "VSTOInstaller tra ve ma $($proc.ExitCode). Chuyen sang phuong an cai dat truc tiep..." -ForegroundColor Yellow
            $UseClickOnce = $false
        }
        else {
            Write-Host "Da cai dat thanh cong bang ClickOnce!" -ForegroundColor Green
            return
        }
    }
    else {
        Write-Host "Khong tim thay VSTOInstaller.exe, chuyen sang phuong an cai dat truc tiep..." -ForegroundColor Yellow
        $UseClickOnce = $false
    }
}

$targetDir = Join-Path $env:LocalAppData 'ADD-in TTVB'
if (-not (Test-Path $targetDir)) {
    New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
}

Copy-Item -Path (Join-Path $sourceDir '*') -Destination $targetDir -Recurse -Force
Unblock-FolderSafely -FolderPath $targetDir

$vstoPath = Join-Path $targetDir 'ADD-in TTVB.vsto'
if (-not (Test-Path $vstoPath)) {
    Write-Error "Khong tim thay tep ADD-in TTVB.vsto trong $targetDir"
}

Trust-ManifestCertificate -VstoFilePath $vstoPath -FallbackCerPath $cerCandidate | Out-Null
Register-VstoInclusionEntry -VstoFilePath $vstoPath

if (Test-Path -LiteralPath $clickOnceVsto) {
    Register-VstoInclusionEntry -VstoFilePath $clickOnceVsto
}

$regPath = 'HKCU:\Software\Microsoft\Office\Word\Addins\ADD-in TTVB'
if (-not (Test-Path $regPath)) {
    New-Item -Path $regPath -Force | Out-Null
}

$manifestUri = ([System.Uri]$vstoPath).AbsoluteUri + '|vstolocal'
Set-ItemProperty -Path $regPath -Name 'Manifest' -Value $manifestUri
Set-ItemProperty -Path $regPath -Name 'Description' -Value 'ADD-in TTVB - Chuan hoa van ban ND 30 & Dang 05-HD/VPTW (Duoc Pham)'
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
    Write-Host "Canh bao: May chua thay VSTO 2010 Runtime. Neu mo Word chua thay Add-in, hay chay ClickOnce_Setup\setup.exe (sau khi da tin cay chung chi o buoc tren)." -ForegroundColor Yellow
}
Write-Host "Hay mo Microsoft Word -> xem tab 'The thuc ND 30' & 'The thuc Dang (05-HD)'." -ForegroundColor Cyan
Write-Host "Tu lan sau chi can bam nut 'Cap nhat' tren Ribbon de tu dong nang cap." -ForegroundColor Cyan
