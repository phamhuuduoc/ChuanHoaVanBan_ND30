$ErrorActionPreference = 'Stop'

$runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
if ($runningWord) {
    Write-Host "Vui long dong tat ca cua so Microsoft Word truoc khi go Add-in." -ForegroundColor Yellow
    pause
    $runningWord = Get-Process -Name WINWORD -ErrorAction SilentlyContinue
    if ($runningWord) {
        Write-Error "Microsoft Word van dang chay. Huy go cai dat."
    }
}

$regPath = 'HKCU:\Software\Microsoft\Office\Word\Addins\ADD-in TTVB'
if (Test-Path $regPath) {
    Remove-Item -Path $regPath -Recurse -Force
    Write-Host "Da xoa dang ky Add-in khoi Word." -ForegroundColor Yellow
}

$inclusionBase = 'HKCU:\Software\Microsoft\VSTO\Security\Inclusion'
if (Test-Path $inclusionBase) {
    Get-ChildItem -Path $inclusionBase -ErrorAction SilentlyContinue | ForEach-Object {
        $url = (Get-ItemProperty -Path $_.PSPath -Name 'Url' -ErrorAction SilentlyContinue).Url
        if ($url -and $url -match 'ADD-in(%20| )TTVB\.vsto') {
            Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

$targetDir = Join-Path $env:LocalAppData 'ADD-in TTVB'
if (Test-Path $targetDir) {
    Remove-Item -LiteralPath $targetDir -Recurse -Force
    Write-Host "Da xoa thu muc chuong trinh: $targetDir" -ForegroundColor Yellow
}

Write-Host "Da go cai dat ADD-in TTVB hoan tat." -ForegroundColor Green
