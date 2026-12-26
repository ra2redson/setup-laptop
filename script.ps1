[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Continue"

Clear-Host
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "       CONG CU THIET LAP LAPTOP TU DONG (1-CLICK) by HOANG OPPA    " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Tool nay se tu dong thuc hien cac buoc sau:" -ForegroundColor White
Write-Host "  1. Go / tat Microsoft Office 365 cai san tren may" -ForegroundColor Gray
Write-Host "  2. Chinh dinh dang ngay thang sang dd/MM/yyyy" -ForegroundColor Gray
Write-Host "  3. Tu tai va cai dat ban moi nhat cac phan mem:" -ForegroundColor Gray
Write-Host "     - EVKey, 7-Zip, Coc Coc, K-Lite Codec (MPC-HC)" -ForegroundColor Gray
Write-Host "     - PDFgear, Zalo, ONLYOFFICE Desktop Editors" -ForegroundColor Gray
Write-Host "     - Zoom Workplace, UltraViewer" -ForegroundColor Gray
Write-Host ""
Write-Host "Luu y: May tinh can co ket noi Internet." -ForegroundColor DarkYellow
Write-Host "-----------------------------------------------------" -ForegroundColor Cyan

# Hoi xac nhan Yes / No
do {
    $confirm = Read-Host "Ban co muon bat dau ngay khong? (Nhap Y de chay / N de thoat)"
    $confirm = $confirm.Trim().ToLower()
} while ($confirm -notin @("y", "yes", "n", "no"))

if ($confirm -in @("n", "no")) {
    Write-Host "`nDa huy. Khong co thay doi nao duoc thuc hien." -ForegroundColor Yellow
    exit 0
}

Write-Host "`n=====================================================" -ForegroundColor Cyan
Write-Host "               BAT DAU QUA TRINH CAI DAT             " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan

# --- 1. GO / TAT MICROSOFT OFFICE 365 CAI SAN ---
Write-Host "`n[BUOC 1/3] Dang go va tat Microsoft 365 / Office cai san..." -ForegroundColor Yellow

Get-Process -Name "WINWORD","EXCEL","POWERPNT","OUTLOOK","ONENOTE","OfficeClickToRun" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

$officeAppxPatterns = @("*MicrosoftOfficeHub*", "*Microsoft.Office*", "*Office.Desktop*", "*Microsoft.365*")
foreach ($pattern in $officeAppxPatterns) {
    Get-AppxPackage -Name $pattern -AllUsers -ErrorAction SilentlyContinue | Remove-AppxPackage -AllUsers -ErrorAction SilentlyContinue
    Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -like $pattern } | Remove-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue
}

$svc = Get-Service -Name "ClickToRunSvc" -ErrorAction SilentlyContinue
if ($svc) {
    Stop-Service -Name "ClickToRunSvc" -Force -ErrorAction SilentlyContinue
    Set-Service -Name "ClickToRunSvc" -StartupType Disabled -ErrorAction SilentlyContinue
}

$officeIds = @("Microsoft.365.en-us", "Microsoft.Office", "Microsoft.365")
foreach ($id in $officeIds) {
    winget uninstall --id $id --silent --accept-source-agreements 2>$null
}
Write-Host "   -> Da don xong phan Office 365." -ForegroundColor Gray

# --- 2. CHINH DINH DANG NGAY THANG dd/MM/yyyy ---
Write-Host "`n[BUOC 2/3] Dang chinh dinh dang ngay sang dd/MM/yyyy..." -ForegroundColor Yellow
try {
    Set-ItemProperty -Path "HKCU:\Control Panel\International" -Name "sShortDate" -Value "dd/MM/yyyy"
    Set-ItemProperty -Path "HKCU:\Control Panel\International" -Name "sDate" -Value "/"
    Write-Host "   -> Da chinh thanh cong (se ap dung day du sau khi khoi dong lai)." -ForegroundColor Gray
} catch {
    Write-Host "   -> Khong the chinh tu dong: $($_.Exception.Message)" -ForegroundColor Red
}

# --- 3. TAI VA CAI DAT UNG DUNG ONLINE QUA WINGET ---
Write-Host "`n[BUOC 3/3] Bat dau tai va cai dat phan mem..." -ForegroundColor Yellow

if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
    Write-Host "[LOI] May chua co winget. Hay mo Microsoft Store cap nhat 'App Installer' roi chay lai." -ForegroundColor Red
    exit 1
}

$appsToInstall = @(
    @{ Name = "EVKey";                       Id = "LamQuangMinh.EVKey" },
    @{ Name = "7-Zip";                       Id = "7zip.7zip" },
    @{ Name = "Coc Coc";                     Id = "CocCoc.CocCoc" },
    @{ Name = "K-Lite Codec Pack (MPC-HC)";  Id = "CodecGuide.K-LiteCodecPack.Standard" },
    @{ Name = "PDFgear";                     Id = "PDFgear.PDFgear" },
    @{ Name = "Zalo";                        Id = "VNGCorp.Zalo" },
    @{ Name = "ONLYOFFICE Desktop Editors";  Id = "ONLYOFFICE.DesktopEditors" },
    @{ Name = "Zoom Workplace";              Id = "Zoom.Zoom" },
    @{ Name = "UltraViewer";                 Id = "DucFabulous.UltraViewer" }
)

$total = $appsToInstall.Count
$i = 1

foreach ($app in $appsToInstall) {
    Write-Host "[$i/$total] Dang tai va cai $($app.Name)..." -ForegroundColor Green
    winget install --id $app.Id -e --silent --accept-package-agreements --accept-source-agreements
    if ($LASTEXITCODE -eq 0) {
        Write-Host "   -> Cai xong $($app.Name)." -ForegroundColor Gray
    } else {
        Write-Host "   -> Bo qua hoac loi (ma: $LASTEXITCODE) - co the app da cai san." -ForegroundColor DarkYellow
    }
    $i++
}

Write-Host "`n=====================================================" -ForegroundColor Cyan
Write-Host "   HOAN TAT! HAY KHOI DONG LAI MAY DE AP DUNG        " -ForegroundColor Cyan
Write-Host "   DINH DANG NGAY dd/MM/yyyy                         " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan