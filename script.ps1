[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Continue"

Clear-Host
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "       CONG CU THIET LAP LAPTOP TU DONG (1-CLICK)    " -ForegroundColor Cyan
Write-Host "                    by HOANG OPPA                    " -ForegroundColor Yellow
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Tool nay se tu dong thuc hien cac buoc sau:" -ForegroundColor White
Write-Host "  1. Go / tat Microsoft Office 365 cai san tren may" -ForegroundColor Gray
Write-Host "  2. Chinh dinh dang ngay thang sang dd/MM/yyyy" -ForegroundColor Gray
Write-Host "  3. Tai EVKey (zip), giai nen vao C:\EVKey, tao shortcut Desktop" -ForegroundColor Gray
Write-Host "  4. Tu tai va cai dat ban moi nhat cac phan mem:" -ForegroundColor Gray
Write-Host "     - 7-Zip, Coc Coc, K-Lite Codec (MPC-HC)" -ForegroundColor Gray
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
Write-Host "`n[BUOC 1/4] Dang go va tat Microsoft 365 / Office cai san..." -ForegroundColor Yellow

Get-Process -Name "WINWORD","EXCEL","POWERPNT","OUTLOOK","ONENOTE","OfficeClickToRun" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

# 1a. Go Office Hub / UWP preinstalled
$officeAppxPatterns = @("*MicrosoftOfficeHub*", "*Microsoft.Office*", "*Office.Desktop*")
foreach ($pattern in $officeAppxPatterns) {
    Get-AppxPackage -Name $pattern -AllUsers -ErrorAction SilentlyContinue | ForEach-Object {
        Remove-AppxPackage -Package $_.PackageFullName -AllUsers -ErrorAction SilentlyContinue
    }
    Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -like $pattern } | ForEach-Object {
        Remove-AppxProvisionedPackage -Online -PackageName $_.PackageName -ErrorAction SilentlyContinue
    }
}

# 1b. Go Office Click-to-Run (O365 / Trial) bang chinh UninstallString trong Registry
$uninstallPaths = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
)
$c2rProducts = Get-ItemProperty $uninstallPaths -ErrorAction SilentlyContinue | Where-Object {
    ($_.DisplayName -like "*Microsoft 365*" -or $_.DisplayName -like "*Office 365*") -and
    $_.UninstallString -match "OfficeClickToRun\.exe"
}

foreach ($item in $c2rProducts) {
    $uninstallCmd = $item.UninstallString
    if ($uninstallCmd -notmatch "DisplayLevel=") {
        $uninstallCmd += " DisplayLevel=False"
    }
    Write-Host "   -> Dang go: $($item.DisplayName)..." -ForegroundColor Gray
    Start-Process -FilePath "cmd.exe" -ArgumentList "/c $uninstallCmd" -Wait -ErrorAction SilentlyContinue
}

# 1c. Tat & disable service ClickToRun neu con sot
$svc = Get-Service -Name "ClickToRunSvc" -ErrorAction SilentlyContinue
if ($svc) {
    Stop-Service -Name "ClickToRunSvc" -Force -ErrorAction SilentlyContinue
    Set-Service -Name "ClickToRunSvc" -StartupType Disabled -ErrorAction SilentlyContinue
}
Write-Host "   -> Da don xong phan Office 365." -ForegroundColor Gray

# --- 2. CHINH DINH DANG NGAY THANG dd/MM/yyyy ---
Write-Host "`n[BUOC 2/4] Dang chinh dinh dang ngay sang dd/MM/yyyy..." -ForegroundColor Yellow
try {
    Set-ItemProperty -Path "HKCU:\Control Panel\International" -Name "sShortDate" -Value "dd/MM/yyyy"
    Set-ItemProperty -Path "HKCU:\Control Panel\International" -Name "sDate" -Value "/"
    Write-Host "   -> Da chinh thanh cong (se ap dung day du sau khi khoi dong lai)." -ForegroundColor Gray
} catch {
    Write-Host "   -> Khong the chinh tu dong: $($_.Exception.Message)" -ForegroundColor Red
}

# --- 3. TAI EVKEY (ZIP), GIAI NEN VAO C:\EVKey, TAO SHORTCUT DESKTOP ---
Write-Host "`n[BUOC 3/4] Dang tai va giai nen EVKey..." -ForegroundColor Green
$evkeyUrl = "https://github.com/lamquangminh/EVKey/releases/download/Release/EVKey.zip"
$evkeyZip = "$env:TEMP\EVKey.zip"
$evkeyDir = "C:\EVKey"

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Invoke-WebRequest -Uri $evkeyUrl -OutFile $evkeyZip -UseBasicParsing
    if (Test-Path $evkeyDir) { Remove-Item -Path $evkeyDir -Recurse -Force -ErrorAction SilentlyContinue }
    Expand-Archive -Path $evkeyZip -DestinationPath $evkeyDir -Force
    Remove-Item -Path $evkeyZip -Force -ErrorAction SilentlyContinue

    $evkeyExe = Get-ChildItem -Path $evkeyDir -Filter "EVKey64.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $evkeyExe) {
        $evkeyExe = Get-ChildItem -Path $evkeyDir -Filter "EVKey*.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    }

    if ($evkeyExe) {
        $desktopPath = [Environment]::GetFolderPath("Desktop")
        $shortcutPath = Join-Path $desktopPath "EVKey.lnk"
        $wsh = New-Object -ComObject WScript.Shell
        $shortcut = $wsh.CreateShortcut($shortcutPath)
        $shortcut.TargetPath = $evkeyExe.FullName
        $shortcut.WorkingDirectory = $evkeyExe.DirectoryName
        $shortcut.Save()
        Write-Host "   -> Da giai nen vao $evkeyDir va tao shortcut EVKey tren Desktop." -ForegroundColor Gray
    } else {
        Write-Host "   -> Da giai nen vao $evkeyDir nhung khong tim thay file .exe." -ForegroundColor DarkYellow
    }
} catch {
    Write-Host "   -> Loi khi tai/giai nen EVKey: $($_.Exception.Message)" -ForegroundColor Red
}

# --- 4. TAI VA CAI DAT UNG DUNG ONLINE QUA WINGET ---
Write-Host "`n[BUOC 4/4] Bat dau tai va cai dat phan mem..." -ForegroundColor Yellow

if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
    Write-Host "[LOI] May chua co winget. Hay mo Microsoft Store cap nhat 'App Installer' roi chay lai." -ForegroundColor Red
    exit 1
}

$appsToInstall = @(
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
Write-Host "                    by HOANG OPPA                    " -ForegroundColor Yellow
Write-Host "=====================================================" -ForegroundColor Cyan