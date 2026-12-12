$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$sourceApp = Join-Path $scriptDir "app\TCH Data Collection"
$sourceTemplates = Join-Path $scriptDir "templates"

if (-not (Test-Path $sourceApp)) {
    Write-Error "Could not find bundled app folder at: $sourceApp"
    exit 1
}

$installDir = Join-Path $env:LOCALAPPDATA "TCH Data Collection"
Write-Host "Installing TCH Data Collection to $installDir..."
if (Test-Path $installDir) {
    Remove-Item -Path $installDir -Recurse -Force
}
Copy-Item -Path $sourceApp -Destination $installDir -Recurse -Force

$desktopDir = [Environment]::GetFolderPath("Desktop")
if ([string]::IsNullOrWhiteSpace($desktopDir) -or -not (Test-Path $desktopDir)) {
    $desktopDir = Join-Path $env:USERPROFILE "Desktop"
}

$workbooksDir = Join-Path $desktopDir "TCH Workbooks"
New-Item -ItemType Directory -Force -Path $workbooksDir | Out-Null

$workbooks = @("DCWorkbook.xlsx", "TNRWorkbook.xlsx", "BlueQGreenWD.xlsx", "PurpleWD.xlsx")
foreach ($wb in $workbooks) {
    $dest = Join-Path $workbooksDir $wb
    $src = Join-Path $sourceTemplates $wb
    if (-not (Test-Path $dest) -and (Test-Path $src)) {
        Copy-Item -Path $src -Destination $dest
        Write-Host "Created Desktop workbook: $dest"
    } else {
        Write-Host "Kept existing workbook: $dest"
    }
}

$exePath = Join-Path $installDir "TCH Data Collection.exe"
$iconPath = Join-Path $installDir "TCH-Cat-Icon.ico"
$shortcutPath = Join-Path $desktopDir "TCH Data Collection.lnk"

$wshShell = New-Object -ComObject WScript.Shell
$shortcut = $wshShell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = $exePath
$shortcut.WorkingDirectory = $workbooksDir
$shortcut.Description = "TCH Data Collection Launcher"
if (Test-Path $iconPath) {
    $shortcut.IconLocation = $iconPath
} else {
    $shortcut.IconLocation = "$exePath,0"
}
$shortcut.Save()

if (Get-Command ie4uinit.exe -ErrorAction SilentlyContinue) {
    Start-Process -FilePath "ie4uinit.exe" -ArgumentList "-show" -WindowStyle Hidden
}

Write-Host ""
Write-Host "=========================================="
Write-Host "  TCH Data Collection installed!"
Write-Host "=========================================="
Write-Host "Desktop shortcut : $shortcutPath"
Write-Host "Workbooks folder : $workbooksDir"
Write-Host ""
if ([string]::IsNullOrWhiteSpace($env:USER_PROD) -or [string]::IsNullOrWhiteSpace($env:PASS_PROD)) {
    Write-Host "NOTE FOR ADMIN: USER_PROD and/or PASS_PROD environment variables are not set yet." -ForegroundColor Yellow
    Write-Host "Set them in Windows Environment Variables before volunteers use the launcher." -ForegroundColor Yellow
}
