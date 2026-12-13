$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$targetDir = Join-Path $projectRoot "target"
$jarPath = Join-Path $targetDir "tch-launcher.jar"
$iconPath = Join-Path $projectRoot "installer\cat-icon.ico"
$templatesDir = Join-Path $projectRoot "src\main\resources\templates"

if (-not (Test-Path $jarPath)) {
    throw "Missing shaded jar at $jarPath. Run 'mvn clean package' first."
}

$distRoot = Join-Path $targetDir "dist"
$installerDir = Join-Path $distRoot "TCH-Data-Collection-Installer"
$jpackageInput = Join-Path $distRoot "jpackage-input"
$appOut = Join-Path $installerDir "app"
$zipOut = Join-Path $distRoot "TCH-Data-Collection-Installer.zip"

if (Test-Path $distRoot) {
    Remove-Item -Path $distRoot -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $jpackageInput, $appOut | Out-Null
Copy-Item -Path $jarPath -Destination (Join-Path $jpackageInput "tch-launcher.jar") -Force

Write-Host "Building standalone Windows app-image with jpackage..."
& jpackage `
    --type app-image `
    --name "TCH Data Collection" `
    --app-version "1.0.0" `
    --vendor "TCH Shelter" `
    --input $jpackageInput `
    --main-jar "tch-launcher.jar" `
    --main-class "launchers.TCHLauncher" `
    --icon $iconPath `
    --dest $appOut

if ($LASTEXITCODE -ne 0) {
    throw "jpackage failed with exit code $LASTEXITCODE"
}

$installedIconTarget = Join-Path $appOut "TCH Data Collection\TCH-Cat-Icon.ico"
Copy-Item -Path $iconPath -Destination $installedIconTarget -Force

Copy-Item -Path (Join-Path $projectRoot "installer\Install-TCH.ps1") -Destination $installerDir -Force
Copy-Item -Path (Join-Path $projectRoot "installer\Install-TCH.bat") -Destination $installerDir -Force

$destTemplates = Join-Path $installerDir "templates"
Copy-Item -Path $templatesDir -Destination $destTemplates -Recurse -Force
Copy-Item -Path (Join-Path $projectRoot "src\main\resources\Weigh-Day.xlsx") -Destination (Join-Path $destTemplates "Weigh-Day.xlsx") -Force

Remove-Item -Path $jpackageInput -Recurse -Force

Write-Host "Creating distributable zip: $zipOut"
Compress-Archive -Path "$installerDir\*" -DestinationPath $zipOut -Force

Write-Host "Done! Installer package ready at:"
Write-Host "  Folder: $installerDir"
Write-Host "  Zip   : $zipOut"
