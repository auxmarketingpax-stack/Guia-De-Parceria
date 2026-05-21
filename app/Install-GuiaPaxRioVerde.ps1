param(
    [string]$InstallRoot = (Join-Path $env:LOCALAPPDATA 'Guia Pax Rio Verde')
)

$ErrorActionPreference = 'Stop'

$sourceRoot = Resolve-Path (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) '..')
$appSource = Join-Path $sourceRoot 'app'
$scriptsSource = Join-Path $sourceRoot 'scripts'
$docsSource = Join-Path $sourceRoot 'docs'
$readmeSource = Join-Path $sourceRoot 'README.md'
$appTarget = Join-Path $InstallRoot 'app'
$scriptsTarget = Join-Path $InstallRoot 'scripts'
$docsTarget = Join-Path $InstallRoot 'docs'

function Assert-ChildPathOfRoot {
    param(
        [string]$RootPath,
        [string]$TargetPath
    )

    $rootFullPath = [System.IO.Path]::GetFullPath($RootPath)
    $targetFullPath = [System.IO.Path]::GetFullPath($TargetPath)

    if (-not $targetFullPath.StartsWith($rootFullPath, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "O caminho '$targetFullPath' esta fora da raiz de instalacao '$rootFullPath'."
    }
}

function Reset-InstallPath {
    param(
        [string]$RootPath,
        [string]$TargetPath
    )

    Assert-ChildPathOfRoot -RootPath $RootPath -TargetPath $TargetPath

    if (Test-Path -LiteralPath $TargetPath) {
        Remove-Item -LiteralPath $TargetPath -Recurse -Force
    }

    [void](New-Item -ItemType Directory -Path $TargetPath -Force)
}

if (-not (Test-Path -LiteralPath $InstallRoot)) {
    [void](New-Item -ItemType Directory -Path $InstallRoot)
}

foreach ($target in @($appTarget, $scriptsTarget, $docsTarget)) {
    Reset-InstallPath -RootPath $InstallRoot -TargetPath $target
}

Get-ChildItem -LiteralPath $appSource -Force | Copy-Item -Destination $appTarget -Recurse -Force
Get-ChildItem -LiteralPath $scriptsSource -Force | Copy-Item -Destination $scriptsTarget -Recurse -Force

if (Test-Path -LiteralPath $docsSource) {
    Get-ChildItem -LiteralPath $docsSource -Force | Copy-Item -Destination $docsTarget -Recurse -Force
}

$readmeTarget = Join-Path $InstallRoot 'README.md'
if (Test-Path -LiteralPath $readmeTarget) {
    Remove-Item -LiteralPath $readmeTarget -Force
}

if (Test-Path -LiteralPath $readmeSource) {
    Copy-Item -LiteralPath $readmeSource -Destination $readmeTarget -Force
}

$shortcutDir = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Guia Pax Rio Verde'
if (-not (Test-Path -LiteralPath $shortcutDir)) {
    [void](New-Item -ItemType Directory -Path $shortcutDir)
}

$startupDir = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup'
$desktopShortcutPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Guia Pax Rio Verde.lnk'
$menuShortcutPath = Join-Path $shortcutDir 'Guia Pax Rio Verde.lnk'
$startupShortcutPath = Join-Path $startupDir 'Guia Pax Rio Verde Theme Watcher.lnk'
$launcherPath = Join-Path $InstallRoot 'app\Run-GuiaPaxRioVerde.vbs'
$watcherPath = Join-Path $InstallRoot 'app\Run-GuiaPaxRioVerdeThemeWatcher.vbs'
$themeScriptPath = Join-Path $InstallRoot 'app\Sync-GuiaPaxRioVerdeTheme.ps1'
$iconPath = Join-Path $InstallRoot 'app\assets\logo.ico'

$shell = New-Object -ComObject WScript.Shell

foreach ($shortcutPath in @($desktopShortcutPath, $menuShortcutPath, $startupShortcutPath)) {
    if (Test-Path -LiteralPath $shortcutPath) {
        Remove-Item -LiteralPath $shortcutPath -Force
    }
}

foreach ($shortcutPath in @($desktopShortcutPath, $menuShortcutPath)) {
    $shortcut = $shell.CreateShortcut($shortcutPath)
    $shortcut.TargetPath = 'wscript.exe'
    $shortcut.Arguments = '"' + $launcherPath + '"'
    $shortcut.WorkingDirectory = (Join-Path $InstallRoot 'app')
    if (Test-Path -LiteralPath $iconPath) {
        $shortcut.IconLocation = $iconPath
    }
    $shortcut.Save()
}

$startupShortcut = $shell.CreateShortcut($startupShortcutPath)
$startupShortcut.TargetPath = 'wscript.exe'
$startupShortcut.Arguments = '"' + $watcherPath + '"'
$startupShortcut.WorkingDirectory = (Join-Path $InstallRoot 'app')
$startupShortcut.WindowStyle = 7
if (Test-Path -LiteralPath $iconPath) {
    $startupShortcut.IconLocation = $iconPath
}
$startupShortcut.Save()

if (Test-Path -LiteralPath $themeScriptPath) {
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $themeScriptPath -ApplyOnly | Out-Null
}

if (Test-Path -LiteralPath $watcherPath) {
    Start-Process -FilePath 'wscript.exe' -ArgumentList @($watcherPath) -WindowStyle Hidden
}

Write-Output "INSTALLED_ROOT=$InstallRoot"
Write-Output "DESKTOP_SHORTCUT=$desktopShortcutPath"
Write-Output "STARTMENU_SHORTCUT=$menuShortcutPath"
Write-Output "STARTUP_SHORTCUT=$startupShortcutPath"
