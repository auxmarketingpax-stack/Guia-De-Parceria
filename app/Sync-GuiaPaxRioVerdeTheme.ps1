param(
    [switch]$ApplyOnly,
    [switch]$Watch
)

$ErrorActionPreference = 'Stop'

$installRoot = Resolve-Path (Join-Path $PSScriptRoot '..')
$desktopShortcutPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Guia Pax Rio Verde.lnk'
$menuShortcutPath = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Guia Pax Rio Verde\Guia Pax Rio Verde.lnk'
$lightIconPath = Join-Path $installRoot 'app\assets\logo.ico'
$darkIconPath = Join-Path $installRoot 'app\assets\logo-white.ico'

function Get-IsWindowsLightTheme {
    try {
        return ([int](Get-ItemPropertyValue -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'AppsUseLightTheme' -ErrorAction Stop) -ne 0)
    } catch {
        return $true
    }
}

function Invoke-ShortcutRefresh {
    $ie4uinit = Join-Path $env:SystemRoot 'System32\ie4uinit.exe'
    if (Test-Path -LiteralPath $ie4uinit) {
        try {
            Start-Process -FilePath $ie4uinit -ArgumentList '-show' -WindowStyle Hidden -Wait
        } catch {
        }
    }
}

function Set-ShortcutIcon {
    param(
        [string]$ShortcutPath,
        [string]$IconLocation
    )

    if (-not (Test-Path -LiteralPath $ShortcutPath)) {
        return $false
    }

    $shell = New-Object -ComObject WScript.Shell
    $shortcut = $shell.CreateShortcut($ShortcutPath)
    if ($shortcut.IconLocation -eq ($IconLocation + ',0')) {
        return $false
    }

    $shortcut.IconLocation = $IconLocation
    $shortcut.Save()
    return $true
}

function Update-ThemeIcons {
    $iconPath = if (Get-IsWindowsLightTheme) { $lightIconPath } else { $darkIconPath }
    if (-not (Test-Path -LiteralPath $iconPath)) {
        return
    }

    $changed = $false
    foreach ($shortcutPath in @($desktopShortcutPath, $menuShortcutPath)) {
        if (Set-ShortcutIcon -ShortcutPath $shortcutPath -IconLocation $iconPath) {
            $changed = $true
        }
    }

    if ($changed) {
        Invoke-ShortcutRefresh
    }
}

if ($ApplyOnly -or -not $Watch) {
    Update-ThemeIcons
    return
}

$mutex = New-Object System.Threading.Mutex($false, 'Local\GuiaPaxRioVerdeThemeWatcher')
if (-not $mutex.WaitOne(0, $false)) {
    return
}

$sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$wmiKeyPath = (($sid + '\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize') -replace '\\', '\\')
$query = "SELECT * FROM RegistryValueChangeEvent WHERE Hive='HKEY_USERS' AND KeyPath='$wmiKeyPath' AND ValueName='AppsUseLightTheme'"

try {
    Update-ThemeIcons
    Register-WmiEvent -Namespace 'root/default' -Query $query -SourceIdentifier 'GuiaPaxRioVerdeThemeWatcher' | Out-Null

    while ($true) {
        $event = Wait-Event -SourceIdentifier 'GuiaPaxRioVerdeThemeWatcher'
        if ($null -eq $event) {
            continue
        }

        Remove-Event -EventIdentifier $event.EventIdentifier
        Update-ThemeIcons
    }
} finally {
    Unregister-Event -SourceIdentifier 'GuiaPaxRioVerdeThemeWatcher' -ErrorAction SilentlyContinue
    $mutex.ReleaseMutex() | Out-Null
    $mutex.Dispose()
}
