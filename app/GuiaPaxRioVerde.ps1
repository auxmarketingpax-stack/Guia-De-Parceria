Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;

public static class GuiaPaxRioVerdeNative {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    public static extern int SetCurrentProcessExplicitAppUserModelID(string appID);

    [DllImport("user32.dll")]
    public static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

    public const int WM_GETMINMAXINFO = 0x0024;
    public const uint MONITOR_DEFAULTTONEAREST = 0x00000002;

    [StructLayout(LayoutKind.Sequential)]
    public struct POINT {
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MINMAXINFO {
        public POINT ptReserved;
        public POINT ptMaxSize;
        public POINT ptMaxPosition;
        public POINT ptMinTrackSize;
        public POINT ptMaxTrackSize;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
    public struct MONITORINFO {
        public int cbSize;
        public RECT rcMonitor;
        public RECT rcWork;
        public int dwFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }
}
"@

$ErrorActionPreference = 'Stop'

$appRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Resolve-Path (Join-Path $appRoot '..')
$scriptsRoot = Join-Path $repoRoot 'scripts'
$workflowPath = Join-Path $scriptsRoot 'Invoke-GuiaPaxRioVerdeWorkflow.ps1'
$catalogScriptPath = Join-Path $scriptsRoot 'Get-GuiaCatalog.ps1'
$commonPath = Join-Path $scriptsRoot 'Guia.Common.ps1'
$logoPath = Join-Path $appRoot 'assets\logo.png'
$logoWhitePath = Join-Path $appRoot 'assets\logo-white.png'
$iconPath = Join-Path $appRoot 'assets\logo.ico'
$iconWhitePath = Join-Path $appRoot 'assets\logo-white.ico'
$settingsDir = Join-Path $env:APPDATA 'GuiaPaxRioVerde'
$settingsPath = Join-Path $settingsDir 'settings.json'
$draftStatePath = Join-Path $settingsDir 'draft-state.json'
$script:ScrollAnimationState = @{}
$script:ComboSourceCache = @{}
$script:SearchableComboTextHooked = @{}
$script:SearchableComboUpdateDepth = @{}
$script:SearchableComboPendingFilter = @{}

function Get-DefaultScriptValue {
    param([scriptblock]$Getter)

    try {
        . $commonPath
        return (& $Getter)
    } catch {
        return ''
    }
}

function Load-Settings {
    if (-not (Test-Path -LiteralPath $settingsPath)) {
        return [ordered]@{}
    }

    try {
        $raw = Get-Content -LiteralPath $settingsPath -Raw
        if (-not $raw) {
            return [ordered]@{}
        }

        return (ConvertTo-Hashtable (ConvertFrom-Json $raw))
    } catch {
        return [ordered]@{}
    }
}

function Load-DraftState {
    if (-not (Test-Path -LiteralPath $draftStatePath)) {
        return [ordered]@{}
    }

    try {
        $raw = Get-Content -LiteralPath $draftStatePath -Raw
        if (-not $raw) {
            return [ordered]@{}
        }

        return (ConvertTo-Hashtable (ConvertFrom-Json $raw))
    } catch {
        return [ordered]@{}
    }
}

function ConvertTo-Hashtable {
    param($InputObject)

    if ($null -eq $InputObject) {
        return $null
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        $table = @{}
        foreach ($key in $InputObject.Keys) {
            $table[$key] = ConvertTo-Hashtable $InputObject[$key]
        }
        return $table
    }

    if ($InputObject -is [System.Collections.IEnumerable] -and -not ($InputObject -is [string])) {
        $items = @()
        foreach ($item in $InputObject) {
            $items += ,(ConvertTo-Hashtable $item)
        }
        return $items
    }

    if ($InputObject -is [psobject] -and $InputObject.PSObject.Properties.Count -gt 0) {
        $table = @{}
        foreach ($property in $InputObject.PSObject.Properties) {
            $table[$property.Name] = ConvertTo-Hashtable $property.Value
        }
        return $table
    }

    return $InputObject
}

function Get-SettingValue {
    param(
        [hashtable]$Settings,
        [string]$Key,
        [string]$Fallback = ''
    )

    if ($Settings.ContainsKey($Key) -and $null -ne $Settings[$Key] -and [string]$Settings[$Key] -ne '') {
        return [string]$Settings[$Key]
    }

    return [string]$Fallback
}

function Save-Settings {
    param([hashtable]$Settings)

    if (-not (Test-Path -LiteralPath $settingsDir)) {
        [void](New-Item -ItemType Directory -Path $settingsDir)
    }

    $json = $Settings | ConvertTo-Json -Depth 4
    Set-Content -LiteralPath $settingsPath -Value $json -Encoding UTF8
}

function Save-DraftState {
    param([hashtable]$DraftState)

    if (-not (Test-Path -LiteralPath $settingsDir)) {
        [void](New-Item -ItemType Directory -Path $settingsDir)
    }

    $json = $DraftState | ConvertTo-Json -Depth 8
    Set-Content -LiteralPath $draftStatePath -Value $json -Encoding UTF8
}

function Clear-DraftState {
    if (Test-Path -LiteralPath $draftStatePath) {
        Remove-Item -LiteralPath $draftStatePath -Force
    }
}

function Get-StringArray {
    param($Value)

    if ($null -eq $Value) {
        return @()
    }

    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) {
        return @($Value | ForEach-Object { [string]$_ })
    }

    return @([string]$Value)
}

function ConvertTo-ProcessArgument {
    param([string]$Value)

    if ($null -eq $Value) {
        return '""'
    }

    if ($Value -notmatch '[\s"]') {
        return $Value
    }

    $escaped = $Value -replace '(\\*)"', '$1$1\"'
    $escaped = $escaped -replace '(\\+)$', '$1$1'
    return '"' + $escaped + '"'
}

function Join-ProcessArguments {
    param([object[]]$Arguments)

    return (($Arguments | ForEach-Object { ConvertTo-ProcessArgument -Value ([string]$_) }) -join ' ')
}

function Get-FriendlyErrorMessage {
    param([string]$Message)

    $text = Normalize-Text $Message
    switch ($text) {
        'Could not identify cities from the existing guide index.' {
            return 'Não foi possível identificar as cidades no guia atual.'
        }
        'Could not find the first city section in the existing guide.' {
            return 'Não foi possível localizar a primeira cidade no guia atual.'
        }
        'No usable story was found in the document.' {
            return 'Não foi encontrado conteúdo utilizável no arquivo selecionado.'
        }
        default {
            return $Message
        }
    }
}

function Show-OpenFilePicker {
    param(
        [string]$Title,
        [string]$Filter
    )

    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = $Title
    $dialog.Filter = $Filter

    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileName
    }

    return $null
}

function Show-FolderPicker {
    param([string]$Description)

    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Description
    $dialog.ShowNewFolderButton = $true

    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.SelectedPath
    }

    return $null
}

function Load-ImageIfExists {
    param(
        [string]$Path,
        $ImageControl
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        $ImageControl.Visibility = 'Collapsed'
        return
    }

    try {
        $bitmap = New-Object Windows.Media.Imaging.BitmapImage
        $bitmap.BeginInit()
        $bitmap.CacheOption = [Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bitmap.UriSource = [Uri]$Path
        $bitmap.EndInit()
        $ImageControl.Source = $bitmap
        $ImageControl.Visibility = 'Visible'
    } catch {
        $ImageControl.Visibility = 'Collapsed'
    }
}

function Get-IsWindowsLightTheme {
    try {
        return ([int](Get-ItemPropertyValue -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'AppsUseLightTheme' -ErrorAction Stop) -ne 0)
    } catch {
        return $true
    }
}

function Set-WindowIconBestMatch {
    param($Window)

    $selectedPath = if (Get-IsWindowsLightTheme) { $iconPath } else { $iconWhitePath }
    if (-not (Test-Path -LiteralPath $selectedPath)) {
        return
    }

    try {
        $bitmap = New-Object Windows.Media.Imaging.BitmapImage
        $bitmap.BeginInit()
        $bitmap.CacheOption = [Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bitmap.UriSource = [Uri]$selectedPath
        $bitmap.EndInit()
        $Window.Icon = $bitmap
    } catch {
    }
}

function Set-ExplicitAppId {
    try {
        [void][GuiaPaxRioVerdeNative]::SetCurrentProcessExplicitAppUserModelID('GuiaPaxRioVerde.App')
    } catch {
    }
}

function Update-MinMaxInfoForTaskbar {
    param(
        [IntPtr]$Hwnd,
        [IntPtr]$LParam
    )

    $monitor = [GuiaPaxRioVerdeNative]::MonitorFromWindow(
        $Hwnd,
        [GuiaPaxRioVerdeNative]::MONITOR_DEFAULTTONEAREST
    )
    if ($monitor -eq [IntPtr]::Zero) {
        return
    }

    $monitorInfo = New-Object GuiaPaxRioVerdeNative+MONITORINFO
    $monitorInfo.cbSize = [System.Runtime.InteropServices.Marshal]::SizeOf([type][GuiaPaxRioVerdeNative+MONITORINFO])
    if (-not [GuiaPaxRioVerdeNative]::GetMonitorInfo($monitor, [ref]$monitorInfo)) {
        return
    }

    $mmi = [System.Runtime.InteropServices.Marshal]::PtrToStructure(
        $LParam,
        [type][GuiaPaxRioVerdeNative+MINMAXINFO]
    )

    $workArea = $monitorInfo.rcWork
    $monitorArea = $monitorInfo.rcMonitor

    $mmi.ptMaxPosition.X = $workArea.Left - $monitorArea.Left
    $mmi.ptMaxPosition.Y = $workArea.Top - $monitorArea.Top
    $mmi.ptMaxSize.X = $workArea.Right - $workArea.Left
    $mmi.ptMaxSize.Y = $workArea.Bottom - $workArea.Top
    $mmi.ptMaxTrackSize.X = $mmi.ptMaxSize.X
    $mmi.ptMaxTrackSize.Y = $mmi.ptMaxSize.Y

    [System.Runtime.InteropServices.Marshal]::StructureToPtr($mmi, $LParam, $true)
}

function Register-TaskbarAwareMaximizeHook {
    param($Window)

    $Window.Add_SourceInitialized({
        $source = [System.Windows.Interop.HwndSource]::FromVisual($Window)
        if ($null -eq $source) {
            return
        }

        $source.AddHook({
            param($hwnd, $msg, $wParam, $lParam, [ref]$handled)

            if ($msg -eq [GuiaPaxRioVerdeNative]::WM_GETMINMAXINFO) {
                Update-MinMaxInfoForTaskbar -Hwnd $hwnd -LParam $lParam
                $handled.Value = $true
            }

            return [IntPtr]::Zero
        })
    })
}

function Get-WindowScreenMetrics {
    param($Window)

    $helper = New-Object System.Windows.Interop.WindowInteropHelper($Window)
    if ($helper.Handle -eq [IntPtr]::Zero) {
        return $null
    }

    $screen = [System.Windows.Forms.Screen]::FromHandle($helper.Handle)
    if ($null -eq $screen) {
        return $null
    }

    return @{
        Bounds = $screen.Bounds
        WorkArea = $screen.WorkingArea
    }
}

function Update-MaximizeButtonState {
    param(
        $Window,
        $Button
    )

    if ($Window.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $Button.Content = [string][char]0x2750
    } else {
        $Button.Content = [string][char]0x25A1
    }
}

function Update-WindowBoundsForTaskbar {
    param($Window)

    $windowChrome = [System.Windows.Shell.WindowChrome]::GetWindowChrome($Window)
    if ($null -ne $windowChrome) {
        if ($Window.WindowState -eq [System.Windows.WindowState]::Maximized) {
            $windowChrome.ResizeBorderThickness = [System.Windows.Thickness]::new(0)
        } else {
            $windowChrome.ResizeBorderThickness = [System.Windows.Thickness]::new(6)
        }
    }

    if ($Window.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $screenMetrics = Get-WindowScreenMetrics -Window $Window
        if ($null -ne $screenMetrics) {
            $Window.MaxWidth = [double]$screenMetrics.WorkArea.Width
            $Window.MaxHeight = [double]$screenMetrics.WorkArea.Height
            return
        }
    }

    $Window.MaxWidth = [double]::PositiveInfinity
    $Window.MaxHeight = [double]::PositiveInfinity
}

function Set-StepState {
    param(
        [hashtable]$StepMap,
        [string]$StepName,
        [string]$State
    )

    if (-not $StepMap.ContainsKey($StepName)) {
        return
    }

    $block = $StepMap[$StepName]
    switch ($State) {
        'running' {
            $block.Text = 'Em andamento'
            $block.Foreground = '#FBBF24'
        }
        'done' {
            $block.Text = 'Concluido'
            $block.Foreground = '#86EFAC'
        }
        'error' {
            $block.Text = 'Falhou'
            $block.Foreground = '#F87171'
        }
        default {
            $block.Text = 'Aguardando'
            $block.Foreground = '#94A3B8'
        }
    }
}

function Normalize-Text {
    param([string]$Text)

    if ($null -eq $Text) {
        return ''
    }

    $value = [string]$Text
    $value = $value -replace [regex]::Escape([string][char]0xFEFF), ''
    $value = $value -replace '[\r\n]+', ' '
    $value = $value -replace '\s+', ' '
    return $value.Trim()
}

function Normalize-Key {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return ''
    }

    $decomposed = $value.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder

    foreach ($char in $decomposed.ToCharArray()) {
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($char)
        if ($category -eq [Globalization.UnicodeCategory]::NonSpacingMark) {
            continue
        }

        if ([char]::IsLetterOrDigit($char)) {
            [void]$builder.Append([char]::ToLowerInvariant($char))
            continue
        }

        if ([char]::IsWhiteSpace($char) -or $char -in '-', '/', '&', '.') {
            [void]$builder.Append(' ')
        }
    }

    return (($builder.ToString() -replace '\s+', ' ').Trim())
}

function Set-ItemsSource {
    param(
        $Control,
        $Items
    )

    $Control.ItemsSource = $null
    if ($Control -is [System.Windows.Controls.ComboBox]) {
        $cacheKey = if ([string]::IsNullOrWhiteSpace($Control.Name)) { [string]$Control.GetHashCode() } else { $Control.Name }
        $script:ComboSourceCache[$cacheKey] = @($Items)
    }

    if ($null -eq $Items) {
        return
    }

    $Control.ItemsSource = @($Items)
}

function Get-ComboSourceItems {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return @()
    }

    $cacheKey = if ([string]::IsNullOrWhiteSpace($ComboBox.Name)) { [string]$ComboBox.GetHashCode() } else { $ComboBox.Name }
    if ($script:ComboSourceCache.ContainsKey($cacheKey)) {
        return @($script:ComboSourceCache[$cacheKey])
    }

    if ($null -ne $ComboBox.ItemsSource) {
        return @($ComboBox.ItemsSource)
    }

    return @($ComboBox.Items)
}

function Get-ReleaseDateValue {
    try {
        return [datetime]::ParseExact(
            $txtReleaseDate.Text,
            'yyyy-MM-dd',
            [Globalization.CultureInfo]::InvariantCulture
        )
    } catch {
        throw 'A data do guia deve estar no formato yyyy-MM-dd.'
    }
}

function Get-GuideFolderName {
    param([datetime]$Date)

    return '{0:dd}.{0:MM}' -f $Date
}

function Get-GuideFolderPreviewPath {
    try {
        $guideDate = Get-ReleaseDateValue
    } catch {
        return ''
    }

    $rootPath = [string]$txtGuideFolderRoot.Text
    if ([string]::IsNullOrWhiteSpace($rootPath)) {
        return ''
    }

    return (Join-Path $rootPath (Get-GuideFolderName -Date $guideDate))
}

function Update-GuideFolderPreview {
    if ($null -eq $txtGuideFolderPreview) {
        return
    }

    $previewPath = Get-GuideFolderPreviewPath
    if ($previewPath) {
        $txtGuideFolderPreview.Text = "Pasta prevista: $previewPath"
    } else {
        $txtGuideFolderPreview.Text = 'Pasta prevista: informe a data do guia e a raiz desejada.'
    }
}

function Get-ComboText {
    param($ComboBox)

    $selectedText = ''
    if ($ComboBox.SelectedItem -and $ComboBox.SelectedItem.PSObject.Properties.Match('DisplayText').Count -gt 0) {
        $selectedText = [string]$ComboBox.SelectedItem.DisplayText
    }

    $typedText = Normalize-Text $ComboBox.Text
    if ($typedText) {
        return $typedText
    }

    return (Normalize-Text $selectedText)
}

function Get-ComboSelectedPropertyValue {
    param(
        $ComboBox,
        [string]$PropertyName
    )

    $resolvedItem = Get-ComboResolvedItem -ComboBox $ComboBox
    if ($null -eq $resolvedItem) {
        return ''
    }

    if ($resolvedItem.PSObject.Properties.Match($PropertyName).Count -eq 0) {
        return ''
    }

    return [string]$resolvedItem.$PropertyName
}

function Get-ComboResolvedItem {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return $null
    }

    if ($ComboBox.SelectedItem) {
        return $ComboBox.SelectedItem
    }

    $typedText = Normalize-Text (Get-ComboText -ComboBox $ComboBox)
    if (-not $typedText) {
        return $null
    }

    $typedKey = Normalize-Key $typedText
    $candidates = @(Get-ComboSourceItems -ComboBox $ComboBox)
    if ($candidates.Count -eq 0) {
        $candidates = @($ComboBox.Items)
    }

    return @(
        $candidates |
        Where-Object {
            $_ -and (
                ($_.PSObject.Properties.Match('DisplayText').Count -gt 0 -and (Normalize-Text ([string]$_.DisplayText)) -eq $typedText) -or
                ($_.PSObject.Properties.Match('SearchKey').Count -gt 0 -and [string]$_.SearchKey -eq $typedKey)
            )
        } |
        Select-Object -First 1
    )[0]
}

function Split-OperationLines {
    param([string]$Text)

    $items = @()
    foreach ($line in ($Text -split '\r?\n')) {
        $value = Normalize-Text $line
        if ($value) {
            $items += $value
        }
    }

    return $items
}

function Set-TextBoxLines {
    param(
        $TextBox,
        [string[]]$Lines
    )

    if ($null -eq $TextBox) {
        return
    }

    $TextBox.Text = (@($Lines) -join [Environment]::NewLine)
}

function Get-OptionalPropertyStringArray {
    param(
        $Item,
        [string]$PropertyName
    )

    if ($null -eq $Item) {
        return @()
    }

    if ($Item.PSObject.Properties.Match($PropertyName).Count -eq 0) {
        return @()
    }

    return @(Get-StringArray $Item.$PropertyName)
}

function Get-OptionalPropertyString {
    param(
        $Item,
        [string]$PropertyName
    )

    if ($null -eq $Item) {
        return ''
    }

    if ($Item.PSObject.Properties.Match($PropertyName).Count -eq 0) {
        return ''
    }

    return [string]$Item.$PropertyName
}

function New-PendingActionDisplayText {
    param($Item)

    switch ([string]$Item.ItemType) {
        'partner_update' {
            return ("[ALTERAR PARCEIRO] {0} | {1} | {2}" -f $Item.CityName, $Item.SegmentName, $Item.OriginalCompanyName)
        }
        'segment_update' {
            return ("[ALTERAR SEGMENTO] {0} | {1} -> {2}" -f $Item.CityName, $Item.OriginalSegmentName, $Item.SegmentName)
        }
        'segment' {
            return ("{0} | {1} | [NOVO SEGMENTO]" -f $Item.CityName, $Item.SegmentName)
        }
        default {
            $companyName = ''
            if ($Item.CompanyLines -and $Item.CompanyLines.Count -gt 0) {
                $companyName = $Item.CompanyLines[0]
            } elseif ($Item.PSObject.Properties.Match('OriginalCompanyName').Count -gt 0) {
                $companyName = [string]$Item.OriginalCompanyName
            }

            return ("{0} | {1} | {2}" -f $Item.CityName, $Item.SegmentName, $companyName)
        }
    }
}

function Get-MatchingCatalogSegments {
    param([string]$CityKey)

    $segments = @($state.CatalogSegments)
    if ($CityKey) {
        $segments = @($segments | Where-Object { $_.CityKey -eq $CityKey })
    }

    return @(
        $segments |
        Group-Object -Property SegmentKey |
        ForEach-Object { $_.Group[0] } |
        Sort-Object -Property SegmentName
    )
}

function Get-MatchingCatalogCompanies {
    param(
        [string]$CityKey,
        [string]$SegmentKey
    )

    $companies = @($state.CatalogCompanies)
    if ($CityKey) {
        $companies = @($companies | Where-Object { $_.CityKey -eq $CityKey })
    }

    if ($SegmentKey) {
        $companies = @($companies | Where-Object { $_.SegmentKey -eq $SegmentKey })
    }

    return @(
        $companies |
        Sort-Object -Property DisplayText -Unique
    )
}

function Get-PendingAlterationItems {
    return @(
        $state.PendingAdditions |
        Where-Object { $_.ItemType -in @('partner_update', 'segment_update') }
    )
}

function Refresh-AddCityOptions {
    $items = @(
        $state.CatalogCities |
        Sort-Object -Property DisplayText -Unique
    )
    Set-ItemsSource -Control $cmbAddCity -Items $items
}

function Refresh-NewSegmentCityOptions {
    $items = @(
        $state.CatalogCities |
        Sort-Object -Property DisplayText -Unique
    )
    Set-ItemsSource -Control $cmbNewSegmentCity -Items $items
}

function Refresh-AddSegmentOptions {
    $cityKey = Get-ComboSelectedPropertyValue -ComboBox $cmbAddCity -PropertyName 'CityKey'
    if (-not $cityKey) {
        $cityKey = Normalize-Key (Get-ComboText -ComboBox $cmbAddCity)
    }
    Set-ItemsSource -Control $cmbAddSegment -Items (Get-MatchingCatalogSegments -CityKey $cityKey)
}

function Refresh-EditCompanyCityOptions {
    $items = @(
        $state.CatalogCities |
        Sort-Object -Property DisplayText -Unique
    )
    Set-ItemsSource -Control $cmbEditCompanyCity -Items $items
}

function Refresh-EditCompanySegmentOptions {
    $cityKey = Get-ComboSelectedPropertyValue -ComboBox $cmbEditCompanyCity -PropertyName 'CityKey'
    if (-not $cityKey) {
        $cityKey = Normalize-Key (Get-ComboText -ComboBox $cmbEditCompanyCity)
    }
    Set-ItemsSource -Control $cmbEditCompanySegment -Items (Get-MatchingCatalogSegments -CityKey $cityKey)
}

function Refresh-EditCompanyOptions {
    $cityKey = Get-ComboSelectedPropertyValue -ComboBox $cmbEditCompanyCity -PropertyName 'CityKey'
    if (-not $cityKey) {
        $cityKey = Normalize-Key (Get-ComboText -ComboBox $cmbEditCompanyCity)
    }

    $segmentKey = Get-ComboSelectedPropertyValue -ComboBox $cmbEditCompanySegment -PropertyName 'SegmentKey'
    if (-not $segmentKey) {
        $segmentKey = Normalize-Key (Get-ComboText -ComboBox $cmbEditCompanySegment)
    }

    Set-ItemsSource -Control $cmbEditCompany -Items (Get-MatchingCatalogCompanies -CityKey $cityKey -SegmentKey $segmentKey)
}

function Refresh-EditSegmentCityOptions {
    $items = @(
        $state.CatalogCities |
        Sort-Object -Property DisplayText -Unique
    )
    Set-ItemsSource -Control $cmbEditSegmentCity -Items $items
}

function Refresh-EditSegmentOptions {
    $cityKey = Get-ComboSelectedPropertyValue -ComboBox $cmbEditSegmentCity -PropertyName 'CityKey'
    if (-not $cityKey) {
        $cityKey = Normalize-Key (Get-ComboText -ComboBox $cmbEditSegmentCity)
    }
    Set-ItemsSource -Control $cmbEditSegment -Items (Get-MatchingCatalogSegments -CityKey $cityKey)
}

function Refresh-CatalogViews {
    Refresh-CatalogSegmentOptions
    Refresh-CatalogCompanyOptions
}

function Ensure-SearchKeyProperties {
    param([object[]]$Items)

    foreach ($item in @($Items)) {
        if ($null -eq $item) {
            continue
        }

        if ($item.PSObject.Properties.Match('DisplayText').Count -eq 0) {
            continue
        }

        if ($item.PSObject.Properties.Match('SearchKey').Count -eq 0) {
            $item | Add-Member -NotePropertyName SearchKey -NotePropertyValue (Normalize-Key $item.DisplayText)
        } elseif (-not $item.SearchKey) {
            $item.SearchKey = Normalize-Key $item.DisplayText
        }
    }
}

function Get-ComboEditableTextBox {
    param($ComboBox)

    try {
        return $ComboBox.Template.FindName('PART_EditableTextBox', $ComboBox)
    } catch {
        return $null
    }
}

function Get-SearchableComboUpdateDepth {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return 0
    }

    $comboKey = if ([string]::IsNullOrWhiteSpace($ComboBox.Name)) { [string]$ComboBox.GetHashCode() } else { $ComboBox.Name }
    if (-not $script:SearchableComboUpdateDepth.ContainsKey($comboKey)) {
        return 0
    }

    return [int]$script:SearchableComboUpdateDepth[$comboKey]
}

function Get-SearchableComboKey {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return ''
    }

    return $(if ([string]::IsNullOrWhiteSpace($ComboBox.Name)) { [string]$ComboBox.GetHashCode() } else { $ComboBox.Name })
}

function Get-ComboItemDisplayText {
    param($Item)

    if ($null -eq $Item) {
        return ''
    }

    if ($Item.PSObject.Properties.Match('DisplayText').Count -gt 0) {
        return [string]$Item.DisplayText
    }

    return [string]$Item
}

function Push-SearchableComboUpdate {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return
    }

    $comboKey = Get-SearchableComboKey -ComboBox $ComboBox
    $currentDepth = 0
    if ($script:SearchableComboUpdateDepth.ContainsKey($comboKey)) {
        $currentDepth = [int]$script:SearchableComboUpdateDepth[$comboKey]
    }

    $script:SearchableComboUpdateDepth[$comboKey] = $currentDepth + 1
}

function Pop-SearchableComboUpdate {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return
    }

    $comboKey = Get-SearchableComboKey -ComboBox $ComboBox
    if (-not $script:SearchableComboUpdateDepth.ContainsKey($comboKey)) {
        return
    }

    $nextDepth = [int]$script:SearchableComboUpdateDepth[$comboKey] - 1
    if ($nextDepth -le 0) {
        $script:SearchableComboUpdateDepth.Remove($comboKey) | Out-Null
        return
    }

    $script:SearchableComboUpdateDepth[$comboKey] = $nextDepth
}

function Schedule-SearchableComboFilterUpdate {
    param(
        $ComboBox,
        [string]$FilterText
    )

    if ($null -eq $ComboBox) {
        return
    }

    $comboKey = Get-SearchableComboKey -ComboBox $ComboBox
    if (-not $comboKey) {
        return
    }

    if (-not $script:SearchableComboPendingFilter.ContainsKey($comboKey)) {
        $timer = New-Object Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(70)

        $state = [ordered]@{
            Timer      = $timer
            ComboBox   = $ComboBox
            FilterText = ''
        }

        $timer.Add_Tick({
            $state.Timer.Stop()
            try {
                if ($null -eq $state.ComboBox) {
                    return
                }

                $selectedDisplayText = Get-ComboItemDisplayText -Item $state.ComboBox.SelectedItem
                if ($selectedDisplayText -and (Normalize-Key $selectedDisplayText) -eq (Normalize-Key $state.FilterText)) {
                    Move-ComboCaretToEndAsync -ComboBox $state.ComboBox -TypedText $selectedDisplayText
                    return
                }

                Update-SearchableComboSelection -ComboBox $state.ComboBox -FilterText $state.FilterText
                Move-ComboCaretToEndAsync -ComboBox $state.ComboBox -TypedText $state.FilterText
            } catch {
            }
        }.GetNewClosure())

        $script:SearchableComboPendingFilter[$comboKey] = $state
    }

    $pendingState = $script:SearchableComboPendingFilter[$comboKey]
    $pendingState.FilterText = [string]$FilterText
    $pendingState.ComboBox = $ComboBox
    $pendingState.Timer.Stop()
    $pendingState.Timer.Start()
}

function Clear-SearchableComboPendingFilter {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return
    }

    $comboKey = Get-SearchableComboKey -ComboBox $ComboBox
    if (-not $comboKey) {
        return
    }

    if (-not $script:SearchableComboPendingFilter.ContainsKey($comboKey)) {
        return
    }

    try {
        $script:SearchableComboPendingFilter[$comboKey].Timer.Stop()
    } catch {
    }
}

function Register-SearchableComboTextHook {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return
    }

    $comboKey = Get-SearchableComboKey -ComboBox $ComboBox
    if ($script:SearchableComboTextHooked.ContainsKey($comboKey)) {
        return
    }

    try {
        $ComboBox.ApplyTemplate()
    } catch {
    }

    $editableTextBox = Get-ComboEditableTextBox -ComboBox $ComboBox
    if ($null -eq $editableTextBox) {
        $targetCombo = $ComboBox
        $ComboBox.Dispatcher.BeginInvoke(
            [Action]{
                Register-SearchableComboTextHook -ComboBox $targetCombo
            }.GetNewClosure(),
            [Windows.Threading.DispatcherPriority]::Loaded
        ) | Out-Null
        return
    }

    $targetCombo = $ComboBox
    $targetTextBox = $editableTextBox
    $editableTextBox.Add_TextChanged({
        if ((Get-SearchableComboUpdateDepth -ComboBox $targetCombo) -gt 0) {
            return
        }

        try {
            $selectedDisplayText = Get-ComboItemDisplayText -Item $targetCombo.SelectedItem
            if ($selectedDisplayText -and (Normalize-Key $selectedDisplayText) -eq (Normalize-Key $targetTextBox.Text)) {
                Clear-SearchableComboPendingFilter -ComboBox $targetCombo
                return
            }

            Schedule-SearchableComboFilterUpdate -ComboBox $targetCombo -FilterText $targetTextBox.Text
        } catch {
        }
    }.GetNewClosure())

    $editableTextBox.Add_SelectionChanged({
        try {
            if (-not $targetCombo.IsKeyboardFocusWithin) {
                return
            }

            if ($targetTextBox.SelectionLength -gt 0) {
                $desiredIndex = $targetTextBox.Text.Length
                $targetTextBox.SelectionStart = $desiredIndex
                $targetTextBox.SelectionLength = 0
                $targetTextBox.CaretIndex = $desiredIndex
                Move-ComboCaretToEndAsync -ComboBox $targetCombo -TypedText $targetTextBox.Text
            }
        } catch {
        }
    }.GetNewClosure())

    $script:SearchableComboTextHooked[$comboKey] = $true
}

function Restore-ComboTypedText {
    param(
        $ComboBox,
        [string]$TypedText
    )

    $ComboBox.Text = $TypedText
    $editableTextBox = Get-ComboEditableTextBox -ComboBox $ComboBox
    if ($null -ne $editableTextBox) {
        $editableTextBox.Text = $TypedText
        $editableTextBox.SelectionStart = $TypedText.Length
        $editableTextBox.SelectionLength = 0
        $editableTextBox.CaretIndex = $TypedText.Length
    }

    $targetCombo = $ComboBox
    $targetText = $TypedText
    $ComboBox.Dispatcher.BeginInvoke(
        [Action]{
            $innerTextBox = Get-ComboEditableTextBox -ComboBox $targetCombo
            if ($null -ne $innerTextBox) {
                $innerTextBox.Text = $targetText
                $innerTextBox.SelectionStart = $targetText.Length
                $innerTextBox.SelectionLength = 0
                $innerTextBox.CaretIndex = $targetText.Length
            }
            $targetCombo.Text = $targetText
        }.GetNewClosure(),
        [Windows.Threading.DispatcherPriority]::Background
    ) | Out-Null
}

function Move-ComboCaretToEndAsync {
    param(
        $ComboBox,
        [string]$TypedText
    )

    if ($null -eq $ComboBox) {
        return
    }

    $targetCombo = $ComboBox
    $targetText = [string]$TypedText
    $ComboBox.Dispatcher.BeginInvoke(
        [Action]{
            try {
                $innerTextBox = Get-ComboEditableTextBox -ComboBox $targetCombo
                if ($null -eq $innerTextBox) {
                    return
                }

                $currentText = [string]$innerTextBox.Text
                $desiredIndex = $currentText.Length
                if ($innerTextBox.SelectionLength -eq 0 -and $innerTextBox.CaretIndex -eq $desiredIndex) {
                    return
                }

                $innerTextBox.SelectionStart = $desiredIndex
                $innerTextBox.SelectionLength = 0
                $innerTextBox.CaretIndex = $desiredIndex
            } catch {
            }
        }.GetNewClosure(),
        [Windows.Threading.DispatcherPriority]::Input
    ) | Out-Null
}

function Ensure-ComboTypedTextState {
    param(
        $ComboBox,
        [string]$TypedText
    )

    $targetCombo = $ComboBox
    $targetText = $TypedText
    $ComboBox.Dispatcher.BeginInvoke(
        [Action]{
            try {
                $innerTextBox = Get-ComboEditableTextBox -ComboBox $targetCombo
                if ($null -ne $innerTextBox) {
                    $innerTextBox.Text = $targetText
                    $innerTextBox.SelectionStart = $targetText.Length
                    $innerTextBox.SelectionLength = 0
                    $innerTextBox.CaretIndex = $targetText.Length
                    $innerTextBox.Focus() | Out-Null
                }

                $targetCombo.Text = $targetText
            } catch {
            }
        }.GetNewClosure(),
        [Windows.Threading.DispatcherPriority]::Background
    ) | Out-Null
}

function Connect-ControlMouseWheelToScrollViewer {
    param(
        $Control,
        $ScrollViewer
    )

    if ($null -eq $Control -or $null -eq $ScrollViewer) {
        return
    }

    $targetViewer = $ScrollViewer
    $Control.Add_PreviewMouseWheel({
        param($sender, $eventArgs)

        $resolvedViewer = $targetViewer
        if ($targetViewer -is [scriptblock]) {
            try {
                $resolvedViewer = & $targetViewer
            } catch {
                $resolvedViewer = $null
            }
        }

        if ($null -ne $resolvedViewer) {
            Start-SmoothScrollAnimation -ScrollViewer $resolvedViewer -WheelDelta $eventArgs.Delta
            $eventArgs.Handled = $true
        }
    }.GetNewClosure())
}

function Start-SmoothScrollAnimation {
    param(
        $ScrollViewer,
        [int]$WheelDelta
    )

    if ($null -eq $ScrollViewer) {
        return
    }

    $viewerKey = [string]$ScrollViewer.GetHashCode()
    if (-not $script:ScrollAnimationState.ContainsKey($viewerKey)) {
        $timer = New-Object Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(12)

        $state = [ordered]@{
            Timer        = $timer
            TargetOffset = 0.0
            Viewer       = $ScrollViewer
        }

        $timer.Add_Tick({
            $currentViewer = $state.Viewer
            if ($null -eq $currentViewer) {
                $state.Timer.Stop()
                return
            }

            $maxOffset = [Math]::Max(0.0, [double]$currentViewer.ScrollableHeight)
            $state.TargetOffset = [Math]::Min($maxOffset, [Math]::Max(0.0, [double]$state.TargetOffset))

            $currentOffset = [double]$currentViewer.VerticalOffset
            $difference = $state.TargetOffset - $currentOffset
            if ([Math]::Abs($difference) -lt 0.75) {
                $currentViewer.ScrollToVerticalOffset($state.TargetOffset)
                $state.Timer.Stop()
                return
            }

            $nextOffset = $currentOffset + ($difference * 0.28)
            $currentViewer.ScrollToVerticalOffset($nextOffset)
        }.GetNewClosure())

        $script:ScrollAnimationState[$viewerKey] = $state
    }

    $scrollState = $script:ScrollAnimationState[$viewerKey]
    if (-not $scrollState.Timer.IsEnabled) {
        $scrollState.TargetOffset = [double]$ScrollViewer.VerticalOffset
    }
    $distance = (-1.0 * [double]$WheelDelta / 120.0) * 90.0
    $scrollState.TargetOffset = [double]$scrollState.TargetOffset + $distance
    $scrollState.TargetOffset = [Math]::Min(
        [Math]::Max(0.0, [double]$ScrollViewer.ScrollableHeight),
        [Math]::Max(0.0, [double]$scrollState.TargetOffset)
    )

    if (-not $scrollState.Timer.IsEnabled) {
        $scrollState.Timer.Start()
    }
}

function Update-SearchableComboSelection {
    param(
        $ComboBox,
        [string]$FilterText = ''
    )

    $allItems = @(Get-ComboSourceItems -ComboBox $ComboBox)
    $filterKey = Normalize-Key $FilterText

    Push-SearchableComboUpdate -ComboBox $ComboBox
    try {
        if ($null -eq $ComboBox.ItemsSource) {
            $ComboBox.ItemsSource = @($allItems)
        }

        $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($ComboBox.ItemsSource)
        if ($null -eq $view) {
            $ComboBox.ItemsSource = @($allItems)
            $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($ComboBox.ItemsSource)
        }

        if ($null -eq $view) {
            return
        }

        if (-not $filterKey) {
            $view.Filter = $null
            $view.Refresh()
            $ComboBox.SelectedItem = $null
            if ($ComboBox.IsKeyboardFocusWithin) {
                $ComboBox.IsDropDownOpen = $false
            }
            Move-ComboCaretToEndAsync -ComboBox $ComboBox -TypedText $FilterText
            return
        }

        $currentFilterKey = $filterKey
        $view.Filter = {
            param($item)

            return (
                $null -ne $item -and
                $item.PSObject.Properties.Match('SearchKey').Count -gt 0 -and
                ([string]$item.SearchKey).Contains($currentFilterKey)
            )
        }.GetNewClosure()
        $view.Refresh()
        $ComboBox.SelectedItem = $null
        $ComboBox.IsDropDownOpen = $true
        Move-ComboCaretToEndAsync -ComboBox $ComboBox -TypedText $FilterText
    } finally {
        Pop-SearchableComboUpdate -ComboBox $ComboBox
    }
}

function Save-SearchableComboState {
    param($ComboBox)

    if ($null -eq $ComboBox -or [string]::IsNullOrWhiteSpace($ComboBox.Name)) {
        return
    }

    $script:SearchableComboState = @{
        Name = $ComboBox.Name
        Text = [string]$ComboBox.Text
    }
}

function Clear-SearchableComboState {
    param($ComboBox)

    if ($null -eq $script:SearchableComboState) {
        return
    }

    if ($null -eq $ComboBox -or $script:SearchableComboState.Name -eq $ComboBox.Name) {
        $script:SearchableComboState = $null
    }
}

function Restore-SearchableComboState {
    param($Window)

    if ($null -eq $script:SearchableComboState) {
        return
    }

    $savedState = $script:SearchableComboState
    $comboBox = $Window.FindName($savedState.Name)
    if ($null -eq $comboBox) {
        $script:SearchableComboState = $null
        return
    }

    $Window.Dispatcher.BeginInvoke(
        [Action]{
            try {
                [void]$comboBox.Focus()
                if (-not [string]::IsNullOrWhiteSpace($savedState.Text)) {
                    Update-SearchableComboSelection -ComboBox $comboBox -FilterText $savedState.Text
                    $comboBox.Text = $savedState.Text
                    $comboBox.IsDropDownOpen = $true
                } else {
                    $comboBox.IsDropDownOpen = $true
                }

                try {
                    $editableTextBox = $comboBox.Template.FindName('PART_EditableTextBox', $comboBox)
                    if ($editableTextBox) {
                        [void]$editableTextBox.Focus()
                        $editableTextBox.CaretIndex = $editableTextBox.Text.Length
                        $editableTextBox.Select($editableTextBox.Text.Length, 0)
                    }
                } catch {
                }
            } catch {
            } finally {
                $script:SearchableComboState = $null
            }
        }.GetNewClosure(),
        [Windows.Threading.DispatcherPriority]::ApplicationIdle
    ) | Out-Null
}

function Move-ElementToPanel {
    param(
        $Element,
        $TargetPanel
    )

    if ($null -eq $Element -or $null -eq $TargetPanel) {
        return
    }

    $currentParent = [System.Windows.Media.VisualTreeHelper]::GetParent($Element)
    if ($currentParent -is [System.Windows.Controls.Panel]) {
        [void]$currentParent.Children.Remove($Element)
    }

    if (-not $TargetPanel.Children.Contains($Element)) {
        [void]$TargetPanel.Children.Add($Element)
    }
}

function Register-SearchableComboPersistence {
    param($ComboBox)

    if ($null -eq $ComboBox) {
        return
    }

    $ComboBox.Add_DropDownOpened({
        Register-SearchableComboTextHook -ComboBox $ComboBox
        Save-SearchableComboState -ComboBox $ComboBox
    }.GetNewClosure())

    $ComboBox.Add_DropDownClosed({
        if ($window.IsActive) {
            Clear-SearchableComboState -ComboBox $ComboBox
        }
    }.GetNewClosure())

    $ComboBox.Add_SelectionChanged({
        try {
            if ($null -eq $ComboBox.SelectedItem) {
                return
            }

            Clear-SearchableComboPendingFilter -ComboBox $ComboBox
            Move-ComboCaretToEndAsync -ComboBox $ComboBox -TypedText (Get-ComboItemDisplayText -Item $ComboBox.SelectedItem)
        } catch {
        }
    }.GetNewClosure())
}

function Update-ResponsiveLayout {
    param($Window)

    if ($null -eq $mainContentGrid -or $null -eq $executionPanel -or $null -eq $sidePanel -or $null -eq $rowLogOutput -or $null -eq $logSectionGrid -or $null -eq $narrowScrollViewer -or $null -eq $narrowStackPanel -or $null -eq $svExcludeTab -or $null -eq $svIncludeTab -or $null -eq $svEditTab) {
        return
    }

    $isNarrowLayout = $Window.ActualWidth -lt 1560
    $script:IsNarrowLayout = $isNarrowLayout
    if ($isNarrowLayout) {
        $mainContentGrid.Visibility = 'Collapsed'
        $logSectionGrid.Visibility = 'Visible'
        $narrowScrollViewer.Visibility = 'Visible'
        $svExcludeTab.VerticalScrollBarVisibility = 'Disabled'
        $svIncludeTab.VerticalScrollBarVisibility = 'Disabled'
        $svEditTab.VerticalScrollBarVisibility = 'Disabled'

        Move-ElementToPanel -Element $executionPanel -TargetPanel $narrowStackPanel
        Move-ElementToPanel -Element $sidePanel -TargetPanel $narrowStackPanel
        Move-ElementToPanel -Element $logSectionGrid -TargetPanel $narrowStackPanel

        $executionPanel.Margin = [System.Windows.Thickness]::new(0, 0, 0, 16)
        $sidePanel.Margin = [System.Windows.Thickness]::new(0)
        $logSectionGrid.Margin = [System.Windows.Thickness]::new(0, 18, 0, 0)
        $rowLogOutput.Height = [System.Windows.GridLength]::new(130)
    } else {
        $narrowScrollViewer.Visibility = 'Collapsed'
        $mainContentGrid.Visibility = 'Visible'
        $logSectionGrid.Visibility = 'Visible'
        $svExcludeTab.VerticalScrollBarVisibility = 'Auto'
        $svIncludeTab.VerticalScrollBarVisibility = 'Visible'
        $svEditTab.VerticalScrollBarVisibility = 'Visible'

        Move-ElementToPanel -Element $executionPanel -TargetPanel $mainContentGrid
        Move-ElementToPanel -Element $sidePanel -TargetPanel $mainContentGrid

        [System.Windows.Controls.Grid]::SetRow($executionPanel, 0)
        [System.Windows.Controls.Grid]::SetColumn($executionPanel, 0)
        $executionPanel.Margin = [System.Windows.Thickness]::new(0, 0, 16, 0)

        [System.Windows.Controls.Grid]::SetColumn($sidePanel, 1)
        $sidePanel.Margin = [System.Windows.Thickness]::new(0)

        Move-ElementToPanel -Element $logSectionGrid -TargetPanel $windowRootGrid
        [System.Windows.Controls.Grid]::SetRow($logSectionGrid, 2)
        [System.Windows.Controls.Grid]::SetColumn($logSectionGrid, 0)
        $logSectionGrid.Margin = [System.Windows.Thickness]::new(0)

        $rowLogOutput.Height = [System.Windows.GridLength]::new(190)
    }
}

function Refresh-CatalogSegmentOptions {
    $segments = @(
        $state.CatalogSegments |
        Sort-Object -Property DisplayText -Unique
    )

    Set-ItemsSource -Control $cmbCatalogSegment -Items $segments
    Update-SearchableComboSelection -ComboBox $cmbCatalogSegment -FilterText $cmbCatalogSegment.Text
}

function Refresh-CatalogCompanyOptions {
    $companies = @(
        $state.CatalogCompanies |
        Sort-Object -Property DisplayText -Unique
    )

    Set-ItemsSource -Control $cmbCatalogCompany -Items $companies
    Update-SearchableComboSelection -ComboBox $cmbCatalogCompany -FilterText $cmbCatalogCompany.Text
}

function Get-CatalogSelectionFromCombo {
    param(
        $ComboBox,
        [object[]]$Items
    )

    $resolvedItem = Get-ComboResolvedItem -ComboBox $ComboBox
    if ($null -ne $resolvedItem) {
        return $resolvedItem
    }

    $typedKey = Normalize-Key (Get-ComboText -ComboBox $ComboBox)
    if (-not $typedKey) {
        return $null
    }

    return @(
        $Items |
        Where-Object {
            $_ -and (
                ($_.PSObject.Properties.Match('SearchKey').Count -gt 0 -and $_.SearchKey -eq $typedKey) -or
                (Normalize-Key $_.DisplayText) -eq $typedKey
            )
        } |
        Select-Object -First 1
    )[0]
}

function Refresh-PendingViews {
    Set-ItemsSource -Control $lstPendingSegmentExclusions -Items $state.PendingSegmentExclusions
    Set-ItemsSource -Control $lstPendingCompanyExclusions -Items $state.PendingCompanyExclusions
    Set-ItemsSource -Control $lstPendingAdditions -Items $state.PendingAdditions
    if ($null -ne $lstPendingAlterations) {
        Set-ItemsSource -Control $lstPendingAlterations -Items (Get-PendingAlterationItems)
    }
}

function Ensure-CatalogNotDuplicate {
    param(
        [System.Collections.ArrayList]$List,
        [string]$UniqueKey
    )

    foreach ($item in $List) {
        if ($item.UniqueKey -eq $UniqueKey) {
            return $false
        }
    }

    return $true
}

function Load-Catalog {
    if (-not (Test-Path -LiteralPath $catalogScriptPath)) {
        throw 'Script de catálogo não encontrado.'
    }

    if (-not (Test-Path -LiteralPath $txtYearFolder.Text)) {
        throw 'Informe uma pasta do ano válida antes de carregar a base.'
    }

    $releaseDate = Get-ReleaseDateValue
    $json = ((& $catalogScriptPath -ReleaseDate $releaseDate -YearFolderPath $txtYearFolder.Text) -join [Environment]::NewLine)
    if (-not $json) {
        throw 'Nenhum dado retornado ao carregar a base atual.'
    }

    $catalog = $json | ConvertFrom-Json
    $state.CatalogCompanies = @($catalog.Companies)
    $state.CatalogSegments = @($catalog.Segments)
    $state.CatalogCities = @($catalog.Cities)
    Ensure-SearchKeyProperties -Items $state.CatalogCompanies
    Ensure-SearchKeyProperties -Items $state.CatalogSegments
    Ensure-SearchKeyProperties -Items $state.CatalogCities
    $state.CatalogLoaded = $true
    $state.CatalogSource = [string]$catalog.SourceDocumentPath

    if ($catalog.SourceReleasePath) {
        $txtCatalogSource.Text = "{0} | {1}" -f $catalog.SourceReleasePath, $catalog.SourceDocumentPath
    } else {
        $txtCatalogSource.Text = [string]$catalog.SourceDocumentPath
    }

    Refresh-CatalogViews
    Refresh-AddCityOptions
    Refresh-AddSegmentOptions
    Refresh-NewSegmentCityOptions
    Refresh-EditCompanyCityOptions
    Refresh-EditCompanySegmentOptions
    Refresh-EditCompanyOptions
    Refresh-EditSegmentCityOptions
    Refresh-EditSegmentOptions
}

function Add-SelectedSegmentExclusion {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbCatalogSegment -Items $state.CatalogSegments
    if ($null -eq $selected) {
        return
    }

    if (-not (Ensure-CatalogNotDuplicate -List $state.PendingSegmentExclusions -UniqueKey $selected.UniqueKey)) {
        return
    }

    [void]$state.PendingSegmentExclusions.Add([pscustomobject]@{
        UniqueKey   = $selected.UniqueKey
        CityName    = $selected.CityName
        SegmentName = $selected.SegmentName
        DisplayText = $selected.DisplayText
    })
    $cmbCatalogSegment.SelectedItem = $null
    $cmbCatalogSegment.Text = ''
    Refresh-CatalogSegmentOptions
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Add-SelectedCompanyExclusion {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbCatalogCompany -Items $state.CatalogCompanies
    if ($null -eq $selected) {
        return
    }

    if (-not (Ensure-CatalogNotDuplicate -List $state.PendingCompanyExclusions -UniqueKey $selected.UniqueKey)) {
        return
    }

    [void]$state.PendingCompanyExclusions.Add([pscustomobject]@{
        UniqueKey   = $selected.UniqueKey
        CompanyName = $selected.CompanyName
        DisplayText = $selected.DisplayText
    })
    $cmbCatalogCompany.SelectedItem = $null
    $cmbCatalogCompany.Text = ''
    Refresh-CatalogCompanyOptions
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Remove-SelectedPendingItem {
    param(
        [System.Collections.ArrayList]$List,
        $ListControl
    )

    $selected = $ListControl.SelectedItem
    if ($null -eq $selected) {
        return
    }

    for ($index = $List.Count - 1; $index -ge 0; $index--) {
        if ($List[$index].UniqueKey -eq $selected.UniqueKey) {
            $List.RemoveAt($index)
        }
    }
}

function Add-PendingAddition {
    $cityName = Get-ComboText -ComboBox $cmbAddCity
    $segmentName = Get-ComboText -ComboBox $cmbAddSegment
    $companyLines = Split-OperationLines -Text $txtAddCompany.Text
    $discountLines = Split-OperationLines -Text $txtAddDiscount.Text
    $addressLines = Split-OperationLines -Text $txtAddAddress.Text
    $contactLines = Split-OperationLines -Text $txtAddContact.Text

    if (-not $cityName) {
        throw 'Informe a cidade da inclusão.'
    }
    if (-not $segmentName) {
        throw 'Informe o segmento da inclusão.'
    }
    if ($companyLines.Count -eq 0) {
        throw 'Informe pelo menos o nome do parceiro.'
    }

    $cityKey = Normalize-Key $cityName
    $segmentKey = Normalize-Key $segmentName

    $existingCity = @($state.CatalogCities | Where-Object { $_.CityKey -eq $cityKey } | Select-Object -First 1)
    if ($existingCity.Count -gt 0) {
        $cityName = $existingCity[0].CityName
    } else {
        $cityName = $cityName.ToUpperInvariant()
    }

    $existingSegment = @(
        $state.CatalogSegments |
        Where-Object { $_.CityKey -eq $cityKey -and $_.SegmentKey -eq $segmentKey } |
        Select-Object -First 1
    )
    if ($existingSegment.Count -gt 0) {
        $segmentName = $existingSegment[0].SegmentName
    } else {
        $segmentName = $segmentName.ToUpperInvariant()
    }

    $displayCompany = $companyLines[0]
    $uniqueKey = "{0}|{1}|{2}|{3}" -f (Normalize-Key $cityName), (Normalize-Key $segmentName), (Normalize-Key $displayCompany), [guid]::NewGuid().ToString('N')
    $item = [pscustomobject]@{
        ItemType      = 'partner'
        UniqueKey     = $uniqueKey
        CityName      = $cityName
        CityKey       = $cityKey
        SegmentName   = $segmentName
        SegmentKey    = $segmentKey
        CompanyLines  = $companyLines
        DiscountLines = $discountLines
        AddressLines  = $addressLines
        ContactLines  = $contactLines
    }
    $item | Add-Member -NotePropertyName DisplayText -NotePropertyValue (New-PendingActionDisplayText -Item $item)
    [void]$state.PendingAdditions.Add($item)

    $txtAddCompany.Clear()
    $txtAddDiscount.Clear()
    $txtAddAddress.Clear()
    $txtAddContact.Clear()
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Add-PendingSegmentAddition {
    $cityName = Get-ComboText -ComboBox $cmbNewSegmentCity
    $segmentName = Normalize-Text $txtNewSegmentName.Text

    if (-not $cityName) {
        throw 'Informe a cidade do novo segmento.'
    }
    if (-not $segmentName) {
        throw 'Informe o nome do novo segmento.'
    }

    $cityKey = Normalize-Key $cityName
    $segmentKey = Normalize-Key $segmentName

    $existingCity = @($state.CatalogCities | Where-Object { $_.CityKey -eq $cityKey } | Select-Object -First 1)
    if ($existingCity.Count -gt 0) {
        $cityName = $existingCity[0].CityName
    } else {
        $cityName = $cityName.ToUpperInvariant()
    }

    $existingSegment = @(
        $state.CatalogSegments |
        Where-Object { $_.CityKey -eq $cityKey -and $_.SegmentKey -eq $segmentKey } |
        Select-Object -First 1
    )
    if ($existingSegment.Count -gt 0) {
        throw 'Esse segmento já existe na cidade informada.'
    }

    $segmentName = $segmentName.ToUpperInvariant()
    $uniqueKey = "segment|{0}|{1}" -f (Normalize-Key $cityName), (Normalize-Key $segmentName)
    if (-not (Ensure-CatalogNotDuplicate -List $state.PendingAdditions -UniqueKey $uniqueKey)) {
        return
    }

    $item = [pscustomobject]@{
        ItemType      = 'segment'
        UniqueKey     = $uniqueKey
        CityName      = $cityName
        CityKey       = $cityKey
        SegmentName   = $segmentName
        SegmentKey    = $segmentKey
        CompanyLines  = @()
        DiscountLines = @()
        AddressLines  = @()
        ContactLines  = @()
    }
    $item | Add-Member -NotePropertyName DisplayText -NotePropertyValue (New-PendingActionDisplayText -Item $item)
    [void]$state.PendingAdditions.Add($item)

    $txtNewSegmentName.Clear()
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Load-SelectedCompanyForEdit {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbEditCompany -Items $state.CatalogCompanies
    if ($null -eq $selected) {
        return
    }

    Set-TextBoxLines -TextBox $txtEditCompanyName -Lines (Get-OptionalPropertyStringArray -Item $selected -PropertyName 'CompanyLines')
    Set-TextBoxLines -TextBox $txtEditCompanyDiscount -Lines (Get-OptionalPropertyStringArray -Item $selected -PropertyName 'DiscountLines')
    Set-TextBoxLines -TextBox $txtEditCompanyAddress -Lines (Get-OptionalPropertyStringArray -Item $selected -PropertyName 'AddressLines')
    Set-TextBoxLines -TextBox $txtEditCompanyContact -Lines (Get-OptionalPropertyStringArray -Item $selected -PropertyName 'ContactLines')
}

function Load-SelectedSegmentForEdit {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbEditSegment -Items $state.CatalogSegments
    if ($null -eq $selected) {
        return
    }

    Set-TextBoxLines -TextBox $txtEditSegmentName -Lines (Get-OptionalPropertyStringArray -Item $selected -PropertyName 'SegmentLines')
}

function Clear-EditCompanyFields {
    $txtEditCompanyName.Clear()
    $txtEditCompanyDiscount.Clear()
    $txtEditCompanyAddress.Clear()
    $txtEditCompanyContact.Clear()
}

function Clear-EditCompanySelectionAndFields {
    $cmbEditCompany.SelectedItem = $null
    $cmbEditCompany.Text = ''
    Clear-EditCompanyFields
}

function Clear-EditSegmentFields {
    $txtEditSegmentName.Clear()
}

function Clear-EditSegmentSelectionAndFields {
    $cmbEditSegment.SelectedItem = $null
    $cmbEditSegment.Text = ''
    Clear-EditSegmentFields
}

function Clear-EditorDraftFields {
    $cmbAddCity.SelectedItem = $null
    $cmbAddCity.Text = ''
    $cmbAddSegment.SelectedItem = $null
    $cmbAddSegment.Text = ''
    $txtAddCompany.Clear()
    $txtAddDiscount.Clear()
    $txtAddAddress.Clear()
    $txtAddContact.Clear()

    $cmbNewSegmentCity.SelectedItem = $null
    $cmbNewSegmentCity.Text = ''
    $txtNewSegmentName.Clear()

    $cmbEditCompanyCity.SelectedItem = $null
    $cmbEditCompanyCity.Text = ''
    $cmbEditCompanySegment.SelectedItem = $null
    $cmbEditCompanySegment.Text = ''
    $cmbEditCompany.SelectedItem = $null
    $cmbEditCompany.Text = ''
    Clear-EditCompanyFields

    $cmbEditSegmentCity.SelectedItem = $null
    $cmbEditSegmentCity.Text = ''
    $cmbEditSegment.SelectedItem = $null
    $cmbEditSegment.Text = ''
    Clear-EditSegmentFields

    Refresh-AddSegmentOptions
    Refresh-EditCompanySegmentOptions
    Refresh-EditCompanyOptions
    Refresh-EditSegmentOptions
}

function Clear-PendingWorkflowDraft {
    $state.PendingAdditions.Clear()
    $state.PendingCompanyExclusions.Clear()
    $state.PendingSegmentExclusions.Clear()
    Clear-EditorDraftFields
    Refresh-PendingViews
    Clear-DraftState
}

function Add-PendingCompanyAlteration {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbEditCompany -Items $state.CatalogCompanies
    if ($null -eq $selected) {
        throw 'Selecione um parceiro existente para alterar.'
    }

    $companyLines = Split-OperationLines -Text $txtEditCompanyName.Text
    $discountLines = Split-OperationLines -Text $txtEditCompanyDiscount.Text
    $addressLines = Split-OperationLines -Text $txtEditCompanyAddress.Text
    $contactLines = Split-OperationLines -Text $txtEditCompanyContact.Text

    if ($companyLines.Count -eq 0) {
        throw 'Informe pelo menos o nome atualizado do parceiro.'
    }

    $item = [pscustomobject]@{
        ItemType            = 'partner_update'
        UniqueKey           = ('partner-update|' + [guid]::NewGuid().ToString('N'))
        CityName            = [string]$selected.CityName
        CityKey             = [string]$selected.CityKey
        SegmentName         = [string]$selected.SegmentName
        SegmentKey          = [string]$selected.SegmentKey
        OriginalCompanyName = [string]$selected.CompanyName
        OriginalCompanyKey  = [string]$selected.CompanyKey
        CompanyLines        = $companyLines
        DiscountLines       = $discountLines
        AddressLines        = $addressLines
        ContactLines        = $contactLines
    }
    $item | Add-Member -NotePropertyName DisplayText -NotePropertyValue (New-PendingActionDisplayText -Item $item)
    [void]$state.PendingAdditions.Add($item)

    $cmbEditCompany.SelectedItem = $null
    $cmbEditCompany.Text = ''
    Clear-EditCompanyFields
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Add-PendingSegmentAlteration {
    $selected = Get-CatalogSelectionFromCombo -ComboBox $cmbEditSegment -Items $state.CatalogSegments
    if ($null -eq $selected) {
        throw 'Selecione um segmento existente para alterar.'
    }

    $segmentLines = Split-OperationLines -Text $txtEditSegmentName.Text
    if ($segmentLines.Count -eq 0) {
        throw 'Informe o texto atualizado do segmento.'
    }

    $segmentName = Normalize-Text ($segmentLines -join ' ')
    $item = [pscustomobject]@{
        ItemType            = 'segment_update'
        UniqueKey           = ('segment-update|' + [guid]::NewGuid().ToString('N'))
        CityName            = [string]$selected.CityName
        CityKey             = [string]$selected.CityKey
        OriginalSegmentName = [string]$selected.SegmentName
        OriginalSegmentKey  = [string]$selected.SegmentKey
        SegmentName         = $segmentName
        SegmentKey          = Normalize-Key $segmentName
        SegmentLines        = $segmentLines
    }
    $item | Add-Member -NotePropertyName DisplayText -NotePropertyValue (New-PendingActionDisplayText -Item $item)
    [void]$state.PendingAdditions.Add($item)

    $cmbEditSegment.SelectedItem = $null
    $cmbEditSegment.Text = ''
    Clear-EditSegmentFields
    Refresh-PendingViews
    Save-DraftStateFromUi
}

function Build-OperationsFile {
    param([string]$Path)

    $lines = New-Object System.Collections.Generic.List[string]

    $partnerAdditions = @($state.PendingAdditions | Where-Object { -not $_.ItemType -or $_.ItemType -eq 'partner' })
    $segmentAdditions = @($state.PendingAdditions | Where-Object { $_.ItemType -eq 'segment' })
    $partnerAlterations = @($state.PendingAdditions | Where-Object { $_.ItemType -eq 'partner_update' })
    $segmentAlterations = @($state.PendingAdditions | Where-Object { $_.ItemType -eq 'segment_update' })

    if ($partnerAdditions.Count -gt 0) {
        $lines.Add('INCLUIR')
        $lines.Add('')
        foreach ($addition in $partnerAdditions) {
            $lines.Add($addition.CityName)
            $lines.Add($addition.SegmentName)
            foreach ($line in $addition.CompanyLines) {
                $lines.Add($line)
            }
            foreach ($line in $addition.DiscountLines) {
                $lines.Add($line)
            }
            foreach ($line in $addition.AddressLines) {
                $lines.Add($line)
            }
            foreach ($line in $addition.ContactLines) {
                $lines.Add($line)
            }
            $lines.Add('')
        }
    }

    if ($segmentAdditions.Count -gt 0) {
        if ($lines.Count -gt 0) {
            $lines.Add('')
        }
        $lines.Add('INCLUIR SEGMENTOS')
        foreach ($addition in $segmentAdditions) {
            $lines.Add($addition.CityName)
            $lines.Add($addition.SegmentName)
            $lines.Add('')
        }
    }

    if ($partnerAlterations.Count -gt 0) {
        if ($lines.Count -gt 0) {
            $lines.Add('')
        }
        $lines.Add('ALTERAR PARCEIROS')
        $lines.Add('')
        foreach ($alteration in $partnerAlterations) {
            $lines.Add($alteration.CityName)
            $lines.Add($alteration.SegmentName)
            $lines.Add($alteration.OriginalCompanyName)
            foreach ($line in $alteration.CompanyLines) {
                $lines.Add($line)
            }
            foreach ($line in $alteration.DiscountLines) {
                $lines.Add($line)
            }
            foreach ($line in $alteration.AddressLines) {
                $lines.Add($line)
            }
            foreach ($line in $alteration.ContactLines) {
                $lines.Add($line)
            }
            $lines.Add('')
        }
    }

    if ($segmentAlterations.Count -gt 0) {
        if ($lines.Count -gt 0) {
            $lines.Add('')
        }
        $lines.Add('ALTERAR SEGMENTOS')
        $lines.Add('')
        foreach ($alteration in $segmentAlterations) {
            $lines.Add($alteration.CityName)
            $lines.Add($alteration.OriginalSegmentName)
            foreach ($line in $alteration.SegmentLines) {
                $lines.Add($line)
            }
            $lines.Add('')
        }
    }

    if ($state.PendingCompanyExclusions.Count -gt 0) {
        if ($lines.Count -gt 0) {
            $lines.Add('')
        }
        $lines.Add('EXCLUIR EMPRESAS')
        foreach ($item in $state.PendingCompanyExclusions) {
            $lines.Add($item.CompanyName)
        }
    }

    if ($state.PendingSegmentExclusions.Count -gt 0) {
        if ($lines.Count -gt 0) {
            $lines.Add('')
        }
        $lines.Add('EXCLUIR SEGMENTOS')
        foreach ($item in $state.PendingSegmentExclusions) {
            $lines.Add('{0} > {1}' -f $item.CityName, $item.SegmentName)
        }
    }

    Set-Content -LiteralPath $Path -Value $lines -Encoding UTF8
}

function Get-CurrentDraftState {
    $pendingAdditions = @(
        foreach ($item in $state.PendingAdditions) {
            [ordered]@{
                ItemType            = [string]$item.ItemType
                UniqueKey           = [string]$item.UniqueKey
                CityName            = [string]$item.CityName
                CityKey             = Get-OptionalPropertyString -Item $item -PropertyName 'CityKey'
                SegmentName         = [string]$item.SegmentName
                SegmentKey          = Get-OptionalPropertyString -Item $item -PropertyName 'SegmentKey'
                OriginalSegmentName = Get-OptionalPropertyString -Item $item -PropertyName 'OriginalSegmentName'
                OriginalSegmentKey  = Get-OptionalPropertyString -Item $item -PropertyName 'OriginalSegmentKey'
                OriginalCompanyName = Get-OptionalPropertyString -Item $item -PropertyName 'OriginalCompanyName'
                OriginalCompanyKey  = Get-OptionalPropertyString -Item $item -PropertyName 'OriginalCompanyKey'
                CompanyLines        = @(Get-StringArray $item.CompanyLines)
                DiscountLines       = @(Get-StringArray $item.DiscountLines)
                AddressLines        = @(Get-StringArray $item.AddressLines)
                ContactLines        = @(Get-StringArray $item.ContactLines)
                SegmentLines        = @(Get-OptionalPropertyStringArray -Item $item -PropertyName 'SegmentLines')
                DisplayText         = [string]$item.DisplayText
            }
        }
    )

    $pendingCompanyExclusions = @(
        foreach ($item in $state.PendingCompanyExclusions) {
            [ordered]@{
                UniqueKey   = [string]$item.UniqueKey
                CompanyName = [string]$item.CompanyName
                DisplayText = [string]$item.DisplayText
            }
        }
    )

    $pendingSegmentExclusions = @(
        foreach ($item in $state.PendingSegmentExclusions) {
            [ordered]@{
                UniqueKey   = [string]$item.UniqueKey
                CityName    = [string]$item.CityName
                SegmentName = [string]$item.SegmentName
                DisplayText = [string]$item.DisplayText
            }
        }
    )

    return [ordered]@{
        release_date               = [string]$txtReleaseDate.Text
        year_folder                = [string]$txtYearFolder.Text
        pabx_reference             = [string]$txtPabxReference.Text
        cartao_reference           = [string]$txtCartaoReference.Text
        add_city_text              = [string]$cmbAddCity.Text
        add_segment_text           = [string]$cmbAddSegment.Text
        add_company_text           = [string]$txtAddCompany.Text
        add_discount_text          = [string]$txtAddDiscount.Text
        add_address_text           = [string]$txtAddAddress.Text
        add_contact_text           = [string]$txtAddContact.Text
        new_segment_city_text      = [string]$cmbNewSegmentCity.Text
        new_segment_name_text      = [string]$txtNewSegmentName.Text
        edit_company_city_text     = [string]$cmbEditCompanyCity.Text
        edit_company_segment_text  = [string]$cmbEditCompanySegment.Text
        edit_company_text          = [string]$cmbEditCompany.Text
        edit_company_name_text     = [string]$txtEditCompanyName.Text
        edit_company_discount_text = [string]$txtEditCompanyDiscount.Text
        edit_company_address_text  = [string]$txtEditCompanyAddress.Text
        edit_company_contact_text  = [string]$txtEditCompanyContact.Text
        edit_segment_city_text     = [string]$cmbEditSegmentCity.Text
        edit_segment_text          = [string]$cmbEditSegment.Text
        edit_segment_name_text     = [string]$txtEditSegmentName.Text
        pending_additions          = $pendingAdditions
        pending_company_exclusions = $pendingCompanyExclusions
        pending_segment_exclusions = $pendingSegmentExclusions
    }
}

function Save-DraftStateFromUi {
    Save-DraftState -DraftState (Get-CurrentDraftState)
}

function Restore-DraftState {
    param([hashtable]$DraftState)

    if ($null -eq $DraftState -or $DraftState.Count -eq 0) {
        return
    }

    $state.PendingAdditions.Clear()
    foreach ($item in @($DraftState['pending_additions'])) {
        if ($null -eq $item) {
            continue
        }

        [void]$state.PendingAdditions.Add([pscustomobject]@{
            ItemType            = if ($item.ContainsKey('ItemType')) { [string]$item['ItemType'] } else { 'partner' }
            UniqueKey           = [string]$item['UniqueKey']
            CityName            = [string]$item['CityName']
            CityKey             = if ($item.ContainsKey('CityKey')) { [string]$item['CityKey'] } else { '' }
            SegmentName         = [string]$item['SegmentName']
            SegmentKey          = if ($item.ContainsKey('SegmentKey')) { [string]$item['SegmentKey'] } else { '' }
            OriginalSegmentName = if ($item.ContainsKey('OriginalSegmentName')) { [string]$item['OriginalSegmentName'] } else { '' }
            OriginalSegmentKey  = if ($item.ContainsKey('OriginalSegmentKey')) { [string]$item['OriginalSegmentKey'] } else { '' }
            OriginalCompanyName = if ($item.ContainsKey('OriginalCompanyName')) { [string]$item['OriginalCompanyName'] } else { '' }
            OriginalCompanyKey  = if ($item.ContainsKey('OriginalCompanyKey')) { [string]$item['OriginalCompanyKey'] } else { '' }
            CompanyLines        = @(Get-StringArray $item['CompanyLines'])
            DiscountLines       = @(Get-StringArray $item['DiscountLines'])
            AddressLines        = @(Get-StringArray $item['AddressLines'])
            ContactLines        = @(Get-StringArray $item['ContactLines'])
            SegmentLines        = @(Get-StringArray $item['SegmentLines'])
            DisplayText         = [string]$item['DisplayText']
        })
    }

    $state.PendingCompanyExclusions.Clear()
    foreach ($item in @($DraftState['pending_company_exclusions'])) {
        if ($null -eq $item) {
            continue
        }

        [void]$state.PendingCompanyExclusions.Add([pscustomobject]@{
            UniqueKey   = [string]$item['UniqueKey']
            CompanyName = [string]$item['CompanyName']
            DisplayText = [string]$item['DisplayText']
        })
    }

    $state.PendingSegmentExclusions.Clear()
    foreach ($item in @($DraftState['pending_segment_exclusions'])) {
        if ($null -eq $item) {
            continue
        }

        [void]$state.PendingSegmentExclusions.Add([pscustomobject]@{
            UniqueKey   = [string]$item['UniqueKey']
            CityName    = [string]$item['CityName']
            SegmentName = [string]$item['SegmentName']
            DisplayText = [string]$item['DisplayText']
        })
    }

    $cmbAddCity.Text = Get-SettingValue -Settings $DraftState -Key 'add_city_text'
    $cmbAddSegment.Text = Get-SettingValue -Settings $DraftState -Key 'add_segment_text'
    $txtAddCompany.Text = Get-SettingValue -Settings $DraftState -Key 'add_company_text'
    $txtAddDiscount.Text = Get-SettingValue -Settings $DraftState -Key 'add_discount_text'
    $txtAddAddress.Text = Get-SettingValue -Settings $DraftState -Key 'add_address_text'
    $txtAddContact.Text = Get-SettingValue -Settings $DraftState -Key 'add_contact_text'
    $cmbNewSegmentCity.Text = Get-SettingValue -Settings $DraftState -Key 'new_segment_city_text'
    $txtNewSegmentName.Text = Get-SettingValue -Settings $DraftState -Key 'new_segment_name_text'
    $cmbEditCompanyCity.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_city_text'
    $cmbEditCompanySegment.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_segment_text'
    $cmbEditCompany.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_text'
    $txtEditCompanyName.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_name_text'
    $txtEditCompanyDiscount.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_discount_text'
    $txtEditCompanyAddress.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_address_text'
    $txtEditCompanyContact.Text = Get-SettingValue -Settings $DraftState -Key 'edit_company_contact_text'
    $cmbEditSegmentCity.Text = Get-SettingValue -Settings $DraftState -Key 'edit_segment_city_text'
    $cmbEditSegment.Text = Get-SettingValue -Settings $DraftState -Key 'edit_segment_text'
    $txtEditSegmentName.Text = Get-SettingValue -Settings $DraftState -Key 'edit_segment_name_text'
}

[xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:shell="clr-namespace:System.Windows.Shell;assembly=PresentationFramework"
        Title="Guia Pax Rio Verde"
        Width="1180"
        Height="820"
        MinWidth="1020"
        MinHeight="760"
        WindowState="Normal"
        ResizeMode="CanResize"
        WindowStyle="None"
        WindowStartupLocation="CenterScreen"
        Background="#0D1B14"
        FontFamily="Segoe UI">
    <shell:WindowChrome.WindowChrome>
        <shell:WindowChrome CaptionHeight="140"
                            ResizeBorderThickness="6"
                            CornerRadius="0"
                            GlassFrameThickness="0"
                            UseAeroCaptionButtons="False"/>
    </shell:WindowChrome.WindowChrome>

    <Window.Resources>
        <SolidColorBrush x:Key="ScrollTrackBrush" Color="#DCEEE3"/>
        <SolidColorBrush x:Key="ScrollThumbBrush" Color="#2B8A5A"/>
        <SolidColorBrush x:Key="ScrollThumbHoverBrush" Color="#227149"/>
        <Style x:Key="InsetThumbStyle" TargetType="Thumb">
            <Setter Property="OverridesDefaultStyle" Value="True"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border x:Name="ThumbBorder"
                                Margin="5,0"
                                Background="{StaticResource ScrollThumbBrush}"
                                CornerRadius="8"/>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ThumbBorder" Property="Background" Value="{StaticResource ScrollThumbHoverBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="InsetScrollBarStyle" TargetType="ScrollBar">
            <Setter Property="Width" Value="12"/>
            <Setter Property="Background" Value="{StaticResource ScrollTrackBrush}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="{TemplateBinding Background}">
                            <Track x:Name="PART_Track"
                                   IsDirectionReversed="True">
                                <Track.DecreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageUpCommand"/>
                                </Track.DecreaseRepeatButton>
                                <Track.Thumb>
                                    <Thumb Style="{StaticResource InsetThumbStyle}"/>
                                </Track.Thumb>
                                <Track.IncreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageDownCommand"/>
                                </Track.IncreaseRepeatButton>
                            </Track>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="Orientation" Value="Horizontal">
                                <Setter Property="Height" Value="12"/>
                                <Setter Property="Width" Value="Auto"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="Thumb">
            <Setter Property="OverridesDefaultStyle" Value="True"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Thumb">
                        <Border x:Name="ThumbBorder"
                                Background="{StaticResource ScrollThumbBrush}"
                                CornerRadius="8"/>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ThumbBorder" Property="Background" Value="{StaticResource ScrollThumbHoverBrush}"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="RepeatButton">
            <Setter Property="OverridesDefaultStyle" Value="True"/>
            <Setter Property="Focusable" Value="False"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="RepeatButton">
                        <Border Background="Transparent"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style TargetType="ScrollBar">
            <Setter Property="Width" Value="12"/>
            <Setter Property="Background" Value="{StaticResource ScrollTrackBrush}"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ScrollBar">
                        <Grid Background="{TemplateBinding Background}">
                            <Track x:Name="PART_Track"
                                   IsDirectionReversed="True">
                                <Track.DecreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageUpCommand"/>
                                </Track.DecreaseRepeatButton>
                                <Track.Thumb>
                                    <Thumb/>
                                </Track.Thumb>
                                <Track.IncreaseRepeatButton>
                                    <RepeatButton Command="ScrollBar.PageDownCommand"/>
                                </Track.IncreaseRepeatButton>
                            </Track>
                        </Grid>
                        <ControlTemplate.Triggers>
                            <Trigger Property="Orientation" Value="Horizontal">
                                <Setter Property="Height" Value="12"/>
                                <Setter Property="Width" Value="Auto"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="PrimaryButtonStyle" TargetType="Button">
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="Background" Value="#1F6F4F"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="13"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Padding" Value="16,10"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="ButtonBorder"
                                Background="{TemplateBinding Background}"
                                CornerRadius="12">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ButtonBorder" Property="Background" Value="#49A868"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="ButtonBorder" Property="Background" Value="#15563B"/>
                            </Trigger>
                            <Trigger Property="IsEnabled" Value="False">
                                <Setter TargetName="ButtonBorder" Property="Background" Value="#BFD3C5"/>
                                <Setter Property="Foreground" Value="#647A6C"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="TitleBarButtonStyle" TargetType="Button">
            <Setter Property="Width" Value="34"/>
            <Setter Property="Height" Value="34"/>
            <Setter Property="Foreground" Value="#F5FFF8"/>
            <Setter Property="Background" Value="#1B3C2C"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="FontWeight" Value="Bold"/>
            <Setter Property="FontSize" Value="14"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border x:Name="TitleButtonBorder"
                                Background="{TemplateBinding Background}"
                                CornerRadius="10">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="TitleButtonBorder" Property="Background" Value="#49A868"/>
                            </Trigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="TitleButtonBorder" Property="Background" Value="#15563B"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>

        <Style x:Key="InputTextBoxStyle" TargetType="TextBox">
            <Setter Property="Height" Value="40"/>
            <Setter Property="Padding" Value="12,8"/>
            <Setter Property="BorderBrush" Value="#CFE0D6"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#173326"/>
        </Style>

        <Style x:Key="InputComboBoxStyle" TargetType="ComboBox">
            <Setter Property="Height" Value="40"/>
            <Setter Property="Padding" Value="8,6"/>
            <Setter Property="BorderBrush" Value="#CFE0D6"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#173326"/>
            <Setter Property="IsEditable" Value="True"/>
            <Setter Property="IsSynchronizedWithCurrentItem" Value="False"/>
        </Style>
        <Style x:Key="ModernTabItemStyle" TargetType="TabItem">
            <Setter Property="Foreground" Value="#486354"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border x:Name="TabBorder"
                                Margin="0,0,10,0"
                                Padding="18,10"
                                Background="#DDEBE3"
                                BorderBrush="#D4E5DA"
                                BorderThickness="1"
                                CornerRadius="14">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"
                                              ContentSource="Header"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="TabBorder" Property="Background" Value="#1F6F4F"/>
                                <Setter Property="Foreground" Value="#FFFFFF"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="TabBorder" Property="Background" Value="#CFE6D8"/>
                            </Trigger>
                            <MultiTrigger>
                                <MultiTrigger.Conditions>
                                    <Condition Property="IsSelected" Value="True"/>
                                    <Condition Property="IsMouseOver" Value="True"/>
                                </MultiTrigger.Conditions>
                                <Setter TargetName="TabBorder" Property="Background" Value="#227149"/>
                            </MultiTrigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="ModernTabControlStyle" TargetType="TabControl">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabControl">
                        <Grid KeyboardNavigation.TabNavigation="Local">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                            </Grid.RowDefinitions>
                            <TabPanel Grid.Row="0"
                                      Margin="14,14,14,0"
                                      Background="Transparent"
                                      IsItemsHost="True"/>
                            <Border Grid.Row="1"
                                    Margin="10"
                                    Background="#EEF7F1"
                                    CornerRadius="16">
                                <ContentPresenter x:Name="PART_SelectedContentHost"
                                                  ContentSource="SelectedContent"/>
                            </Border>
                        </Grid>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="CatalogListBoxStyle" TargetType="ListBox">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#CFE0D6"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="6"/>
            <Setter Property="ScrollViewer.VerticalScrollBarVisibility" Value="Auto"/>
            <Setter Property="TextSearch.TextPath" Value="DisplayText"/>
        </Style>
        <Style x:Key="CatalogListBoxItemStyle" TargetType="ListBoxItem">
            <Setter Property="Padding" Value="12,10"/>
            <Setter Property="Margin" Value="0,0,0,6"/>
            <Setter Property="Foreground" Value="#173326"/>
            <Setter Property="Background" Value="#F6FBF8"/>
            <Setter Property="BorderBrush" Value="#E1ECE5"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="ListBoxItem">
                        <Border x:Name="ItemBorder"
                                Background="{TemplateBinding Background}"
                                BorderBrush="{TemplateBinding BorderBrush}"
                                BorderThickness="{TemplateBinding BorderThickness}"
                                CornerRadius="10"
                                Padding="{TemplateBinding Padding}">
                            <ContentPresenter/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="#EAF6EF"/>
                                <Setter TargetName="ItemBorder" Property="BorderBrush" Value="#AFD6BF"/>
                            </Trigger>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="ItemBorder" Property="Background" Value="#D7EEDF"/>
                                <Setter TargetName="ItemBorder" Property="BorderBrush" Value="#2B8A5A"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>

    <Grid x:Name="windowRootGrid" Margin="18">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <Border x:Name="dragHeader"
                Grid.Row="0"
                Padding="24"
                CornerRadius="24"
                Background="#123222">
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>

                <StackPanel Grid.Column="0">
                    <TextBlock Text="Guia Pax Rio Verde"
                               FontSize="31"
                               FontWeight="Bold"
                               Foreground="#F6FFF9"/>
                    <TextBlock Margin="0,8,0,0"
                               Text="Pesquise o guia atual em Word, monte inclusões e exclusões no app e gere todo o guia em Word e PDF."
                               TextWrapping="Wrap"
                               FontSize="14"
                               Foreground="#D4E8DB"/>
                </StackPanel>

                <Image x:Name="imgLogo"
                       Grid.Column="1"
                       Width="220"
                       Height="92"
                       Margin="18,0,12,0"
                       Stretch="Uniform"
                       HorizontalAlignment="Right"
                       VerticalAlignment="Center"
                       Visibility="Collapsed"/>

                <TextBlock x:Name="txtLogoFallback"
                           Grid.Column="1"
                           Margin="18,0,12,0"
                           VerticalAlignment="Center"
                           Text="PAX"
                           FontSize="30"
                           FontWeight="Bold"
                           Foreground="#FFFFFF"/>

                <StackPanel Grid.Column="2"
                            shell:WindowChrome.IsHitTestVisibleInChrome="True"
                            Orientation="Horizontal"
                            VerticalAlignment="Top">
                    <Button x:Name="btnWindowMinimize"
                            shell:WindowChrome.IsHitTestVisibleInChrome="True"
                            Style="{StaticResource TitleBarButtonStyle}"
                            Margin="0,0,8,0"
                            Content="&#x2212;"/>
                    <Button x:Name="btnWindowMaximize"
                            shell:WindowChrome.IsHitTestVisibleInChrome="True"
                            Style="{StaticResource TitleBarButtonStyle}"
                            Margin="0,0,8,0"
                            Content="&#x25A1;"/>
                    <Button x:Name="btnWindowClose"
                            shell:WindowChrome.IsHitTestVisibleInChrome="True"
                            Style="{StaticResource TitleBarButtonStyle}"
                            Content="&#x2715;"/>
                </StackPanel>
            </Grid>
        </Border>

        <Grid x:Name="mainContentGrid" Grid.Row="1" Margin="0,18,0,18">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="2.1*"/>
                <ColumnDefinition Width="1.2*"/>
            </Grid.ColumnDefinitions>

            <Border x:Name="executionPanel"
                    Grid.Column="0"
                    Margin="0,0,16,0"
                    Padding="22"
                    CornerRadius="22"
                    Background="#F7FBF8"
                    BorderBrush="#DCE8E0"
                    BorderThickness="1">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="Auto"/>
                        <RowDefinition Height="*"/>
                    </Grid.RowDefinitions>

                    <TextBlock Grid.Row="0"
                               Text="Dados da Execução"
                               FontSize="20"
                               FontWeight="SemiBold"
                               Foreground="#173326"/>

                    <Grid Grid.Row="1" Margin="0,18,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="160"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="Catálogo base atual" Foreground="#355543" FontWeight="SemiBold"/>
                            <TextBox x:Name="txtCatalogSource"
                                     Margin="0,8,12,0"
                                     Style="{StaticResource InputTextBoxStyle}"
                                     IsReadOnly="True"
                                     Background="#F0F7F2"/>
                        </StackPanel>
                        <Button x:Name="btnLoadCatalog"
                                Grid.Column="1"
                                Margin="0,26,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Carregar base"/>
                    </Grid>

                    <Grid Grid.Row="2" Margin="0,16,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="220"/>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="138"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0" Margin="0,0,12,0">
                            <TextBlock Text="Data do guia" Foreground="#355543" FontWeight="SemiBold"/>
                            <TextBox x:Name="txtReleaseDate" Margin="0,8,0,0" Style="{StaticResource InputTextBoxStyle}"/>
                        </StackPanel>
                        <StackPanel Grid.Column="1" Margin="0,0,12,0">
                            <TextBlock Text="Raiz das pastas do guia" Foreground="#355543" FontWeight="SemiBold"/>
                            <TextBox x:Name="txtYearFolder" Margin="0,8,0,0" Style="{StaticResource InputTextBoxStyle}"/>
                        </StackPanel>
                        <Button x:Name="btnBrowseYearFolder"
                                Grid.Column="2"
                                Margin="0,26,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Escolher"/>
                    </Grid>

                    <Grid Grid.Row="3" Margin="0,16,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="138"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="Modelo Word do alterado (opcional)" Foreground="#355543" FontWeight="SemiBold"/>
                            <TextBox x:Name="txtPabxReference" Margin="0,8,12,0" Style="{StaticResource InputTextBoxStyle}"/>
                        </StackPanel>
                        <Button x:Name="btnBrowsePabxReference"
                                Grid.Column="1"
                                Margin="0,26,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Selecionar"/>
                    </Grid>

                    <Grid Grid.Row="4" Margin="0,16,0,0">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*"/>
                            <ColumnDefinition Width="138"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0">
                            <TextBlock Text="Pasta Capas e Contracapa (opcional)" Foreground="#355543" FontWeight="SemiBold"/>
                            <TextBox x:Name="txtCartaoReference" Margin="0,8,12,0" Style="{StaticResource InputTextBoxStyle}"/>
                        </StackPanel>
                        <Button x:Name="btnBrowseCartaoReference"
                                Grid.Column="1"
                                Margin="0,26,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Selecionar"/>
                    </Grid>

                    <Border Grid.Row="5"
                            Margin="0,22,0,0"
                            Padding="0"
                            CornerRadius="18"
                            Background="#EEF7F1"
                            BorderBrush="#D4E5DA"
                            BorderThickness="1">
                        <TabControl x:Name="tabEditor"
                                    Style="{StaticResource ModernTabControlStyle}"
                                    Background="#EEF7F1"
                                    BorderThickness="0">
                            <TabItem Header="Excluir do guia"
                                     Style="{StaticResource ModernTabItemStyle}">
                                <ScrollViewer x:Name="svExcludeTab"
                                              VerticalScrollBarVisibility="Auto"
                                              HorizontalScrollBarVisibility="Disabled"
                                              CanContentScroll="False">
                                    <ScrollViewer.Resources>
                                        <Style TargetType="ScrollBar" BasedOn="{StaticResource InsetScrollBarStyle}"/>
                                    </ScrollViewer.Resources>
                                    <Grid Margin="14">
                                        <Grid.RowDefinitions>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="*"/>
                                        </Grid.RowDefinitions>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="1.25*"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>

                                        <StackPanel Grid.Row="0" Grid.ColumnSpan="2">
                                            <TextBlock Text="Escolha no guia atual"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>
                                            <TextBlock Margin="0,6,0,0"
                                                       Text="Nada é apagado agora; clique na lista e digite para pesquisar por cidade, segmento ou parceiro. A remoção só acontece ao clicar em Atualizar guia."
                                                       TextWrapping="NoWrap"
                                                       Foreground="#5B7566"/>
                                        </StackPanel>

                                        <Grid Grid.Row="2" Grid.ColumnSpan="2" Margin="0,16,0,0">
                                            <Grid.RowDefinitions>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="*"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="*"/>
                                                <RowDefinition Height="Auto"/>
                                            </Grid.RowDefinitions>
                                            <Grid.ColumnDefinitions>
                                                <ColumnDefinition Width="1*"/>
                                                <ColumnDefinition Width="1*"/>
                                            </Grid.ColumnDefinitions>

                                            <TextBlock Grid.Row="0" Grid.ColumnSpan="2"
                                                       Text="1. Escolha no guia atual"
                                                       FontSize="15"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>
                                            <TextBlock Grid.Row="1" Grid.Column="0"
                                                       Margin="0,6,0,0"
                                                       Text="Segmentos"
                                                       FontWeight="SemiBold"
                                                       Foreground="#355543"/>
                                            <TextBlock Grid.Row="1" Grid.Column="1"
                                                       Margin="12,6,0,0"
                                                       Text="Parceiros"
                                                       FontWeight="SemiBold"
                                                       Foreground="#355543"/>
                                            <ComboBox x:Name="cmbCatalogSegment"
                                                      Grid.Row="2"
                                                      Grid.Column="0"
                                                      Margin="0,8,12,10"
                                                      IsEditable="True"
                                                      IsTextSearchEnabled="False"
                                                      StaysOpenOnEdit="True"
                                                      Style="{StaticResource InputComboBoxStyle}"
                                                      DisplayMemberPath="DisplayText"/>
                                            <ComboBox x:Name="cmbCatalogCompany"
                                                      Grid.Row="2"
                                                      Grid.Column="1"
                                                      Margin="12,8,0,10"
                                                      IsEditable="True"
                                                      IsTextSearchEnabled="False"
                                                      StaysOpenOnEdit="True"
                                                      Style="{StaticResource InputComboBoxStyle}"
                                                      DisplayMemberPath="DisplayText"/>
                                            <Button x:Name="btnMarkSegmentExclusion"
                                                    Grid.Row="3"
                                                    Grid.Column="0"
                                                    Margin="0,0,12,0"
                                                    Height="38"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Adicionar segmento à exclusão"/>
                                            <Button x:Name="btnMarkCompanyExclusion"
                                                    Grid.Row="3"
                                                    Grid.Column="1"
                                                    Margin="12,0,0,0"
                                                    Height="38"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Adicionar parceiro à exclusão"/>

                                            <TextBlock Grid.Row="5" Grid.ColumnSpan="2"
                                                       Margin="0,18,0,0"
                                                       Text="2. Lista do que será removido"
                                                       FontSize="15"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>
                                            <TextBlock Grid.Row="6" Grid.Column="0"
                                                       Margin="0,6,0,0"
                                                       Text="Segmentos na lista de remoção"
                                                       FontWeight="SemiBold"
                                                       Foreground="#355543"/>
                                            <TextBlock Grid.Row="6" Grid.Column="1"
                                                       Margin="12,6,0,0"
                                                       Text="Parceiros na lista de remoção"
                                                       FontWeight="SemiBold"
                                                       Foreground="#355543"/>
                                            <ListBox x:Name="lstPendingSegmentExclusions"
                                                     Grid.Row="7"
                                                     Grid.Column="0"
                                                     Margin="0,8,12,10"
                                                     MinHeight="120"
                                                     Style="{StaticResource CatalogListBoxStyle}"
                                                     ItemContainerStyle="{StaticResource CatalogListBoxItemStyle}"
                                                     DisplayMemberPath="DisplayText"/>
                                            <Button x:Name="btnRemoveSegmentExclusion"
                                                    Grid.Row="8"
                                                    Grid.Column="0"
                                                    Margin="0,0,12,0"
                                                    Height="38"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Tirar segmento da lista"/>
                                            <ListBox x:Name="lstPendingCompanyExclusions"
                                                     Grid.Row="7"
                                                     Grid.Column="1"
                                                     Margin="12,8,0,10"
                                                     MinHeight="120"
                                                     Style="{StaticResource CatalogListBoxStyle}"
                                                     ItemContainerStyle="{StaticResource CatalogListBoxItemStyle}"
                                                     DisplayMemberPath="DisplayText"/>
                                            <Button x:Name="btnRemoveCompanyExclusion"
                                                    Grid.Row="8"
                                                    Grid.Column="1"
                                                    Margin="12,0,0,0"
                                                    Height="38"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Tirar parceiro da lista"/>
                                        </Grid>
                                    </Grid>
                                </ScrollViewer>
                            </TabItem>

                            <TabItem Header="Incluir no guia"
                                     Style="{StaticResource ModernTabItemStyle}">
                                <ScrollViewer x:Name="svIncludeTab"
                                              VerticalScrollBarVisibility="Visible"
                                              HorizontalScrollBarVisibility="Disabled"
                                              CanContentScroll="False"
                                              PanningMode="VerticalOnly">
                                    <ScrollViewer.Resources>
                                        <Style TargetType="ScrollBar" BasedOn="{StaticResource InsetScrollBarStyle}"/>
                                    </ScrollViewer.Resources>
                                    <Grid Margin="14">
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="1.2*"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>

                                        <Grid Grid.Column="0" Margin="0,0,12,0">
                                            <Grid.RowDefinitions>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                            </Grid.RowDefinitions>

                                            <TextBlock Grid.Row="0"
                                                       Text="Incluir parceiro"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>

                                            <StackPanel Grid.Row="1" Margin="0,12,0,0">
                                                <TextBlock Text="Cidade" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbAddCity"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="2" Margin="0,12,0,0">
                                                <TextBlock Text="Segmento" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbAddSegment"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="3" Margin="0,12,0,0">
                                                <TextBlock Text="Nome do parceiro" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtAddCompany"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="4" Margin="0,12,0,0">
                                                <TextBlock Text="Desconto / benefício" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtAddDiscount"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="5" Margin="0,12,0,0">
                                                <TextBlock Text="Endereço" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtAddAddress"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="6" Margin="0,12,0,0">
                                                <TextBlock Text="Contato" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtAddContact"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <Button x:Name="btnAddPendingInclusion"
                                                    Grid.Row="7"
                                                    Margin="0,16,0,0"
                                                    Height="40"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Adicionar parceiro à fila"/>
                                        </Grid>

                                        <Grid Grid.Column="1" Margin="12,0,0,0">
                                            <Grid.RowDefinitions>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="*"/>
                                            </Grid.RowDefinitions>

                                            <TextBlock Grid.Row="0"
                                                       Text="Incluir segmento"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>
                                            <TextBlock Grid.Row="1"
                                                       Margin="0,6,0,0"
                                                       Text="Use a cidade e digite um segmento novo. A lista abaixo é a fila do que será processado quando você clicar em Atualizar guia. Para remover da fila, dê duplo clique no item."
                                                       TextWrapping="Wrap"
                                                       Foreground="#5B7566"/>
                                            <StackPanel Grid.Row="2" Margin="0,12,0,12">
                                                <TextBlock Text="Cidade"
                                                           FontWeight="SemiBold"
                                                           Foreground="#355543"/>
                                                <ComboBox x:Name="cmbNewSegmentCity"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                                <TextBlock Margin="0,12,0,0"
                                                           Text="Novo segmento"
                                                           FontWeight="SemiBold"
                                                           Foreground="#355543"/>
                                                <TextBox x:Name="txtNewSegmentName"
                                                         Margin="0,8,0,0"
                                                         Style="{StaticResource InputTextBoxStyle}"/>
                                                <Button x:Name="btnAddPendingSegment"
                                                        Margin="0,12,0,0"
                                                        Height="38"
                                                        Style="{StaticResource PrimaryButtonStyle}"
                                                        Content="Adicionar segmento à fila"/>
                                            </StackPanel>
                                            <ListBox x:Name="lstPendingAdditions"
                                                     Grid.Row="3"
                                                     MinHeight="260"
                                                     Style="{StaticResource CatalogListBoxStyle}"
                                                     ItemContainerStyle="{StaticResource CatalogListBoxItemStyle}"
                                                     DisplayMemberPath="DisplayText"/>
                                        </Grid>
                                    </Grid>
                                </ScrollViewer>
                            </TabItem>

                            <TabItem Header="Alterar no guia"
                                     Style="{StaticResource ModernTabItemStyle}">
                                <ScrollViewer x:Name="svEditTab"
                                              VerticalScrollBarVisibility="Visible"
                                              HorizontalScrollBarVisibility="Disabled"
                                              CanContentScroll="False"
                                              PanningMode="VerticalOnly">
                                    <ScrollViewer.Resources>
                                        <Style TargetType="ScrollBar" BasedOn="{StaticResource InsetScrollBarStyle}"/>
                                    </ScrollViewer.Resources>
                                    <Grid Margin="14">
                                        <Grid.RowDefinitions>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="Auto"/>
                                            <RowDefinition Height="*"/>
                                        </Grid.RowDefinitions>
                                        <Grid.ColumnDefinitions>
                                            <ColumnDefinition Width="1.2*"/>
                                            <ColumnDefinition Width="*"/>
                                        </Grid.ColumnDefinitions>

                                        <StackPanel Grid.Row="0" Grid.ColumnSpan="2">
                                            <TextBlock Text="Alterar parceiro ou segmento existente"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>
                                            <TextBlock Margin="0,6,0,0"
                                                       Text="Escolha primeiro no guia atual e depois ajuste os textos. A alteração entra na mesma fila usada na atualização final."
                                                       TextWrapping="Wrap"
                                                       Foreground="#5B7566"/>
                                        </StackPanel>

                                        <Grid Grid.Row="1" Grid.Column="0" Margin="0,16,12,0">
                                            <Grid.RowDefinitions>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                            </Grid.RowDefinitions>

                                            <TextBlock Grid.Row="0"
                                                       Text="Alterar parceiro"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>

                                            <StackPanel Grid.Row="1" Margin="0,12,0,0">
                                                <TextBlock Text="Cidade" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbEditCompanyCity"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="2" Margin="0,12,0,0">
                                                <TextBlock Text="Segmento" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbEditCompanySegment"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="3" Margin="0,12,0,0">
                                                <TextBlock Text="Parceiro" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbEditCompany"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="4" Margin="0,12,0,0">
                                                <TextBlock Text="Nome do parceiro" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtEditCompanyName"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="5" Margin="0,12,0,0">
                                                <TextBlock Text="Desconto / benefício" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtEditCompanyDiscount"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="6" Margin="0,12,0,0">
                                                <TextBlock Text="Endereço" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtEditCompanyAddress"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="7" Margin="0,12,0,0">
                                                <TextBlock Text="Contato" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtEditCompanyContact"
                                                         Margin="0,8,0,0"
                                                         Height="68"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                                <Button x:Name="btnAddPendingCompanyUpdate"
                                                        Margin="0,12,0,0"
                                                        Height="40"
                                                        Style="{StaticResource PrimaryButtonStyle}"
                                                        Content="Adicionar alteração do parceiro"/>
                                            </StackPanel>
                                        </Grid>

                                        <Grid Grid.Row="1" Grid.Column="1" Margin="12,16,0,0">
                                            <Grid.RowDefinitions>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="Auto"/>
                                                <RowDefinition Height="*"/>
                                            </Grid.RowDefinitions>

                                            <TextBlock Grid.Row="0"
                                                       Text="Alterar segmento"
                                                       FontSize="16"
                                                       FontWeight="SemiBold"
                                                       Foreground="#173326"/>

                                            <StackPanel Grid.Row="1" Margin="0,12,0,0">
                                                <TextBlock Text="Cidade" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbEditSegmentCity"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="2" Margin="0,12,0,0">
                                                <TextBlock Text="Segmento atual" FontWeight="SemiBold" Foreground="#355543"/>
                                                <ComboBox x:Name="cmbEditSegment"
                                                          Margin="0,8,0,0"
                                                          Style="{StaticResource InputComboBoxStyle}"
                                                          IsTextSearchEnabled="False"
                                                          StaysOpenOnEdit="True"
                                                          DisplayMemberPath="DisplayText"/>
                                            </StackPanel>

                                            <StackPanel Grid.Row="3" Margin="0,12,0,0">
                                                <TextBlock Text="Texto atualizado do segmento" FontWeight="SemiBold" Foreground="#355543"/>
                                                <TextBox x:Name="txtEditSegmentName"
                                                         Margin="0,8,0,0"
                                                         Height="80"
                                                         AcceptsReturn="True"
                                                         TextWrapping="Wrap"
                                                         VerticalScrollBarVisibility="Auto"/>
                                            </StackPanel>

                                            <Button x:Name="btnAddPendingSegmentUpdate"
                                                    Grid.Row="4"
                                                    Margin="0,12,0,0"
                                                    Height="40"
                                                    Style="{StaticResource PrimaryButtonStyle}"
                                                    Content="Adicionar alteração do segmento"/>

                                            <StackPanel Grid.Row="5" Margin="0,18,0,0">
                                                <TextBlock Text="Fila de inclusões e alterações"
                                                           FontSize="15"
                                                           FontWeight="SemiBold"
                                                           Foreground="#173326"/>
                                                <TextBlock Margin="0,6,0,0"
                                                           Text="Dê duplo clique em um item da fila para remover antes de atualizar o guia."
                                                           TextWrapping="Wrap"
                                                           Foreground="#5B7566"/>
                                                <ListBox x:Name="lstPendingAlterations"
                                                         Margin="0,10,0,0"
                                                         MinHeight="220"
                                                         Style="{StaticResource CatalogListBoxStyle}"
                                                         ItemContainerStyle="{StaticResource CatalogListBoxItemStyle}"
                                                         DisplayMemberPath="DisplayText"/>
                                            </StackPanel>
                                        </Grid>
                                    </Grid>
                                </ScrollViewer>
                            </TabItem>
                        </TabControl>
                    </Border>
                </Grid>
            </Border>

            <StackPanel x:Name="sidePanel"
                        Grid.Column="1">
                <Border Padding="18"
                        CornerRadius="22"
                        Background="#FFFFFF"
                        BorderBrush="#DCE8E0"
                        BorderThickness="1">
                    <StackPanel>
                        <TextBlock Text="Etapas do Processo"
                                   FontSize="20"
                                   FontWeight="SemiBold"
                                   Foreground="#173326"/>

                        <Grid Margin="0,18,0,0">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*"/>
                                <ColumnDefinition Width="100"/>
                            </Grid.ColumnDefinitions>

                            <TextBlock Grid.Row="0" Grid.Column="0" Text="Criar pasta do guia" Margin="0,0,0,12" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepCriar" Grid.Row="0" Grid.Column="1" Text="Aguardando" Margin="0,0,0,12" HorizontalAlignment="Right" Foreground="#94A3B8"/>

                            <TextBlock Grid.Row="1" Grid.Column="0" Text="Aplicar alterações no guia" Margin="0,0,0,12" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepImportar" Grid.Row="1" Grid.Column="1" Text="Aguardando" Margin="0,0,0,12" HorizontalAlignment="Right" Foreground="#94A3B8"/>

                            <TextBlock Grid.Row="2" Grid.Column="0" Text="Atualizar sumário e versão" Margin="0,0,0,12" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepFormatar" Grid.Row="2" Grid.Column="1" Text="Aguardando" Margin="0,0,0,12" HorizontalAlignment="Right" Foreground="#94A3B8"/>

                            <TextBlock Grid.Row="3" Grid.Column="0" Text="Gerar PABX" Margin="0,0,0,12" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepPabx" Grid.Row="3" Grid.Column="1" Text="Aguardando" Margin="0,0,0,12" HorizontalAlignment="Right" Foreground="#94A3B8"/>

                            <TextBlock Grid.Row="4" Grid.Column="0" Text="Gerar cartão digital" Margin="0,0,0,12" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepCartao" Grid.Row="4" Grid.Column="1" Text="Aguardando" Margin="0,0,0,12" HorizontalAlignment="Right" Foreground="#94A3B8"/>

                            <TextBlock Grid.Row="5" Grid.Column="0" Text="Exportar PDFs" Foreground="#3B5848"/>
                            <TextBlock x:Name="stepPdf" Grid.Row="5" Grid.Column="1" Text="Aguardando" HorizontalAlignment="Right" Foreground="#94A3B8"/>
                        </Grid>
                    </StackPanel>
                </Border>

                <Border Margin="0,16,0,0"
                        Padding="18"
                        CornerRadius="22"
                        Background="#F1F9F3"
                        BorderBrush="#D4E5DA"
                        BorderThickness="1">
                    <StackPanel>
                        <TextBlock Text="Dependencias"
                                   FontSize="18"
                                   FontWeight="SemiBold"
                                   Foreground="#173326"/>
                        <TextBlock Margin="0,10,0,0"
                                   TextWrapping="Wrap"
                                   Foreground="#486354"
                                   Text="A máquina precisa ter Microsoft Word instalado e acesso às pastas do guia para consultar a base atual e gerar os arquivos finais."/>
                    </StackPanel>
                </Border>

                <Border Margin="0,16,0,0"
                        Padding="18"
                        CornerRadius="22"
                        Background="#FFFFFF"
                        BorderBrush="#DCE8E0"
                        BorderThickness="1">
                    <StackPanel>
                        <TextBlock Text="Status"
                                   FontSize="18"
                                   FontWeight="SemiBold"
                                   Foreground="#173326"/>
                        <TextBlock x:Name="txtStatus"
                                   Margin="0,10,0,0"
                                   TextWrapping="Wrap"
                                   Foreground="#256B47"
                                   Text="Pronto para iniciar."/>
                    </StackPanel>
                </Border>

                <Border Margin="0,16,0,0"
                        Padding="18"
                        CornerRadius="22"
                        Background="#FFFFFF"
                        BorderBrush="#DCE8E0"
                        BorderThickness="1">
                    <StackPanel>
                        <TextBlock Text="Criar pasta do guia"
                                   FontSize="18"
                                   FontWeight="SemiBold"
                                   Foreground="#173326"/>
                        <TextBlock Margin="0,10,0,0"
                                   TextWrapping="Wrap"
                                   Foreground="#486354"
                                   Text="Usa a data do guia acima e cria a pasta DD.MM dentro da raiz escolhida. Essa mesma raiz será usada ao atualizar o guia."/>
                        <TextBlock Margin="0,14,0,0"
                                   Text="Raiz das pastas do guia"
                                   FontWeight="SemiBold"
                                   Foreground="#355543"/>
                        <TextBox x:Name="txtGuideFolderRoot"
                                 Margin="0,8,0,0"
                                 Style="{StaticResource InputTextBoxStyle}"/>
                        <Button x:Name="btnBrowseGuideFolderRoot"
                                Margin="0,12,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Escolher raiz"/>
                        <TextBlock x:Name="txtGuideFolderPreview"
                                   Margin="0,12,0,0"
                                   TextWrapping="Wrap"
                                   Foreground="#486354"
                                   Text="Pasta prevista:"/>
                        <Button x:Name="btnCreateGuideFolder"
                                Margin="0,14,0,0"
                                Height="40"
                                Style="{StaticResource PrimaryButtonStyle}"
                                Content="Criar pasta DD.MM"/>
                    </StackPanel>
                </Border>
            </StackPanel>
        </Grid>

        <ScrollViewer x:Name="narrowScrollViewer"
                      Grid.Row="1"
                      Grid.RowSpan="2"
                      Visibility="Collapsed"
                      VerticalScrollBarVisibility="Auto"
                      HorizontalScrollBarVisibility="Disabled"
                      CanContentScroll="False"
                      Background="#0D1B14">
            <ScrollViewer.Resources>
                <SolidColorBrush x:Key="NarrowScrollTrackBrush" Color="#0D1B14"/>
                <SolidColorBrush x:Key="NarrowScrollThumbBrush" Color="#2B8A5A"/>
                <SolidColorBrush x:Key="NarrowScrollThumbHoverBrush" Color="#227149"/>
                <Style TargetType="Thumb">
                    <Setter Property="OverridesDefaultStyle" Value="True"/>
                    <Setter Property="Template">
                        <Setter.Value>
                            <ControlTemplate TargetType="Thumb">
                                <Border x:Name="ThumbBorder"
                                        Margin="5,0"
                                        Background="{StaticResource NarrowScrollThumbBrush}"
                                        CornerRadius="8"/>
                                <ControlTemplate.Triggers>
                                    <Trigger Property="IsMouseOver" Value="True">
                                        <Setter TargetName="ThumbBorder" Property="Background" Value="{StaticResource NarrowScrollThumbHoverBrush}"/>
                                    </Trigger>
                                </ControlTemplate.Triggers>
                            </ControlTemplate>
                        </Setter.Value>
                    </Setter>
                </Style>
                <Style TargetType="ScrollBar">
                    <Setter Property="Width" Value="12"/>
                    <Setter Property="Background" Value="{StaticResource NarrowScrollTrackBrush}"/>
                    <Setter Property="Template">
                        <Setter.Value>
                            <ControlTemplate TargetType="ScrollBar">
                                <Grid Background="{TemplateBinding Background}">
                                    <Track x:Name="PART_Track"
                                           IsDirectionReversed="True">
                                        <Track.DecreaseRepeatButton>
                                            <RepeatButton Command="ScrollBar.PageUpCommand"/>
                                        </Track.DecreaseRepeatButton>
                                        <Track.Thumb>
                                            <Thumb/>
                                        </Track.Thumb>
                                        <Track.IncreaseRepeatButton>
                                            <RepeatButton Command="ScrollBar.PageDownCommand"/>
                                        </Track.IncreaseRepeatButton>
                                    </Track>
                                </Grid>
                                <ControlTemplate.Triggers>
                                    <Trigger Property="Orientation" Value="Horizontal">
                                        <Setter Property="Height" Value="12"/>
                                        <Setter Property="Width" Value="Auto"/>
                                    </Trigger>
                                </ControlTemplate.Triggers>
                            </ControlTemplate>
                        </Setter.Value>
                    </Setter>
                </Style>
            </ScrollViewer.Resources>
            <StackPanel x:Name="narrowStackPanel" Margin="0,18,0,0"/>
        </ScrollViewer>

        <Grid x:Name="logSectionGrid" Grid.Row="2">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition x:Name="rowLogOutput" Height="190"/>
                <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="160"/>
                <ColumnDefinition Width="170"/>
            </Grid.ColumnDefinitions>

            <TextBlock Grid.Row="0"
                       Grid.Column="0"
                       Margin="4,0,0,8"
                       Text="Log da execução"
                       FontSize="18"
                       FontWeight="SemiBold"
                       Foreground="#EEF8F2"/>

            <TextBox x:Name="txtLog"
                     Grid.Row="1"
                     Grid.Column="0"
                     Grid.ColumnSpan="3"
                     Margin="0,0,0,14"
                     Padding="14"
                     BorderBrush="#284A39"
                     BorderThickness="1"
                     Background="#08130F"
                     Foreground="#E3F7EA"
                     VerticalScrollBarVisibility="Auto"
                     HorizontalScrollBarVisibility="Auto"
                     AcceptsReturn="True"
                     TextWrapping="Wrap"
                     IsReadOnly="True"
                     FontFamily="Consolas"/>

            <Button x:Name="btnOpenFolder"
                    Grid.Row="2"
                    Grid.Column="1"
                    Margin="0,0,12,0"
                    Height="42"
                    Style="{StaticResource PrimaryButtonStyle}"
                    Content="Abrir pasta"
                    IsEnabled="False"/>

            <Button x:Name="btnRun"
                    Grid.Row="2"
                    Grid.Column="2"
                    Height="42"
                    Style="{StaticResource PrimaryButtonStyle}"
                    Content="Atualizar guia"/>
        </Grid>
    </Grid>
</Window>
"@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
Register-TaskbarAwareMaximizeHook -Window $window

$windowRootGrid = $window.FindName('windowRootGrid')
$mainContentGrid = $window.FindName('mainContentGrid')
$executionPanel = $window.FindName('executionPanel')
$sidePanel = $window.FindName('sidePanel')
$narrowScrollViewer = $window.FindName('narrowScrollViewer')
$narrowStackPanel = $window.FindName('narrowStackPanel')
$logSectionGrid = $window.FindName('logSectionGrid')
$rowLogOutput = $window.FindName('rowLogOutput')
$txtCatalogSource = $window.FindName('txtCatalogSource')
$txtReleaseDate = $window.FindName('txtReleaseDate')
$txtYearFolder = $window.FindName('txtYearFolder')
$txtPabxReference = $window.FindName('txtPabxReference')
$txtCartaoReference = $window.FindName('txtCartaoReference')
$txtLog = $window.FindName('txtLog')
$txtStatus = $window.FindName('txtStatus')
$txtGuideFolderRoot = $window.FindName('txtGuideFolderRoot')
$txtGuideFolderPreview = $window.FindName('txtGuideFolderPreview')
$cmbCatalogSegment = $window.FindName('cmbCatalogSegment')
$cmbCatalogCompany = $window.FindName('cmbCatalogCompany')
$cmbAddCity = $window.FindName('cmbAddCity')
$cmbAddSegment = $window.FindName('cmbAddSegment')
$cmbNewSegmentCity = $window.FindName('cmbNewSegmentCity')
$txtNewSegmentName = $window.FindName('txtNewSegmentName')
$txtAddCompany = $window.FindName('txtAddCompany')
$txtAddDiscount = $window.FindName('txtAddDiscount')
$txtAddAddress = $window.FindName('txtAddAddress')
$txtAddContact = $window.FindName('txtAddContact')
$cmbEditCompanyCity = $window.FindName('cmbEditCompanyCity')
$cmbEditCompanySegment = $window.FindName('cmbEditCompanySegment')
$cmbEditCompany = $window.FindName('cmbEditCompany')
$txtEditCompanyName = $window.FindName('txtEditCompanyName')
$txtEditCompanyDiscount = $window.FindName('txtEditCompanyDiscount')
$txtEditCompanyAddress = $window.FindName('txtEditCompanyAddress')
$txtEditCompanyContact = $window.FindName('txtEditCompanyContact')
$cmbEditSegmentCity = $window.FindName('cmbEditSegmentCity')
$cmbEditSegment = $window.FindName('cmbEditSegment')
$txtEditSegmentName = $window.FindName('txtEditSegmentName')
$imgLogo = $window.FindName('imgLogo')
$txtLogoFallback = $window.FindName('txtLogoFallback')
$lstPendingSegmentExclusions = $window.FindName('lstPendingSegmentExclusions')
$lstPendingCompanyExclusions = $window.FindName('lstPendingCompanyExclusions')
$lstPendingAdditions = $window.FindName('lstPendingAdditions')
$lstPendingAlterations = $window.FindName('lstPendingAlterations')
$btnLoadCatalog = $window.FindName('btnLoadCatalog')
$btnMarkSegmentExclusion = $window.FindName('btnMarkSegmentExclusion')
$btnMarkCompanyExclusion = $window.FindName('btnMarkCompanyExclusion')
$btnRemoveSegmentExclusion = $window.FindName('btnRemoveSegmentExclusion')
$btnRemoveCompanyExclusion = $window.FindName('btnRemoveCompanyExclusion')
$btnAddPendingSegment = $window.FindName('btnAddPendingSegment')
$btnAddPendingInclusion = $window.FindName('btnAddPendingInclusion')
$btnAddPendingCompanyUpdate = $window.FindName('btnAddPendingCompanyUpdate')
$btnAddPendingSegmentUpdate = $window.FindName('btnAddPendingSegmentUpdate')
$btnBrowseYearFolder = $window.FindName('btnBrowseYearFolder')
$btnBrowseGuideFolderRoot = $window.FindName('btnBrowseGuideFolderRoot')
$btnBrowsePabxReference = $window.FindName('btnBrowsePabxReference')
$btnBrowseCartaoReference = $window.FindName('btnBrowseCartaoReference')
$btnCreateGuideFolder = $window.FindName('btnCreateGuideFolder')
$btnOpenFolder = $window.FindName('btnOpenFolder')
$btnRun = $window.FindName('btnRun')
$dragHeader = $window.FindName('dragHeader')
$btnWindowMinimize = $window.FindName('btnWindowMinimize')
$btnWindowMaximize = $window.FindName('btnWindowMaximize')
$btnWindowClose = $window.FindName('btnWindowClose')
$svExcludeTab = $window.FindName('svExcludeTab')
$svIncludeTab = $window.FindName('svIncludeTab')
$svEditTab = $window.FindName('svEditTab')

$script:IsSyncingGuideRootText = $false
$script:IsNarrowLayout = $false
$script:SearchableComboState = $null

$stepMap = @{
    'criar-pasta'   = $window.FindName('stepCriar')
    'importar-word' = $window.FindName('stepImportar')
    'formatar'      = $window.FindName('stepFormatar')
    'gerar-pabx'    = $window.FindName('stepPabx')
    'gerar-cartao'  = $window.FindName('stepCartao')
    'exportar-pdf'  = $window.FindName('stepPdf')
}

$state = [ordered]@{
    Process          = $null
    Timer            = $null
    StdOutPath       = $null
    StdErrPath       = $null
    RunFolder        = $null
    LastLog          = ''
    CurrentStep      = $null
    ReleaseFolder    = $null
    LastExitCode     = $null
    CatalogLoaded    = $false
    CatalogSource    = ''
    CatalogCompanies = @()
    CatalogSegments  = @()
    CatalogCities    = @()
    PendingCompanyExclusions = New-Object System.Collections.ArrayList
    PendingSegmentExclusions = New-Object System.Collections.ArrayList
    PendingAdditions         = New-Object System.Collections.ArrayList
}

$settings = Load-Settings
$draftState = Load-DraftState

$txtReleaseDate.Text = Get-SettingValue -Settings $draftState -Key 'release_date' -Fallback (Get-SettingValue -Settings $settings -Key 'release_date' -Fallback ((Get-Date).ToString('yyyy-MM-dd')))
$txtYearFolder.Text = Get-SettingValue -Settings $draftState -Key 'year_folder' -Fallback (Get-SettingValue -Settings $settings -Key 'year_folder' -Fallback (Get-DefaultScriptValue { Get-DefaultYearFolderPath }))
$txtGuideFolderRoot.Text = $txtYearFolder.Text
$txtPabxReference.Text = Get-SettingValue -Settings $draftState -Key 'pabx_reference' -Fallback (Get-SettingValue -Settings $settings -Key 'pabx_reference' -Fallback '')
$txtCartaoReference.Text = Get-SettingValue -Settings $draftState -Key 'cartao_reference' -Fallback (Get-SettingValue -Settings $settings -Key 'cartao_reference' -Fallback '')
$txtCatalogSource.Text = 'Clique em "Carregar base" para listar segmentos e parceiros.'
Restore-DraftState -DraftState $draftState
Update-GuideFolderPreview

foreach ($control in @(
    $svExcludeTab,
    $cmbCatalogSegment,
    $cmbCatalogCompany,
    $lstPendingSegmentExclusions,
    $lstPendingCompanyExclusions
)) {
    Connect-ControlMouseWheelToScrollViewer -Control $control -ScrollViewer {
        if ($script:IsNarrowLayout) {
            return $narrowScrollViewer
        }
        return $svExcludeTab
    }
}

foreach ($control in @(
    $svIncludeTab,
    $cmbAddCity,
    $cmbAddSegment,
    $txtAddCompany,
    $txtAddDiscount,
    $txtAddAddress,
    $txtAddContact,
    $cmbNewSegmentCity,
    $txtNewSegmentName,
    $lstPendingAdditions
)) {
    Connect-ControlMouseWheelToScrollViewer -Control $control -ScrollViewer {
        if ($script:IsNarrowLayout) {
            return $narrowScrollViewer
        }
        return $svIncludeTab
    }
}

foreach ($control in @(
    $svEditTab,
    $cmbEditCompanyCity,
    $cmbEditCompanySegment,
    $cmbEditCompany,
    $txtEditCompanyName,
    $txtEditCompanyDiscount,
    $txtEditCompanyAddress,
    $txtEditCompanyContact,
    $cmbEditSegmentCity,
    $cmbEditSegment,
    $txtEditSegmentName,
    $lstPendingAlterations
)) {
    Connect-ControlMouseWheelToScrollViewer -Control $control -ScrollViewer {
        if ($script:IsNarrowLayout) {
            return $narrowScrollViewer
        }
        return $svEditTab
    }
}

foreach ($comboBox in @(
    $cmbCatalogSegment,
    $cmbCatalogCompany,
    $cmbAddCity,
    $cmbAddSegment,
    $cmbNewSegmentCity,
    $cmbEditCompanyCity,
    $cmbEditCompanySegment,
    $cmbEditCompany,
    $cmbEditSegmentCity,
    $cmbEditSegment
)) {
    Register-SearchableComboPersistence -ComboBox $comboBox
    Register-SearchableComboTextHook -ComboBox $comboBox
}

foreach ($control in @(
    $narrowScrollViewer
)) {
    Connect-ControlMouseWheelToScrollViewer -Control $control -ScrollViewer {
        if ($script:IsNarrowLayout) {
            return $narrowScrollViewer
        }
        return $null
    }
}

Set-ExplicitAppId
Load-ImageIfExists -Path $logoWhitePath -ImageControl $imgLogo
if ($imgLogo.Visibility -ne 'Visible') {
    Load-ImageIfExists -Path $logoPath -ImageControl $imgLogo
}
if ($imgLogo.Visibility -eq 'Visible') {
    $txtLogoFallback.Visibility = 'Collapsed'
}
Set-WindowIconBestMatch -Window $window

$btnWindowMinimize.Add_Click({
    $window.WindowState = [System.Windows.WindowState]::Minimized
})

$btnWindowMaximize.Add_Click({
    if ($window.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $window.WindowState = [System.Windows.WindowState]::Normal
    } else {
        $window.WindowState = [System.Windows.WindowState]::Maximized
    }
    Update-MaximizeButtonState -Window $window -Button $btnWindowMaximize
})

$btnWindowClose.Add_Click({
    $window.Close()
})

$window.Add_StateChanged({
    Update-WindowBoundsForTaskbar -Window $window
    if ($window.WindowState -eq [System.Windows.WindowState]::Minimized) {
        return
    }

    Update-ResponsiveLayout -Window $window
    Update-MaximizeButtonState -Window $window -Button $btnWindowMaximize
})

$window.Add_SourceInitialized({
    Update-WindowBoundsForTaskbar -Window $window
    $window.Dispatcher.BeginInvoke(
        [Action]{
            if ($window.WindowState -ne [System.Windows.WindowState]::Maximized) {
                $window.WindowState = [System.Windows.WindowState]::Maximized
            }
            Update-ResponsiveLayout -Window $window
            Update-MaximizeButtonState -Window $window -Button $btnWindowMaximize
        },
        [Windows.Threading.DispatcherPriority]::Loaded
    ) | Out-Null
})

$window.Add_SizeChanged({
    Update-ResponsiveLayout -Window $window
})

$window.Add_Activated({
    Restore-SearchableComboState -Window $window
})

$window.Add_Deactivated({
    foreach ($comboBox in @(
        $cmbCatalogSegment,
        $cmbCatalogCompany,
        $cmbAddCity,
        $cmbAddSegment,
        $cmbNewSegmentCity,
        $cmbEditCompanyCity,
        $cmbEditCompanySegment,
        $cmbEditCompany,
        $cmbEditSegmentCity,
        $cmbEditSegment
    )) {
        if ($comboBox -and $comboBox.IsDropDownOpen) {
            Save-SearchableComboState -ComboBox $comboBox
            break
        }
    }
})

$btnLoadCatalog.Add_Click({
    try {
        $txtStatus.Text = 'Carregando a base atual para pesquisa.'
        $txtStatus.Foreground = '#256B47'
        Load-Catalog
        $txtStatus.Text = 'Base atual carregada para pesquisa e exclusão.'
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao carregar a base atual.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$btnBrowseYearFolder.Add_Click({
    $selected = Show-FolderPicker -Description 'Selecione a raiz onde ficam as pastas do guia'
    if ($selected) {
        $txtYearFolder.Text = $selected
    }
})

$btnBrowseGuideFolderRoot.Add_Click({
    $selected = Show-FolderPicker -Description 'Selecione a raiz onde a pasta DD.MM será criada'
    if ($selected) {
        $txtGuideFolderRoot.Text = $selected
    }
})

$txtYearFolder.Add_TextChanged({
    if ($script:IsSyncingGuideRootText) {
        return
    }

    $script:IsSyncingGuideRootText = $true
    try {
        if ($txtGuideFolderRoot.Text -ne $txtYearFolder.Text) {
            $txtGuideFolderRoot.Text = $txtYearFolder.Text
        }
        Update-GuideFolderPreview
    } finally {
        $script:IsSyncingGuideRootText = $false
    }

    Save-DraftStateFromUi
})

$txtGuideFolderRoot.Add_TextChanged({
    if ($script:IsSyncingGuideRootText) {
        return
    }

    $script:IsSyncingGuideRootText = $true
    try {
        if ($txtYearFolder.Text -ne $txtGuideFolderRoot.Text) {
            $txtYearFolder.Text = $txtGuideFolderRoot.Text
        }
        Update-GuideFolderPreview
    } finally {
        $script:IsSyncingGuideRootText = $false
    }

    Save-DraftStateFromUi
})

$txtReleaseDate.Add_TextChanged({
    Update-GuideFolderPreview
    Save-DraftStateFromUi
})

foreach ($textControl in @(
    $txtPabxReference,
    $txtCartaoReference,
    $txtAddCompany,
    $txtAddDiscount,
    $txtAddAddress,
    $txtAddContact,
    $txtNewSegmentName,
    $txtEditCompanyName,
    $txtEditCompanyDiscount,
    $txtEditCompanyAddress,
    $txtEditCompanyContact,
    $txtEditSegmentName
)) {
    if ($null -eq $textControl) {
        continue
    }

    $textControl.Add_TextChanged({
        Save-DraftStateFromUi
    }.GetNewClosure())
}

$cmbCatalogSegment.Add_DropDownOpened({
    try {
        if ($null -eq $cmbCatalogSegment.ItemsSource) {
            Refresh-CatalogSegmentOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbCatalogSegment -FilterText $cmbCatalogSegment.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de segmentos.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbCatalogCompany.Add_DropDownOpened({
    try {
        if ($null -eq $cmbCatalogCompany.ItemsSource) {
            Refresh-CatalogCompanyOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbCatalogCompany -FilterText $cmbCatalogCompany.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de parceiros.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbAddCity.Add_SelectionChanged({
    Refresh-AddSegmentOptions
    Save-DraftStateFromUi
})

$cmbAddCity.Add_DropDownOpened({
    try {
        if ($null -eq $cmbAddCity.ItemsSource) {
            Refresh-AddCityOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbAddCity -FilterText $cmbAddCity.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de cidades.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbAddCity.Add_LostKeyboardFocus({
    Refresh-AddSegmentOptions
    Save-DraftStateFromUi
})

$cmbAddSegment.Add_SelectionChanged({
    Save-DraftStateFromUi
})

$cmbAddSegment.Add_DropDownOpened({
    try {
        Refresh-AddSegmentOptions
        Update-SearchableComboSelection -ComboBox $cmbAddSegment -FilterText $cmbAddSegment.Text
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de segmentos da inclusão.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbNewSegmentCity.Add_SelectionChanged({
    Save-DraftStateFromUi
})

$cmbNewSegmentCity.Add_DropDownOpened({
    try {
        if ($null -eq $cmbNewSegmentCity.ItemsSource) {
            Refresh-NewSegmentCityOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbNewSegmentCity -FilterText $cmbNewSegmentCity.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de cidades do novo segmento.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbEditCompanyCity.Add_SelectionChanged({
    Refresh-EditCompanySegmentOptions
    Refresh-EditCompanyOptions
    Clear-EditCompanySelectionAndFields
    Save-DraftStateFromUi
})

$cmbEditCompanyCity.Add_DropDownOpened({
    try {
        if ($null -eq $cmbEditCompanyCity.ItemsSource) {
            Refresh-EditCompanyCityOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbEditCompanyCity -FilterText $cmbEditCompanyCity.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de cidades da alteração de parceiro.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbEditCompanySegment.Add_SelectionChanged({
    Refresh-EditCompanyOptions
    Clear-EditCompanySelectionAndFields
    Save-DraftStateFromUi
})

$cmbEditCompanySegment.Add_DropDownOpened({
    try {
        Refresh-EditCompanySegmentOptions
        Update-SearchableComboSelection -ComboBox $cmbEditCompanySegment -FilterText $cmbEditCompanySegment.Text
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de segmentos da alteração de parceiro.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbEditCompany.Add_SelectionChanged({
    Load-SelectedCompanyForEdit
    Save-DraftStateFromUi
})

$cmbEditCompany.Add_DropDownOpened({
    try {
        Refresh-EditCompanyOptions
        Update-SearchableComboSelection -ComboBox $cmbEditCompany -FilterText $cmbEditCompany.Text
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de parceiros para alteração.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbEditSegmentCity.Add_SelectionChanged({
    Refresh-EditSegmentOptions
    Clear-EditSegmentSelectionAndFields
    Save-DraftStateFromUi
})

$cmbEditSegmentCity.Add_DropDownOpened({
    try {
        if ($null -eq $cmbEditSegmentCity.ItemsSource) {
            Refresh-EditSegmentCityOptions
        } else {
            Update-SearchableComboSelection -ComboBox $cmbEditSegmentCity -FilterText $cmbEditSegmentCity.Text
        }
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de cidades da alteração de segmento.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$cmbEditSegment.Add_SelectionChanged({
    Load-SelectedSegmentForEdit
    Save-DraftStateFromUi
})

$cmbEditSegment.Add_DropDownOpened({
    try {
        Refresh-EditSegmentOptions
        Update-SearchableComboSelection -ComboBox $cmbEditSegment -FilterText $cmbEditSegment.Text
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao abrir a lista de segmentos para alteração.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$btnAddPendingSegment.Add_Click({
    try {
        Add-PendingSegmentAddition
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao adicionar novo segmento.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$btnAddPendingCompanyUpdate.Add_Click({
    try {
        Add-PendingCompanyAlteration
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao adicionar alteração do parceiro.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$btnAddPendingSegmentUpdate.Add_Click({
    try {
        Add-PendingSegmentAlteration
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Text = 'Falha ao adicionar alteração do segmento.'
        $txtStatus.Foreground = '#FCA5A5'
    }
})

$btnMarkSegmentExclusion.Add_Click({
    Add-SelectedSegmentExclusion
})

$btnMarkCompanyExclusion.Add_Click({
    Add-SelectedCompanyExclusion
})

$btnRemoveSegmentExclusion.Add_Click({
    Remove-SelectedPendingItem -List $state.PendingSegmentExclusions -ListControl $lstPendingSegmentExclusions
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$btnRemoveCompanyExclusion.Add_Click({
    Remove-SelectedPendingItem -List $state.PendingCompanyExclusions -ListControl $lstPendingCompanyExclusions
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$lstPendingSegmentExclusions.Add_MouseDoubleClick({
    Remove-SelectedPendingItem -List $state.PendingSegmentExclusions -ListControl $lstPendingSegmentExclusions
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$lstPendingCompanyExclusions.Add_MouseDoubleClick({
    Remove-SelectedPendingItem -List $state.PendingCompanyExclusions -ListControl $lstPendingCompanyExclusions
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$btnAddPendingInclusion.Add_Click({
    try {
        Add-PendingAddition
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
    }
})

$lstPendingAdditions.Add_MouseDoubleClick({
    Remove-SelectedPendingItem -List $state.PendingAdditions -ListControl $lstPendingAdditions
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$lstPendingAlterations.Add_MouseDoubleClick({
    Remove-SelectedPendingItem -List $state.PendingAdditions -ListControl $lstPendingAlterations
    Refresh-PendingViews
    Save-DraftStateFromUi
})

$btnBrowsePabxReference.Add_Click({
    $selected = Show-OpenFilePicker -Title 'Selecione o modelo Word do alterado' -Filter 'Word|*.docx'
    if ($selected) {
        $txtPabxReference.Text = $selected
    }
})

$btnBrowseCartaoReference.Add_Click({
    $selected = Show-FolderPicker -Description 'Selecione a pasta Capas e Contracapa'
    if ($selected) {
        $txtCartaoReference.Text = $selected
    }
})

$btnCreateGuideFolder.Add_Click({
    try {
        if (-not (Test-Path -LiteralPath $txtGuideFolderRoot.Text)) {
            throw 'A raiz das pastas do guia não foi encontrada.'
        }

        $guideDate = Get-ReleaseDateValue
        $txtStatus.Foreground = '#256B47'
        $txtStatus.Text = 'Criando a pasta do guia.'

        $folderOutput = & (Join-Path $scriptsRoot 'New-GuiaReleaseFolder.ps1') `
            -ReleaseDate $guideDate `
            -YearFolderPath $txtGuideFolderRoot.Text

        $createdFolder = $null
        foreach ($line in $folderOutput) {
            if ($line -like 'TARGET_FOLDER=*') {
                $createdFolder = $line.Substring('TARGET_FOLDER='.Length)
                break
            }
        }

        if (-not $createdFolder) {
            throw 'Não foi possível identificar a pasta criada do guia.'
        }

        $state.ReleaseFolder = $createdFolder
        $btnOpenFolder.IsEnabled = (Test-Path -LiteralPath $createdFolder)
        Update-GuideFolderPreview
        $txtStatus.Foreground = '#9AE6B4'
        $txtStatus.Text = "Pasta do guia criada ou atualizada em: $createdFolder"
    } catch {
        [System.Windows.MessageBox]::Show((Get-FriendlyErrorMessage $_.Exception.Message), 'Guia Pax Rio Verde')
        $txtStatus.Foreground = '#FCA5A5'
        $txtStatus.Text = 'Falha ao criar a pasta do guia.'
    }
})

$btnOpenFolder.Add_Click({
    if ($state.ReleaseFolder -and (Test-Path -LiteralPath $state.ReleaseFolder)) {
        Start-Process explorer.exe -ArgumentList @($state.ReleaseFolder)
    }
})

function Reset-StepStates {
    foreach ($step in $stepMap.Keys) {
        Set-StepState -StepMap $stepMap -StepName $step -State 'waiting'
    }
}

function Save-CurrentSettings {
    param([bool]$SaveDraft = $true)

    $current = @{
        release_date      = $txtReleaseDate.Text
        year_folder       = $txtYearFolder.Text
        pabx_reference    = $txtPabxReference.Text
        cartao_reference  = $txtCartaoReference.Text
    }

    Save-Settings -Settings $current
    if ($SaveDraft) {
        Save-DraftStateFromUi
    }
}

function Update-LogView {
    $parts = [System.Collections.Generic.List[string]]::new()

    if ($state.StdOutPath -and (Test-Path -LiteralPath $state.StdOutPath)) {
        try {
            $parts.Add((Get-Content -LiteralPath $state.StdOutPath -Raw))
        } catch {
        }
    }

    if ($state.StdErrPath -and (Test-Path -LiteralPath $state.StdErrPath)) {
        try {
            $stderrContent = Get-Content -LiteralPath $state.StdErrPath -Raw
            if ($stderrContent) {
                $parts.Add($stderrContent)
            }
        } catch {
        }
    }

    $combined = ($parts -join [Environment]::NewLine).Trim()
    if ($combined -eq $state.LastLog) {
        return
    }

    $state.LastLog = $combined
    $txtLog.Text = $combined
    $txtLog.ScrollToEnd()

    foreach ($line in ($combined -split "`r?`n")) {
        if ($line -like 'STEP=*') {
            $stepName = $line.Substring(5)
            if ($state.CurrentStep -and $state.CurrentStep -ne $stepName -and $state.CurrentStep -ne 'concluido') {
                Set-StepState -StepMap $stepMap -StepName $state.CurrentStep -State 'done'
            }

            if ($stepName -eq 'concluido') {
                foreach ($step in $stepMap.Keys) {
                    Set-StepState -StepMap $stepMap -StepName $step -State 'done'
                }
            } else {
                Set-StepState -StepMap $stepMap -StepName $stepName -State 'running'
            }

            $state.CurrentStep = $stepName
        }

        if ($line -like 'RELEASE_FOLDER=*') {
            $state.ReleaseFolder = $line.Substring('RELEASE_FOLDER='.Length)
        }
    }
}

function Finish-Execution {
    Update-LogView

    if ($state.Timer) {
        $state.Timer.Stop()
    }

    $state.LastExitCode = $state.Process.ExitCode

    $btnRun.IsEnabled = $true
    $btnOpenFolder.IsEnabled = $false

    if ($state.Process.ExitCode -eq 0) {
        if ($state.CurrentStep -and $state.CurrentStep -ne 'concluido') {
            Set-StepState -StepMap $stepMap -StepName $state.CurrentStep -State 'done'
        }

        $txtStatus.Text = 'Processo concluído com sucesso.'
        $txtStatus.Foreground = '#9AE6B4'
        if ($state.ReleaseFolder -and (Test-Path -LiteralPath $state.ReleaseFolder)) {
            $btnOpenFolder.IsEnabled = $true
        }

        Clear-PendingWorkflowDraft
    } else {
        if ($state.CurrentStep) {
            Set-StepState -StepMap $stepMap -StepName $state.CurrentStep -State 'error'
        }
        $txtStatus.Text = "Processo encerrado com erro. Codigo: $($state.Process.ExitCode)"
        $txtStatus.Foreground = '#FCA5A5'
    }

    if ($state.Process.ExitCode -eq 0) {
        Save-CurrentSettings -SaveDraft $false
        Clear-DraftState
    } else {
        Save-CurrentSettings
    }
}

$btnRun.Add_Click({
    if ($state.Process -and -not $state.Process.HasExited) {
        return
    }

    $resumeStartAt = $null
    $resumeReleaseFolder = $null
    if (
        $state.LastExitCode -ne $null -and
        $state.LastExitCode -ne 0 -and
        $state.CurrentStep -and
        $state.CurrentStep -ne 'criar-pasta' -and
        $state.CurrentStep -ne 'concluido' -and
        $state.ReleaseFolder -and
        (Test-Path -LiteralPath $state.ReleaseFolder)
    ) {
        $message = "O último processo falhou em '$($state.CurrentStep)'. Deseja retomar da etapa onde parou usando a pasta já criada?`n`n$($state.ReleaseFolder)"
        $choice = [System.Windows.MessageBox]::Show($message, 'Guia Pax Rio Verde', [System.Windows.MessageBoxButton]::YesNoCancel, [System.Windows.MessageBoxImage]::Question)
        if ($choice -eq [System.Windows.MessageBoxResult]::Cancel) {
            return
        }

        if ($choice -eq [System.Windows.MessageBoxResult]::Yes) {
            $resumeStartAt = $state.CurrentStep
            $resumeReleaseFolder = $state.ReleaseFolder
        }
    }

    $txtStatus.Foreground = '#9AE6B4'
    $txtStatus.Text = 'Validando os dados de entrada.'
    $txtLog.Text = ''
    $state.LastLog = ''
    $state.ReleaseFolder = $null
    $state.CurrentStep = $null
    $btnOpenFolder.IsEnabled = $false
    Reset-StepStates

    if (-not (Test-Path -LiteralPath $workflowPath)) {
        [System.Windows.MessageBox]::Show('Fluxo principal não encontrado.', 'Guia Pax Rio Verde')
        return
    }

    if (($state.PendingAdditions.Count + $state.PendingCompanyExclusions.Count + $state.PendingSegmentExclusions.Count) -eq 0) {
        [System.Windows.MessageBox]::Show('Não há inclusões ou exclusões pendentes para processar.', 'Guia Pax Rio Verde')
        return
    }

    if (-not (Test-Path -LiteralPath $txtYearFolder.Text)) {
        [System.Windows.MessageBox]::Show('Informe uma raiz válida para as pastas do guia.', 'Guia Pax Rio Verde')
        return
    }

    try {
        $releaseDate = [datetime]::ParseExact(
            $txtReleaseDate.Text,
            'yyyy-MM-dd',
            [Globalization.CultureInfo]::InvariantCulture
        )
    } catch {
        [System.Windows.MessageBox]::Show('A data do guia deve estar no formato yyyy-MM-dd.', 'Guia Pax Rio Verde')
        return
    }

    if ($txtPabxReference.Text -and -not (Test-Path -LiteralPath $txtPabxReference.Text)) {
        [System.Windows.MessageBox]::Show("Modelo Word não encontrado: $($txtPabxReference.Text)", 'Guia Pax Rio Verde')
        return
    }

    if ($txtCartaoReference.Text -and -not (Test-Path -LiteralPath $txtCartaoReference.Text)) {
        [System.Windows.MessageBox]::Show("Pasta Capas e Contracapa não encontrada: $($txtCartaoReference.Text)", 'Guia Pax Rio Verde')
        return
    }

    $state.RunFolder = Join-Path $env:TEMP ("GuiaPaxRioVerde-" + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $state.RunFolder)
    $state.StdOutPath = Join-Path $state.RunFolder 'stdout.log'
    $state.StdErrPath = Join-Path $state.RunFolder 'stderr.log'
    $operationsFilePath = Join-Path $state.RunFolder 'operacoes-app.txt'

    try {
        Build-OperationsFile -Path $operationsFilePath
    } catch {
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Guia Pax Rio Verde')
        return
    }

    Save-DraftStateFromUi

    $argumentList = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', $workflowPath,
        '-WordFilePath', $operationsFilePath,
        '-ReleaseDate', $releaseDate.ToString('yyyy-MM-dd'),
        '-YearFolderPath', $txtYearFolder.Text
    )

    if ($resumeStartAt) {
        $argumentList += @('-StartAt', $resumeStartAt, '-ReleaseFolderPath', $resumeReleaseFolder)
    }

    if ($txtPabxReference.Text) {
        $argumentList += @('-AlteracaoTemplatePath', $txtPabxReference.Text)
    }

    if ($txtCartaoReference.Text) {
        $argumentList += @('-CoverFolderPath', $txtCartaoReference.Text)
    }

    $txtStatus.Text = 'Atualizando guia com as alterações montadas no app.'
    $btnRun.IsEnabled = $false
    $argumentString = Join-ProcessArguments -Arguments $argumentList

    try {
        $state.Process = Start-Process -FilePath 'powershell.exe' `
            -ArgumentList $argumentString `
            -WindowStyle Hidden `
            -RedirectStandardOutput $state.StdOutPath `
            -RedirectStandardError $state.StdErrPath `
            -PassThru
    } catch {
        $btnRun.IsEnabled = $true
        [System.Windows.MessageBox]::Show($_.Exception.Message, 'Guia Pax Rio Verde')
        return
    }

    $state.Timer = New-Object Windows.Threading.DispatcherTimer
    $state.Timer.Interval = [TimeSpan]::FromMilliseconds(700)
    $state.Timer.Add_Tick({
        Update-LogView
        if ($state.Process.HasExited) {
            Finish-Execution
        }
    })
    $state.Timer.Start()
})

$window.Add_Closing({
    Save-CurrentSettings
})

Reset-StepStates
Refresh-PendingViews
Refresh-CatalogViews
Refresh-AddCityOptions
Refresh-AddSegmentOptions
Refresh-NewSegmentCityOptions
Refresh-EditCompanyCityOptions
Refresh-EditCompanySegmentOptions
Refresh-EditCompanyOptions
Refresh-EditSegmentCityOptions
Refresh-EditSegmentOptions
[void]$window.ShowDialog()
