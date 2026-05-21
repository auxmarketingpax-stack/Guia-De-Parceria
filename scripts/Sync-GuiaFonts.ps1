param(
    [Parameter(Mandatory = $true)]
    [string]$DocumentPath,
    [string]$YearFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Normalize-FontKey {
    param([string]$Text)

    if ($null -eq $Text) {
        return ''
    }

    $value = [string]$Text
    $value = $value.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder

    foreach ($char in $value.ToCharArray()) {
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($char)
        if ($category -eq [Globalization.UnicodeCategory]::NonSpacingMark) {
            continue
        }

        if ([char]::IsLetterOrDigit($char)) {
            [void]$builder.Append([char]::ToLowerInvariant($char))
            continue
        }

        if ([char]::IsWhiteSpace($char) -or $char -in '-', '_', '.', '(', ')') {
            [void]$builder.Append(' ')
        }
    }

    return (($builder.ToString() -replace '\s+', ' ').Trim())
}

function Get-FontRegistryEntries {
    $items = New-Object System.Collections.Generic.List[object]
    $registryPaths = @(
        'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts',
        'HKCU:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'
    )

    foreach ($registryPath in $registryPaths) {
        if (-not (Test-Path -LiteralPath $registryPath)) {
            continue
        }

        $properties = Get-ItemProperty -LiteralPath $registryPath
        foreach ($property in $properties.PSObject.Properties) {
            if ($property.Name -in @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')) {
                continue
            }

            $rawPath = [string]$property.Value
            if (-not $rawPath) {
                continue
            }

            $resolvedPath = $rawPath
            if (-not [IO.Path]::IsPathRooted($resolvedPath)) {
                $resolvedPath = Join-Path $env:WINDIR ("Fonts\" + $resolvedPath)
            }

            if (-not (Test-Path -LiteralPath $resolvedPath)) {
                continue
            }

            $displayName = ([string]$property.Name -replace '\s*\(.*?\)\s*$', '').Trim()
            $items.Add([pscustomobject]@{
                DisplayName = $displayName
                DisplayKey  = Normalize-FontKey $displayName
                FilePath    = $resolvedPath
            })
        }
    }

    return $items
}

function Get-DocumentFonts {
    param($Document)

    $fonts = New-Object System.Collections.Generic.List[object]
    $seen = @{}

    for ($i = 1; $i -le $Document.Fonts.Count; $i++) {
        $font = $Document.Fonts.Item($i)

        $candidates = New-Object System.Collections.Generic.List[string]
        foreach ($propertyName in @('FullName', 'Name', 'FontFamily', 'Family', 'PostscriptName')) {
            try {
                $value = [string]$font.$propertyName
                if ($value) {
                    $candidates.Add($value)
                }
            } catch {
            }
        }

        try {
            $family = [string]$font.FontFamily
            $style = [string]$font.FontStyleName
            if ($family -and $style) {
                $candidates.Add("$family $style")
            }
        } catch {
        }

        $normalizedCandidates = @(
            $candidates |
            Where-Object { $_ } |
            ForEach-Object { Normalize-FontKey $_ } |
            Where-Object { $_ } |
            Select-Object -Unique
        )

        if ($normalizedCandidates.Count -eq 0) {
            continue
        }

        $seenKey = $normalizedCandidates[0]
        if ($seen.ContainsKey($seenKey)) {
            continue
        }

        $seen[$seenKey] = $true
        $fonts.Add([pscustomobject]@{
            DisplayName = $candidates[0]
            Keys        = $normalizedCandidates
        })
    }

    return $fonts
}

function Resolve-FontFile {
    param(
        $FontInfo,
        [System.Collections.Generic.List[object]]$RegistryEntries
    )

    foreach ($key in $FontInfo.Keys) {
        $exact = @($RegistryEntries | Where-Object { $_.DisplayKey -eq $key } | Select-Object -First 1)
        if ($exact.Count -gt 0) {
            return $exact[0]
        }
    }

    foreach ($key in $FontInfo.Keys) {
        $partial = @(
            $RegistryEntries |
            Where-Object { $_.DisplayKey.StartsWith($key) -or $key.StartsWith($_.DisplayKey) } |
            Select-Object -First 1
        )
        if ($partial.Count -gt 0) {
            return $partial[0]
        }
    }

    return $null
}

if (-not $YearFolderPath) {
    $YearFolderPath = Get-DefaultYearFolderPath
}

$YearFolderPath = Resolve-ExistingPathSafe $YearFolderPath
$DocumentPath = Resolve-ExistingPathSafe $DocumentPath
$fontsTargetPath = Join-Path $YearFolderPath 'fonts'

if (-not (Test-Path -LiteralPath $fontsTargetPath)) {
    [void](New-Item -ItemType Directory -Path $fontsTargetPath -Force)
}

$app = Get-InDesignApp
$document = $null
$openedHere = $false

try {
    $document = Open-InDesignDocument -App $app -Path $DocumentPath
    $openedHere = $true

    $registryEntries = Get-FontRegistryEntries
    $documentFonts = Get-DocumentFonts -Document $document
    $copiedFiles = @{}
    $copiedCount = 0
    $unresolvedCount = 0

    Write-Output "FONTS_TARGET=$fontsTargetPath"

    foreach ($fontInfo in $documentFonts) {
        $resolvedFont = Resolve-FontFile -FontInfo $fontInfo -RegistryEntries $registryEntries
        if ($null -eq $resolvedFont) {
            $unresolvedCount++
            Write-Output "FONT_UNRESOLVED=$($fontInfo.DisplayName)"
            continue
        }

        $destinationPath = Join-Path $fontsTargetPath ([IO.Path]::GetFileName($resolvedFont.FilePath))
        if (-not $copiedFiles.ContainsKey($destinationPath)) {
            Copy-Item -LiteralPath $resolvedFont.FilePath -Destination $destinationPath -Force
            $copiedFiles[$destinationPath] = $true
            $copiedCount++
        }

        Write-Output "FONT_OK=$($fontInfo.DisplayName)|$destinationPath"
    }

    Write-Output "FONT_FILES_COPIED=$copiedCount"
    Write-Output "FONT_ITEMS_UNRESOLVED=$unresolvedCount"
} finally {
    if ($openedHere) {
        Close-InDesignDocumentNoSave -Document $document
    }
}
