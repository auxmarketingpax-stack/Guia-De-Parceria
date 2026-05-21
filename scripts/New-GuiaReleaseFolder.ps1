param(
    [datetime]$ReleaseDate = (Get-Date),
    [string]$YearFolderPath,
    [string]$ChangesFilePath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Get-AlteracaoLabel {
    return ('Altera' + [char]0x00E7 + [char]0x00E3 + 'o')
}

function Get-CartaoLabel {
    return ('Cart' + [char]0x00E3 + 'o')
}

function Get-AlteracaoFileName {
    param([string]$DateStamp, [string]$Extension)
    return ("Guia Para {0} - {1}{2}" -f (Get-AlteracaoLabel), $DateStamp, $Extension)
}

function Get-CartaoDigitalFileName {
    param([string]$DateStamp, [string]$Extension)
    return ("Guia Completo {0} Digital com Capa - {1}{2}" -f (Get-CartaoLabel), $DateStamp, $Extension)
}

function Normalize-ReleaseFileName {
    param([string]$Name)

    if (-not $Name) {
        return $Name
    }

    $extension = [IO.Path]::GetExtension($Name)
    $dateStamp = Get-DateStampFromName -Name $Name
    if (-not $dateStamp) {
        return $Name
    }

    if ($Name -like 'Guia Para Altera*o -*') {
        return (Get-AlteracaoFileName -DateStamp $dateStamp -Extension $extension)
    }

    if ($Name -like 'Guia Completo Cart*o Digital com Capa -*') {
        return (Get-CartaoDigitalFileName -DateStamp $dateStamp -Extension $extension)
    }

    return $Name
}

if (-not $YearFolderPath) {
    $YearFolderPath = Get-DefaultYearFolderPath
}

$YearFolderPath = Resolve-ExistingPathSafe $YearFolderPath

$newFolderName = Get-DateFolderName -Date $ReleaseDate
$newDateStamp = Get-DateStamp -Date $ReleaseDate
$targetFolder = Join-Path $YearFolderPath $newFolderName

if (-not (Test-Path -LiteralPath $YearFolderPath)) {
    throw "Year folder not found: $YearFolderPath"
}

$sourceFolder = Get-LatestReleaseFolderBeforeDate -YearFolderPath $YearFolderPath -ReleaseDate $ReleaseDate
$allowedExtensions = @('.docx', '.pdf')

if (-not (Test-Path -LiteralPath $targetFolder)) {
    [void](New-Item -ItemType Directory -Path $targetFolder)
}

$oldDateStamp = $null
$sourceFiles = @(
    Get-ChildItem -LiteralPath $sourceFolder.FullName -File |
    Where-Object { $allowedExtensions -contains $_.Extension.ToLowerInvariant() }
)
foreach ($file in $sourceFiles) {
    $detectedDate = Get-DateStampFromName -Name $file.Name
    if ($detectedDate) {
        $oldDateStamp = $detectedDate
        break
    }
}

foreach ($file in $sourceFiles) {
    $targetName = Normalize-ReleaseFileName -Name $file.Name
    if ($oldDateStamp) {
        $targetName = $targetName.Replace($oldDateStamp, $newDateStamp)
    }

    Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $targetFolder $targetName) -Force
}

if ($ChangesFilePath) {
    $ChangesFilePath = Resolve-ExistingPathSafe $ChangesFilePath
    if (-not (Test-Path -LiteralPath $ChangesFilePath)) {
        throw "Changes file not found: $ChangesFilePath"
    }

    Copy-Item -LiteralPath $ChangesFilePath -Destination (Join-Path $targetFolder ([IO.Path]::GetFileName($ChangesFilePath))) -Force
}

Write-Output "SOURCE_FOLDER=$($sourceFolder.FullName)"
Write-Output "TARGET_FOLDER=$targetFolder"
