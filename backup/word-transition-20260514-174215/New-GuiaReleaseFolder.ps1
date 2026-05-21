param(
    [datetime]$ReleaseDate = (Get-Date),
    [string]$YearFolderPath,
    [string]$ChangesFilePath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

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

if (-not (Test-Path -LiteralPath $targetFolder)) {
    [void](New-Item -ItemType Directory -Path $targetFolder)
}

$oldDateStamp = $null
$sourceFiles = Get-ChildItem -LiteralPath $sourceFolder.FullName -File
foreach ($file in $sourceFiles) {
    $detectedDate = Get-DateStampFromName -Name $file.Name
    if ($detectedDate) {
        $oldDateStamp = $detectedDate
        break
    }
}

foreach ($file in $sourceFiles) {
    $targetName = $file.Name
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
