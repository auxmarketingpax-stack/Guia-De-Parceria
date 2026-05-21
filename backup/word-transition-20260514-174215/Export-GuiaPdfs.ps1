param(
    [Parameter(Mandatory = $true)]
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$ReleaseFolderPath = Resolve-ExistingPathSafe $ReleaseFolderPath

if (-not (Test-Path -LiteralPath $ReleaseFolderPath)) {
    throw "Release folder not found: $ReleaseFolderPath"
}

$files = Get-ChildItem -LiteralPath $ReleaseFolderPath -File -Filter '*.indd'
if (-not $files) {
    throw "No InDesign files were found in: $ReleaseFolderPath"
}

$app = Get-InDesignApp
$preset = Get-PdfPreset -App $app

foreach ($file in $files) {
    $document = Open-InDesignDocument -App $app -Path $file.FullName
    try {
        $pdfPath = [IO.Path]::ChangeExtension($file.FullName, '.pdf')
        [void]$document.Export(1952403524, $pdfPath, $false, $preset)
        [void]$document.Save()
        Write-Output "EXPORTED=$pdfPath"
    } finally {
        Close-InDesignDocumentNoSave -Document $document
    }
}
