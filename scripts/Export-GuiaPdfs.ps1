param(
    [Parameter(Mandatory = $true)]
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'

function Get-ReleaseDocxPath {
    param(
        [string]$FolderPath,
        [string]$Pattern,
        [string]$Label
    )

    $file = Get-ChildItem -LiteralPath $FolderPath -File | Where-Object { $_.Name -like $Pattern } | Select-Object -First 1
    if ($null -eq $file) {
        throw "$Label Word file not found in release folder: $FolderPath"
    }

    return $file.FullName
}

$ReleaseFolderPath = (Resolve-Path -LiteralPath $ReleaseFolderPath -ErrorAction Stop).Path
if (-not (Test-Path -LiteralPath $ReleaseFolderPath)) {
    throw "Release folder not found: $ReleaseFolderPath"
}

$targets = @(
    Get-ReleaseDocxPath -FolderPath $ReleaseFolderPath -Pattern 'Guia Para Altera*o -*.docx' -Label 'Guia Para Alteracao'
    Get-ReleaseDocxPath -FolderPath $ReleaseFolderPath -Pattern 'Guia Completo PABX -*.docx' -Label 'Guia Completo PABX'
    Get-ReleaseDocxPath -FolderPath $ReleaseFolderPath -Pattern 'Guia Completo Cart*o Digital com Capa -*.docx' -Label 'Guia Completo Cartao Digital com Capa'
)

foreach ($path in $targets) {
    Write-Output "EXPORTING=$path"
    $pdfPath = [IO.Path]::ChangeExtension($path, '.pdf')
    if (Test-Path -LiteralPath $pdfPath) {
        Remove-Item -LiteralPath $pdfPath -Force
    }

    $word = $null
    $document = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $document = $word.Documents.Open($path, $false, $true)
        [void]$document.SaveAs([ref]$pdfPath, [ref]17)
        Write-Output "EXPORTED=$pdfPath"
    } finally {
        if ($null -ne $document) {
            try {
                [void]$document.Close($false)
            } catch {
            }
        }
        if ($null -ne $word) {
            try {
                [void]$word.Quit()
            } catch {
            }
        }
    }
}
