param(
    [Parameter(Mandatory = $true)]
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$ReleaseFolderPath = Resolve-ExistingPathSafe $ReleaseFolderPath

$files = Get-ChildItem -LiteralPath $ReleaseFolderPath -File
$alteracao = $files | Where-Object { $_.Name -like 'Guia Para Altera*o -*.indd' } | Select-Object -First 1
$pabx = $files | Where-Object { $_.Name -like 'Guia Completo PABX -*.indd' } | Select-Object -First 1
$cartao = $files | Where-Object { $_.Name -like 'Guia Completo Cart*o Digital com Capa -*.indd' } | Select-Object -First 1

if ($null -eq $alteracao) {
    throw 'Guia Para Alteracao not found in release folder.'
}
if ($null -eq $pabx) {
    throw 'Guia Completo PABX not found in release folder.'
}
if ($null -eq $cartao) {
    throw 'Guia Completo Cartao Digital com Capa not found in release folder.'
}

& "$PSScriptRoot\Build-GuiaPABX.ps1" -SourceDocumentPath $alteracao.FullName -TargetDocumentPath $pabx.FullName
& "$PSScriptRoot\Build-GuiaCartaoDigital.ps1" -SourceDocumentPath $alteracao.FullName -TargetDocumentPath $cartao.FullName
& "$PSScriptRoot\Export-GuiaPdfs.ps1" -ReleaseFolderPath $ReleaseFolderPath
