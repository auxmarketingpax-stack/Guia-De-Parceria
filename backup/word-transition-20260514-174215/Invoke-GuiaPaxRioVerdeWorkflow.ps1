param(
    [Parameter(Mandatory = $true)]
    [string]$WordFilePath,
    [datetime]$ReleaseDate = (Get-Date),
    [string]$YearFolderPath,
    [string]$PabxReferenceDocumentPath,
    [string]$CartaoReferenceDocumentPath,
    [ValidateSet('criar-pasta', 'importar-word', 'formatar', 'ajustar-capacidade', 'gerar-pabx', 'gerar-cartao', 'exportar-pdf')]
    [string]$StartAt = 'criar-pasta',
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Write-Step {
    param([string]$Name)
    Write-Output "STEP=$Name"
}

function Get-ReleaseDocumentPath {
    param(
        [string]$ReleaseFolderPath,
        [string]$Pattern,
        [string]$Label
    )

    $file = Get-ChildItem -LiteralPath $ReleaseFolderPath -File | Where-Object { $_.Name -like $Pattern } | Select-Object -First 1
    if ($null -eq $file) {
        throw "$Label not found in release folder: $ReleaseFolderPath"
    }

    return $file.FullName
}

function Test-ShouldRunStep {
    param(
        [string]$StepName,
        [string]$StartAtStep
    )

    $stepOrder = @(
        'criar-pasta',
        'importar-word',
        'formatar',
        'ajustar-capacidade',
        'gerar-pabx',
        'gerar-cartao',
        'exportar-pdf'
    )

    return ($stepOrder.IndexOf($StepName) -ge $stepOrder.IndexOf($StartAtStep))
}

$WordFilePath = Resolve-ExistingPathSafe $WordFilePath
$startFromExistingFolder = $StartAt -ne 'criar-pasta'

$releaseFolder = $null

if ($startFromExistingFolder) {
    if ($ReleaseFolderPath) {
        $releaseFolder = Resolve-ExistingPathSafe $ReleaseFolderPath
    } else {
        if (-not $YearFolderPath) {
            $YearFolderPath = Get-DefaultYearFolderPath
        }

        $YearFolderPath = Resolve-ExistingPathSafe $YearFolderPath
        $releaseFolder = Resolve-ExistingPathSafe (Join-Path $YearFolderPath (Get-DateFolderName -Date $ReleaseDate))
    }

    Write-Output "RESUME_START_AT=$StartAt"
    Write-Output "RELEASE_FOLDER=$releaseFolder"
} else {
    Write-Step 'criar-pasta'
    $folderOutput = & "$PSScriptRoot\New-GuiaReleaseFolder.ps1" -ReleaseDate $ReleaseDate -YearFolderPath $YearFolderPath -ChangesFilePath $WordFilePath
    foreach ($line in $folderOutput) {
        Write-Output $line
        if ($line -like 'TARGET_FOLDER=*') {
            $releaseFolder = $line.Substring('TARGET_FOLDER='.Length)
        }
    }

    if (-not $releaseFolder) {
        throw 'Could not determine the target release folder.'
    }

    Write-Output "RELEASE_FOLDER=$releaseFolder"
}

$alteracaoPath = Get-ReleaseDocumentPath -ReleaseFolderPath $releaseFolder -Pattern 'Guia Para Altera*o -*.indd' -Label 'Guia Para Alteracao'
$pabxPath = Get-ReleaseDocumentPath -ReleaseFolderPath $releaseFolder -Pattern 'Guia Completo PABX -*.indd' -Label 'Guia Completo PABX'
$cartaoPath = Get-ReleaseDocumentPath -ReleaseFolderPath $releaseFolder -Pattern 'Guia Completo Cart*o Digital com Capa -*.indd' -Label 'Guia Completo Cartao Digital com Capa'

if (Test-ShouldRunStep -StepName 'importar-word' -StartAtStep $StartAt) {
    Write-Step 'importar-word'
    & "$PSScriptRoot\Guia.WordImport.ps1" -DocumentPath $alteracaoPath -WordFilePath $WordFilePath | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'formatar' -StartAtStep $StartAt) {
    Write-Step 'formatar'
    & "$PSScriptRoot\Format-GuiaParceria.ps1" -DocumentPath $alteracaoPath -Save | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'ajustar-capacidade' -StartAtStep $StartAt) {
    Write-Step 'ajustar-capacidade'
    & "$PSScriptRoot\Ensure-GuiaStoryCapacity.ps1" -DocumentPath $alteracaoPath | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'gerar-pabx' -StartAtStep $StartAt) {
    & "$PSScriptRoot\Sync-GuiaFonts.ps1" -DocumentPath $alteracaoPath -YearFolderPath $YearFolderPath | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'gerar-pabx' -StartAtStep $StartAt) {
    Write-Step 'gerar-pabx'
    if ($PabxReferenceDocumentPath) {
        & "$PSScriptRoot\Build-GuiaPABX.ps1" -SourceDocumentPath $alteracaoPath -TargetDocumentPath $pabxPath -ReferenceDocumentPath $PabxReferenceDocumentPath | ForEach-Object { Write-Output $_ }
    } else {
        & "$PSScriptRoot\Build-GuiaPABX.ps1" -SourceDocumentPath $alteracaoPath -TargetDocumentPath $pabxPath | ForEach-Object { Write-Output $_ }
    }
}

if (Test-ShouldRunStep -StepName 'gerar-cartao' -StartAtStep $StartAt) {
    Write-Step 'gerar-cartao'
    if ($CartaoReferenceDocumentPath) {
        & "$PSScriptRoot\Build-GuiaCartaoDigital.ps1" -SourceDocumentPath $alteracaoPath -TargetDocumentPath $cartaoPath -ReferenceDocumentPath $CartaoReferenceDocumentPath | ForEach-Object { Write-Output $_ }
    } else {
        & "$PSScriptRoot\Build-GuiaCartaoDigital.ps1" -SourceDocumentPath $alteracaoPath -TargetDocumentPath $cartaoPath | ForEach-Object { Write-Output $_ }
    }

    & "$PSScriptRoot\Update-GuiaOpening.ps1" -DocumentPath $cartaoPath -ReleaseDate $ReleaseDate -Save | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'exportar-pdf' -StartAtStep $StartAt) {
    Write-Step 'exportar-pdf'
    & "$PSScriptRoot\Export-GuiaPdfs.ps1" -ReleaseFolderPath $releaseFolder | ForEach-Object { Write-Output $_ }
}

Write-Step 'concluido'
Write-Output "RELEASE_FOLDER=$releaseFolder"
Write-Output "ALTERACAO_DOCUMENT=$alteracaoPath"
Write-Output "PABX_DOCUMENT=$pabxPath"
Write-Output "CARTAO_DOCUMENT=$cartaoPath"
