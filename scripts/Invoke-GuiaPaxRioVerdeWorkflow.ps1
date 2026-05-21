param(
    [Parameter(Mandatory = $true)]
    [string]$WordFilePath,
    [datetime]$ReleaseDate = (Get-Date),
    [string]$YearFolderPath,
    [Alias('PabxReferenceDocumentPath')]
    [string]$AlteracaoTemplatePath,
    [Alias('CartaoReferenceDocumentPath')]
    [string]$CoverFolderPath,
    [ValidateSet('criar-pasta', 'importar-word', 'formatar', 'gerar-pabx', 'gerar-cartao', 'exportar-pdf')]
    [string]$StartAt = 'criar-pasta',
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Write-Step {
    param([string]$Name)
    Write-Output "STEP=$Name"
}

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

function Normalize-ReleaseFolderFileNames {
    param([string]$FolderPath)

    foreach ($file in (Get-ChildItem -LiteralPath $FolderPath -File)) {
        $normalizedName = Normalize-ReleaseFileName -Name $file.Name
        if ($normalizedName -eq $file.Name) {
            continue
        }

        $normalizedPath = Join-Path $FolderPath $normalizedName
        if (Test-Path -LiteralPath $normalizedPath) {
            Remove-Item -LiteralPath $file.FullName -Force
            continue
        }

        Rename-Item -LiteralPath $file.FullName -NewName $normalizedName
    }
}

function Get-ReleaseDocumentPath {
    param(
        [string]$FolderPath,
        [string]$ExpectedFileName,
        [string]$Pattern,
        [string]$Label
    )

    if ($ExpectedFileName) {
        $expectedPath = Join-Path $FolderPath $ExpectedFileName
        if (Test-Path -LiteralPath $expectedPath) {
            return $expectedPath
        }
    }

    $file = Get-ChildItem -LiteralPath $FolderPath -File | Where-Object { $_.Name -like $Pattern } | Select-Object -First 1
    if ($null -eq $file) {
        throw "$Label not found in release folder: $FolderPath"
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
        'gerar-pabx',
        'gerar-cartao',
        'exportar-pdf'
    )

    return ($stepOrder.IndexOf($StepName) -ge $stepOrder.IndexOf($StartAtStep))
}

function Ensure-ReleaseWordDocumentFromTemplate {
    param(
        [string]$FolderPath,
        [string]$ExpectedFileName,
        [string]$TemplatePath
    )

    $targetPath = Join-Path $FolderPath $ExpectedFileName
    if (Test-Path -LiteralPath $targetPath) {
        return $targetPath
    }

    if (-not $TemplatePath) {
        return $null
    }

    $TemplatePath = Resolve-ExistingPathSafe $TemplatePath
    Copy-Item -LiteralPath $TemplatePath -Destination $targetPath -Force
    return $targetPath
}

function Invoke-PowershellScriptWithOutput {
    param(
        [string]$ScriptPath,
        [string[]]$Arguments
    )

    $command = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $ScriptPath) + @($Arguments)
    & powershell.exe @command | ForEach-Object { Write-Output $_ }
    if ($LASTEXITCODE -ne 0) {
        throw "Script failed: $ScriptPath"
    }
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

$dateStamp = Get-DateStamp -Date $ReleaseDate
$alteracaoFileName = Get-AlteracaoFileName -DateStamp $dateStamp -Extension '.docx'
$pabxFileName = "Guia Completo PABX - {0}.docx" -f $dateStamp
$cartaoFileName = Get-CartaoDigitalFileName -DateStamp $dateStamp -Extension '.docx'

[void](Ensure-ReleaseWordDocumentFromTemplate -FolderPath $releaseFolder -ExpectedFileName $alteracaoFileName -TemplatePath $AlteracaoTemplatePath)
Normalize-ReleaseFolderFileNames -FolderPath $releaseFolder

$alteracaoPath = Get-ReleaseDocumentPath -FolderPath $releaseFolder -ExpectedFileName $alteracaoFileName -Pattern 'Guia Para Altera*o -*.docx' -Label 'Guia Para Alteracao'
$pabxPath = Get-ReleaseDocumentPath -FolderPath $releaseFolder -ExpectedFileName $pabxFileName -Pattern 'Guia Completo PABX -*.docx' -Label 'Guia Completo PABX'
$cartaoPath = Get-ReleaseDocumentPath -FolderPath $releaseFolder -ExpectedFileName $cartaoFileName -Pattern 'Guia Completo Cart*o Digital com Capa -*.docx' -Label 'Guia Completo Cartao Digital com Capa'

if (Test-ShouldRunStep -StepName 'importar-word' -StartAtStep $StartAt) {
    Write-Step 'importar-word'
    & "$PSScriptRoot\Update-GuiaWordAlteracao.ps1" -DocumentPath $alteracaoPath -WordFilePath $WordFilePath -ReleaseDate $ReleaseDate | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'formatar' -StartAtStep $StartAt) {
    Write-Step 'formatar'
    & "$PSScriptRoot\Update-GuiaWordOpening.ps1" -DocumentPath $alteracaoPath -ReleaseDate $ReleaseDate | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'gerar-pabx' -StartAtStep $StartAt) {
    Write-Step 'gerar-pabx'
    & "$PSScriptRoot\Build-GuiaPABXWord.ps1" -SourceDocxPath $alteracaoPath -TargetDocxPath $pabxPath | ForEach-Object { Write-Output $_ }
}

if (Test-ShouldRunStep -StepName 'gerar-cartao' -StartAtStep $StartAt) {
    Write-Step 'gerar-cartao'
    if ($CoverFolderPath) {
        Invoke-PowershellScriptWithOutput -ScriptPath "$PSScriptRoot\Build-GuiaCartaoDigitalWord.ps1" -Arguments @(
            '-SourceDocxPath', $alteracaoPath,
            '-TargetDocxPath', $cartaoPath,
            '-CoverFolderPath', $CoverFolderPath
        )
    } else {
        Invoke-PowershellScriptWithOutput -ScriptPath "$PSScriptRoot\Build-GuiaCartaoDigitalWord.ps1" -Arguments @(
            '-SourceDocxPath', $alteracaoPath,
            '-TargetDocxPath', $cartaoPath
        )
    }
}

if (Test-ShouldRunStep -StepName 'exportar-pdf' -StartAtStep $StartAt) {
    Write-Step 'exportar-pdf'
    $docxTargets = @($alteracaoPath, $pabxPath, $cartaoPath)
    foreach ($docxPath in $docxTargets) {
        Write-Output "EXPORTING=$docxPath"
        $pdfPath = [IO.Path]::ChangeExtension($docxPath, '.pdf')
        if (Test-Path -LiteralPath $pdfPath) {
            Remove-Item -LiteralPath $pdfPath -Force
        }

        $word = $null
        $document = $null
        try {
            $word = New-Object -ComObject Word.Application
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $document = $word.Documents.Open($docxPath, $false, $true)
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
}

Write-Step 'concluido'
Write-Output "RELEASE_FOLDER=$releaseFolder"
Write-Output "ALTERACAO_DOCUMENT=$alteracaoPath"
Write-Output "PABX_DOCUMENT=$pabxPath"
Write-Output "CARTAO_DOCUMENT=$cartaoPath"
