param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDocxPath,
    [Parameter(Mandatory = $true)]
    [string]$TargetDocxPath,
    [string]$CoverFolderPath
)

$ErrorActionPreference = 'Stop'

function Get-DigitalTemplatePath {
    param(
        [string]$SourceDocxPath,
        [string]$TargetDocxPath
    )

    if (Test-Path -LiteralPath $TargetDocxPath) {
        return (Resolve-Path -LiteralPath $TargetDocxPath -ErrorAction Stop).Path
    }

    $sourceFolder = Split-Path -Parent $SourceDocxPath
    $candidate = Get-ChildItem -LiteralPath $sourceFolder -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like 'Guia Completo Cart*o Digital com Capa -*.docx' } |
        Select-Object -First 1
    if ($null -ne $candidate) {
        return $candidate.FullName
    }

    return $null
}

function Get-DefaultCoverFolderPath {
    param([string]$DocumentPath)

    $releaseFolder = Split-Path -Parent $DocumentPath
    $yearRoot = Split-Path -Parent $releaseFolder
    $candidate = Join-Path $yearRoot 'Capas e Contracapa'
    if (Test-Path -LiteralPath $candidate) {
        return (Resolve-Path -LiteralPath $candidate -ErrorAction Stop).Path
    }

    return $null
}

function Get-DigitalCoverImagePaths {
    param([string]$FolderPath)

    if (-not $FolderPath -or -not (Test-Path -LiteralPath $FolderPath)) {
        return @()
    }

    $files = Get-ChildItem -LiteralPath $FolderPath -File | Where-Object {
        $_.Extension -in '.jpg', '.jpeg', '.png', '.tif', '.tiff' -and $_.Length -ge 51200
    } | Sort-Object {
        $match = [regex]::Match($_.BaseName, '\d+')
        if ($match.Success) {
            return [int]$match.Value
        }

        return [int]::MaxValue
    }, Name

    return @($files.FullName)
}

function Get-DigitalCoverImageSet {
    param([string[]]$ImagePaths)

    $selected = @($ImagePaths | Select-Object -First 8)
    if ($selected.Count -lt 8) {
        throw 'Sao necessarias 8 fotos em "Capas e Contracapa" para montar o Digital.'
    }

    return [pscustomobject]@{
        Front = @($selected[0..3])
        Back  = @($selected[4..7])
    }
}

function Get-WordPageSetupSnapshot {
    param($PageSetup)

    return [ordered]@{
        PageWidth  = [double]$PageSetup.PageWidth
        PageHeight = [double]$PageSetup.PageHeight
    }
}

function Set-SectionToFullPage {
    param(
        $Section,
        [hashtable]$ReferencePageSetup
    )

    $pageSetup = $Section.PageSetup
    $pageSetup.PageWidth = $ReferencePageSetup.PageWidth
    $pageSetup.PageHeight = $ReferencePageSetup.PageHeight
    $pageSetup.TopMargin = 0
    $pageSetup.BottomMargin = 0
    $pageSetup.LeftMargin = 0
    $pageSetup.RightMargin = 0
    $pageSetup.HeaderDistance = 0
    $pageSetup.FooterDistance = 0
}

function Add-FullPageImageToRange {
    param(
        $Range,
        [string]$ImagePath,
        [hashtable]$ReferencePageSetup
    )

    $Range.ParagraphFormat.Alignment = 1
    $Range.ParagraphFormat.SpaceBefore = 0
    $Range.ParagraphFormat.SpaceAfter = 0
    $Range.ParagraphFormat.LineSpacingRule = 0
    $shape = $Range.InlineShapes.AddPicture($ImagePath, $false, $true)
    $shape.LockAspectRatio = -1

    $maxWidth = [math]::Max(1.0, $ReferencePageSetup.PageWidth - 6.0)
    $maxHeight = [math]::Max(1.0, $ReferencePageSetup.PageHeight - 6.0)
    $widthScale = $maxWidth / [double]$shape.Width
    $heightScale = $maxHeight / [double]$shape.Height
    $scale = [math]::Min($widthScale, $heightScale)

    $shape.Width = [double]$shape.Width * $scale
    $shape.Height = [double]$shape.Height * $scale
}

function Add-FullPageImageSection {
    param(
        $Document,
        [string]$ImagePath,
        [hashtable]$ReferencePageSetup,
        [bool]$IsFirstSection
    )

    $insertRange = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    if (-not $IsFirstSection) {
        [void]$insertRange.InsertBreak(2)
        $insertRange = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    }

    $section = $Document.Sections.Item($Document.Sections.Count)
    Set-SectionToFullPage -Section $section -ReferencePageSetup $ReferencePageSetup
    Add-FullPageImageToRange -Range $insertRange -ImagePath $ImagePath -ReferencePageSetup $ReferencePageSetup
}

function Update-WordFieldsBestEffort {
    param($Document)

    try {
        for ($i = 1; $i -le $Document.TablesOfContents.Count; $i++) {
            [void]$Document.TablesOfContents.Item($i).Update()
        }
    } catch {
    }

    try {
        for ($i = 1; $i -le $Document.Fields.Count; $i++) {
            [void]$Document.Fields.Item($i).Update()
        }
    } catch {
    }
}

function Get-BodySectionSpan {
    param($Document)

    $firstBody = $null
    $lastBody = $null
    for ($i = 1; $i -le $Document.Sections.Count; $i++) {
        $section = $Document.Sections.Item($i)
        $columnCount = 0
        try {
            $columnCount = [int]$section.PageSetup.TextColumns.Count
        } catch {
        }

        if ($columnCount -ge 2) {
            if ($null -eq $firstBody) {
                $firstBody = $i
            }
            $lastBody = $i
        }
    }

    if ($null -eq $firstBody -or $null -eq $lastBody) {
        return $null
    }

    return [pscustomobject]@{
        First = $firstBody
        Last  = $lastBody
    }
}

function Build-DigitalFromTemplate {
    param(
        [string]$TemplateDocxPath,
        [string]$SourceDocxPath,
        [string]$TargetDocxPath
    )

    $word = $null
    $templateDocument = $null
    $document = $null
    $templateCopyPath = $null
    $frontDocPath = $null
    $backDocPath = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0

        $templateCopyPath = Join-Path ([IO.Path]::GetTempPath()) ('guia-digital-template-{0}.docx' -f [guid]::NewGuid().ToString('N'))
        Copy-Item -LiteralPath $TemplateDocxPath -Destination $templateCopyPath -Force
        $templateDocument = $word.Documents.Open($templateCopyPath, $false, $true)
        if ($templateDocument.Sections.Count -lt 8) {
            throw 'O template do Digital precisa ter pelo menos 8 secoes para preservar 4 paginas no inicio e 4 no final.'
        }

        $frontEnd = $templateDocument.Sections.Item(5).Range.Start
        $backSectionStart = $templateDocument.Sections.Item($templateDocument.Sections.Count - 3).Range.Start

        $frontDocPath = Join-Path ([IO.Path]::GetTempPath()) ('guia-digital-front-{0}.docx' -f [guid]::NewGuid().ToString('N'))
        $backDocPath = Join-Path ([IO.Path]::GetTempPath()) ('guia-digital-back-{0}.docx' -f [guid]::NewGuid().ToString('N'))
        Copy-Item -LiteralPath $templateCopyPath -Destination $frontDocPath -Force
        Copy-Item -LiteralPath $templateCopyPath -Destination $backDocPath -Force

        $sliceDocument = $word.Documents.Open($frontDocPath, $false, $false)
        try {
            $deleteRange = $sliceDocument.Range($frontEnd, $sliceDocument.Content.End - 1)
            [void]$deleteRange.Delete()
            [void]$sliceDocument.Save()
        } finally {
            $sliceDocument.Close([ref]0)
        }

        $sliceDocument = $word.Documents.Open($backDocPath, $false, $false)
        try {
            $deleteRange = $sliceDocument.Range(0, $backSectionStart)
            [void]$deleteRange.Delete()
            [void]$sliceDocument.Save()
        } finally {
            $sliceDocument.Close([ref]0)
        }

        $document = $word.Documents.Add()
        [void]$document.Content.Delete()

        $insertRange = $document.Range(0, 0)
        [void]$insertRange.InsertFile($frontDocPath)
        $insertRange = $document.Range($document.Content.End - 1, $document.Content.End - 1)
        [void]$insertRange.InsertFile($SourceDocxPath)
        $insertRange = $document.Range($document.Content.End - 1, $document.Content.End - 1)
        [void]$insertRange.InsertFile($backDocPath)

        Update-WordFieldsBestEffort -Document $document
        if (Test-Path -LiteralPath $TargetDocxPath) {
            Remove-Item -LiteralPath $TargetDocxPath -Force
        }
        [void]$document.SaveAs([ref]$TargetDocxPath, [ref]12)
    } finally {
        if ($null -ne $templateDocument) {
            $templateDocument.Close([ref]0)
        }
        if ($null -ne $document) {
            $document.Close([ref]0)
        }
        if ($null -ne $word) {
            $word.Quit([ref]0)
        }
        if ($templateCopyPath -and (Test-Path -LiteralPath $templateCopyPath)) {
            Remove-Item -LiteralPath $templateCopyPath -Force
        }
        if ($frontDocPath -and (Test-Path -LiteralPath $frontDocPath)) {
            Remove-Item -LiteralPath $frontDocPath -Force
        }
        if ($backDocPath -and (Test-Path -LiteralPath $backDocPath)) {
            Remove-Item -LiteralPath $backDocPath -Force
        }
    }
}

$SourceDocxPath = (Resolve-Path -LiteralPath $SourceDocxPath -ErrorAction Stop).Path
$templateDocxPath = Get-DigitalTemplatePath -SourceDocxPath $SourceDocxPath -TargetDocxPath $TargetDocxPath
if (-not $CoverFolderPath) {
    $CoverFolderPath = Get-DefaultCoverFolderPath -DocumentPath $TargetDocxPath
} else {
    $CoverFolderPath = (Resolve-Path -LiteralPath $CoverFolderPath -ErrorAction Stop).Path
}

$coverImageSet = Get-DigitalCoverImageSet -ImagePaths (Get-DigitalCoverImagePaths -FolderPath $CoverFolderPath)
$targetDirectory = Split-Path -Parent $TargetDocxPath
if (-not (Test-Path -LiteralPath $targetDirectory)) {
    [void](New-Item -ItemType Directory -Path $targetDirectory -Force)
}

$usedTemplateBuild = $false
$templateBuildError = $null
$resolvedTargetPath = if (Test-Path -LiteralPath $TargetDocxPath) {
    (Resolve-Path -LiteralPath $TargetDocxPath -ErrorAction Stop).Path
} else {
    $TargetDocxPath
}

if ($templateDocxPath) {
    try {
        Build-DigitalFromTemplate -TemplateDocxPath $templateDocxPath -SourceDocxPath $SourceDocxPath -TargetDocxPath $resolvedTargetPath
        $usedTemplateBuild = $true
    } catch {
        $templateBuildError = $_
    }
}

if (-not $usedTemplateBuild) {
$word = $null
$sourceDocument = $null
$document = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    $sourceDocument = $word.Documents.Open($SourceDocxPath, $false, $true)
    $referencePageSetup = Get-WordPageSetupSnapshot -PageSetup $sourceDocument.Sections.Item(1).PageSetup
    $sourceDocument.Close([ref]0)
    $sourceDocument = $null

    $document = $word.Documents.Add()
    [void]$document.Content.Delete()

    $isFirstSection = $true
    foreach ($imagePath in $coverImageSet.Front) {
        Add-FullPageImageSection -Document $document -ImagePath $imagePath -ReferencePageSetup $referencePageSetup -IsFirstSection $isFirstSection
        $isFirstSection = $false
    }

    $insertRange = $document.Range($document.Content.End - 1, $document.Content.End - 1)
    [void]$insertRange.InsertBreak(2)
    $insertRange = $document.Range($document.Content.End - 1, $document.Content.End - 1)
    [void]$insertRange.InsertFile($SourceDocxPath)

    foreach ($imagePath in $coverImageSet.Back) {
        Add-FullPageImageSection -Document $document -ImagePath $imagePath -ReferencePageSetup $referencePageSetup -IsFirstSection $false
    }

    Update-WordFieldsBestEffort -Document $document
    if (Test-Path -LiteralPath $TargetDocxPath) {
        Remove-Item -LiteralPath $TargetDocxPath -Force
    }
    [void]$document.SaveAs([ref]$TargetDocxPath, [ref]12)
} finally {
    if ($null -ne $sourceDocument) {
        $sourceDocument.Close([ref]0)
    }
    if ($null -ne $document) {
        $document.Close([ref]0)
    }
    if ($null -ne $word) {
        $word.Quit([ref]0)
    }
}
}

if (-not $usedTemplateBuild -and $null -ne $templateBuildError) {
    Write-Output ("DIGITAL_TEMPLATE_FALLBACK={0}" -f $templateBuildError.Exception.Message)
}

Write-Output "DIGITAL_SOURCE=$SourceDocxPath"
Write-Output "DIGITAL_TARGET=$TargetDocxPath"
Write-Output "COVER_FOLDER=$CoverFolderPath"
if ($templateDocxPath) {
    Write-Output "DIGITAL_TEMPLATE=$templateDocxPath"
}
