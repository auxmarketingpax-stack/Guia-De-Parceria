param(
    [datetime]$ReleaseDate = [datetime]'2026-01-08',
    [string]$ReleaseFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Get-ReleaseFolderPathForDate {
    param([datetime]$Date)

    if ($ReleaseFolderPath) {
        return (Resolve-ExistingPathSafe $ReleaseFolderPath)
    }

    $yearFolder = Get-DefaultYearFolderPath
    return (Resolve-ExistingPathSafe (Join-Path $yearFolder (Get-DateFolderName -Date $Date)))
}

function Get-ReleasePdfPath {
    param(
        [string]$FolderPath,
        [string]$Pattern,
        [string]$Label
    )

    $file = Get-ChildItem -LiteralPath $FolderPath -File | Where-Object { $_.Name -like $Pattern } | Select-Object -First 1
    if ($null -eq $file) {
        throw "$Label PDF not found in release folder: $FolderPath"
    }

    return $file.FullName
}

function Get-YearRootTemplatePath {
    param(
        [string]$ReleaseFolderPath,
        [string]$TargetDocxPath
    )

    $yearRoot = Split-Path -Parent $ReleaseFolderPath
    $candidate = Join-Path $yearRoot ([IO.Path]::GetFileName($TargetDocxPath))
    if (Test-Path -LiteralPath $candidate) {
        return (Resolve-ExistingPathSafe $candidate)
    }

    return $null
}

function Get-CoverFolderPath {
    param([string]$ReleaseFolderPath)

    $yearRoot = Split-Path -Parent $ReleaseFolderPath
    $candidate = Join-Path $yearRoot 'Capas e Contracapa'
    if (Test-Path -LiteralPath $candidate) {
        return (Resolve-ExistingPathSafe $candidate)
    }

    return $null
}

function Get-DigitalCoverImagePaths {
    param([string]$CoverFolderPath)

    if (-not $CoverFolderPath) {
        return @()
    }

    $files = Get-ChildItem -LiteralPath $CoverFolderPath -File | Where-Object {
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

function Invoke-PdfRender {
    param(
        [string]$PdfPath,
        [string]$OutputDir,
        [string]$ManifestPath
    )

    $python = 'py'
    $arguments = @(
        '-3.14',
        (Join-Path $PSScriptRoot 'render_pdf_pages.py'),
        $PdfPath,
        $OutputDir,
        $ManifestPath
    )

    & $python @arguments
}

function Set-WordPageSetup {
    param(
        $Section,
        [double]$PageWidthPoints,
        [double]$PageHeightPoints
    )

    $pageSetup = $Section.PageSetup
    $pageSetup.TopMargin = 0
    $pageSetup.BottomMargin = 0
    $pageSetup.LeftMargin = 0
    $pageSetup.RightMargin = 0
    $pageSetup.HeaderDistance = 0
    $pageSetup.FooterDistance = 0
    $pageSetup.PageWidth = $PageWidthPoints
    $pageSetup.PageHeight = $PageHeightPoints
}

function Add-RenderedPageToDocument {
    param(
        $Document,
        [string]$ImagePath,
        [double]$PageWidthPoints,
        [double]$PageHeightPoints,
        [switch]$InsertPageBreak
    )

    $usableHeight = [math]::Max(1.0, $PageHeightPoints - 2.0)
    $scale = $usableHeight / $PageHeightPoints
    $renderWidth = $PageWidthPoints * $scale

    if ($InsertPageBreak) {
        $range = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
        [void]$range.InsertBreak(7)
    }

    $insertRange = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    $insertRange.ParagraphFormat.SpaceBefore = 0
    $insertRange.ParagraphFormat.SpaceAfter = 0
    $insertRange.ParagraphFormat.LineSpacingRule = 0

    $inlineShape = $insertRange.InlineShapes.AddPicture($ImagePath, $false, $true)
    $inlineShape.LockAspectRatio = -1
    $inlineShape.Width = $renderWidth
    $inlineShape.Height = $usableHeight
}

function Build-WordDocumentFromManifest {
    param(
        $Word,
        [string]$ManifestPath,
        [string]$TargetDocxPath
    )

    $manifest = Get-Content -LiteralPath $ManifestPath -Raw | ConvertFrom-Json
    if ($manifest.page_count -le 0) {
        throw "No rendered pages were found for $ManifestPath"
    }

    $document = $null
    try {
        $document = $Word.Documents.Add()
        $pages = @($manifest.pages)
        $firstPage = $pages[0]
        Set-WordPageSetup -Section $document.Sections.Item(1) -PageWidthPoints ([double]$firstPage.width_points) -PageHeightPoints ([double]$firstPage.height_points)

        $document.Content.Delete()
        for ($i = 0; $i -lt $pages.Count; $i++) {
            $page = $pages[$i]
            Add-RenderedPageToDocument `
                -Document $document `
                -ImagePath ([string]$page.image_path) `
                -PageWidthPoints ([double]$page.width_points) `
                -PageHeightPoints ([double]$page.height_points) `
                -InsertPageBreak:($i -gt 0)
        }

        [void]$document.SaveAs([ref]$TargetDocxPath, [ref]12)
    } finally {
        if ($null -ne $document) {
            $document.Close([ref]0)
        }
    }
}

function Set-WordSectionToFullPage {
    param(
        $Section,
        $ReferencePageSetup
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
        $PageSetup
    )

    $Range.ParagraphFormat.Alignment = 1
    $Range.ParagraphFormat.SpaceBefore = 0
    $Range.ParagraphFormat.SpaceAfter = 0
    $Range.ParagraphFormat.LineSpacingRule = 0
    $Range.Font.Size = 1
    $shape = $Range.InlineShapes.AddPicture($ImagePath, $false, $true)
    $shape.LockAspectRatio = -1

    $maxWidth = [math]::Max(1.0, [double]$PageSetup.PageWidth - 6.0)
    $maxHeight = [math]::Max(1.0, [double]$PageSetup.PageHeight - 6.0)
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
        $ReferencePageSetup
    )

    $insertRange = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    if ($Document.Characters.Count -gt 1) {
        [void]$insertRange.InsertBreak(2)
        $insertRange = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    } else {
        $Document.Content.Delete()
        $insertRange = $Document.Range(0, 0)
    }

    $section = $Document.Sections.Item($Document.Sections.Count)
    Set-WordSectionToFullPage -Section $section -ReferencePageSetup $ReferencePageSetup
    Add-FullPageImageToRange -Range $insertRange -ImagePath $ImagePath -PageSetup $section.PageSetup
}

function Build-CoverOnlyWordDocument {
    param(
        $Word,
        [string]$TargetDocxPath,
        [string[]]$ImagePaths,
        $ReferencePageSetup
    )

    $document = $null
    try {
        $document = $Word.Documents.Add()
        $document.Content.Delete()

        foreach ($imagePath in $ImagePaths) {
            Add-FullPageImageSection -Document $document -ImagePath $imagePath -ReferencePageSetup $ReferencePageSetup
        }

        [void]$document.SaveAs([ref]$TargetDocxPath, [ref]12)
    } finally {
        if ($null -ne $document) {
            $document.Close([ref]0)
        }
    }
}

function Build-DigitalWordFromAlteracaoTemplate {
    param(
        $Word,
        [string]$SourceDocxPath,
        [string]$TargetDocxPath,
        [string[]]$FrontCoverImagePaths,
        [string[]]$BackCoverImagePaths
    )

    $sourceDocument = $null
    $document = $null
    $frontDocxPath = Join-Path ([IO.Path]::GetDirectoryName($TargetDocxPath)) ([IO.Path]::GetFileNameWithoutExtension($TargetDocxPath) + ' - front.tmp.docx')
    $backDocxPath = Join-Path ([IO.Path]::GetDirectoryName($TargetDocxPath)) ([IO.Path]::GetFileNameWithoutExtension($TargetDocxPath) + ' - back.tmp.docx')
    try {
        $sourceDocument = $Word.Documents.Open($SourceDocxPath, $false, $true)
        $referencePageSetup = $sourceDocument.Sections.Item(1).PageSetup
        Build-CoverOnlyWordDocument -Word $Word -TargetDocxPath $frontDocxPath -ImagePaths $FrontCoverImagePaths -ReferencePageSetup $referencePageSetup
        Build-CoverOnlyWordDocument -Word $Word -TargetDocxPath $backDocxPath -ImagePaths $BackCoverImagePaths -ReferencePageSetup $referencePageSetup
        $sourceDocument.Close([ref]0)
        $sourceDocument = $null

        Copy-Item -LiteralPath $SourceDocxPath -Destination $TargetDocxPath -Force
        $document = $Word.Documents.Open($TargetDocxPath, $false, $false)

        $beginRange = $document.Range(0, 0)
        [void]$beginRange.InsertFile($frontDocxPath)

        $endRange = $document.Range($document.Content.End - 1, $document.Content.End - 1)
        [void]$endRange.InsertFile($backDocxPath)

        [void]$document.Save()
    } finally {
        if ($null -ne $sourceDocument) {
            $sourceDocument.Close([ref]0)
        }

        if ($null -ne $document) {
            $document.Close([ref]0)
        }

        Remove-Item -LiteralPath $frontDocxPath, $backDocxPath -Force -ErrorAction SilentlyContinue
    }
}

$releaseFolder = Get-ReleaseFolderPathForDate -Date $ReleaseDate
$alteracaoPdf = Get-ReleasePdfPath -FolderPath $releaseFolder -Pattern 'Guia Para Altera*o -*.pdf' -Label 'Guia Para Alteracao'
$digitalPdf = Get-ReleasePdfPath -FolderPath $releaseFolder -Pattern 'Guia Completo Cart*o Digital com Capa -*.pdf' -Label 'Guia Completo Cartao Digital com Capa'

$alteracaoDocx = [IO.Path]::ChangeExtension($alteracaoPdf, '.docx')
$pabxDocx = Join-Path $releaseFolder ("Guia Completo PABX - {0}.docx" -f (Get-DateStamp -Date $ReleaseDate))
$digitalDocx = [IO.Path]::ChangeExtension($digitalPdf, '.docx')

$alteracaoTemplateDocx = Get-YearRootTemplatePath -ReleaseFolderPath $releaseFolder -TargetDocxPath $alteracaoDocx
$digitalTemplateDocx = Get-YearRootTemplatePath -ReleaseFolderPath $releaseFolder -TargetDocxPath $digitalDocx
$alteracaoSourceDocx = $alteracaoDocx
if (-not (Test-Path -LiteralPath $alteracaoSourceDocx) -and $alteracaoTemplateDocx) {
    $alteracaoSourceDocx = $alteracaoTemplateDocx
}

$coverFolderPath = Get-CoverFolderPath -ReleaseFolderPath $releaseFolder
$digitalCoverImagePaths = @(Get-DigitalCoverImagePaths -CoverFolderPath $coverFolderPath)
$digitalCoverImageSet = $null
if (-not $digitalTemplateDocx -and $digitalCoverImagePaths.Count -gt 0) {
    $digitalCoverImageSet = Get-DigitalCoverImageSet -ImagePaths $digitalCoverImagePaths
}

$tempRoot = Join-Path $env:TEMP ("guia-word-variants-{0}" -f ([guid]::NewGuid().ToString('N')))
$alteracaoRenderDir = Join-Path $tempRoot 'alteracao-pages'
$digitalRenderDir = Join-Path $tempRoot 'digital-pages'
$alteracaoManifest = Join-Path $tempRoot 'alteracao-manifest.json'
$digitalManifest = Join-Path $tempRoot 'digital-manifest.json'

$word = $null
try {
    New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null

    if (-not (Test-Path -LiteralPath $alteracaoDocx) -and -not $alteracaoTemplateDocx) {
        Invoke-PdfRender -PdfPath $alteracaoPdf -OutputDir $alteracaoRenderDir -ManifestPath $alteracaoManifest
    }

    Copy-Item -LiteralPath $alteracaoSourceDocx -Destination $pabxDocx -Force

    if ($digitalTemplateDocx) {
        Copy-Item -LiteralPath $digitalTemplateDocx -Destination $digitalDocx -Force
    }

    if ((-not (Test-Path -LiteralPath $alteracaoDocx) -and -not $alteracaoTemplateDocx) -or (-not $digitalTemplateDocx) -or $null -ne $digitalCoverImageSet) {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0

        if (-not (Test-Path -LiteralPath $alteracaoDocx) -and -not $alteracaoTemplateDocx) {
            Build-WordDocumentFromManifest -Word $word -ManifestPath $alteracaoManifest -TargetDocxPath $alteracaoDocx
            $alteracaoSourceDocx = $alteracaoDocx
            Copy-Item -LiteralPath $alteracaoDocx -Destination $pabxDocx -Force
        }

        if ($digitalTemplateDocx) {
            Copy-Item -LiteralPath $digitalTemplateDocx -Destination $digitalDocx -Force
        } elseif ($null -ne $digitalCoverImageSet) {
            Build-DigitalWordFromAlteracaoTemplate `
                -Word $word `
                -SourceDocxPath $alteracaoSourceDocx `
                -TargetDocxPath $digitalDocx `
                -FrontCoverImagePaths $digitalCoverImageSet.Front `
                -BackCoverImagePaths $digitalCoverImageSet.Back
        } else {
            Invoke-PdfRender -PdfPath $digitalPdf -OutputDir $digitalRenderDir -ManifestPath $digitalManifest
            Build-WordDocumentFromManifest -Word $word -ManifestPath $digitalManifest -TargetDocxPath $digitalDocx
        }
    }
} finally {
    if ($null -ne $word) {
        $word.Quit([ref]0)
    }

    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output "WORD_RELEASE_FOLDER=$releaseFolder"
Write-Output "WORD_ALTERACAO=$alteracaoDocx"
Write-Output "WORD_PABX=$pabxDocx"
Write-Output "WORD_DIGITAL=$digitalDocx"
