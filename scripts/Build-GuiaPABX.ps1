param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDocumentPath,
    [Parameter(Mandatory = $true)]
    [string]$TargetDocumentPath,
    [string]$ReferenceDocumentPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$script:GuiaLogoWidth = 13.215
$script:GuiaLogoHeight = 5.705
$script:GuiaFitContentAware = 1667327593

function Write-PabxLog {
    param([string]$Message)
    Write-Output "PABX_LOG=$Message"
}

function Close-InDesignAppBestEffort {
    param($App)

    if ($null -eq $App) {
        return
    }

    try {
        [void]$App.Quit()
    } catch {
    }
}

function Open-PabxDocumentsWithRetry {
    param(
        [string]$ReferencePath,
        [string]$TargetPath
    )

    $lastError = $null

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $sessionApp = $null
        $sessionReference = $null
        $sessionTarget = $null

        try {
            Write-PabxLog "session-start|attempt=$attempt"
            $sessionApp = Get-InDesignApp
            Write-PabxLog "session-app-ready|attempt=$attempt"
            $sessionReference = Open-InDesignDocument -App $sessionApp -Path $ReferencePath
            Write-PabxLog "session-reference-open|attempt=$attempt"
            $sessionTarget = Open-InDesignDocument -App $sessionApp -Path $TargetPath
            Write-PabxLog "session-target-open|attempt=$attempt"

            return [pscustomobject]@{
                App       = $sessionApp
                Reference = $sessionReference
                Target    = $sessionTarget
            }
        } catch {
            $lastError = $_
            Write-PabxLog "session-fail|attempt=$attempt|message=$($_.Exception.Message)"
            Close-InDesignDocumentNoSave -Document $sessionTarget
            Close-InDesignDocumentNoSave -Document $sessionReference
            Close-InDesignAppBestEffort -App $sessionApp

            if ($attempt -lt 3) {
                Start-Sleep -Milliseconds 2000
            }
        }
    }

    if ($null -ne $lastError) {
        throw $lastError
    }

    throw 'Could not open the PABX InDesign session.'
}

function Get-AllPageItemSnapshot {
    param($Page)

    $items = New-Object System.Collections.Generic.List[object]

    for ($i = 1; $i -le $Page.PageItems.Count; $i++) {
        $items.Add($Page.PageItems.Item($i))
    }

    return $items
}

function Get-TopLevelPageItemSnapshot {
    param($Page)

    $items = New-Object System.Collections.Generic.List[object]

    for ($i = 1; $i -le $Page.PageItems.Count; $i++) {
        $item = $Page.PageItems.Item($i)
        $parentIsPageItem = $false

        try {
            $parentPage = $item.Parent.ParentPage
            if ($null -ne $parentPage) {
                $parentIsPageItem = $true
            }
        } catch {
        }

        if ($parentIsPageItem) {
            continue
        }

        $items.Add($item)
    }

    return $items
}

function Get-TopMostPageItemPosition {
    param(
        [System.Collections.Generic.List[object]]$Items
    )

    $topMost = $null

    foreach ($item in $Items) {
        try {
            $bounds = $item.GeometricBounds
            $top = [double]$bounds[0]
            if ($null -eq $topMost -or $top -lt $topMost) {
                $topMost = $top
            }
        } catch {
        }
    }

    if ($null -eq $topMost) {
        return 0.0
    }

    return [double]$topMost
}

function Get-PrimaryGraphicLinkName {
    param($Item)

    try {
        if ($item.AllGraphics.Count -gt 0) {
            return [string]$item.AllGraphics.Item(1).ItemLink.Name
        }
    } catch {
    }

    return ''
}

function Normalize-LinkName {
    param([string]$Name)

    if (-not $Name) {
        return ''
    }

    $decomposed = $Name.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder

    foreach ($char in $decomposed.ToCharArray()) {
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($char)
        if ($category -eq [Globalization.UnicodeCategory]::NonSpacingMark) {
            continue
        }

        [void]$builder.Append([char]::ToLowerInvariant($char))
    }

    return $builder.ToString()
}

function Test-IsLogoPageItem {
    param($Item)

    $linkName = Get-PrimaryGraphicLinkName -Item $Item
    return $linkName -like 'Logo Pax Rio Verde*'
}

function Test-IsWordSearchPageItem {
    param($Item)

    $linkName = Normalize-LinkName (Get-PrimaryGraphicLinkName -Item $Item)
    if (-not $linkName) {
        return $false
    }

    return ($linkName -like '*caca palavras*') -or ($linkName -like '*ca?a palavras*')
}

function Get-PageTopTargetY {
    param(
        [int]$PageNumber,
        [System.Collections.Generic.List[object]]$Items
    )

    if ($PageNumber -eq 1) {
        return 5.0
    }

    return 10.0
}

function Get-LogoGraphic {
    param($Item)

    if (-not (Test-IsLogoPageItem -Item $Item)) {
        return $null
    }

    try {
        if ($Item.PDFs.Count -gt 0) {
            return $Item.PDFs.Item(1)
        }
    } catch {
    }

    try {
        if ($Item.AllGraphics.Count -gt 0) {
            return $Item.AllGraphics.Item(1)
        }
    } catch {
    }

    return $null
}

function Set-LogoGraphicSize {
    param($Item)

    $graphic = Get-LogoGraphic -Item $Item
    if ($null -eq $graphic) {
        return
    }

    try {
        $frameBounds = @($Item.GeometricBounds)
        $frameTop = [double]$frameBounds[0]
        $frameLeft = [double]$frameBounds[1]
        $frameBottom = [double]$frameBounds[2]
        $frameRight = [double]$frameBounds[3]
        $frameCenterY = ($frameTop + $frameBottom) / 2.0
        $frameCenterX = ($frameLeft + $frameRight) / 2.0
        $bounds = @($graphic.GeometricBounds)
        $halfHeight = $script:GuiaLogoHeight / 2.0
        $halfWidth = $script:GuiaLogoWidth / 2.0

        $graphic.GeometricBounds = @(
            ($frameCenterY - $halfHeight),
            ($frameCenterX - $halfWidth),
            ($frameCenterY + $halfHeight),
            ($frameCenterX + $halfWidth)
        )
    } catch {
    }
}

function Normalize-LogoPageItem {
    param($Item)

    if (-not (Test-IsLogoPageItem -Item $Item)) {
        return
    }

    Set-LogoGraphicSize -Item $Item
}

function Apply-WordSearchContentAwareFit {
    param($Item)

    if (-not (Test-IsWordSearchPageItem -Item $Item)) {
        return
    }

    try {
        $Item.FrameFittingOptions.AutoFit = $true
    } catch {
    }

    try {
        [void]$Item.Fit($script:GuiaFitContentAware)
    } catch {
    }
}

function Get-DescendantPageItems {
    param(
        $Page,
        [int]$AncestorId
    )

    $items = New-Object System.Collections.Generic.List[object]

    if ($AncestorId -lt 0) {
        return $items
    }

    for ($i = 1; $i -le $Page.AllPageItems.Count; $i++) {
        $candidate = $Page.AllPageItems.Item($i)
        $candidateId = -1

        try {
            $candidateId = [int]$candidate.Id
        } catch {
        }

        if ($candidateId -eq $AncestorId) {
            continue
        }

        $current = $candidate
        while ($null -ne $current) {
            $parent = $null
            $parentId = -1

            try {
                $parent = $current.Parent
                $parentId = [int]$parent.Id
            } catch {
                break
            }

            if ($parentId -eq $AncestorId) {
                $items.Add($candidate)
                break
            }

            $current = $parent
        }
    }

    return $items
}

function Move-PageItemWithDescendantsVertical {
    param(
        $Page,
        $Item,
        [double]$Offset
    )

    $itemId = -1
    try {
        $itemId = [int]$Item.Id
    } catch {
    }

    $descendants = Get-DescendantPageItems -Page $Page -AncestorId $itemId
    Move-PageItemVertical -Item $Item -Offset $Offset

    foreach ($descendant in $descendants) {
        Move-PageItemVertical -Item $descendant -Offset $Offset
    }
}

if (-not $ReferenceDocumentPath) {
    $ReferenceDocumentPath = Get-DefaultPabxReferencePath
}

$SourceDocumentPath = Resolve-ExistingPathSafe $SourceDocumentPath
$TargetDocumentPath = Resolve-PathForOutput $TargetDocumentPath
$ReferenceDocumentPath = Resolve-ExistingPathSafe $ReferenceDocumentPath

Copy-Item -LiteralPath $SourceDocumentPath -Destination $TargetDocumentPath -Force

$app = $null
$referenceDoc = $null
$targetDoc = $null
$stage = 'start'
$buildWatch = [System.Diagnostics.Stopwatch]::StartNew()

try {
    $stage = 'open session'
    Write-PabxLog 'open-session'
    $session = Open-PabxDocumentsWithRetry -ReferencePath $ReferenceDocumentPath -TargetPath $TargetDocumentPath
    $app = $session.App
    $referenceDoc = $session.Reference
    $targetDoc = $session.Target

    $stage = 'resize pages'
    $pageHeight = [double]$targetDoc.DocumentPreferences.PageHeight
    $targetDoc.DocumentPreferences.PageHeight = $pageHeight * 2
    Write-PabxLog "pages-resized|count=$($targetDoc.Pages.Count)|pageHeight=$pageHeight"

    $stage = 'load separators'
    $separatorTopSource = $referenceDoc.Pages.Item(1).GraphicLines.Item(1)
    $separatorMiddleSource = $referenceDoc.Pages.Item(1).GraphicLines.Item(2)
    Write-PabxLog 'separators-loaded'

    for ($p = 1; $p -le $targetDoc.Pages.Count; $p++) {
        $stage = "transform page $p"
        $pageWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $page = $targetDoc.Pages.Item($p)
        $items = Get-TopLevelPageItemSnapshot -Page $page
        $topMost = Get-TopMostPageItemPosition -Items $items
        $topTarget = Get-PageTopTargetY -PageNumber $p -Items $items
        $topShift = $topTarget - $topMost
        $logoCount = 0

        foreach ($item in $items) {
            if (Test-IsLogoPageItem -Item $item) {
                $logoCount++
            }
        }

        Write-PabxLog "page-start|page=$p|items=$($items.Count)|logos=$logoCount|topMost=$topMost|targetY=$topTarget|shift=$topShift"

        foreach ($item in $items) {
            Move-PageItemVertical -Item $item -Offset $topShift
        }

        # Duplicate back-to-front so the copied stack keeps the same visual order.
        for ($i = $items.Count - 1; $i -ge 0; $i--) {
            $item = $items[$i]
            $duplicate = $item.Duplicate($page)
            Move-PageItemVertical -Item $duplicate -Offset $pageHeight
        }

        foreach ($item in $page.PageItems) {
            Normalize-LogoPageItem -Item $item
        }

        if ($p -eq $targetDoc.Pages.Count) {
            foreach ($item in $page.PageItems) {
                Apply-WordSearchContentAwareFit -Item $item
            }
        }

        [void]$separatorTopSource.Duplicate($page)
        [void]$separatorMiddleSource.Duplicate($page)
        $pageWatch.Stop()
        Write-PabxLog "page-done|page=$p|ms=$($pageWatch.ElapsedMilliseconds)"
    }

    $stage = 'save target'
    Write-PabxLog 'save-target'
    [void]$targetDoc.Save()
    $buildWatch.Stop()
    Write-PabxLog "build-done|ms=$($buildWatch.ElapsedMilliseconds)"
} catch {
    throw "Build-GuiaPABX failed at stage: $stage. $($_.Exception.Message)"
} finally {
    Close-InDesignDocumentNoSave -Document $targetDoc
    Close-InDesignDocumentNoSave -Document $referenceDoc
    Close-InDesignAppBestEffort -App $app
}

Write-Output "BUILT_PABX=$TargetDocumentPath"
