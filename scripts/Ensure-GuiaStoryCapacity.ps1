param(
    [Parameter(Mandatory = $true)]
    [string]$DocumentPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function Write-CapacityLog {
    param([string]$Message)
    Write-Output "CAPACITY_LOG=$Message"
}

function Get-GuideStory {
    param($Document)

    $bestStory = $null
    $bestLength = -1

    for ($s = 1; $s -le $Document.Stories.Count; $s++) {
        $story = $Document.Stories.Item($s)
        $content = [string]$story.Contents
        if ($content.Length -gt $bestLength) {
            $bestLength = $content.Length
            $bestStory = $story
        }
    }

    if ($null -eq $bestStory) {
        throw 'No usable story was found in the document.'
    }

    return $bestStory
}

function Invoke-StoryRecomposeBestEffort {
    param($Story)

    if ($null -eq $Story) {
        return
    }

    try {
        [void]$Story.Recompose()
    } catch {
    }
}

function Test-StoryHasOverflow {
    param($LastFrame)

    try {
        return [bool]$LastFrame.Overflows
    } catch {
        return $false
    }
}

function Get-PageStoryTextFrames {
    param(
        $Story,
        $Page
    )

    $frames = New-Object System.Collections.Generic.List[object]
    if ($null -eq $Page) {
        return ,$frames
    }

    $storyId = [int]$Story.Id
    for ($i = 1; $i -le $Page.TextFrames.Count; $i++) {
        $frame = $Page.TextFrames.Item($i)
        try {
            $parentStory = $frame.ParentStory
            if ($null -eq $parentStory) {
                continue
            }

            if ([int]$parentStory.Id -ne $storyId) {
                continue
            }

            $frames.Add($frame)
        } catch {
        }
    }

    if ($frames.Count -le 1) {
        return ,$frames
    }

    $ordered = $frames | Sort-Object { [double]$_.GeometricBounds[0] }, { [double]$_.GeometricBounds[1] }
    $sortedFrames = New-Object System.Collections.Generic.List[object]
    foreach ($frame in $ordered) {
        $sortedFrames.Add($frame)
    }

    return ,$sortedFrames
}

function Get-LastStoryTextFrame {
    param(
        $Document,
        $Story
    )

    for ($p = $Document.Pages.Count; $p -ge 1; $p--) {
        $page = $Document.Pages.Item($p)
        $frames = Get-PageStoryTextFrames -Story $Story -Page $page
        if ($frames.Count -eq 0) {
            continue
        }

        return $frames[$frames.Count - 1]
    }

    return $null
}

function Test-IsLeftLayoutPage {
    param($Page)

    $bounds = @($Page.Bounds)
    return ([math]::Abs([double]$bounds[1]) -lt 0.01)
}

function Get-DocumentPageIndex {
    param(
        $Document,
        $Page
    )

    $pageId = [int]$Page.Id
    for ($i = 1; $i -le $Document.Pages.Count; $i++) {
        if ([int]$Document.Pages.Item($i).Id -eq $pageId) {
            return $i
        }
    }

    throw 'Nao foi possivel localizar a pagina no documento.'
}

function Get-NextDocumentPage {
    param(
        $Document,
        $Page
    )

    $pageIndex = Get-DocumentPageIndex -Document $Document -Page $Page
    if ($pageIndex -ge $Document.Pages.Count) {
        return $null
    }

    return $Document.Pages.Item($pageIndex + 1)
}

function New-DocumentPageAfter {
    param(
        $Document,
        $Page
    )

    return $Document.Pages.Add($script:GuiaLocationAfter, $Page)
}

function Get-RelativeFrameBounds {
    param(
        $Frame,
        $Page
    )

    $frameBounds = @($Frame.GeometricBounds)
    $pageBounds = @($Page.Bounds)

    return @(
        ([double]$frameBounds[0] - [double]$pageBounds[0]),
        ([double]$frameBounds[1] - [double]$pageBounds[1]),
        ([double]$frameBounds[2] - [double]$pageBounds[0]),
        ([double]$frameBounds[3] - [double]$pageBounds[1])
    )
}

function Get-SideTemplatePage {
    param(
        $Document,
        $Story,
        [bool]$IsLeftPage,
        $AnchorPage
    )

    $bestPage = $null
    $bestDistance = [int]::MaxValue
    $anchorIndex = 0

    if ($null -ne $AnchorPage) {
        $anchorIndex = Get-DocumentPageIndex -Document $Document -Page $AnchorPage
    }

    for ($p = 1; $p -le $Document.Pages.Count; $p++) {
        $page = $Document.Pages.Item($p)
        if ((Test-IsLeftLayoutPage -Page $page) -ne $IsLeftPage) {
            continue
        }

        $frames = Get-PageStoryTextFrames -Story $Story -Page $page
        if ($frames.Count -eq 0) {
            continue
        }

        $distance = [math]::Abs($p - $anchorIndex)
        if ($distance -lt $bestDistance) {
            $bestDistance = $distance
            $bestPage = $page
        }
    }

    if ($null -eq $bestPage) {
        throw 'Nao foi possivel identificar a pagina modelo do guia.'
    }

    return $bestPage
}

function Get-TemplateFramesFromPage {
    param(
        $Story,
        $Page
    )

    $frames = Get-PageStoryTextFrames -Story $Story -Page $Page
    if ($frames.Count -eq 0) {
        throw 'Nao foi possivel identificar os quadros modelo do guia.'
    }

    return ,$frames
}

function Test-IsStoryTextFrame {
    param(
        $Item,
        $Story
    )

    try {
        $parentStory = $Item.ParentStory
        if ($null -eq $parentStory) {
            return $false
        }

        return ([int]$parentStory.Id -eq [int]$Story.Id)
    } catch {
        return $false
    }
}

function Initialize-ExpansionPageFromTemplate {
    param(
        $TargetPage,
        $TemplatePage,
        $Story
    )

    if ($TargetPage.PageItems.Count -gt 0) {
        return
    }

    for ($i = 1; $i -le $TemplatePage.PageItems.Count; $i++) {
        $item = $TemplatePage.PageItems.Item($i)
        if (Test-IsStoryTextFrame -Item $item -Story $Story) {
            continue
        }

        try {
            [void]$item.Duplicate($TargetPage)
        } catch {
        }
    }
}

function Get-FrameTemplateSlotIndex {
    param(
        $Frame,
        $Page,
        [System.Collections.Generic.List[object]]$TemplateFrames
    )

    $frameRelativeBounds = Get-RelativeFrameBounds -Frame $Frame -Page $Page
    $bestIndex = 0
    $bestDistance = [double]::PositiveInfinity

    for ($i = 0; $i -lt $TemplateFrames.Count; $i++) {
        $templateFrame = $TemplateFrames[$i]
        $templatePage = $templateFrame.ParentPage
        $templateRelativeBounds = Get-RelativeFrameBounds -Frame $templateFrame -Page $templatePage
        $distance = 0.0

        for ($b = 0; $b -lt 4; $b++) {
            $distance += [math]::Abs([double]$frameRelativeBounds[$b] - [double]$templateRelativeBounds[$b])
        }

        if ($distance -lt $bestDistance) {
            $bestDistance = $distance
            $bestIndex = $i
        }
    }

    return $bestIndex
}

function New-TextFrameFromTemplate {
    param(
        $TemplateFrame,
        $TargetPage
    )

    $sourcePage = $TemplateFrame.ParentPage
    if ($null -eq $sourcePage) {
        throw 'Nao foi possivel identificar a pagina do quadro de origem.'
    }

    $sourcePageBounds = @($sourcePage.Bounds)
    $targetPageBounds = @($TargetPage.Bounds)
    $templateBounds = @($TemplateFrame.GeometricBounds)
    $newFrame = $TargetPage.TextFrames.Add()

    try {
        $newFrame.AppliedObjectStyle = $TemplateFrame.AppliedObjectStyle
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.InsetSpacing = $TemplateFrame.TextFramePreferences.InsetSpacing
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.FirstBaselineOffset = $TemplateFrame.TextFramePreferences.FirstBaselineOffset
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.MinimumFirstBaselineOffset = $TemplateFrame.TextFramePreferences.MinimumFirstBaselineOffset
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.VerticalJustification = $TemplateFrame.TextFramePreferences.VerticalJustification
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.TextColumnCount = $TemplateFrame.TextFramePreferences.TextColumnCount
    } catch {
    }

    try {
        $newFrame.TextFramePreferences.TextColumnGutter = $TemplateFrame.TextFramePreferences.TextColumnGutter
    } catch {
    }

    $newFrame.GeometricBounds = @(
        ([double]$targetPageBounds[0] + ([double]$templateBounds[0] - [double]$sourcePageBounds[0])),
        ([double]$targetPageBounds[1] + ([double]$templateBounds[1] - [double]$sourcePageBounds[1])),
        ([double]$targetPageBounds[2] + ([double]$templateBounds[2] - [double]$sourcePageBounds[2])),
        ([double]$targetPageBounds[3] + ([double]$templateBounds[3] - [double]$sourcePageBounds[3]))
    )

    return $newFrame
}

function Expand-GuideStoryOnce {
    param(
        $Document,
        $Story
    )

    $lastFrame = Get-LastStoryTextFrame -Document $Document -Story $Story
    if ($null -eq $lastFrame) {
        throw 'Nao foi possivel localizar o ultimo quadro de texto do guia.'
    }

    $currentPage = $lastFrame.ParentPage
    if ($null -eq $currentPage) {
        throw 'Nao foi possivel localizar a pagina final do guia.'
    }

    $currentSideIsLeft = Test-IsLeftLayoutPage -Page $currentPage
    $currentSideTemplates = Get-TemplateFramesFromPage -Story $Story -Page $currentPage
    $currentSlotIndex = Get-FrameTemplateSlotIndex -Frame $lastFrame -Page $currentPage -TemplateFrames $currentSideTemplates
    $targetTemplate = $null
    $targetPage = $null

    if (($currentSlotIndex + 1) -lt $currentSideTemplates.Count) {
        $targetPage = $currentPage
        $targetTemplate = $currentSideTemplates[$currentSlotIndex + 1]
    } else {
        $nextSideIsLeft = -not $currentSideIsLeft
        $nextTemplatePage = Get-SideTemplatePage -Document $Document -Story $Story -IsLeftPage $nextSideIsLeft -AnchorPage $currentPage
        $nextSideTemplates = Get-TemplateFramesFromPage -Story $Story -Page $nextTemplatePage
        $targetTemplate = $nextSideTemplates[0]
        $candidatePage = Get-NextDocumentPage -Document $Document -Page $currentPage

        if (
            $null -ne $candidatePage -and
            (Test-IsLeftLayoutPage -Page $candidatePage) -eq $nextSideIsLeft -and
            (Get-PageStoryTextFrames -Story $Story -Page $candidatePage).Count -eq 0
        ) {
            $targetPage = $candidatePage
        } else {
            $targetPage = New-DocumentPageAfter -Document $Document -Page $currentPage
        }

        Initialize-ExpansionPageFromTemplate -TargetPage $targetPage -TemplatePage $nextTemplatePage -Story $Story
    }

    if ($null -eq $targetPage -or $null -eq $targetTemplate) {
        throw 'Nao foi possivel determinar o proximo quadro do guia.'
    }

    if ($targetPage.Id -ne $currentPage.Id -and (Get-PageStoryTextFrames -Story $Story -Page $targetPage).Count -gt 0) {
        throw 'A pagina de destino ja possui quadros de texto deste guia; a expansao automatica foi interrompida para evitar conflito.'
    }

    $newFrame = New-TextFrameFromTemplate -TemplateFrame $targetTemplate -TargetPage $targetPage
    $lastFrame.NextTextFrame = $newFrame
    Invoke-StoryRecomposeBestEffort -Story $Story
}

function Ensure-GuideStoryCapacity {
    param(
        $Document,
        $Story
    )

    for ($iteration = 1; $iteration -le 100; $iteration++) {
        Write-CapacityLog "iteration=$iteration|stage=begin"
        $lastFrame = Get-LastStoryTextFrame -Document $Document -Story $Story
        if ($null -eq $lastFrame) {
            Write-CapacityLog "iteration=$iteration|state=no-last-frame"
            return 0
        }

        $lastPage = ''
        try {
            if ($null -ne $lastFrame.ParentPage) {
                $lastPage = [int]$lastFrame.ParentPage.DocumentOffset
            }
        } catch {
        }

        $hasOverflow = Test-StoryHasOverflow -LastFrame $lastFrame
        Write-CapacityLog "iteration=$iteration|overflow=$hasOverflow|lastPage=$lastPage"

        if (-not $hasOverflow) {
            return [pscustomobject]@{
                AddedFrames = ($iteration - 1)
                Resolved    = $true
            }
        }

        Expand-GuideStoryOnce -Document $Document -Story $Story
        Write-CapacityLog "iteration=$iteration|stage=expanded"
    }

    return [pscustomobject]@{
        AddedFrames = 100
        Resolved    = $false
    }
}

$DocumentPath = Resolve-ExistingPathSafe $DocumentPath

$app = Get-InDesignApp
$document = $null

try {
    Write-CapacityLog 'open-document'
    $document = Open-InDesignDocument -App $app -Path $DocumentPath
    Write-CapacityLog "document-opened|pages=$($document.Pages.Count)"
    $story = Get-GuideStory -Document $document
    $lastFrame = Get-LastStoryTextFrame -Document $document -Story $story
    $hasOverflow = $false
    if ($null -ne $lastFrame) {
        $hasOverflow = Test-StoryHasOverflow -LastFrame $lastFrame
    }
    Write-CapacityLog "story-loaded|hasOverflow=$hasOverflow"
    if (-not $hasOverflow) {
        $addedFrames = 0
        $resolved = $true
        [void]$document.Save()
        Write-CapacityLog 'saved-without-adjustment'
    } else {
        $capacityResult = Ensure-GuideStoryCapacity -Document $document -Story $story
        $addedFrames = [int]$capacityResult.AddedFrames
        $resolved = [bool]$capacityResult.Resolved
        Write-CapacityLog "capacity-adjusted|addedFrames=$addedFrames|resolved=$resolved|pages=$($document.Pages.Count)"
        if ($resolved) {
            [void]$document.Save()
            Write-CapacityLog 'saved'
        } else {
            Write-CapacityLog 'skipped-save-unresolved'
        }
    }
} finally {
    Close-InDesignDocumentNoSave -Document $document
}

Write-Output "CAPACITY_DOCUMENT=$DocumentPath"
Write-Output "CAPACITY_ADDED_FRAMES=$addedFrames"
Write-Output "CAPACITY_RESOLVED=$resolved"
