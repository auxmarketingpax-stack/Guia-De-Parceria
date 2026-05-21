param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDocumentPath,
    [Parameter(Mandatory = $true)]
    [string]$TargetDocumentPath,
    [string]$ReferenceDocumentPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

if (-not $ReferenceDocumentPath) {
    $ReferenceDocumentPath = Get-DefaultCartaoReferencePath
}

$SourceDocumentPath = Resolve-ExistingPathSafe $SourceDocumentPath
$TargetDocumentPath = Resolve-PathForOutput $TargetDocumentPath
$ReferenceDocumentPath = Resolve-ExistingPathSafe $ReferenceDocumentPath

Copy-Item -LiteralPath $SourceDocumentPath -Destination $TargetDocumentPath -Force

$app = Get-InDesignApp
$referenceDoc = $null
$targetDoc = $null
$stage = 'start'

try {
    $stage = 'open reference'
    $referenceDoc = Open-InDesignDocument -App $app -Path $ReferenceDocumentPath
    $stage = 'open target'
    $targetDoc = Open-InDesignDocument -App $app -Path $TargetDocumentPath

    $stage = 'insert opening pages'
    for ($i = 1; $i -le 4; $i++) {
        [void]$targetDoc.Pages.Add($script:GuiaLocationBefore, $targetDoc.Pages.Item(1))
    }

    $stage = 'insert ending pages'
    for ($i = 1; $i -le 4; $i++) {
        [void]$targetDoc.Pages.Add($script:GuiaLocationAfter, $targetDoc.Pages.Item($targetDoc.Pages.Count))
    }

    $stage = 'copy opening pages'
    foreach ($pageNumber in 1,2,3,4) {
        Copy-PageItemsToPage -SourcePage $referenceDoc.Pages.Item($pageNumber) -TargetPage $targetDoc.Pages.Item($pageNumber)
    }

    $stage = 'copy ending pages'
    $targetLastStart = $targetDoc.Pages.Count - 3
    $referenceLastStart = $referenceDoc.Pages.Count - 3
    for ($offset = 0; $offset -lt 4; $offset++) {
        Copy-PageItemsToPage -SourcePage $referenceDoc.Pages.Item($referenceLastStart + $offset) -TargetPage $targetDoc.Pages.Item($targetLastStart + $offset)
    }

    $stage = 'set numbering'
    $contentStartPage = $targetDoc.Pages.Item(5)
    $contentSection = $targetDoc.Sections.Add($contentStartPage)
    $contentSection.ContinueNumbering = $false
    $contentSection.PageNumberStart = 1

    $stage = 'save target'
    [void]$targetDoc.Save()
} catch {
    throw "Build-GuiaCartaoDigital failed at stage: $stage. $($_.Exception.Message)"
} finally {
    Close-InDesignDocumentNoSave -Document $targetDoc
    Close-InDesignDocumentNoSave -Document $referenceDoc
}

Write-Output "BUILT_CARTAO=$TargetDocumentPath"
