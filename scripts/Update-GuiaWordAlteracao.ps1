param(
    [Parameter(Mandatory = $true)]
    [string]$DocumentPath,
    [Parameter(Mandatory = $true)]
    [string]$WordFilePath,
    [datetime]$ReleaseDate = (Get-Date)
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$script:WdStyleNormal = -1
$script:WdStyleHeading1 = -2
$script:WdStyleHeading6 = -7
$script:WdStyleHeading8 = -9
$script:WdStyleBodyText = -67

function Get-WordStyleName {
    param($Paragraph)

    try {
        $style = $Paragraph.Range.Style
        if ($null -ne $style) {
            return [string]$style.NameLocal
        }
    } catch {
    }

    return ''
}

function Get-WordStyleKey {
    param([string]$StyleName)

    return ((Normalize-Key $StyleName) -replace '\s+', '')
}

function Get-WordDocumentParagraphItems {
    param($Document)

    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -le $Document.Paragraphs.Count; $i++) {
        $paragraph = $Document.Paragraphs.Item($i)
        $rawText = [string]$paragraph.Range.Text
        $text = $rawText.TrimEnd([char]13, [char]7)
        $items.Add([pscustomobject]@{
            Index     = $i
            Text      = $text
            CleanText = Normalize-Text $text
            StyleName = Get-WordStyleName -Paragraph $paragraph
            Ref       = $paragraph
        })
    }

    return $items
}

function Get-CityListFromWordParagraphs {
    param([System.Collections.Generic.List[object]]$Paragraphs)

    $cities = New-StringList
    $pendingParts = New-Object System.Collections.Generic.List[string]

    foreach ($paragraph in $Paragraphs) {
        $text = $paragraph.CleanText
        if (-not $text) {
            continue
        }

        if ((Get-WordStyleKey $paragraph.StyleName) -eq 'titulo1') {
            if ($pendingParts.Count -gt 0) {
                Add-CityIfMissing -Cities $cities -Name ($pendingParts -join ' ')
                $pendingParts.Clear()
            }

            $pendingParts.Add($text)
            continue
        }

        if ($pendingParts.Count -gt 0) {
            Add-CityIfMissing -Cities $cities -Name ($pendingParts -join ' ')
            $pendingParts.Clear()
        }
    }

    if ($pendingParts.Count -gt 0) {
        Add-CityIfMissing -Cities $cities -Name ($pendingParts -join ' ')
    }

    return $cities
}

function Get-WordBodyStartParagraphIndex {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [System.Collections.Generic.List[string]]$Cities
    )

    $cityKeys = @{}
    foreach ($city in $Cities) {
        $cityKey = Normalize-Key $city
        if ($cityKey) {
            $cityKeys[$cityKey] = $true
        }
    }

    foreach ($paragraph in $Paragraphs) {
        if ((Get-WordStyleKey $paragraph.StyleName) -ne 'titulo1') {
            continue
        }

        if (-not $paragraph.CleanText) {
            continue
        }

        if ($cityKeys.Count -eq 0 -or $cityKeys.ContainsKey((Normalize-Key $paragraph.CleanText))) {
            return $paragraph.Index
        }
    }

    $lines = New-StringList
    foreach ($paragraph in $Paragraphs) {
        $lines.Add($paragraph.CleanText)
    }

    $start = Get-GuideContentStartIndex -Lines $lines -Cities $Cities
    if ($start -lt 0) {
        return -1
    }

    $nonEmptyIndex = 0
    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        if (-not $Paragraphs[$i].CleanText) {
            continue
        }

        if ($nonEmptyIndex -eq $start) {
            return $Paragraphs[$i].Index
        }

        $nonEmptyIndex++
    }

    return -1
}

function Get-WordPageSetupSnapshot {
    param($PageSetup)

    $snapshot = [ordered]@{
        TopMargin                      = $null
        BottomMargin                   = $null
        LeftMargin                     = $null
        RightMargin                    = $null
        HeaderDistance                 = $null
        FooterDistance                 = $null
        PageWidth                      = $null
        PageHeight                     = $null
        Orientation                    = $null
        DifferentFirstPageHeaderFooter = $null
        OddAndEvenPagesHeaderFooter    = $null
        MirrorMargins                  = $null
        Gutter                         = $null
        TextColumnCount                = 0
        TextColumnsEvenlySpaced        = $true
        TextColumns                    = @()
    }

    $columnSnapshot = New-Object System.Collections.Generic.List[object]
    $columnCount = 0
    $evenlySpaced = $true
    try {
        $columnCount = [int]$PageSetup.TextColumns.Count
        $evenlySpaced = [bool]$PageSetup.TextColumns.EvenlySpaced
        for ($i = 1; $i -le $columnCount; $i++) {
            $column = $PageSetup.TextColumns.Item($i)
            $columnSnapshot.Add([pscustomobject]@{
                Width   = [double]$column.Width
                Spacing = [double]$column.SpaceAfter
            })
        }
    } catch {
    }

    foreach ($property in @(
        'TopMargin',
        'BottomMargin',
        'LeftMargin',
        'RightMargin',
        'HeaderDistance',
        'FooterDistance',
        'PageWidth',
        'PageHeight',
        'Orientation',
        'DifferentFirstPageHeaderFooter',
        'OddAndEvenPagesHeaderFooter',
        'MirrorMargins',
        'Gutter'
    )) {
        try {
            $snapshot[$property] = $PageSetup.$property
        } catch {
        }
    }

    $snapshot.TextColumnCount = $columnCount
    $snapshot.TextColumnsEvenlySpaced = $evenlySpaced
    $snapshot.TextColumns = [object[]]($columnSnapshot.ToArray())
    return $snapshot
}

function Set-WordPageSetupFromSnapshot {
    param(
        $PageSetup,
        [hashtable]$Snapshot
    )

    foreach ($property in $Snapshot.Keys) {
        if ($property -in @('TextColumnCount', 'TextColumnsEvenlySpaced', 'TextColumns')) {
            continue
        }

        if ($null -eq $Snapshot[$property]) {
            continue
        }

        try {
            $PageSetup.$property = $Snapshot[$property]
        } catch {
        }
    }

    try {
        $textColumns = $PageSetup.TextColumns
        $columnCount = [int]$Snapshot.TextColumnCount
        if ($columnCount -gt 0) {
            [void]$textColumns.SetCount($columnCount)
            try {
                $textColumns.EvenlySpaced = [bool]$Snapshot.TextColumnsEvenlySpaced
            } catch {
            }

            $savedColumns = @($Snapshot.TextColumns)
            for ($i = 0; $i -lt [Math]::Min($columnCount, $savedColumns.Count); $i++) {
                $column = $textColumns.Item($i + 1)
                try {
                    $column.Width = [double]$savedColumns[$i].Width
                } catch {
                }
                try {
                    $column.SpaceAfter = [double]$savedColumns[$i].Spacing
                } catch {
                }
            }
        }
    } catch {
    }
}

function Reset-WordGuideBodySection {
    param(
        $Document,
        [int]$StartParagraphIndex
    )

    $startParagraph = $Document.Paragraphs.Item($StartParagraphIndex)
    $referenceSection = $startParagraph.Range.Sections.Item(1)
    $snapshot = Get-WordPageSetupSnapshot -PageSetup $referenceSection.PageSetup
    $deleteRange = $Document.Range($startParagraph.Range.Start, $Document.Content.End - 1)
    [void]$deleteRange.Delete()

    if ($Document.Sections.Count -lt 2) {
        $range = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
        [void]$range.InsertBreak(2)
    }

    $bodySection = $Document.Sections.Item($Document.Sections.Count)
    Set-WordPageSetupFromSnapshot -PageSetup $bodySection.PageSetup -Snapshot $snapshot

    return $bodySection
}

function Find-TemplateParagraph {
    param(
        $Document,
        [scriptblock]$Predicate
    )

    for ($i = 1; $i -le $Document.Paragraphs.Count; $i++) {
        $paragraph = $Document.Paragraphs.Item($i)
        if (& $Predicate $paragraph) {
            return $paragraph
        }
    }

    return $null
}

function Get-AdjacentNonEmptyParagraphItem {
    param(
        [System.Collections.Generic.List[object]]$ParagraphItems,
        [int]$Position,
        [ValidateSet(-1, 1)]
        [int]$Direction
    )

    $index = $Position + $Direction
    while ($index -ge 0 -and $index -lt $ParagraphItems.Count) {
        $item = $ParagraphItems[$index]
        if ($item.CleanText) {
            return $item
        }

        $index += $Direction
    }

    return $null
}

function New-StructuredWordEntry {
    param(
        [System.Collections.Generic.List[string]]$CompanyLines,
        [System.Collections.Generic.List[string]]$DiscountLines,
        [System.Collections.Generic.List[string]]$AddressLines,
        [System.Collections.Generic.List[string]]$ContactLines
    )

    $allLines = New-Object System.Collections.Generic.List[string]
    foreach ($collection in @($CompanyLines, $DiscountLines, $AddressLines, $ContactLines)) {
        foreach ($line in $collection) {
            $allLines.Add($line)
        }
    }

    $companyName = Normalize-Text ($CompanyLines -join ' ')
    return [pscustomobject]@{
        Lines         = $allLines
        CompanyLines  = $CompanyLines
        CompanyName   = $companyName
        CompanyKey    = Normalize-Key $companyName
        DiscountLines = $DiscountLines
        AddressLines  = $AddressLines
        ContactLines  = $ContactLines
    }
}

function Parse-ExistingWordModelFromParagraphs {
    param([System.Collections.Generic.List[object]]$ParagraphItems)

    $model = [pscustomobject]@{
        PrefixLines = New-StringList
        Cities      = New-Object System.Collections.Generic.List[object]
    }

    $currentCity = $null
    $currentBucket = $null
    $i = 0

    while ($i -lt $ParagraphItems.Count) {
        $item = $ParagraphItems[$i]
        $text = $item.CleanText
        if (-not $text) {
            $i++
            continue
        }

        $styleKey = Get-WordStyleKey $item.StyleName

        if ($styleKey -eq 'titulo1') {
            $cityLines = New-StringList
            while ($i -lt $ParagraphItems.Count) {
                $cityItem = $ParagraphItems[$i]
                if ((Get-WordStyleKey $cityItem.StyleName) -ne 'titulo1' -or -not $cityItem.CleanText) {
                    break
                }

                $cityLines.Add($cityItem.CleanText)
                $i++
            }

            $currentCity = New-CitySection -CityLines $cityLines
            $model.Cities.Add($currentCity)
            $currentBucket = $null
            continue
        }

        if ($null -eq $currentCity) {
            $model.PrefixLines.Add($text)
            $i++
            continue
        }

        if ($styleKey -eq 'titulo6') {
            $segmentLines = New-StringList
            while ($i -lt $ParagraphItems.Count) {
                $segmentItem = $ParagraphItems[$i]
                if ((Get-WordStyleKey $segmentItem.StyleName) -ne 'titulo6' -or -not $segmentItem.CleanText) {
                    break
                }

                $segmentLines.Add($segmentItem.CleanText)
                $i++
            }

            $currentBucket = New-Bucket -SegmentLines $segmentLines
            $currentCity.Buckets.Add($currentBucket)
            continue
        }

        if ($styleKey -ne 'titulo8') {
            $i++
            continue
        }

        if ($null -eq $currentBucket) {
            $currentBucket = Get-OrCreateDefaultBucket -CitySection $currentCity
        }

        $companyLines = New-StringList
        while ($i -lt $ParagraphItems.Count) {
            $companyItem = $ParagraphItems[$i]
            if ((Get-WordStyleKey $companyItem.StyleName) -ne 'titulo8' -or -not $companyItem.CleanText) {
                break
            }

            $companyLines.Add($companyItem.CleanText)
            $i++
        }

        $discountLines = New-StringList
        $addressLines = New-StringList
        $contactLines = New-StringList

        while ($i -lt $ParagraphItems.Count) {
            $detailItem = $ParagraphItems[$i]
            $detailText = $detailItem.CleanText
            if (-not $detailText) {
                $i++
                continue
            }

            $detailStyleKey = Get-WordStyleKey $detailItem.StyleName
            if ($detailStyleKey -in @('titulo1', 'titulo6', 'titulo8')) {
                break
            }

            if ($detailStyleKey -eq 'corpodetexto') {
                $discountLines.Add($detailText)
                $i++
                continue
            }

            if (Test-IsContact $detailText) {
                $contactLines.Add($detailText)
                $i++
                continue
            }

            if ($discountLines.Count -eq 0 -and (Test-IsDiscountCue $detailText)) {
                $discountLines.Add($detailText)
                $i++
                continue
            }

            $addressLines.Add($detailText)
            $i++
        }

        $currentBucket.Entries.Add((New-StructuredWordEntry -CompanyLines $companyLines -DiscountLines $discountLines -AddressLines $addressLines -ContactLines $contactLines))
    }

    return $model
}

function Normalize-SegmentLinesForCity {
    param(
        [System.Collections.Generic.List[string]]$CityLines,
        [System.Collections.Generic.List[string]]$SegmentLines
    )

    $normalized = New-Object System.Collections.Generic.List[string]
    $cityKey = Normalize-Key ($CityLines -join ' ')

    foreach ($line in @($SegmentLines)) {
        $text = Normalize-Text ([string]$line)
        if (-not $text) {
            continue
        }

        if ($text.Contains('|')) {
            $parts = $text -split '\s*\|\s*', 2
            if ($parts.Count -eq 2 -and (Normalize-Key $parts[0]) -eq $cityKey) {
                $text = Normalize-Text $parts[1]
            }
        }

        $normalized.Add($text)
    }

    Write-Output -NoEnumerate $normalized
}

function Normalize-SegmentEntryForCity {
    param($Entry)

    if ($null -eq $Entry) {
        return
    }

    $normalizedLines = Normalize-SegmentLinesForCity -CityLines $Entry.CityLines -SegmentLines $Entry.SegmentLines
    $Entry.SegmentLines = $normalizedLines
    $Entry.SegmentName = Normalize-Text ($normalizedLines -join ' ')
    $Entry.SegmentKey = Normalize-Key ($normalizedLines -join ' ')
}

function Find-TemplateParagraphByItems {
    param(
        [System.Collections.Generic.List[object]]$ParagraphItems,
        [scriptblock]$Predicate
    )

    for ($i = 0; $i -lt $ParagraphItems.Count; $i++) {
        $item = $ParagraphItems[$i]
        if (& $Predicate $item $i $ParagraphItems) {
            return $item.Ref
        }
    }

    return $null
}

function New-WordBodyTemplateRepository {
    param(
        $TemplateDocument
    )

    $paragraphItems = Get-WordDocumentParagraphItems -Document $TemplateDocument

    $city = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item)
        ((Get-WordStyleKey $item.StyleName) -eq 'titulo1') -and $item.CleanText
    }
    $cityContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'titulo1' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo1')
    }
    $cityGap = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'corpodetexto' -or $item.CleanText) {
            return $false
        }

        $next = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction 1
        return ($null -ne $next -and (Get-WordStyleKey $next.StyleName) -eq 'titulo1')
    }
    $cityTrailingBlank = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'normal' -or $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo1')
    }

    $segment = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item)
        ((Get-WordStyleKey $item.StyleName) -eq 'titulo6') -and $item.CleanText
    }
    $segmentContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'titulo6' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo6')
    }
    $segmentGap = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'corpodetexto' -or $item.CleanText) {
            return $false
        }

        $next = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction 1
        return ($null -ne $next -and (Get-WordStyleKey $next.StyleName) -eq 'titulo6')
    }

    $companyAfterSegment = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'titulo8' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo6')
    }
    $companyAfterEntry = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'titulo8' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'normal')
    }
    $companyContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'titulo8' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo8')
    }

    $discount = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'corpodetexto' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'titulo8')
    }
    $discountContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'corpodetexto' -or -not $item.CleanText) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'corpodetexto')
    }

    $addressFirst = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'normal' -or -not $item.CleanText -or (Test-IsContact $item.CleanText)) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'corpodetexto')
    }
    $addressContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'normal' -or -not $item.CleanText -or (Test-IsContact $item.CleanText)) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Get-WordStyleKey $previous.StyleName) -eq 'normal' -and -not (Test-IsContact $previous.CleanText))
    }

    $contactFirst = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'normal' -or -not $item.CleanText -or -not (Test-IsContact $item.CleanText)) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and -not (Test-IsContact $previous.CleanText))
    }
    $contactContinuation = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'normal' -or -not $item.CleanText -or -not (Test-IsContact $item.CleanText)) {
            return $false
        }

        $previous = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction -1
        return ($null -ne $previous -and (Test-IsContact $previous.CleanText))
    }

    $entryGap = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item, $index, $items)
        if ((Get-WordStyleKey $item.StyleName) -ne 'corpodetexto' -or $item.CleanText) {
            return $false
        }

        $next = Get-AdjacentNonEmptyParagraphItem -ParagraphItems $items -Position $index -Direction 1
        return ($null -ne $next -and (Get-WordStyleKey $next.StyleName) -eq 'titulo8')
    }
    $normalText = Find-TemplateParagraphByItems -ParagraphItems $paragraphItems -Predicate {
        param($item)
        ((Get-WordStyleKey $item.StyleName) -eq 'normal') -and $item.CleanText
    }

    if (
        $null -eq $city -or
        $null -eq $segment -or
        $null -eq $companyAfterSegment -or
        $null -eq $discount -or
        $null -eq $cityTrailingBlank -or
        $null -eq $normalText
    ) {
        throw 'Nao foi possivel identificar todos os paragrafos-modelo no Word base.'
    }

    return [pscustomobject]@{
        City                = $city
        CityContinuation    = $(if ($cityContinuation) { $cityContinuation } else { $city })
        CityGap             = $(if ($cityGap) { $cityGap } else { $entryGap })
        CityTrailingBlank   = $cityTrailingBlank
        Segment             = $segment
        SegmentContinuation = $(if ($segmentContinuation) { $segmentContinuation } else { $segment })
        SegmentGap          = $(if ($segmentGap) { $segmentGap } else { $entryGap })
        CompanyAfterSegment = $companyAfterSegment
        CompanyAfterEntry   = $(if ($companyAfterEntry) { $companyAfterEntry } else { $companyAfterSegment })
        CompanyContinuation = $(if ($companyContinuation) { $companyContinuation } else { $companyAfterSegment })
        Discount            = $discount
        DiscountContinuation= $(if ($discountContinuation) { $discountContinuation } else { $discount })
        AddressFirst        = $(if ($addressFirst) { $addressFirst } else { $normalText })
        AddressContinuation = $(if ($addressContinuation) { $addressContinuation } else { $(if ($addressFirst) { $addressFirst } else { $normalText }) })
        ContactFirst        = $(if ($contactFirst) { $contactFirst } else { $normalText })
        ContactContinuation = $(if ($contactContinuation) { $contactContinuation } else { $(if ($contactFirst) { $contactFirst } else { $normalText }) })
        EntryGap            = $(if ($entryGap) { $entryGap } else { $segmentGap })
    }
}

function Add-ParagraphFromTemplate {
    param(
        $Document,
        $TemplateParagraph,
        [string]$Text = $null
    )

    $range = $Document.Range($Document.Content.End - 1, $Document.Content.End - 1)
    $newText = if ($PSBoundParameters.ContainsKey('Text')) { "$Text`r" } else { "`r" }
    $range.Text = $newText
    $newParagraph = $Document.Paragraphs.Item($Document.Paragraphs.Count - 1)

    try {
        $newParagraph.Range.Style = $TemplateParagraph.Range.Style
    } catch {
    }
    try {
        $newParagraph.Range.ParagraphFormat = $TemplateParagraph.Range.ParagraphFormat
    } catch {
    }
    try {
        $newParagraph.Range.Font = $TemplateParagraph.Range.Font
    } catch {
    }

    return $newParagraph
}

function New-StringListCopy {
    param($Values)

    $list = New-Object System.Collections.Generic.List[string]
    if ($null -eq $Values) {
        Write-Output -NoEnumerate $list
        return
    }

    foreach ($value in @($Values)) {
        $text = Normalize-Text ([string]$value)
        if ($text) {
            $list.Add($text)
        }
    }

    Write-Output -NoEnumerate $list
}

function Convert-LegacyEntryToStructuredEntry {
    param($Entry)

    if ($null -eq $Entry) {
        return [pscustomobject]@{
            Lines         = New-Object System.Collections.Generic.List[string]
            CompanyLines  = New-Object System.Collections.Generic.List[string]
            CompanyName   = ''
            CompanyKey    = ''
            DiscountLines = New-Object System.Collections.Generic.List[string]
            AddressLines  = New-Object System.Collections.Generic.List[string]
            ContactLines  = New-Object System.Collections.Generic.List[string]
        }
    }

    $companyLines = New-StringListCopy $Entry.CompanyLines
    $discountLines = New-StringListCopy $Entry.DiscountLines
    $addressLines = New-StringListCopy $Entry.AddressLines
    $contactLines = New-StringListCopy $Entry.ContactLines

    if ($null -eq $companyLines) { $companyLines = New-Object System.Collections.Generic.List[string] }
    if ($null -eq $discountLines) { $discountLines = New-Object System.Collections.Generic.List[string] }
    if ($null -eq $addressLines) { $addressLines = New-Object System.Collections.Generic.List[string] }
    if ($null -eq $contactLines) { $contactLines = New-Object System.Collections.Generic.List[string] }

    if ($companyLines.Count -eq 0) {
        $lineList = New-StringListCopy $Entry.Lines
        if ($lineList.Count -gt 0) {
            $companyLines.Add($lineList[0])
        }
    }

    if ($discountLines.Count -eq 0 -and $addressLines.Count -eq 0 -and $contactLines.Count -eq 0) {
        $allLines = New-StringListCopy $Entry.Lines
        $startIndex = [Math]::Min($companyLines.Count, $allLines.Count)
        $i = $startIndex

        while ($i -lt $allLines.Count) {
            $line = $allLines[$i]
            if (-not $line) {
                $i++
                continue
            }

            if (Test-IsContact $line) {
                break
            }

            if ($discountLines.Count -eq 0 -and (Test-IsAddressStart $line)) {
                break
            }

            if ($discountLines.Count -gt 0 -and (Test-IsAddressStart $line)) {
                break
            }

            $discountLines.Add($line)
            $i++
        }

        while ($i -lt $allLines.Count) {
            $line = $allLines[$i]
            if (-not $line) {
                $i++
                continue
            }

            if (Test-IsContact $line) {
                break
            }

            $addressLines.Add($line)
            $i++
        }

        while ($i -lt $allLines.Count) {
            $line = $allLines[$i]
            if (-not $line) {
                $i++
                continue
            }

            $contactLines.Add($line)
            $i++
        }
    }

    $allStructuredLines = New-Object System.Collections.Generic.List[string]
    foreach ($collection in @($companyLines, $discountLines, $addressLines, $contactLines)) {
        foreach ($line in $collection) {
            $allStructuredLines.Add($line)
        }
    }

    return [pscustomobject]@{
        Lines         = $allStructuredLines
        CompanyLines  = $companyLines
        CompanyName   = $(if ($Entry.PSObject.Properties['CompanyName']) { $Entry.CompanyName } else { Normalize-Text ($companyLines -join ' ') })
        CompanyKey    = $(if ($Entry.PSObject.Properties['CompanyKey']) { $Entry.CompanyKey } else { Normalize-Key ($companyLines -join ' ') })
        DiscountLines = $discountLines
        AddressLines  = $addressLines
        ContactLines  = $contactLines
    }
}

function Convert-ModelEntriesToStructuredLines {
    param($Model)

    foreach ($city in $Model.Cities) {
        foreach ($bucket in $city.Buckets) {
            for ($i = 0; $i -lt $bucket.Entries.Count; $i++) {
                $bucket.Entries[$i] = Convert-LegacyEntryToStructuredEntry -Entry $bucket.Entries[$i]
            }
        }
    }
}

function Write-WordGuideBodyFromModel {
    param(
        $Document,
        $Model,
        $Templates
    )

    $firstCity = $true
    foreach ($city in $Model.Cities) {
        if (-not $firstCity) {
            [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $Templates.CityGap)
        }

        for ($cityLineIndex = 0; $cityLineIndex -lt $city.CityLines.Count; $cityLineIndex++) {
            $line = $city.CityLines[$cityLineIndex]
            if ($line) {
                $template = if ($cityLineIndex -eq 0) { $Templates.City } else { $Templates.CityContinuation }
                [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $line)
            }
        }

        [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $Templates.CityTrailingBlank)

        $firstBucket = $true
        foreach ($bucket in $city.Buckets) {
            if (-not $firstBucket) {
                [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $Templates.SegmentGap)
            }

            for ($segmentLineIndex = 0; $segmentLineIndex -lt $bucket.SegmentLines.Count; $segmentLineIndex++) {
                $segmentLine = $bucket.SegmentLines[$segmentLineIndex]
                if ($segmentLine) {
                    $template = if ($segmentLineIndex -eq 0) { $Templates.Segment } else { $Templates.SegmentContinuation }
                    [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $segmentLine)
                }
            }

            $firstEntry = $true
            foreach ($entry in $bucket.Entries) {
                for ($companyLineIndex = 0; $companyLineIndex -lt $entry.CompanyLines.Count; $companyLineIndex++) {
                    $companyLine = $entry.CompanyLines[$companyLineIndex]
                    if ($companyLine) {
                        if ($companyLineIndex -eq 0) {
                            $template = if ($firstEntry) { $Templates.CompanyAfterSegment } else { $Templates.CompanyAfterEntry }
                        } else {
                            $template = $Templates.CompanyContinuation
                        }

                        [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $companyLine)
                    }
                }

                for ($discountLineIndex = 0; $discountLineIndex -lt $entry.DiscountLines.Count; $discountLineIndex++) {
                    $discountLine = $entry.DiscountLines[$discountLineIndex]
                    if ($discountLine) {
                        $template = if ($discountLineIndex -eq 0) { $Templates.Discount } else { $Templates.DiscountContinuation }
                        [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $discountLine)
                    }
                }

                for ($addressLineIndex = 0; $addressLineIndex -lt $entry.AddressLines.Count; $addressLineIndex++) {
                    $addressLine = $entry.AddressLines[$addressLineIndex]
                    if ($addressLine) {
                        $template = if ($addressLineIndex -eq 0) { $Templates.AddressFirst } else { $Templates.AddressContinuation }
                        [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $addressLine)
                    }
                }

                for ($contactLineIndex = 0; $contactLineIndex -lt $entry.ContactLines.Count; $contactLineIndex++) {
                    $contactLine = $entry.ContactLines[$contactLineIndex]
                    if ($contactLine) {
                        $template = if ($contactLineIndex -eq 0) { $Templates.ContactFirst } else { $Templates.ContactContinuation }
                        [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $template -Text $contactLine)
                    }
                }

                [void](Add-ParagraphFromTemplate -Document $Document -TemplateParagraph $Templates.EntryGap)
                $firstEntry = $false
            }

            $firstBucket = $false
        }

        $firstCity = $false
    }
}

function Update-WordVersionParagraph {
    param(
        $Document,
        [datetime]$ReleaseDate
    )

    $updated = $false
    $newValue = ('Vers' + [char]0x00E3 + 'o {0:d.MM.yyyy}') -f $ReleaseDate

    for ($i = 1; $i -le $Document.Paragraphs.Count; $i++) {
        $paragraph = $Document.Paragraphs.Item($i)
        $text = Normalize-Text ([string]$paragraph.Range.Text)
        if ((Normalize-Key $text) -like 'vers*') {
            $paragraph.Range.Text = $newValue
            try {
                $paragraph.Range.Style = $Document.Styles.Item($script:WdStyleNormal)
            } catch {
            }
            $updated = $true
            break
        }
    }

    return $updated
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

function Normalize-WordGuideSectionColumns {
    param($Document)

    for ($i = 1; $i -le $Document.Sections.Count; $i++) {
        $section = $Document.Sections.Item($i)
        try {
            $textColumns = $section.PageSetup.TextColumns
            $count = [int]$textColumns.Count
            if ($count -le 2) {
                continue
            }

            [void]$textColumns.SetCount(2)
        } catch {
        }
    }
}

$helperSourcePath = Join-Path $PSScriptRoot 'Guia.WordImport.ps1'
$helperSourceText = Get-Content -LiteralPath $helperSourcePath -Raw
$helperStartMarker = 'function New-StringList'
$helperEndMarker = '$DocumentPath = Resolve-ExistingPathSafe $DocumentPath'
$helperStartIndex = $helperSourceText.IndexOf($helperStartMarker)
$helperEndIndex = $helperSourceText.IndexOf($helperEndMarker)
if ($helperStartIndex -lt 0 -or $helperEndIndex -lt 0 -or $helperEndIndex -le $helperStartIndex) {
    throw 'Nao foi possivel carregar os helpers do importador do guia.'
}

$helperCode = $helperSourceText.Substring($helperStartIndex, $helperEndIndex - $helperStartIndex)
. ([scriptblock]::Create($helperCode))

$DocumentPath = Resolve-ExistingPathSafe $DocumentPath
$WordFilePath = Resolve-ExistingPathSafe $WordFilePath

$paragraphs = Get-WordParagraphs -Path $WordFilePath
$payload = Convert-WordParagraphsToPayload -Paragraphs $paragraphs
if (
    $payload.ContentLines.Count -eq 0 -and
    $payload.SegmentAdditionLines.Count -eq 0 -and
    $payload.CompanyAlterationLines.Count -eq 0 -and
    $payload.SegmentAlterationLines.Count -eq 0 -and
    $payload.CompanyExclusionLines.Count -eq 0 -and
    $payload.SegmentExclusionLines.Count -eq 0
) {
    throw 'No usable content or exclusion rules were found in the Word file.'
}

$word = $null
$templateDocument = $null
$document = $null
$templateCopyPath = $null
$additionEntries = @()
$segmentAdditionEntries = @()
$companyAlterationEntries = @()
$segmentAlterationEntries = @()
$removedCompanies = @()
$removedSegments = @()
$mergeStats = $null
$segmentMergeStats = $null
$companyAlterationStats = $null
$segmentAlterationStats = $null
$versionUpdated = $false

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    $templateCopyPath = Join-Path ([IO.Path]::GetTempPath()) ('guia-word-template-{0}.docx' -f [guid]::NewGuid().ToString('N'))
    Copy-Item -LiteralPath $DocumentPath -Destination $templateCopyPath -Force

    $templateDocument = $word.Documents.Open($templateCopyPath, $false, $true)
    $document = $word.Documents.Open($DocumentPath, $false, $false)
    $templates = New-WordBodyTemplateRepository -TemplateDocument $templateDocument

    $paragraphItems = Get-WordDocumentParagraphItems -Document $document
    $allLines = New-StringList
    foreach ($item in $paragraphItems) {
        if ($item.CleanText) {
            $allLines.Add($item.CleanText)
        }
    }

    $cities = Get-CityListFromIndex -Lines $allLines
    if ($cities.Count -eq 0) {
        $cities = Get-CityListFromWordParagraphs -Paragraphs $paragraphItems
    }

    $bodyStartParagraphIndex = Get-WordBodyStartParagraphIndex -Paragraphs $paragraphItems -Cities $cities
    if ($bodyStartParagraphIndex -lt 0) {
        throw 'Nao foi possivel localizar o inicio do corpo do guia atual.'
    }

    $bodyParagraphItems = New-Object System.Collections.Generic.List[object]
    $existingLines = New-StringList
    foreach ($item in $paragraphItems) {
        if ($item.Index -lt $bodyStartParagraphIndex) {
            continue
        }

        $bodyParagraphItems.Add($item)
        if ($item.CleanText) {
            $existingLines.Add($item.CleanText)
        }
    }

    $cities = Get-CityListFromWordParagraphs -Paragraphs $bodyParagraphItems
    if ($cities.Count -eq 0) {
        $cities = Get-CityListFromIndex -Lines $allLines
    }

    $model = Parse-ExistingWordModelFromParagraphs -ParagraphItems $bodyParagraphItems
    $removedSegments = Remove-ExcludedSegmentsFromModel -Model $model -SegmentExclusionLines $payload.SegmentExclusionLines
    $removedCompanies = Remove-ExcludedEntriesFromModel -Model $model -ExclusionLines $payload.CompanyExclusionLines
    $segmentAdditionEntries = Parse-SegmentAdditionEntries -Lines $payload.SegmentAdditionLines
    foreach ($entry in @($segmentAdditionEntries)) {
        Normalize-SegmentEntryForCity -Entry $entry
    }
    $segmentMergeStats = Merge-SegmentAdditions -Model $model -SegmentAdditionEntries $segmentAdditionEntries
    $additionEntries = Parse-AdditionEntries -Lines $payload.ContentLines
    foreach ($entry in @($additionEntries)) {
        Normalize-SegmentEntryForCity -Entry $entry
    }
    $mergeStats = Merge-AdditionEntries -Model $model -AdditionEntries $additionEntries
    $companyAlterationEntries = Parse-CompanyAlterationEntries -Lines $payload.CompanyAlterationLines
    foreach ($entry in @($companyAlterationEntries)) {
        Normalize-SegmentEntryForCity -Entry $entry
    }
    $companyAlterationStats = Apply-CompanyAlterations -Model $model -CompanyAlterationEntries $companyAlterationEntries
    $segmentAlterationEntries = Parse-SegmentAlterationEntries -Lines $payload.SegmentAlterationLines
    foreach ($entry in @($segmentAlterationEntries)) {
        $entry.OldSegmentLines = Normalize-SegmentLinesForCity -CityLines $entry.CityLines -SegmentLines $entry.OldSegmentLines
        $entry.OldSegmentName = Normalize-Text ($entry.OldSegmentLines -join ' ')
        $entry.OldSegmentKey = Normalize-Key ($entry.OldSegmentLines -join ' ')
        $entry.NewSegmentLines = Normalize-SegmentLinesForCity -CityLines $entry.CityLines -SegmentLines $entry.NewSegmentLines
        $entry.NewSegmentName = Normalize-Text ($entry.NewSegmentLines -join ' ')
        $entry.NewSegmentKey = Normalize-Key ($entry.NewSegmentLines -join ' ')
    }
    $segmentAlterationStats = Apply-SegmentAlterations -Model $model -SegmentAlterationEntries $segmentAlterationEntries
    Sort-ModelEntries -Model $model
    Convert-ModelEntriesToStructuredLines -Model $model

    [void](Reset-WordGuideBodySection -Document $document -StartParagraphIndex $bodyStartParagraphIndex)
    Write-WordGuideBodyFromModel -Document $document -Model $model -Templates $templates
    $versionUpdated = Update-WordVersionParagraph -Document $document -ReleaseDate $ReleaseDate
    Normalize-WordGuideSectionColumns -Document $document
    Update-WordFieldsBestEffort -Document $document
    [void]$document.Save()
} finally {
    if ($null -ne $templateDocument) {
        try {
            [void]$templateDocument.Close($false)
        } catch {
        }
    }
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
    if ($templateCopyPath -and (Test-Path -LiteralPath $templateCopyPath)) {
        try {
            Remove-Item -LiteralPath $templateCopyPath -Force
        } catch {
        }
    }
}

Write-Output "UPDATED_WORD=$WordFilePath"
Write-Output "TARGET_DOCUMENT=$DocumentPath"
Write-Output "ADDITION_BLOCKS=$(@($additionEntries).Count)"
Write-Output "SEGMENT_ADDITION_BLOCKS=$(@($segmentAdditionEntries).Count)"
Write-Output "COMPANY_ALTERATION_BLOCKS=$(@($companyAlterationEntries).Count)"
Write-Output "SEGMENT_ALTERATION_BLOCKS=$(@($segmentAlterationEntries).Count)"
Write-Output "COMPANY_EXCLUSION_RULES=$($payload.CompanyExclusionLines.Count)"
Write-Output "SEGMENT_EXCLUSION_RULES=$($payload.SegmentExclusionLines.Count)"
Write-Output "EXCLUDED_ENTRIES=$($removedCompanies.Count)"
Write-Output "EXCLUDED_SEGMENTS=$($removedSegments.Count)"
Write-Output "REPLACED_ENTRIES=$($mergeStats.ReplacedEntries)"
Write-Output "ADDED_ENTRIES=$($mergeStats.AddedEntries)"
Write-Output "ADDED_SEGMENTS=$($segmentMergeStats.AddedSegments)"
Write-Output "UPDATED_COMPANIES=$($companyAlterationStats.UpdatedCompanies)"
Write-Output "UPDATED_SEGMENTS=$($segmentAlterationStats.UpdatedSegments)"
Write-Output "MERGED_SEGMENTS=$($segmentAlterationStats.MergedSegments)"
Write-Output "MISSING_COMPANY_UPDATES=$($companyAlterationStats.MissingCompanies)"
Write-Output "MISSING_SEGMENT_UPDATES=$($segmentAlterationStats.MissingSegments)"
Write-Output "CREATED_CITIES=$($mergeStats.CreatedCities + $segmentMergeStats.CreatedCities)"
Write-Output "CREATED_SEGMENTS=$($mergeStats.CreatedSegments + $segmentMergeStats.CreatedSegments)"
Write-Output "UPDATED_VERSION=$versionUpdated"
foreach ($segment in $removedSegments) {
    Write-Output "REMOVED_SEGMENT=$segment"
}
foreach ($company in $removedCompanies) {
    Write-Output "REMOVED_COMPANY=$company"
}
