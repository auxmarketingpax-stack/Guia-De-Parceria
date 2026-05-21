param(
    [string]$DocumentPath,
    [switch]$UseActiveDocument,
    [datetime]$ReleaseDate = (Get-Date),
    [switch]$Save
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$script:OpeningUpdateLogs = New-Object System.Collections.Generic.List[string]

function Normalize-Text {
    param([string]$Text)

    if ($null -eq $Text) {
        return ''
    }

    $value = [string]$Text
    $value = $value -replace [regex]::Escape([string][char]0xFEFF), ''
    $value = $value -replace '[\r\n]+', ' '
    $value = $value -replace '\s+', ' '
    return $value.Trim()
}

function Normalize-Key {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return ''
    }

    $decomposed = $value.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder

    foreach ($char in $decomposed.ToCharArray()) {
        $category = [Globalization.CharUnicodeInfo]::GetUnicodeCategory($char)
        if ($category -eq [Globalization.UnicodeCategory]::NonSpacingMark) {
            continue
        }

        if ([char]::IsLetterOrDigit($char)) {
            [void]$builder.Append([char]::ToLowerInvariant($char))
            continue
        }

        if ([char]::IsWhiteSpace($char) -or $char -in '-', '/', '&', '.') {
            [void]$builder.Append(' ')
        }
    }

    return (($builder.ToString() -replace '\s+', ' ').Trim())
}

function Test-IsVersionMarker {
    param([string]$Text)

    return (Normalize-Key $Text) -like 'vers*'
}

function Get-GuideStory {
    param($Document)

    $bestStory = $null
    $bestLength = -1

    for ($i = 1; $i -le $Document.Stories.Count; $i++) {
        $story = $Document.Stories.Item($i)
        $length = (Normalize-Text ([string]$story.Contents)).Length
        if ($length -gt $bestLength) {
            $bestLength = $length
            $bestStory = $story
        }
    }

    if ($null -eq $bestStory) {
        throw 'No usable story was found in the document.'
    }

    return $bestStory
}

function Get-BestOpenDocument {
    param($App)

    if ($App.Documents.Count -lt 1) {
        throw 'No document is open in InDesign.'
    }

    $bestDocument = $null
    $bestScore = -1

    for ($i = 1; $i -le $App.Documents.Count; $i++) {
        $document = $App.Documents.Item($i)
        $score = 0

        try { $score += [int]$document.Stories.Count * 1000 } catch {}
        try { $score += ([string]$document.Name).Length } catch {}

        if ($score -gt $bestScore) {
            $bestScore = $score
            $bestDocument = $document
        }
    }

    if ($null -eq $bestDocument) {
        throw 'Could not identify the best open document.'
    }

    return $bestDocument
}

function Get-StoryParagraphs {
    param($Story)

    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -le $Story.Paragraphs.Count; $i++) {
        $paragraph = $Story.Paragraphs.Item($i)
        $raw = [string]$paragraph.Contents
        $items.Add([pscustomobject]@{
            Index = $i
            Raw   = $raw
            Text  = Normalize-Text $raw
            Ref   = $paragraph
        })
    }

    return $items
}

function Get-ParagraphPageLabel {
    param($Paragraph)

    try {
        if ($Paragraph.ParentTextFrames.Count -lt 1) {
            return ''
        }

        $frame = $Paragraph.ParentTextFrames.Item(1)
        if ($null -eq $frame -or $null -eq $frame.ParentPage) {
            return ''
        }

        $page = $frame.ParentPage
        $pageName = Normalize-Text ([string]$page.Name)
        if ($pageName) {
            return $pageName
        }

        return ([int]$page.DocumentOffset + 1).ToString()
    } catch {
        return ''
    }
}

function Replace-ParagraphMatchPreserveFormatting {
    param(
        $Paragraph,
        [string]$Pattern,
        [string]$Replacement,
        [switch]$RequireEndOfParagraph
    )

    $rawText = [string]$Paragraph.Contents
    if (-not $rawText) {
        return $false
    }

    $match = [regex]::Match($rawText, $Pattern, [Text.RegularExpressions.RegexOptions]::Singleline)
    if (-not $match.Success) {
        return $false
    }

    if ($RequireEndOfParagraph) {
        $tail = $rawText.Substring($match.Index + $match.Length)
        if (($tail -replace '[\r\n]+', '') -match '\S') {
            return $false
        }
    }

    $newRawText = $rawText.Remove($match.Index, $match.Length).Insert($match.Index, $Replacement)
    if ($newRawText -eq $rawText) {
        return $false
    }

    $Paragraph.Contents = $newRawText
    return $true
}

function Get-CityEntriesFromOpening {
    param([System.Collections.Generic.List[object]]$Paragraphs)

    $entries = New-Object System.Collections.Generic.List[object]

    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        $line = $Paragraphs[$i].Text
        if (Test-IsVersionMarker $line) {
            break
        }

        $sameLineMatch = [regex]::Match($line, '^(?<name>.+?)\s+(?<page>\d{1,4})$')
        if ($sameLineMatch.Success) {
            $cityName = Normalize-Text $sameLineMatch.Groups['name'].Value
            if ($cityName) {
                $entries.Add([pscustomobject]@{
                    CityName      = $cityName
                    CityKey       = Normalize-Key $cityName
                    PageLineIndex = $i
                    Mode          = 'same_line'
                })
                continue
            }
        }

        foreach ($span in 3, 2, 1) {
            $pageIndex = $i + $span
            if ($pageIndex -ge $Paragraphs.Count) {
                continue
            }

            if ($Paragraphs[$pageIndex].Text -notmatch '^\d{1,4}$') {
                continue
            }

            $parts = @()
            $valid = $true
            for ($offset = 0; $offset -lt $span; $offset++) {
                $part = $Paragraphs[$i + $offset].Text
                if (-not $part -or (Test-IsVersionMarker $part)) {
                    $valid = $false
                    break
                }
                $parts += $part
            }

            if (-not $valid) {
                continue
            }

            $cityName = Normalize-Text ($parts -join ' ')
            if ($cityName) {
                $entries.Add([pscustomobject]@{
                    CityName      = $cityName
                    CityKey       = Normalize-Key $cityName
                    PageLineIndex = $pageIndex
                    Mode          = 'split_page'
                })
                $i = $pageIndex
                break
            }
        }
    }

    return $entries
}

function Get-GuideContentStartIndex {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [string[]]$CityKeys
    )

    $searchStart = -1
    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        if (Test-IsVersionMarker $Paragraphs[$i].Text) {
            $searchStart = $i + 1
        }
    }

    if ($searchStart -lt 0) {
        return -1
    }

    for ($i = $searchStart; $i -lt $Paragraphs.Count; $i++) {
        $first = Normalize-Key $Paragraphs[$i].Text
        if ($CityKeys -contains $first) {
            return $i
        }

        if (($i + 1) -lt $Paragraphs.Count) {
            $two = Normalize-Key ($Paragraphs[$i].Text + ' ' + $Paragraphs[$i + 1].Text)
            if ($CityKeys -contains $two) {
                return $i
            }
        }

        if (($i + 2) -lt $Paragraphs.Count) {
            $three = Normalize-Key ($Paragraphs[$i].Text + ' ' + $Paragraphs[$i + 1].Text + ' ' + $Paragraphs[$i + 2].Text)
            if ($CityKeys -contains $three) {
                return $i
            }
        }
    }

    return -1
}

function Get-CityPageMap {
    param([System.Collections.Generic.List[object]]$Paragraphs)

    $entries = Get-CityEntriesFromOpening -Paragraphs $Paragraphs
    $cityKeys = @($entries | ForEach-Object { $_.CityKey } | Select-Object -Unique)
    $map = @{}

    $start = Get-GuideContentStartIndex -Paragraphs $Paragraphs -CityKeys $cityKeys
    if ($start -lt 0) {
        return $map
    }

    for ($i = $start; $i -lt $Paragraphs.Count; $i++) {
        foreach ($entry in $entries) {
            $key1 = Normalize-Key $Paragraphs[$i].Text
            $key2 = if (($i + 1) -lt $Paragraphs.Count) { Normalize-Key ($Paragraphs[$i].Text + ' ' + $Paragraphs[$i + 1].Text) } else { '' }
            $key3 = if (($i + 2) -lt $Paragraphs.Count) { Normalize-Key ($Paragraphs[$i].Text + ' ' + $Paragraphs[$i + 1].Text + ' ' + $Paragraphs[$i + 2].Text) } else { '' }

            if ($entry.CityKey -in @($key1, $key2, $key3)) {
                if (-not $map.ContainsKey($entry.CityKey)) {
                    $map[$entry.CityKey] = Get-ParagraphPageLabel -Paragraph $Paragraphs[$i].Ref
                }
                break
            }
        }
    }

    return $map
}

function Get-NextVersionText {
    param(
        [string]$CurrentText,
        [datetime]$ReleaseDate
    )

    $match = [regex]::Match($CurrentText, '(?<major>\d{1,2})\.(?<month>\d{2})\.(?<year>\d{4})')
    if (-not $match.Success) {
        return ('01.{0:MM}.{0:yyyy}' -f $ReleaseDate)
    }

    $major = [int]$match.Groups['major'].Value
    $month = [int]$match.Groups['month'].Value
    $year = [int]$match.Groups['year'].Value

    if ($month -eq $ReleaseDate.Month -and $year -eq $ReleaseDate.Year) {
        $major++
    } else {
        $major = 1
    }

    return ('{0:00}.{1:00}.{2:0000}' -f $major, $ReleaseDate.Month, $ReleaseDate.Year)
}

function Update-IndexPageNumbers {
    param([System.Collections.Generic.List[object]]$Paragraphs)

    $updated = 0
    $entries = Get-CityEntriesFromOpening -Paragraphs $Paragraphs
    $pageMap = Get-CityPageMap -Paragraphs $Paragraphs

    foreach ($entry in $entries) {
        if (-not $pageMap.ContainsKey($entry.CityKey)) {
            continue
        }

        $targetPage = [string]$pageMap[$entry.CityKey]
        if (-not $targetPage) {
            continue
        }

        $paragraph = $Paragraphs[$entry.PageLineIndex].Ref
        $rawText = [string]$paragraph.Contents
        $pattern = if ($entry.Mode -eq 'same_line') { '\d{1,4}(?=\s*\r?$)' } else { '\d{1,4}' }
        $match = [regex]::Match($rawText, $pattern)
        if (-not $match.Success -or $match.Value -eq $targetPage) {
            continue
        }

        $replaced = Replace-ParagraphMatchPreserveFormatting -Paragraph $paragraph -Pattern $pattern -Replacement $targetPage -RequireEndOfParagraph:($entry.Mode -eq 'same_line')
        if (-not $replaced) {
            continue
        }

        $script:OpeningUpdateLogs.Add("UPDATED_SUMMARY_PAGE=$($entry.CityName)|$targetPage")
        $updated++
    }

    return $updated
}

function Update-VersionParagraph {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [datetime]$ReleaseDate
    )

    $updated = 0
    $lastVersionIndex = -1

    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        if (Test-IsVersionMarker $Paragraphs[$i].Text) {
            $lastVersionIndex = $i
        }
    }

    if ($lastVersionIndex -lt 0) {
        return $updated
    }

    $paragraph = $Paragraphs[$lastVersionIndex].Ref
    $rawText = [string]$paragraph.Contents
    $match = [regex]::Match($rawText, '\d{1,2}\.\d{2}\.\d{4}')
    if (-not $match.Success) {
        return $updated
    }

    $newVersion = Get-NextVersionText -CurrentText $rawText -ReleaseDate $ReleaseDate
    if ($match.Value -eq $newVersion) {
        return $updated
    }

    if (Replace-ParagraphMatchPreserveFormatting -Paragraph $paragraph -Pattern '\d{1,2}\.\d{2}\.\d{4}' -Replacement $newVersion) {
        $script:OpeningUpdateLogs.Add("UPDATED_VERSION=$newVersion")
        $updated++
    }

    return $updated
}

$app = Get-InDesignApp
$document = $null
$openedHere = $false

if (-not $UseActiveDocument -and -not $DocumentPath) {
    $UseActiveDocument = $true
}

try {
    if ($UseActiveDocument) {
        $document = Get-BestOpenDocument -App $app
    } else {
        $DocumentPath = Resolve-ExistingPathSafe $DocumentPath
        $document = Open-InDesignDocument -App $app -Path $DocumentPath
        $openedHere = $true
    }

    $story = Get-GuideStory -Document $document
    $paragraphs = Get-StoryParagraphs -Story $story

    $updatedSummaryCount = Update-IndexPageNumbers -Paragraphs $paragraphs
    $paragraphs = Get-StoryParagraphs -Story $story
    $updatedVersionCount = Update-VersionParagraph -Paragraphs $paragraphs -ReleaseDate $ReleaseDate

    foreach ($line in $script:OpeningUpdateLogs) {
        Write-Output $line
    }

    Write-Output "UPDATED_SUMMARY_COUNT=$updatedSummaryCount"
    Write-Output "UPDATED_VERSION_COUNT=$updatedVersionCount"

    if ($Save) {
        [void]$document.Save()
        if (-not $UseActiveDocument) {
            Write-Output "OPENING_UPDATED=$DocumentPath"
        }
    }
} catch {
    throw "Update-GuiaOpening failed. $($_.Exception.Message)"
} finally {
    if ($openedHere) {
        Close-InDesignDocumentNoSave -Document $document
    }
}
