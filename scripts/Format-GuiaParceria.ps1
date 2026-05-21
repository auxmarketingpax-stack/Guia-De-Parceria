param(
    [string]$DocumentPath,
    [switch]$UseActiveDocument,
    [switch]$Save,
    [switch]$ReportOnly
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

$CharacterStyles = [ordered]@{
    City1              = 'titulo'
    City2              = '2titulo'
    SegmentWithCity    = 'subtitulocomtitulo'
    SegmentWithoutCity = 'subtitulosemtitulo'
    Segment2           = '2subtitulo'
    CompanyWithSegment = 'nomecomsubtitulo'
    CompanyWithoutSeg  = 'nomesemsubtitulo'
    Company2           = '2nome'
    Discount           = 'desconto'
    Address            = 'endereco'
    Contact            = 'contato'
}

function Get-InDesignApp {
    $lastError = $null

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $app = $null

        try {
            $app = New-Object -ComObject InDesign.Application.2026
        } catch {
            $lastError = $_
            try {
                $app = New-Object -ComObject InDesign.Application
            } catch {
                $lastError = $_
            }
        }

        if ($null -eq $app) {
            Start-Sleep -Milliseconds 1500
            continue
        }

        try {
            Wait-InDesignAppReady -App $app
            return $app
        } catch {
            $lastError = $_
            Start-Sleep -Milliseconds 1500
        }
    }

    if ($null -ne $lastError) {
        throw $lastError
    }

    throw 'Could not create a usable InDesign COM app.'
}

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

function Normalize-StyleKey {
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
        }
    }

    return $builder.ToString()
}

function Get-CleanDetectionText {
    param([string]$Text)

    $value = Normalize-Text $Text
    $value = $value -replace '^[\.\:\;\,\-\s]+', ''
    return $value.Trim()
}

function Get-BestOpenDocument {
    param($App)

    if ($App.Documents.Count -lt 1) {
        throw 'No document is open in InDesign.'
    }

    $bestDocument = $null
    $bestScore = -1

    for ($d = 1; $d -le $App.Documents.Count; $d++) {
        $document = $App.Documents.Item($d)
        $score = 0

        try {
            $score += [int]$document.Stories.Count * 1000
        } catch {
        }

        try {
            $score += ([string]$document.Name).Length
        } catch {
        }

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
        $text = Normalize-Text $raw

        $items.Add([pscustomobject]@{
            Index = $i
            Text  = $text
            Raw   = $raw
            Ref   = $paragraph
        })
    }

    return $items
}

function Get-GuideStory {
    param($Document)

    $bestStory = $null
    $bestLength = -1

    for ($s = 1; $s -le $Document.Stories.Count; $s++) {
        $story = $Document.Stories.Item($s)
        $content = Normalize-Text ([string]$story.Contents)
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

function Test-IsIndexPageNumber {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $false
    }

    return $value -match '^\d{1,4}$'
}

function Test-IsLikelyIndexNameFragment {
    param([string]$Text)

    $value = Get-CleanDetectionText $Text
    if (-not $value) {
        return $false
    }

    if (-not ($value -match '\p{L}')) {
        return $false
    }

    if (Test-IsIndexPageNumber $value) {
        return $false
    }

    $key = Normalize-StyleKey $value
    if ($key -in @('indice', 'indicegeral', 'sumario', 'guia', 'guiapaxrioverde', 'versao', 'versaodigital')) {
        return $false
    }

    return $true
}

function Get-CityNameFromIndexLine {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $null
    }

    $match = [regex]::Match($value, '^(?<name>.+?)(?:\s*[\.\:\;\-…·•_]+\s*|\s+)(?<page>\d{1,4})$')
    if (-not $match.Success) {
        return $null
    }

    $name = Normalize-Text ($match.Groups['name'].Value -replace '[\.\:\;\-…·•_]+$')
    if (-not (Test-IsLikelyIndexNameFragment $name)) {
        return $null
    }

    return $name
}

function Test-IsVersionMarker {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $false
    }

    return (Normalize-StyleKey $value) -like 'vers*'
}

function Test-IsGuideIntroMarker {
    param([string]$Text)

    return (Test-IsVersionMarker $Text)
}

function Add-CityIfMissing {
    param(
        [System.Collections.Generic.List[string]]$Cities,
        [string]$Name
    )

    $cityName = Normalize-Text $Name
    if ($cityName -and -not $Cities.Contains($cityName)) {
        $Cities.Add($cityName)
    }
}

function Get-CityNameFromIndexLine {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $null
    }

    $match = [regex]::Match($value, '^(?<name>.+?)(?:\s*[.\:\;\-_]+\s*|\s+)(?<page>\d{1,4})$')
    if (-not $match.Success) {
        return $null
    }

    $name = Normalize-Text ($match.Groups['name'].Value -replace '[.\:\;\-_]+$')
    if (-not (Test-IsLikelyIndexNameFragment $name)) {
        return $null
    }

    return $name
}

function Get-CityListFromIndex {
    param([System.Collections.Generic.List[object]]$Paragraphs)

    $cities = New-Object System.Collections.Generic.List[string]

    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        $line = Normalize-Text $Paragraphs[$i].Text
        if (Test-IsVersionMarker $line) {
            break
        }

        $sameLineCity = Get-CityNameFromIndexLine $line
        if ($sameLineCity) {
            Add-CityIfMissing -Cities $cities -Name $sameLineCity
            continue
        }

        foreach ($span in @(3, 2, 1)) {
            $pageIndex = $i + $span
            if ($pageIndex -ge $Paragraphs.Count) {
                continue
            }

            if (-not (Test-IsIndexPageNumber $Paragraphs[$pageIndex].Text)) {
                continue
            }

            $nameParts = @()
            $valid = $true
            for ($offset = 0; $offset -lt $span; $offset++) {
                $part = Normalize-Text $Paragraphs[$i + $offset].Text
                if (-not (Test-IsLikelyIndexNameFragment $part)) {
                    $valid = $false
                    break
                }

                $nameParts += $part
            }

            if (-not $valid) {
                continue
            }

            Add-CityIfMissing -Cities $cities -Name ($nameParts -join ' ')
            $i = $pageIndex
            break
        }

        if (Test-IsVersionMarker $line) {
            break
        }
    }

    return $cities
}

function Test-IsAllCapsLike {
    param([string]$Text)

    $value = Get-CleanDetectionText $Text
    if (-not $value) {
        return $false
    }

    $letters = ($value.ToCharArray() | Where-Object { [char]::IsLetter($_) }) -join ''
    if (-not $letters) {
        return $false
    }

    return $letters -ceq $letters.ToUpper()
}

function Test-IsContact {
    param([string]$Text)

    $value = Get-CleanDetectionText $Text
    if (-not $value) {
        return $false
    }

    return (
        $value -match '(?i)(whatsapp|telefone|fone)' -or
        $value -match '(\(?\d{2}\)?\s*)?\d{4,5}\s*(?:\p{Pd})\s*\d{4}' -or
        $value -match '^\d{4,5}\s*(?:\p{Pd})\s*\d{4}$'
    )
}

function Test-IsDiscountCue {
    param([string]$Text)

    $value = Get-CleanDetectionText $Text
    if (-not $value) {
        return $false
    }

    return (
        $value -match '^(?i)(desc|desconto|valor)' -or
        $value -match '%' -or
        $value -match 'R\$'
    )
}

function Test-IsAddressStart {
    param([string]$Text)

    $value = Get-CleanDetectionText $Text
    if (-not $value) {
        return $false
    }

    return (
        $value -match '^(?i)(rua|r\.|avenida|av\.|alameda|rodovia|rod\.|praca|travessa|tv\.|loja|shopping|setor|residencial|bairro|jardim|parque|quadra|qd\.|lote|lt\.|sala|bloco|hospital|buriti|centro)\b' -or
        $value -match '(?i)\b(shopping|setor|residencial|bairro|jardim|parque|quadra|qd\.|lote|lt\.|drive thru|centro)\b'
    )
}

function Get-CityMatchSpan {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if ($Position -ge $Paragraphs.Count) {
        return 0
    }

    $first = Normalize-Text $Paragraphs[$Position].Text
    if (-not $first) {
        return 0
    }

    $firstKey = Normalize-StyleKey $first

    foreach ($city in $Cities) {
        $cityKey = Normalize-StyleKey $city
        if ($firstKey -eq $cityKey) {
            return 1
        }

        if (($Position + 1) -lt $Paragraphs.Count) {
            $second = Normalize-Text $Paragraphs[$Position + 1].Text
            if ($second -and (Normalize-StyleKey "$first $second") -eq $cityKey) {
                return 2
            }
        }

        if (($Position + 2) -lt $Paragraphs.Count) {
            $second = Normalize-Text $Paragraphs[$Position + 1].Text
            $third = Normalize-Text $Paragraphs[$Position + 2].Text
            if ($second -and $third -and (Normalize-StyleKey "$first $second $third") -eq $cityKey) {
                return 3
            }
        }
    }

    return 0
}

function Test-IsSegmentStart {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if ($Position -ge $Paragraphs.Count) {
        return $false
    }

    $text = $Paragraphs[$Position].Text
    if (-not $text) {
        return $false
    }

    if ((Get-CityMatchSpan -Paragraphs $Paragraphs -Position $Position -Cities $Cities) -gt 0) {
        return $false
    }

    if (Test-IsContact $text) {
        return $false
    }

    if (Test-IsDiscountCue $text) {
        return $false
    }

    if (Test-IsAddressStart $text) {
        return $false
    }

    if ($text.EndsWith(':')) {
        return $true
    }

    if (Test-IsAllCapsLike $text) {
        return $true
    }

    return $false
}

function Set-ParagraphCharacterStyle {
    param(
        $Paragraph,
        $CharacterStyle,
        [switch]$ReportOnly
    )

    $preview = Normalize-Text ([string]$Paragraph.Contents)
    Write-Output ("STYLE {0,-22} -> {1}" -f $CharacterStyle.Name, $preview)

    if (-not $ReportOnly) {
        $Paragraph.AppliedCharacterStyle = $CharacterStyle

        try {
            $text = $Paragraph.Texts.Item(1)
        } catch {
            $text = $null
        }

        if ($null -ne $text) {
            try {
                $text.ClearOverrides()
            } catch {
            }

            try {
                $text.AppliedCharacterStyle = $CharacterStyle
            } catch {
            }

            try {
                for ($r = 1; $r -le $text.TextStyleRanges.Count; $r++) {
                    $text.TextStyleRanges.Item($r).AppliedCharacterStyle = $CharacterStyle
                }
            } catch {
            }
        }

        try {
            $characterCount = [int]$Paragraph.Characters.Count
        } catch {
            $characterCount = 0
        }

        if ($characterCount -le 0) {
            return
        }

        $lastCharacterIndex = if ($characterCount -gt 1) { $characterCount - 1 } else { 1 }

        try {
            $range = $Paragraph.Characters.ItemByRange(
                $Paragraph.Characters.Item(1),
                $Paragraph.Characters.Item($lastCharacterIndex)
            )
            $range.AppliedCharacterStyle = $CharacterStyle
        } catch {
            for ($i = 1; $i -le $lastCharacterIndex; $i++) {
                try {
                    $Paragraph.Characters.Item($i).AppliedCharacterStyle = $CharacterStyle
                } catch {
                }
            }
        }
    }
}

function Update-AllLinksBestEffort {
    param($Document)

    for ($l = 1; $l -le $Document.Links.Count; $l++) {
        $link = $Document.Links.Item($l)
        try {
            [void]$link.Update()
        } catch {
        }
    }
}

function Get-GuideContentStartIndex {
    param(
        [System.Collections.Generic.List[object]]$Paragraphs,
        [System.Collections.Generic.List[string]]$Cities
    )

    $searchStart = -1
    for ($i = 0; $i -lt $Paragraphs.Count; $i++) {
        if (Test-IsGuideIntroMarker $Paragraphs[$i].Text) {
            $searchStart = $i + 1
        }
    }

    if ($searchStart -lt 0) {
        return -1
    }

    for ($i = $searchStart; $i -lt $Paragraphs.Count; $i++) {
        if ((Get-CityMatchSpan -Paragraphs $Paragraphs -Position $i -Cities $Cities) -gt 0) {
            return $i
        }
    }

    return -1
}

function Get-ParagraphVisualLineTexts {
    param($Paragraph)

    $lines = New-Object System.Collections.Generic.List[string]

    try {
        $lineCount = [int]$Paragraph.Lines.Count
    } catch {
        return $lines
    }

    if ($lineCount -lt 2) {
        return $lines
    }

    for ($i = 1; $i -le $lineCount; $i++) {
        try {
            $lineText = Normalize-Text ([string]$Paragraph.Lines.Item($i).Contents)
            if ($lineText) {
                $lines.Add($lineText)
            }
        } catch {
        }
    }

    return $lines
}

function Get-ParagraphPageDocumentOffset {
    param($Paragraph)

    if ($null -eq $Paragraph) {
        return -1
    }

    try {
        if ($Paragraph.ParentTextFrames.Count -lt 1) {
            return -1
        }

        $frame = $Paragraph.ParentTextFrames.Item(1)
        if ($null -eq $frame -or $null -eq $frame.ParentPage) {
            return -1
        }

        return [int]$frame.ParentPage.DocumentOffset
    } catch {
        return -1
    }
}

function Split-PhoneContactLine {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return @()
    }

    $phoneMatches = [regex]::Matches($value, '(\(?\d{2}\)?\s*)?\d{4,5}\s*(?:\p{Pd})\s*\d{4}')
    if ($phoneMatches.Count -lt 2) {
        return @()
    }

    $parts = @($value -split '\s*(?:/|\|)\s*')
    if ($parts.Count -lt 2) {
        return @()
    }

    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($part in $parts) {
        $clean = Normalize-Text $part
        if ($clean) {
            $lines.Add($clean)
        }
    }

    if ($lines.Count -lt 2) {
        return @()
    }

    return @($lines)
}

function Set-ParagraphAsLines {
    param(
        $Paragraph,
        [string[]]$Lines,
        [switch]$ReportOnly
    )

    if ($null -eq $Paragraph -or $null -eq $Lines -or $Lines.Count -lt 2) {
        return $false
    }

    $joined = [string]::Join("`r", @($Lines | Where-Object { $_ }))
    if (-not $joined) {
        return $false
    }

    $current = Normalize-Text ([string]$Paragraph.Contents)
    $target = Normalize-Text ($joined -replace "`r", ' ')
    if ($current -ne $target) {
        return $false
    }

    $newContents = $joined + "`r"
    if ([string]$Paragraph.Contents -eq $newContents) {
        return $false
    }

    Write-Output ("BREAK {0}" -f $joined.Replace("`r", ' | '))
    if (-not $ReportOnly) {
        $Paragraph.Contents = $newContents
    }

    return $true
}

function Normalize-GuideLineBreaks {
    param(
        $Document,
        [switch]$ReportOnly
    )

    for ($pass = 0; $pass -lt 8; $pass++) {
        $story = Get-GuideStory -Document $Document
        $paragraphs = Get-StoryParagraphs -Story $story
        $nonEmpty = New-Object System.Collections.Generic.List[object]

        foreach ($item in $paragraphs) {
            if ($item.Text) {
                $nonEmpty.Add($item)
            }
        }

        $cities = Get-CityListFromIndex -Paragraphs $nonEmpty
        if ($cities.Count -eq 0) {
            return
        }

        $start = Get-GuideContentStartIndex -Paragraphs $nonEmpty -Cities $cities

        if ($start -lt 0) {
            return
        }

        $changed = $false
        $context = 'after_entry'
        $segmentIsOpen = $false
        $i = $start

        while ($i -lt $nonEmpty.Count) {
            $item = $nonEmpty[$i]
            $text = $item.Text

            $citySpan = Get-CityMatchSpan -Paragraphs $nonEmpty -Position $i -Cities $cities
            if ($citySpan -gt 0) {
                $visualLines = Get-ParagraphVisualLineTexts -Paragraph $item.Ref
                if ($visualLines.Count -gt 1 -and (Set-ParagraphAsLines -Paragraph $item.Ref -Lines $visualLines -ReportOnly:$ReportOnly)) {
                    $changed = $true
                    break
                }

                $context = 'after_city'
                $segmentIsOpen = $false
                $i += $citySpan
                continue
            }

            if (Test-IsSegmentStart -Paragraphs $nonEmpty -Position $i -Cities $cities) {
                $visualLines = Get-ParagraphVisualLineTexts -Paragraph $item.Ref
                if ($visualLines.Count -gt 1 -and (Set-ParagraphAsLines -Paragraph $item.Ref -Lines $visualLines -ReportOnly:$ReportOnly)) {
                    $changed = $true
                    break
                }

                $j = $i + 1
                while ($j -lt $nonEmpty.Count) {
                    $candidate = $nonEmpty[$j].Text
                    if (-not $candidate) { break }
                    if ((Get-CityMatchSpan -Paragraphs $nonEmpty -Position $j -Cities $cities) -gt 0) { break }
                    if (Test-IsContact $candidate) { break }
                    if (Test-IsDiscountCue $candidate) { break }
                    if (Test-IsAddressStart $candidate) { break }
                    if (-not (Test-IsAllCapsLike $candidate)) { break }

                    $tailVisualLines = Get-ParagraphVisualLineTexts -Paragraph $nonEmpty[$j].Ref
                    if ($tailVisualLines.Count -gt 1 -and (Set-ParagraphAsLines -Paragraph $nonEmpty[$j].Ref -Lines $tailVisualLines -ReportOnly:$ReportOnly)) {
                        $changed = $true
                        break
                    }

                    $j++
                }

                if ($changed) {
                    break
                }

                $context = 'after_segment'
                $segmentIsOpen = $true
                $i = $j
                continue
            }

            if (Test-IsContact $text) {
                $contactLines = Split-PhoneContactLine -Text $text
                if ($contactLines.Count -gt 1 -and (Set-ParagraphAsLines -Paragraph $item.Ref -Lines $contactLines -ReportOnly:$ReportOnly)) {
                    $changed = $true
                    break
                }

                $i++
                continue
            }

            if (-not (Test-IsDiscountCue $text) -and -not (Test-IsAddressStart $text)) {
                $visualLines = Get-ParagraphVisualLineTexts -Paragraph $item.Ref
                if ($visualLines.Count -gt 1 -and (Set-ParagraphAsLines -Paragraph $item.Ref -Lines $visualLines -ReportOnly:$ReportOnly)) {
                    $changed = $true
                    break
                }
            }

            $context = 'after_entry'
            $segmentIsOpen = $false
            $i++
        }

        if (-not $changed) {
            break
        }
    }
}

function Get-StyleByName {
    param($Document, [string]$Name)

    $wanted = Normalize-StyleKey $Name
    for ($i = 1; $i -le $Document.CharacterStyles.Count; $i++) {
        $style = $Document.CharacterStyles.Item($i)
        if ((Normalize-StyleKey ([string]$style.Name)) -eq $wanted) {
            return $style
        }
    }

    throw "Character style not found: $Name"
}

function Remove-EmptyPagesBestEffort {
    param(
        $Document,
        [int]$ProtectedPageOffset = -1
    )

    if ($null -eq $Document) {
        return
    }

    for ($p = $Document.Pages.Count; $p -ge 1; $p--) {
        if ($Document.Pages.Count -le 1) {
            break
        }

        $page = $Document.Pages.Item($p)
        try {
            if ($ProtectedPageOffset -ge 0 -and [int]$page.DocumentOffset -lt $ProtectedPageOffset) {
                continue
            }
        } catch {
        }
        $hasNonTextItems = $false
        $pageText = New-Object System.Text.StringBuilder

        for ($i = 1; $i -le $page.PageItems.Count; $i++) {
            $item = $page.PageItems.Item($i)
            $itemType = ''
            try {
                $itemType = [string]$item.GetType().Name
            } catch {
            }

            $isTextLike = $false
            try {
                $null = $item.ParentStory
                $isTextLike = $true
            } catch {
            }

            if ($isTextLike) {
                try {
                    [void]$pageText.Append(' ')
                    [void]$pageText.Append((Normalize-Text ([string]$item.Contents)))
                } catch {
                }
                continue
            }

            $hasNonTextItems = $true
            break
        }

        if ($hasNonTextItems) {
            continue
        }

        $textValue = Normalize-Text $pageText.ToString()
        $textLetters = $textValue -replace '[^A-Za-zÀ-ÿ]', ''
        if (-not $textLetters) {
            try {
                [void]$page.Delete()
                Write-Output "REMOVED_EMPTY_PAGE=$p"
            } catch {
            }
        }
    }
}

function Apply-GuideFormatting {
    param(
        $Document,
        [switch]$ReportOnly
    )

    $story = Get-GuideStory -Document $Document
    $paragraphs = Get-StoryParagraphs -Story $story
    $nonEmpty = New-Object System.Collections.Generic.List[object]

    foreach ($item in $paragraphs) {
        if ($item.Text) {
            $nonEmpty.Add($item)
        }
    }

    $cities = Get-CityListFromIndex -Paragraphs $nonEmpty
    if ($cities.Count -eq 0) {
        throw 'Could not identify cities from the index.'
    }

    $styles = @{
        City1 = Get-StyleByName $Document $CharacterStyles.City1
        City2 = Get-StyleByName $Document $CharacterStyles.City2
        SegmentWithCity = Get-StyleByName $Document $CharacterStyles.SegmentWithCity
        SegmentWithoutCity = Get-StyleByName $Document $CharacterStyles.SegmentWithoutCity
        Segment2 = Get-StyleByName $Document $CharacterStyles.Segment2
        CompanyWithSegment = Get-StyleByName $Document $CharacterStyles.CompanyWithSegment
        CompanyWithoutSeg = Get-StyleByName $Document $CharacterStyles.CompanyWithoutSeg
        Company2 = Get-StyleByName $Document $CharacterStyles.Company2
        Discount = Get-StyleByName $Document $CharacterStyles.Discount
        Address = Get-StyleByName $Document $CharacterStyles.Address
        Contact = Get-StyleByName $Document $CharacterStyles.Contact
    }

    $start = Get-GuideContentStartIndex -Paragraphs $nonEmpty -Cities $cities

    if ($start -lt 0) {
        throw 'Could not find the first city section.'
    }

    $context = 'after_entry'
    $segmentIsOpen = $false
    $i = $start

    while ($i -lt $nonEmpty.Count) {
        $item = $nonEmpty[$i]
        $text = $item.Text

        $citySpan = Get-CityMatchSpan -Paragraphs $nonEmpty -Position $i -Cities $cities
        if ($citySpan -gt 0) {
            Set-ParagraphCharacterStyle -Paragraph $item.Ref -CharacterStyle $styles.City1 -ReportOnly:$ReportOnly
            if ($citySpan -eq 2) {
                Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i + 1].Ref -CharacterStyle $styles.City2 -ReportOnly:$ReportOnly
            } elseif ($citySpan -eq 3) {
                Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i + 1].Ref -CharacterStyle $styles.City2 -ReportOnly:$ReportOnly
                Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i + 2].Ref -CharacterStyle $styles.City2 -ReportOnly:$ReportOnly
            }

            $context = 'after_city'
            $segmentIsOpen = $false
            $i += $citySpan
            continue
        }

        if (Test-IsSegmentStart -Paragraphs $nonEmpty -Position $i -Cities $cities) {
            $segmentStyle = if ($context -eq 'after_city') { $styles.SegmentWithCity } else { $styles.SegmentWithoutCity }
            Set-ParagraphCharacterStyle -Paragraph $item.Ref -CharacterStyle $segmentStyle -ReportOnly:$ReportOnly

            if ($text.EndsWith(':') -and ($i + 1) -lt $nonEmpty.Count) {
                $nextText = $nonEmpty[$i + 1].Text
                if ($nextText -and -not (Test-IsDiscountCue $nextText) -and -not (Test-IsAddressStart $nextText) -and -not (Test-IsContact $nextText)) {
                    Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i + 1].Ref -CharacterStyle $styles.SegmentWithoutCity -ReportOnly:$ReportOnly
                    $i += 2

                    $tail = New-Object System.Collections.Generic.List[object]
                    while ($i -lt $nonEmpty.Count) {
                        if ((Get-CityMatchSpan -Paragraphs $nonEmpty -Position $i -Cities $cities) -gt 0) { break }
                        if (Test-IsSegmentStart -Paragraphs $nonEmpty -Position $i -Cities $cities) { break }
                        if (Test-IsContact $nonEmpty[$i].Text) { break }
                        $tail.Add($nonEmpty[$i])
                        $i++
                    }

                    $addressAt = -1
                    for ($t = 0; $t -lt $tail.Count; $t++) {
                        if (Test-IsAddressStart $tail[$t].Text) {
                            $addressAt = $t
                            break
                        }
                    }

                    for ($t = 0; $t -lt $tail.Count; $t++) {
                        $styleToUse = if ($addressAt -ge 0 -and $t -ge $addressAt) { $styles.Address } else { $styles.Discount }
                        Set-ParagraphCharacterStyle -Paragraph $tail[$t].Ref -CharacterStyle $styleToUse -ReportOnly:$ReportOnly
                    }

                    while ($i -lt $nonEmpty.Count -and (Test-IsContact $nonEmpty[$i].Text)) {
                        Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i].Ref -CharacterStyle $styles.Contact -ReportOnly:$ReportOnly
                        $i++
                    }

                    $context = 'after_entry'
                    $segmentIsOpen = $true
                    continue
                }
            }

            $j = $i + 1
            while ($j -lt $nonEmpty.Count) {
                $candidate = $nonEmpty[$j].Text
                if (-not $candidate) { break }
                if ((Get-CityMatchSpan -Paragraphs $nonEmpty -Position $j -Cities $cities) -gt 0) { break }
                if (Test-IsContact $candidate) { break }
                if (Test-IsDiscountCue $candidate) { break }
                if (Test-IsAddressStart $candidate) { break }
                if (-not (Test-IsAllCapsLike $candidate)) { break }

                Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$j].Ref -CharacterStyle $styles.Segment2 -ReportOnly:$ReportOnly
                $j++
            }

            $context = 'after_segment'
            $segmentIsOpen = $true
            $i = $j
            continue
        }

        $companyStyle = if ($segmentIsOpen) { $styles.CompanyWithSegment } else { $styles.CompanyWithoutSeg }
        Set-ParagraphCharacterStyle -Paragraph $item.Ref -CharacterStyle $companyStyle -ReportOnly:$ReportOnly

        $i++
        while ($i -lt $nonEmpty.Count) {
            $candidate = $nonEmpty[$i].Text
            if ((Get-CityMatchSpan -Paragraphs $nonEmpty -Position $i -Cities $cities) -gt 0) { break }
            if (Test-IsSegmentStart -Paragraphs $nonEmpty -Position $i -Cities $cities) { break }
            if (Test-IsContact $candidate) { break }
            if (Test-IsDiscountCue $candidate) { break }
            if (Test-IsAddressStart $candidate) { break }

            Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i].Ref -CharacterStyle $styles.Company2 -ReportOnly:$ReportOnly
            $i++
        }

        $tail = New-Object System.Collections.Generic.List[object]
        while ($i -lt $nonEmpty.Count) {
            if ((Get-CityMatchSpan -Paragraphs $nonEmpty -Position $i -Cities $cities) -gt 0) { break }
            if (Test-IsSegmentStart -Paragraphs $nonEmpty -Position $i -Cities $cities) { break }
            if (Test-IsContact $nonEmpty[$i].Text) { break }
            $tail.Add($nonEmpty[$i])
            $i++
        }

        $addressAt = -1
        for ($t = 0; $t -lt $tail.Count; $t++) {
            if (Test-IsAddressStart $tail[$t].Text) {
                $addressAt = $t
                break
            }
        }

        for ($t = 0; $t -lt $tail.Count; $t++) {
            $styleToUse = if ($addressAt -ge 0 -and $t -ge $addressAt) { $styles.Address } else { $styles.Discount }
            Set-ParagraphCharacterStyle -Paragraph $tail[$t].Ref -CharacterStyle $styleToUse -ReportOnly:$ReportOnly
        }

        while ($i -lt $nonEmpty.Count -and (Test-IsContact $nonEmpty[$i].Text)) {
            Set-ParagraphCharacterStyle -Paragraph $nonEmpty[$i].Ref -CharacterStyle $styles.Contact -ReportOnly:$ReportOnly
            $i++
        }

        $context = 'after_entry'
    }
}

$app = Get-InDesignApp
$openedHere = $false

if (-not $UseActiveDocument -and -not $DocumentPath) {
    $UseActiveDocument = $true
}

if (-not $UseActiveDocument) {
    $DocumentPath = Resolve-ExistingPathSafe $DocumentPath
}

if ($UseActiveDocument) {
    $document = Get-BestOpenDocument -App $app
} else {
    $document = Open-InDesignDocument -App $app -Path $DocumentPath
    $openedHere = $true
}

Update-AllLinksBestEffort -Document $document
Normalize-GuideLineBreaks -Document $document -ReportOnly:$ReportOnly
Apply-GuideFormatting -Document $document -ReportOnly:$ReportOnly
Normalize-GuideLineBreaks -Document $document -ReportOnly:$ReportOnly
Apply-GuideFormatting -Document $document -ReportOnly:$ReportOnly
if (-not $ReportOnly) {
    $protectedPageOffset = -1
    try {
        $story = Get-GuideStory -Document $document
        $paragraphs = Get-StoryParagraphs -Story $story
        $nonEmpty = New-Object System.Collections.Generic.List[object]
        foreach ($item in $paragraphs) {
            if ($item.Text) {
                $nonEmpty.Add($item)
            }
        }

        $cities = Get-CityListFromIndex -Paragraphs $nonEmpty
        if ($cities.Count -gt 0) {
            $start = Get-GuideContentStartIndex -Paragraphs $nonEmpty -Cities $cities
            if ($start -ge 0) {
                $protectedPageOffset = Get-ParagraphPageDocumentOffset -Paragraph $nonEmpty[$start].Ref
            }
        }
    } catch {
    }

    Remove-EmptyPagesBestEffort -Document $document -ProtectedPageOffset $protectedPageOffset
}

if ($Save -and -not $ReportOnly) {
    [void]$document.Save()
}

if ($openedHere) {
    Close-InDesignDocumentNoSave -Document $document
}

