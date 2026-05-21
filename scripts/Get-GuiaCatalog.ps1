param(
    [string]$DocumentPath,
    [datetime]$ReleaseDate = (Get-Date),
    [string]$YearFolderPath
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\Guia.Common.ps1"

function New-StringList {
    return New-Object System.Collections.Generic.List[string]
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

function Normalize-StyleKey {
    param([string]$Text)

    return (Normalize-Key $Text) -replace ' ', ''
}

function Get-CleanDetectionText {
    param([string]$Text)

    $value = Normalize-Text $Text
    $value = $value -replace '^[\.\:\;\,\-\s]+', ''
    return $value.Trim()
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

    $key = Normalize-Key $value
    if ($key -in @('indice', 'indice geral', 'sumario', 'guia', 'guia pax rio verde', 'versao', 'versao digital')) {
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

    return (Normalize-Key $value) -like 'vers*'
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
    param([System.Collections.Generic.List[string]]$Lines)

    $cities = New-StringList
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        $line = Normalize-Text $Lines[$i]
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
            if ($pageIndex -ge $Lines.Count) {
                continue
            }

            if (-not (Test-IsIndexPageNumber $Lines[$pageIndex])) {
                continue
            }

            $nameParts = @()
            $valid = $true
            for ($offset = 0; $offset -lt $span; $offset++) {
                $part = Normalize-Text $Lines[$i + $offset]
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
        [System.Collections.Generic.List[string]]$Lines,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if ($Position -ge $Lines.Count) {
        return 0
    }

    $first = Normalize-Text $Lines[$Position]
    if (-not $first) {
        return 0
    }

    $firstKey = Normalize-Key $first

    foreach ($city in $Cities) {
        $cityKey = Normalize-Key $city
        if ($firstKey -eq $cityKey) {
            return 1
        }

        if (($Position + 1) -lt $Lines.Count) {
            $second = Normalize-Text $Lines[$Position + 1]
            if ($second -and (Normalize-Key "$first $second") -eq $cityKey) {
                return 2
            }
        }

        if (($Position + 2) -lt $Lines.Count) {
            $second = Normalize-Text $Lines[$Position + 1]
            $third = Normalize-Text $Lines[$Position + 2]
            if ($second -and $third -and (Normalize-Key "$first $second $third") -eq $cityKey) {
                return 3
            }
        }
    }

    return 0
}

function Get-GuideContentStartIndex {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [System.Collections.Generic.List[string]]$Cities
    )

    $searchStart = -1
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if (Test-IsGuideIntroMarker $Lines[$i]) {
            $searchStart = $i + 1
        }
    }

    if ($searchStart -lt 0) {
        return -1
    }

    for ($i = $searchStart; $i -lt $Lines.Count; $i++) {
        if ((Get-CityMatchSpan -Lines $Lines -Position $i -Cities $Cities) -gt 0) {
            return $i
        }
    }

    return -1
}

function Test-IsSegmentStart {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if ($Position -ge $Lines.Count) {
        return $false
    }

    $text = $Lines[$Position]
    if (-not $text) {
        return $false
    }

    if ($null -ne $Cities -and (Get-CityMatchSpan -Lines $Lines -Position $Position -Cities $Cities) -gt 0) {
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

    return (Test-IsAllCapsLike $text)
}

function Get-SegmentBlock {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if (-not (Test-IsSegmentStart -Lines $Lines -Position $Position -Cities $Cities)) {
        return $null
    }

    $segmentLines = New-StringList
    $segmentLines.Add($Lines[$Position])
    $i = $Position + 1

    if ($Lines[$Position].EndsWith(':') -and $i -lt $Lines.Count) {
        $candidate = $Lines[$i]
        if (
            $candidate -and
            -not (Test-IsContact $candidate) -and
            -not (Test-IsDiscountCue $candidate) -and
            -not (Test-IsAddressStart $candidate) -and
            -not (Test-IsSegmentStart -Lines $Lines -Position $i -Cities $Cities) -and
            (($null -eq $Cities) -or ((Get-CityMatchSpan -Lines $Lines -Position $i -Cities $Cities) -eq 0))
        ) {
            $segmentLines.Add($candidate)
            $i++
        }
    }

    while ($i -lt $Lines.Count) {
        if ($null -ne $Cities -and (Get-CityMatchSpan -Lines $Lines -Position $i -Cities $Cities) -gt 0) { break }
        if (Test-IsSegmentStart -Lines $Lines -Position $i -Cities $Cities) { break }
        if (Test-IsContact $Lines[$i]) { break }
        if (Test-IsDiscountCue $Lines[$i]) { break }
        if (Test-IsAddressStart $Lines[$i]) { break }
        if (-not (Test-IsAllCapsLike $Lines[$i])) { break }

        $segmentLines.Add($Lines[$i])
        $i++
    }

    return [pscustomobject]@{
        Lines     = $segmentLines
        NextIndex = $i
    }
}

function Get-EntryBlock {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [int]$Position,
        [System.Collections.Generic.List[string]]$Cities
    )

    if ($Position -ge $Lines.Count) {
        return $null
    }

    $companyLines = New-StringList
    $entryLines = New-StringList

    $companyLines.Add($Lines[$Position])
    $entryLines.Add($Lines[$Position])
    $i = $Position + 1

    while ($i -lt $Lines.Count) {
        if ($null -ne $Cities -and (Get-CityMatchSpan -Lines $Lines -Position $i -Cities $Cities) -gt 0) { break }
        if (Test-IsSegmentStart -Lines $Lines -Position $i -Cities $Cities) { break }
        if (Test-IsContact $Lines[$i]) { break }
        if (Test-IsDiscountCue $Lines[$i]) { break }
        if (Test-IsAddressStart $Lines[$i]) { break }

        $companyLines.Add($Lines[$i])
        $entryLines.Add($Lines[$i])
        $i++
    }

    while ($i -lt $Lines.Count) {
        if ($null -ne $Cities -and (Get-CityMatchSpan -Lines $Lines -Position $i -Cities $Cities) -gt 0) { break }
        if (Test-IsSegmentStart -Lines $Lines -Position $i -Cities $Cities) { break }
        if (Test-IsContact $Lines[$i]) { break }

        $entryLines.Add($Lines[$i])
        $i++
    }

    while ($i -lt $Lines.Count -and (Test-IsContact $Lines[$i])) {
        $entryLines.Add($Lines[$i])
        $i++
    }

    $companyName = Normalize-Text ($companyLines -join ' ')
    return [pscustomobject]@{
        Entry = [pscustomobject]@{
            Lines        = $entryLines
            CompanyLines = $companyLines
            CompanyName  = $companyName
            CompanyKey   = Normalize-Key $companyName
        }
        NextIndex = $i
    }
}

function Split-EntryDetailsFromLines {
    param(
        [System.Collections.Generic.List[string]]$CompanyLines,
        [System.Collections.Generic.List[string]]$EntryLines
    )

    $discountLines = New-StringList
    $addressLines = New-StringList
    $contactLines = New-StringList

    $startIndex = 0
    if ($null -ne $CompanyLines) {
        $startIndex = $CompanyLines.Count
    }

    $mode = 'discount'
    for ($i = $startIndex; $i -lt $EntryLines.Count; $i++) {
        $line = $EntryLines[$i]
        if (-not $line) {
            continue
        }

        if (Test-IsContact $line) {
            $mode = 'contact'
        } elseif ($mode -ne 'contact' -and (Test-IsAddressStart $line)) {
            $mode = 'address'
        }

        switch ($mode) {
            'address' {
                $addressLines.Add($line)
            }
            'contact' {
                $contactLines.Add($line)
            }
            default {
                $discountLines.Add($line)
            }
        }
    }

    return [pscustomobject]@{
        DiscountLines = $discountLines
        AddressLines  = $addressLines
        ContactLines  = $contactLines
    }
}

function New-CitySection {
    param([System.Collections.Generic.List[string]]$CityLines)

    return [pscustomobject]@{
        CityLines = $CityLines
        CityName  = Normalize-Text ($CityLines -join ' ')
        CityKey   = Normalize-Key ($CityLines -join ' ')
        Buckets   = New-Object System.Collections.Generic.List[object]
    }
}

function New-Bucket {
    param([System.Collections.Generic.List[string]]$SegmentLines)

    if ($null -eq $SegmentLines) {
        $SegmentLines = New-StringList
    }

    return [pscustomobject]@{
        SegmentLines = $SegmentLines
        SegmentName  = Normalize-Text ($SegmentLines -join ' ')
        SegmentKey   = Normalize-Key ($SegmentLines -join ' ')
        Entries      = New-Object System.Collections.Generic.List[object]
    }
}

function Get-OrCreateDefaultBucket {
    param($CitySection)

    foreach ($bucket in $CitySection.Buckets) {
        if (-not $bucket.SegmentKey) {
            return $bucket
        }
    }

    $bucket = New-Bucket -SegmentLines (New-StringList)
    $CitySection.Buckets.Add($bucket)
    return $bucket
}

function Parse-ExistingGuideModel {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [System.Collections.Generic.List[string]]$Cities = $null
    )

    if ($null -eq $Cities -or $Cities.Count -eq 0) {
        $Cities = Get-CityListFromIndex -Lines $Lines
    }

    $cities = $Cities
    if ($cities.Count -eq 0) {
        throw 'Não foi possível identificar as cidades no guia atual.'
    }

    $start = Get-GuideContentStartIndex -Lines $Lines -Cities $cities

    if ($start -lt 0) {
        throw 'Não foi possível localizar a primeira cidade no guia atual.'
    }

    $model = [pscustomobject]@{
        Cities = New-Object System.Collections.Generic.List[object]
    }

    $currentCity = $null
    $currentBucket = $null
    $i = $start

    while ($i -lt $Lines.Count) {
        $citySpan = Get-CityMatchSpan -Lines $Lines -Position $i -Cities $cities
        if ($citySpan -gt 0) {
            $cityLines = New-StringList
            for ($offset = 0; $offset -lt $citySpan; $offset++) {
                $cityLines.Add($Lines[$i + $offset])
            }

            $currentCity = New-CitySection -CityLines $cityLines
            $model.Cities.Add($currentCity)
            $currentBucket = $null
            $i += $citySpan
            continue
        }

        if ($null -eq $currentCity) {
            $i++
            continue
        }

        $segmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $cities
        if ($null -ne $segmentBlock) {
            $currentBucket = New-Bucket -SegmentLines $segmentBlock.Lines
            $currentCity.Buckets.Add($currentBucket)
            $i = $segmentBlock.NextIndex
            continue
        }

        $entryBlock = Get-EntryBlock -Lines $Lines -Position $i -Cities $cities
        if ($null -eq $entryBlock) {
            break
        }

        if ($null -eq $currentBucket) {
            $currentBucket = Get-OrCreateDefaultBucket -CitySection $currentCity
        }

        $currentBucket.Entries.Add($entryBlock.Entry)
        $i = $entryBlock.NextIndex
    }

    return $model
}

function Get-WordParagraphStyleName {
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

function Get-WordParagraphStyleKey {
    param($Paragraph)

    return Normalize-StyleKey (Get-WordParagraphStyleName -Paragraph $Paragraph)
}

function Get-WordDocumentLines {
    param($Document)

    $lines = New-StringList
    for ($i = 1; $i -le $Document.Paragraphs.Count; $i++) {
        $raw = [string]$Document.Paragraphs.Item($i).Range.Text
        $text = Normalize-Text ($raw.TrimEnd([char]13, [char]7))
        if ($text) {
            $lines.Add($text)
        }
    }

    return $lines
}

function Get-CityListFromWordStyledParagraphs {
    param($Document)

    $cities = New-StringList
    $pendingParts = New-Object System.Collections.Generic.List[string]

    for ($i = 1; $i -le $Document.Paragraphs.Count; $i++) {
        $paragraph = $Document.Paragraphs.Item($i)
        $text = Normalize-Text ([string]$paragraph.Range.Text)
        if (-not $text) {
            continue
        }

        $styleKey = Get-WordParagraphStyleKey -Paragraph $paragraph
        if ($styleKey -eq 'titulo1') {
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

function Resolve-CatalogDocumentPath {
    param(
        [string]$DocumentPath,
        [datetime]$ReleaseDate,
        [string]$YearFolderPath
    )

    if ($DocumentPath) {
        return [pscustomobject]@{
            DocumentPath      = Resolve-ExistingPathSafe $DocumentPath
            SourceReleasePath = $null
        }
    }

    if (-not $YearFolderPath) {
        $YearFolderPath = Get-DefaultYearFolderPath
    }

    $YearFolderPath = Resolve-ExistingPathSafe $YearFolderPath
    $sourceFolder = Get-LatestReleaseFolderBeforeDate -YearFolderPath $YearFolderPath -ReleaseDate $ReleaseDate
    $file = Get-ChildItem -LiteralPath $sourceFolder.FullName -File | Where-Object { $_.Name -like 'Guia Para Altera*o -*.docx' } | Select-Object -First 1
    if ($null -eq $file) {
        throw "Guia Para Alteração não encontrado em $($sourceFolder.FullName)"
    }

    return [pscustomobject]@{
        DocumentPath      = $file.FullName
        SourceReleasePath = $sourceFolder.FullName
    }
}

$resolved = Resolve-CatalogDocumentPath -DocumentPath $DocumentPath -ReleaseDate $ReleaseDate -YearFolderPath $YearFolderPath
$word = $null
$document = $null

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($resolved.DocumentPath, $false, $true)
    $lines = Get-WordDocumentLines -Document $document
    $cities = Get-CityListFromIndex -Lines $lines
    if ($cities.Count -eq 0) {
        $cities = Get-CityListFromWordStyledParagraphs -Document $document
    }
    $model = Parse-ExistingGuideModel -Lines $lines -Cities $cities

    $companies = New-Object System.Collections.Generic.List[object]
    $segments = New-Object System.Collections.Generic.List[object]
    $cities = New-Object System.Collections.Generic.List[object]

    foreach ($city in $model.Cities) {
        $cities.Add([pscustomobject]@{
            CityName    = $city.CityName
            CityKey     = $city.CityKey
            DisplayText = $city.CityName
        })

        foreach ($bucket in $city.Buckets) {
            if ($bucket.SegmentKey) {
                $segments.Add([pscustomobject]@{
                    CityName     = $city.CityName
                    CityKey      = $city.CityKey
                    SegmentName  = $bucket.SegmentName
                    SegmentKey   = $bucket.SegmentKey
                    SegmentLines = @($bucket.SegmentLines)
                    DisplayText  = "$($city.CityName) | $($bucket.SegmentName)"
                    UniqueKey    = "$($city.CityKey)|$($bucket.SegmentKey)"
                })
            }

            foreach ($entry in $bucket.Entries) {
                $entryDetails = Split-EntryDetailsFromLines -CompanyLines $entry.CompanyLines -EntryLines $entry.Lines
                $companies.Add([pscustomobject]@{
                    CityName     = $city.CityName
                    CityKey      = $city.CityKey
                    SegmentName  = $bucket.SegmentName
                    SegmentKey   = $bucket.SegmentKey
                    CompanyName  = $entry.CompanyName
                    CompanyKey   = $entry.CompanyKey
                    SegmentLines = @($bucket.SegmentLines)
                    CompanyLines = @($entry.CompanyLines)
                    DiscountLines = @($entryDetails.DiscountLines)
                    AddressLines = @($entryDetails.AddressLines)
                    ContactLines = @($entryDetails.ContactLines)
                    EntryLines   = @($entry.Lines)
                    DisplayText  = "$($city.CityName) | $($bucket.SegmentName) | $($entry.CompanyName)"
                    UniqueKey    = "$($city.CityKey)|$($bucket.SegmentKey)|$($entry.CompanyKey)"
                })
            }
        }
    }

    $output = [pscustomobject]@{
        SourceDocumentPath = $resolved.DocumentPath
        SourceReleasePath  = $resolved.SourceReleasePath
        Cities             = $cities
        Segments           = $segments
        Companies          = $companies
    }

    $output | ConvertTo-Json -Depth 6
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
