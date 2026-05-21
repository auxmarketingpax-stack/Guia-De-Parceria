param(
    [Parameter(Mandatory = $true)]
    [string]$DocumentPath,
    [Parameter(Mandatory = $true)]
    [string]$WordFilePath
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
    $value = $value -replace '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', ''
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

function Test-IsExclusionHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'excluir',
        'exclusoes',
        'itens para excluir',
        'itens excluir',
        'remover',
        'retirar'
    )
}

function Test-IsCompanyExclusionHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'excluir empresas',
        'excluir empresa',
        'remover empresas',
        'remover empresa'
    )
}

function Test-IsSegmentExclusionHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'excluir segmentos',
        'excluir segmento',
        'remover segmentos',
        'remover segmento'
    )
}

function Test-IsSegmentAdditionHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'incluir segmentos',
        'incluir segmento',
        'novo segmento',
        'novos segmentos',
        'adicionar segmento',
        'adicionar segmentos'
    )
}

function Test-IsCompanyAlterationHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'alterar parceiros',
        'alterar parceiro',
        'alterar empresas',
        'alterar empresa',
        'editar parceiros',
        'editar parceiro',
        'editar empresas',
        'editar empresa'
    )
}

function Test-IsSegmentAlterationHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'alterar segmentos',
        'alterar segmento',
        'editar segmentos',
        'editar segmento'
    )
}

function Test-IsAdditionHeading {
    param([string]$Text)

    $key = Normalize-Key $Text
    return $key -in @(
        'incluir',
        'incluir parceiros',
        'incluir empresas',
        'adicionar',
        'adicionar parceiros',
        'adicionar empresas'
    )
}

function Get-InlineExclusionTarget {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $null
    }

    $patterns = @(
        '^\[(?i:excluir)\]\s*(.+)$',
        '^\((?i:excluir)\)\s*(.+)$',
        '^(?i:excluir)\s*[:\-]\s*(.+)$'
    )

    foreach ($pattern in $patterns) {
        $match = [regex]::Match($value, $pattern)
        if ($match.Success) {
            return (Normalize-Text $match.Groups[1].Value)
        }
    }

    return $null
}

function Get-WordParagraphsFromTextFile {
    param([string]$Path)

    $lines = Get-Content -LiteralPath $Path
    return [System.Collections.Generic.List[string]]::new([string[]]$lines)
}

function Get-WordParagraphTextFromNode {
    param($ParagraphNode)

    $namespaceUri = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $builder = New-Object System.Text.StringBuilder

    foreach ($node in $ParagraphNode.SelectNodes('.//*')) {
        if ($node.NamespaceURI -ne $namespaceUri) {
            continue
        }

        switch ($node.LocalName) {
            't' {
                [void]$builder.Append($node.InnerText)
            }
            'tab' {
                [void]$builder.Append("`t")
            }
            'br' {
                [void]$builder.Append(' ')
            }
            'cr' {
                [void]$builder.Append(' ')
            }
        }
    }

    return $builder.ToString()
}

function Get-WordParagraphsFromDocx {
    param([string]$Path)

    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.GetEntry('word/document.xml')
        if ($null -eq $entry) {
            throw "word/document.xml not found in $Path"
        }

        $stream = $entry.Open()
        try {
            $reader = New-Object IO.StreamReader($stream)
            $xmlText = $reader.ReadToEnd()
        } finally {
            if ($null -ne $reader) {
                $reader.Dispose()
            }
            $stream.Dispose()
        }
    } finally {
        $zip.Dispose()
    }

    [xml]$xml = $xmlText
    $manager = New-Object Xml.XmlNamespaceManager($xml.NameTable)
    $manager.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $paragraphs = New-StringList

    foreach ($node in $xml.SelectNodes('//w:body//w:p', $manager)) {
        $paragraphs.Add((Get-WordParagraphTextFromNode -ParagraphNode $node))
    }

    return $paragraphs
}

function Get-WordParagraphsFromCom {
    param([string]$Path)

    $word = $null
    $document = $null

    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $document = $word.Documents.Open($Path, $false, $true)

        $paragraphs = New-StringList
        for ($i = 1; $i -le $document.Paragraphs.Count; $i++) {
            $text = [string]$document.Paragraphs.Item($i).Range.Text
            $text = $text.TrimEnd([char]13, [char]7)
            $paragraphs.Add($text)
        }

        return $paragraphs
    } finally {
        if ($null -ne $document) {
            [void]$document.Close($false)
        }
        if ($null -ne $word) {
            [void]$word.Quit()
        }
    }
}

function Get-WordParagraphs {
    param([string]$Path)

    $extension = [IO.Path]::GetExtension($Path).ToLowerInvariant()

    if ($extension -in @('.txt', '.md')) {
        return Get-WordParagraphsFromTextFile -Path $Path
    }

    if ($extension -eq '.docx') {
        return Get-WordParagraphsFromDocx -Path $Path
    }

    return Get-WordParagraphsFromCom -Path $Path
}

function Convert-WordParagraphsToPayload {
    param([System.Collections.Generic.List[string]]$Paragraphs)

    $contentLines = New-StringList
    $segmentAdditionLines = New-StringList
    $companyAlterationLines = New-StringList
    $segmentAlterationLines = New-StringList
    $companyExclusionLines = New-StringList
    $segmentExclusionLines = New-StringList
    $mode = 'content'

    foreach ($paragraph in $Paragraphs) {
        $text = Normalize-Text $paragraph
        if (-not $text) {
            continue
        }

        if (Test-IsSegmentExclusionHeading $text) {
            $mode = 'exclude_segments'
            continue
        }

        if (Test-IsCompanyAlterationHeading $text) {
            $mode = 'alter_companies'
            continue
        }

        if (Test-IsSegmentAlterationHeading $text) {
            $mode = 'alter_segments'
            continue
        }

        if (Test-IsAdditionHeading $text) {
            $mode = 'content'
            continue
        }

        if (Test-IsSegmentAdditionHeading $text) {
            $mode = 'add_segments'
            continue
        }

        if (Test-IsCompanyExclusionHeading $text) {
            $mode = 'exclude_companies'
            continue
        }

        if (Test-IsExclusionHeading $text) {
            $mode = 'exclude_companies'
            continue
        }

        $inlineTarget = Get-InlineExclusionTarget $text
        if ($inlineTarget) {
            $companyExclusionLines.Add($inlineTarget)
            continue
        }

        if ($mode -eq 'exclude_companies') {
            $companyExclusionLines.Add($text)
            continue
        }

        if ($mode -eq 'exclude_segments') {
            $segmentExclusionLines.Add($text)
            continue
        }

        if ($mode -eq 'alter_companies') {
            $companyAlterationLines.Add($text)
            continue
        }

        if ($mode -eq 'alter_segments') {
            $segmentAlterationLines.Add($text)
            continue
        }

        if ($mode -eq 'add_segments') {
            $segmentAdditionLines.Add($text)
            continue
        }

        if ($mode -eq 'content') {
            $contentLines.Add($text)
        }
    }

    return [pscustomobject]@{
        SegmentAdditionLines   = $segmentAdditionLines
        CompanyAlterationLines = $companyAlterationLines
        SegmentAlterationLines = $segmentAlterationLines
        ContentLines           = $contentLines
        CompanyExclusionLines  = $companyExclusionLines
        SegmentExclusionLines  = $segmentExclusionLines
    }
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
            Lines          = $entryLines
            CompanyLines   = $companyLines
            CompanyName    = $companyName
            CompanyKey     = Normalize-Key $companyName
        }
        NextIndex = $i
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

    $prefix = New-StringList
    for ($i = 0; $i -lt $start; $i++) {
        $prefix.Add($Lines[$i])
    }

    $model = [pscustomobject]@{
        PrefixLines = $prefix
        Cities      = New-Object System.Collections.Generic.List[object]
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
            $model.PrefixLines.Add($Lines[$i])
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

function Get-AdditionCitySpan {
    param(
        [System.Collections.Generic.List[string]]$Lines,
        [int]$Position
    )

    if ($Position -ge $Lines.Count) {
        return 0
    }

    if (($Position + 1) -ge $Lines.Count) {
        return 1
    }

    if ((Test-IsSegmentStart -Lines $Lines -Position ($Position + 1) -Cities $null)) {
        return 1
    }

    if (($Position + 2) -lt $Lines.Count -and (Test-IsSegmentStart -Lines $Lines -Position ($Position + 2) -Cities $null)) {
        return 2
    }

    if (($Position + 3) -lt $Lines.Count -and (Test-IsSegmentStart -Lines $Lines -Position ($Position + 3) -Cities $null)) {
        return 3
    }

    return 1
}

function Parse-AdditionEntries {
    param([System.Collections.Generic.List[string]]$Lines)

    $entries = New-Object System.Collections.Generic.List[object]
    $i = 0

    while ($i -lt $Lines.Count) {
        $citySpan = Get-AdditionCitySpan -Lines $Lines -Position $i
        if ($citySpan -le 0) {
            throw "Could not identify the city line for addition block starting at line $($i + 1)."
        }

        $cityLines = New-StringList
        for ($offset = 0; $offset -lt $citySpan; $offset++) {
            $cityLines.Add($Lines[$i + $offset])
        }
        $i += $citySpan

        if ($i -ge $Lines.Count) {
            throw "Missing segment after city block: $($cityLines -join ' / ')"
        }

        $segmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $segmentBlock) {
            throw "Could not identify the segment for city block: $($cityLines -join ' / '). Use the segment in uppercase or ending with ':'."
        }

        $i = $segmentBlock.NextIndex
        if ($i -ge $Lines.Count) {
            throw "Missing company data after segment: $($segmentBlock.Lines -join ' / ')"
        }

        $entryBlock = Get-EntryBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $entryBlock) {
            throw "Could not identify the company block after segment: $($segmentBlock.Lines -join ' / ')"
        }

        $entries.Add([pscustomobject]@{
            CityLines    = $cityLines
            CityName     = Normalize-Text ($cityLines -join ' ')
            CityKey      = Normalize-Key ($cityLines -join ' ')
            SegmentLines = $segmentBlock.Lines
            SegmentName  = Normalize-Text ($segmentBlock.Lines -join ' ')
            SegmentKey   = Normalize-Key ($segmentBlock.Lines -join ' ')
            Entry        = $entryBlock.Entry
        })

        $i = $entryBlock.NextIndex
    }

    return $entries
}

function Parse-SegmentAdditionEntries {
    param([System.Collections.Generic.List[string]]$Lines)

    $entries = New-Object System.Collections.Generic.List[object]
    $i = 0

    while ($i -lt $Lines.Count) {
        $citySpan = Get-AdditionCitySpan -Lines $Lines -Position $i
        if ($citySpan -le 0) {
            throw "Could not identify the city line for segment addition block starting at line $($i + 1)."
        }

        $cityLines = New-StringList
        for ($offset = 0; $offset -lt $citySpan; $offset++) {
            $cityLines.Add($Lines[$i + $offset])
        }
        $i += $citySpan

        if ($i -ge $Lines.Count) {
            throw "Missing segment after city block: $($cityLines -join ' / ')"
        }

        $segmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $segmentBlock) {
            throw "Could not identify the new segment for city block: $($cityLines -join ' / '). Use the segment in uppercase or ending with ':'."
        }

        $entries.Add([pscustomobject]@{
            CityLines    = $cityLines
            CityName     = Normalize-Text ($cityLines -join ' ')
            CityKey      = Normalize-Key ($cityLines -join ' ')
            SegmentLines = $segmentBlock.Lines
            SegmentName  = Normalize-Text ($segmentBlock.Lines -join ' ')
            SegmentKey   = Normalize-Key ($segmentBlock.Lines -join ' ')
        })

        $i = $segmentBlock.NextIndex
    }

    return $entries
}

function Parse-CompanyAlterationEntries {
    param([System.Collections.Generic.List[string]]$Lines)

    $entries = New-Object System.Collections.Generic.List[object]
    $i = 0

    while ($i -lt $Lines.Count) {
        $citySpan = Get-AdditionCitySpan -Lines $Lines -Position $i
        if ($citySpan -le 0) {
            throw "Could not identify the city line for company alteration block starting at line $($i + 1)."
        }

        $cityLines = New-StringList
        for ($offset = 0; $offset -lt $citySpan; $offset++) {
            $cityLines.Add($Lines[$i + $offset])
        }
        $i += $citySpan

        if ($i -ge $Lines.Count) {
            throw "Missing current segment after city block: $($cityLines -join ' / ')"
        }

        $segmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $segmentBlock) {
            throw "Could not identify the current segment for city block: $($cityLines -join ' / ')."
        }

        $i = $segmentBlock.NextIndex
        if ($i -ge $Lines.Count) {
            throw "Missing current company name after segment: $($segmentBlock.Lines -join ' / ')"
        }

        $oldCompanyName = Normalize-Text $Lines[$i]
        if (-not $oldCompanyName) {
            throw "Missing current company name after segment: $($segmentBlock.Lines -join ' / ')"
        }
        $i++

        if ($i -ge $Lines.Count) {
            throw "Missing new company data after current company: $oldCompanyName"
        }

        $entryBlock = Get-EntryBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $entryBlock) {
            throw "Could not identify the new company block after current company: $oldCompanyName"
        }

        $entries.Add([pscustomobject]@{
            CityLines      = $cityLines
            CityName       = Normalize-Text ($cityLines -join ' ')
            CityKey        = Normalize-Key ($cityLines -join ' ')
            SegmentLines   = $segmentBlock.Lines
            SegmentName    = Normalize-Text ($segmentBlock.Lines -join ' ')
            SegmentKey     = Normalize-Key ($segmentBlock.Lines -join ' ')
            OldCompanyName = $oldCompanyName
            OldCompanyKey  = Normalize-Key $oldCompanyName
            Entry          = $entryBlock.Entry
        })

        $i = $entryBlock.NextIndex
    }

    return $entries
}

function Parse-SegmentAlterationEntries {
    param([System.Collections.Generic.List[string]]$Lines)

    $entries = New-Object System.Collections.Generic.List[object]
    $i = 0

    while ($i -lt $Lines.Count) {
        $citySpan = Get-AdditionCitySpan -Lines $Lines -Position $i
        if ($citySpan -le 0) {
            throw "Could not identify the city line for segment alteration block starting at line $($i + 1)."
        }

        $cityLines = New-StringList
        for ($offset = 0; $offset -lt $citySpan; $offset++) {
            $cityLines.Add($Lines[$i + $offset])
        }
        $i += $citySpan

        if ($i -ge $Lines.Count) {
            throw "Missing current segment after city block: $($cityLines -join ' / ')"
        }

        $currentSegmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $currentSegmentBlock) {
            throw "Could not identify the current segment for city block: $($cityLines -join ' / ')."
        }

        $i = $currentSegmentBlock.NextIndex
        if ($i -ge $Lines.Count) {
            throw "Missing new segment after current segment: $($currentSegmentBlock.Lines -join ' / ')"
        }

        $newSegmentBlock = Get-SegmentBlock -Lines $Lines -Position $i -Cities $null
        if ($null -eq $newSegmentBlock) {
            throw "Could not identify the new segment after current segment: $($currentSegmentBlock.Lines -join ' / ')."
        }

        $entries.Add([pscustomobject]@{
            CityLines       = $cityLines
            CityName        = Normalize-Text ($cityLines -join ' ')
            CityKey         = Normalize-Key ($cityLines -join ' ')
            OldSegmentLines = $currentSegmentBlock.Lines
            OldSegmentName  = Normalize-Text ($currentSegmentBlock.Lines -join ' ')
            OldSegmentKey   = Normalize-Key ($currentSegmentBlock.Lines -join ' ')
            NewSegmentLines = $newSegmentBlock.Lines
            NewSegmentName  = Normalize-Text ($newSegmentBlock.Lines -join ' ')
            NewSegmentKey   = Normalize-Key ($newSegmentBlock.Lines -join ' ')
        })

        $i = $newSegmentBlock.NextIndex
    }

    return $entries
}

function Remove-CompanyFromModel {
    param(
        $Model,
        [string]$CompanyKey
    )

    if (-not $CompanyKey) {
        return 0
    }

    $removed = 0
    foreach ($city in $Model.Cities) {
        foreach ($bucket in $city.Buckets) {
            for ($index = $bucket.Entries.Count - 1; $index -ge 0; $index--) {
                $entry = $bucket.Entries[$index]
                if ($entry.CompanyKey -eq $CompanyKey) {
                    $bucket.Entries.RemoveAt($index)
                    $removed++
                }
            }
        }
    }

    return $removed
}

function Remove-CompanyFromBucket {
    param(
        $Bucket,
        [string]$CompanyKey
    )

    if (-not $CompanyKey) {
        return $null
    }

    for ($index = $Bucket.Entries.Count - 1; $index -ge 0; $index--) {
        $entry = $Bucket.Entries[$index]
        if ($entry.CompanyKey -eq $CompanyKey) {
            $Bucket.Entries.RemoveAt($index)
            return $entry
        }
    }

    return $null
}

function Test-ExclusionMatch {
    param(
        [string]$CompanyName,
        [string[]]$ExclusionKeys
    )

    $companyKey = Normalize-Key $CompanyName
    if (-not $companyKey) {
        return $false
    }

    foreach ($rule in $ExclusionKeys) {
        if (-not $rule) {
            continue
        }

        if ($companyKey -eq $rule) {
            return $true
        }

        if ($companyKey.Contains($rule) -or $rule.Contains($companyKey)) {
            return $true
        }
    }

    return $false
}

function Remove-ExcludedEntriesFromModel {
    param(
        $Model,
        [System.Collections.Generic.List[string]]$ExclusionLines
    )

    $removedCompanies = New-StringList
    if ($ExclusionLines.Count -eq 0) {
        return $removedCompanies
    }

    $rules = @($ExclusionLines | ForEach-Object { Normalize-Key $_ } | Where-Object { $_ })
    foreach ($city in $Model.Cities) {
        foreach ($bucket in $city.Buckets) {
            for ($index = $bucket.Entries.Count - 1; $index -ge 0; $index--) {
                $entry = $bucket.Entries[$index]
                if (Test-ExclusionMatch -CompanyName $entry.CompanyName -ExclusionKeys $rules) {
                    $removedCompanies.Add($entry.CompanyName)
                    $bucket.Entries.RemoveAt($index)
                }
            }
        }
    }

    return $removedCompanies
}

function Parse-SegmentExclusionRule {
    param([string]$Text)

    $value = Normalize-Text $Text
    if (-not $value) {
        return $null
    }

    $parts = $value -split '\s*(?:>|/|\|)\s*', 2
    if ($parts.Count -ne 2) {
        throw "Invalid segment exclusion rule: $Text. Use 'CIDADE > SEGMENTO'."
    }

    $cityName = Normalize-Text $parts[0]
    $segmentName = Normalize-Text $parts[1]
    if (-not $cityName -or -not $segmentName) {
        throw "Invalid segment exclusion rule: $Text. Use 'CIDADE > SEGMENTO'."
    }

    return [pscustomobject]@{
        CityName    = $cityName
        CityKey     = Normalize-Key $cityName
        SegmentName = $segmentName
        SegmentKey  = Normalize-Key $segmentName
    }
}

function Remove-ExcludedSegmentsFromModel {
    param(
        $Model,
        [System.Collections.Generic.List[string]]$SegmentExclusionLines
    )

    $removedSegments = New-StringList
    if ($SegmentExclusionLines.Count -eq 0) {
        return $removedSegments
    }

    foreach ($line in $SegmentExclusionLines) {
        $rule = Parse-SegmentExclusionRule -Text $line
        foreach ($city in $Model.Cities) {
            if ($city.CityKey -ne $rule.CityKey) {
                continue
            }

            for ($index = $city.Buckets.Count - 1; $index -ge 0; $index--) {
                $bucket = $city.Buckets[$index]
                if ($bucket.SegmentKey -eq $rule.SegmentKey) {
                    $removedSegments.Add("$($city.CityName) > $($bucket.SegmentName)")
                    $city.Buckets.RemoveAt($index)
                }
            }
        }
    }

    return $removedSegments
}

function Get-OrCreateCitySection {
    param(
        $Model,
        $AdditionEntry
    )

    foreach ($city in $Model.Cities) {
        if ($city.CityKey -eq $AdditionEntry.CityKey) {
            return $city
        }
    }

    $newCity = New-CitySection -CityLines $AdditionEntry.CityLines
    $Model.Cities.Add($newCity)
    return $newCity
}

function Get-OrCreateBucket {
    param(
        $CitySection,
        $AdditionEntry
    )

    foreach ($bucket in $CitySection.Buckets) {
        if ($bucket.SegmentKey -eq $AdditionEntry.SegmentKey) {
            return $bucket
        }
    }

    $newBucket = New-Bucket -SegmentLines $AdditionEntry.SegmentLines
    $CitySection.Buckets.Add($newBucket)
    return $newBucket
}

function Merge-AdditionEntries {
    param(
        $Model,
        [System.Collections.Generic.List[object]]$AdditionEntries
    )

    $added = 0
    $replaced = 0
    $createdCities = 0
    $createdSegments = 0

    foreach ($addition in $AdditionEntries) {
        $existingCity = $null
        foreach ($city in $Model.Cities) {
            if ($city.CityKey -eq $addition.CityKey) {
                $existingCity = $city
                break
            }
        }

        if ($null -eq $existingCity) {
            $existingCity = Get-OrCreateCitySection -Model $Model -AdditionEntry $addition
            $createdCities++
        }

        $existingBucket = $null
        foreach ($bucket in $existingCity.Buckets) {
            if ($bucket.SegmentKey -eq $addition.SegmentKey) {
                $existingBucket = $bucket
                break
            }
        }

        if ($null -eq $existingBucket) {
            $existingBucket = Get-OrCreateBucket -CitySection $existingCity -AdditionEntry $addition
            $createdSegments++
        }

        $replaced += Remove-CompanyFromModel -Model $Model -CompanyKey $addition.Entry.CompanyKey
        $existingBucket.Entries.Add($addition.Entry)
        $added++
    }

    return [pscustomobject]@{
        AddedEntries    = $added
        ReplacedEntries = $replaced
        CreatedCities   = $createdCities
        CreatedSegments = $createdSegments
    }
}

function Merge-SegmentAdditions {
    param(
        $Model,
        [System.Collections.Generic.List[object]]$SegmentAdditionEntries
    )

    $added = 0
    $createdCities = 0
    $createdSegments = 0

    foreach ($addition in $SegmentAdditionEntries) {
        $existingCity = $null
        foreach ($city in $Model.Cities) {
            if ($city.CityKey -eq $addition.CityKey) {
                $existingCity = $city
                break
            }
        }

        if ($null -eq $existingCity) {
            $existingCity = Get-OrCreateCitySection -Model $Model -AdditionEntry $addition
            $createdCities++
        }

        $existingBucket = $null
        foreach ($bucket in $existingCity.Buckets) {
            if ($bucket.SegmentKey -eq $addition.SegmentKey) {
                $existingBucket = $bucket
                break
            }
        }

        if ($null -eq $existingBucket) {
            [void](Get-OrCreateBucket -CitySection $existingCity -AdditionEntry $addition)
            $createdSegments++
            $added++
        }
    }

    return [pscustomobject]@{
        AddedSegments   = $added
        CreatedCities   = $createdCities
        CreatedSegments = $createdSegments
    }
}

function Apply-CompanyAlterations {
    param(
        $Model,
        [System.Collections.Generic.List[object]]$CompanyAlterationEntries
    )

    $updated = 0
    $missing = 0

    foreach ($alteration in $CompanyAlterationEntries) {
        $existingCity = @($Model.Cities | Where-Object { $_.CityKey -eq $alteration.CityKey } | Select-Object -First 1)
        if ($existingCity.Count -eq 0) {
            $missing++
            continue
        }

        $existingBucket = @($existingCity[0].Buckets | Where-Object { $_.SegmentKey -eq $alteration.SegmentKey } | Select-Object -First 1)
        if ($existingBucket.Count -eq 0) {
            $missing++
            continue
        }

        $removedEntry = Remove-CompanyFromBucket -Bucket $existingBucket[0] -CompanyKey $alteration.OldCompanyKey
        if ($null -eq $removedEntry) {
            $missing++
            continue
        }

        $existingBucket[0].Entries.Add($alteration.Entry)
        $updated++
    }

    return [pscustomobject]@{
        UpdatedCompanies = $updated
        MissingCompanies = $missing
    }
}

function Apply-SegmentAlterations {
    param(
        $Model,
        [System.Collections.Generic.List[object]]$SegmentAlterationEntries
    )

    $updated = 0
    $merged = 0
    $missing = 0

    foreach ($alteration in $SegmentAlterationEntries) {
        $existingCity = @($Model.Cities | Where-Object { $_.CityKey -eq $alteration.CityKey } | Select-Object -First 1)
        if ($existingCity.Count -eq 0) {
            $missing++
            continue
        }

        $sourceBucket = @($existingCity[0].Buckets | Where-Object { $_.SegmentKey -eq $alteration.OldSegmentKey } | Select-Object -First 1)
        if ($sourceBucket.Count -eq 0) {
            $missing++
            continue
        }

        $targetBucket = @(
            $existingCity[0].Buckets |
            Where-Object { $_.SegmentKey -eq $alteration.NewSegmentKey -and $_.SegmentKey -ne $alteration.OldSegmentKey } |
            Select-Object -First 1
        )

        if ($targetBucket.Count -gt 0) {
            foreach ($entry in $sourceBucket[0].Entries) {
                $targetBucket[0].Entries.Add($entry)
            }

            for ($index = $existingCity[0].Buckets.Count - 1; $index -ge 0; $index--) {
                if ($existingCity[0].Buckets[$index].SegmentKey -eq $alteration.OldSegmentKey) {
                    $existingCity[0].Buckets.RemoveAt($index)
                    break
                }
            }

            $merged++
            continue
        }

        $sourceBucket[0].SegmentLines = $alteration.NewSegmentLines
        $sourceBucket[0].SegmentName = $alteration.NewSegmentName
        $sourceBucket[0].SegmentKey = $alteration.NewSegmentKey
        $updated++
    }

    return [pscustomobject]@{
        UpdatedSegments = $updated
        MergedSegments  = $merged
        MissingSegments = $missing
    }
}

function Sort-ModelEntries {
    param($Model)

    foreach ($city in $Model.Cities) {
        if ($city.Buckets.Count -gt 1) {
            $sortedBuckets = @(
                $city.Buckets |
                Sort-Object -Property @{
                    Expression = {
                        if ($_.SegmentKey) { '0|' + $_.SegmentKey } else { '1|' }
                    }
                }, @{
                    Expression = { $_.SegmentName }
                }
            )

            $city.Buckets.Clear()
            foreach ($bucket in $sortedBuckets) {
                $city.Buckets.Add($bucket)
            }
        }

        foreach ($bucket in $city.Buckets) {
            if ($bucket.Entries.Count -lt 2) {
                continue
            }

            $sortedEntries = @(
                $bucket.Entries |
                Sort-Object -Property @{
                    Expression = { Normalize-Key $_.CompanyName }
                }, @{
                    Expression = { $_.CompanyName }
                }
            )

            $bucket.Entries.Clear()
            foreach ($entry in $sortedEntries) {
                $bucket.Entries.Add($entry)
            }
        }
    }
}

function Render-GuideModel {
    param($Model)

    $lines = New-StringList
    foreach ($line in $Model.PrefixLines) {
        $lines.Add($line)
    }

    foreach ($city in $Model.Cities) {
        foreach ($line in $city.CityLines) {
            $lines.Add($line)
        }

        foreach ($bucket in $city.Buckets) {
            foreach ($line in $bucket.SegmentLines) {
                if ($line) {
                    $lines.Add($line)
                }
            }

            foreach ($entry in $bucket.Entries) {
                foreach ($line in $entry.Lines) {
                    $lines.Add($line)
                }
            }
        }
    }

    return $lines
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

function Get-StoryLines {
    param($Story)

    $paragraphs = New-StringList
    for ($i = 1; $i -le $Story.Paragraphs.Count; $i++) {
        $raw = [string]$Story.Paragraphs.Item($i).Contents
        $text = Normalize-Text $raw
        if ($text) {
            $paragraphs.Add($text)
        }
    }

    return $paragraphs
}

function Get-StoryParagraphItems {
    param($Story)

    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -le $Story.Paragraphs.Count; $i++) {
        $paragraph = $Story.Paragraphs.Item($i)
        $raw = [string]$paragraph.Contents
        $text = Normalize-Text $raw
        if ($text) {
            $items.Add([pscustomobject]@{
                Index = $i
                Text  = $text
                Raw   = $raw
                Ref   = $paragraph
            })
        }
    }

    return $items
}

function Replace-GuideBodyPreservingOpening {
    param(
        $Story,
        [System.Collections.Generic.List[string]]$Cities,
        [string[]]$BodyLines
    )

    $paragraphItems = Get-StoryParagraphItems -Story $Story
    if ($paragraphItems.Count -eq 0) {
        throw 'Nao foi possivel identificar paragrafos no guia atual.'
    }

    $textLines = New-StringList
    foreach ($item in $paragraphItems) {
        $textLines.Add($item.Text)
    }

    $start = Get-GuideContentStartIndex -Lines $textLines -Cities $Cities
    if ($start -lt 0) {
        throw 'Nao foi possivel localizar o inicio do corpo do guia atual.'
    }

    $startParagraphItem = $paragraphItems[$start]
    $startParagraph = $startParagraphItem.Ref
    $bodyText = ([string]::Join("`r", $BodyLines) + "`r")
    $startPoint = $startParagraph.InsertionPoints.Item(1)

    try {
        $range = $Story.Texts.ItemByRange(
            $startPoint,
            $Story.Characters.Item($Story.Characters.Count)
        )
        $range.Contents = $bodyText
        return
    } catch {
    }

    try {
        for ($i = $Story.Paragraphs.Count; $i -gt $startParagraphItem.Index; $i--) {
            $Story.Paragraphs.Item($i).Contents = ''
        }

        $startParagraph.Contents = $bodyText
        return
    } catch {
    }

    $startParagraph.Contents = $bodyText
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

function Get-StoryTextFrameContainers {
    param($Story)

    $frames = New-Object System.Collections.Generic.List[object]

    try {
        for ($i = 1; $i -le $Story.TextContainers.Count; $i++) {
            $container = $Story.TextContainers.Item($i)
            if ($null -ne $container) {
                $frames.Add($container)
            }
        }
    } catch {
    }

    return ,$frames
}

function Get-LastStoryTextFrame {
    param($Story)

    $frames = Get-StoryTextFrameContainers -Story $Story
    if ($frames.Count -eq 0) {
        return $null
    }

    return $frames[$frames.Count - 1]
}

function Test-StoryHasOverflow {
    param(
        $Story,
        $LastFrame
    )

    try {
        if ($LastFrame.Overflows) {
            return $true
        }
    } catch {
    }

    return $false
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

    $pageId = [int]$Page.Id
    foreach ($frame in (Get-StoryTextFrameContainers -Story $Story)) {
        try {
            $parentPage = $frame.ParentPage
            if ($null -eq $parentPage) {
                continue
            }

            if ([int]$parentPage.Id -ne $pageId) {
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

function Get-SideTemplateFrames {
    param(
        $Document,
        $Story,
        [bool]$IsLeftPage
    )

    $bestFrames = New-Object System.Collections.Generic.List[object]

    for ($p = 1; $p -le $Document.Pages.Count; $p++) {
        $page = $Document.Pages.Item($p)
        if ((Test-IsLeftLayoutPage -Page $page) -ne $IsLeftPage) {
            continue
        }

        $frames = Get-PageStoryTextFrames -Story $Story -Page $page
        if ($frames.Count -lt $bestFrames.Count) {
            continue
        }

        if ($frames.Count -eq 0) {
            continue
        }

        $bestFrames = New-Object System.Collections.Generic.List[object]
        foreach ($frame in $frames) {
            $bestFrames.Add($frame)
        }
    }

    if ($bestFrames.Count -eq 0) {
        throw 'Nao foi possivel identificar o modelo de quadros do guia.'
    }

    return ,$bestFrames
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

    $lastFrame = Get-LastStoryTextFrame -Story $Story
    if ($null -eq $lastFrame) {
        throw 'Nao foi possivel localizar o ultimo quadro de texto do guia.'
    }

    $currentPage = $lastFrame.ParentPage
    if ($null -eq $currentPage) {
        throw 'Nao foi possivel localizar a pagina final do guia.'
    }

    $currentSideIsLeft = Test-IsLeftLayoutPage -Page $currentPage
    $currentSideTemplates = Get-SideTemplateFrames -Document $Document -Story $Story -IsLeftPage $currentSideIsLeft
    $currentSlotIndex = Get-FrameTemplateSlotIndex -Frame $lastFrame -Page $currentPage -TemplateFrames $currentSideTemplates
    $targetTemplate = $null
    $targetPage = $null

    if (($currentSlotIndex + 1) -lt $currentSideTemplates.Count) {
        $targetPage = $currentPage
        $targetTemplate = $currentSideTemplates[$currentSlotIndex + 1]
    } else {
        $nextSideIsLeft = -not $currentSideIsLeft
        $nextSideTemplates = Get-SideTemplateFrames -Document $Document -Story $Story -IsLeftPage $nextSideIsLeft
        $targetTemplate = $nextSideTemplates[0]

        if ($currentSideIsLeft) {
            $candidatePage = Get-NextDocumentPage -Document $Document -Page $currentPage
            if ($null -ne $candidatePage -and -not (Test-IsLeftLayoutPage -Page $candidatePage) -and (Get-PageStoryTextFrames -Story $Story -Page $candidatePage).Count -eq 0) {
                $targetPage = $candidatePage
            } else {
                $targetPage = New-DocumentPageAfter -Document $Document -Page $currentPage
            }
        } else {
            $targetPage = New-DocumentPageAfter -Document $Document -Page $currentPage
        }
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
        Invoke-StoryRecomposeBestEffort -Story $Story
        $lastFrame = Get-LastStoryTextFrame -Story $Story
        if ($null -eq $lastFrame) {
            return
        }

        if (-not (Test-StoryHasOverflow -Story $Story -LastFrame $lastFrame)) {
            return
        }

        Expand-GuideStoryOnce -Document $Document -Story $Story
    }

    throw 'A expansao automatica do guia excedeu o limite de seguranca.'
}

function Get-ParagraphStyleKey {
    param($Paragraph)

    try {
        return (Normalize-StyleKey ([string]$Paragraph.AppliedCharacterStyle.Name))
    } catch {
        return ''
    }
}

function Get-CityListFromStyledParagraphs {
    param($Story)

    $cities = New-StringList
    $pendingParts = New-Object System.Collections.Generic.List[string]

    for ($i = 1; $i -le $Story.Paragraphs.Count; $i++) {
        $paragraph = $Story.Paragraphs.Item($i)
        $text = Normalize-Text ([string]$paragraph.Contents)
        if (-not $text) {
            continue
        }

        $styleKey = Get-ParagraphStyleKey -Paragraph $paragraph
        if ($styleKey -eq 'titulo') {
            if ($pendingParts.Count -gt 0) {
                Add-CityIfMissing -Cities $cities -Name ($pendingParts -join ' ')
                $pendingParts.Clear()
            }

            $pendingParts.Add($text)
            continue
        }

        if ($styleKey -eq '2titulo' -and $pendingParts.Count -gt 0) {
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

$DocumentPath = Resolve-ExistingPathSafe $DocumentPath
$WordFilePath = Resolve-ExistingPathSafe $WordFilePath

$paragraphs = Get-WordParagraphs -Path $WordFilePath
$payload = Convert-WordParagraphsToPayload -Paragraphs $paragraphs
if ($payload.ContentLines.Count -eq 0 -and $payload.SegmentAdditionLines.Count -eq 0 -and $payload.CompanyAlterationLines.Count -eq 0 -and $payload.SegmentAlterationLines.Count -eq 0 -and $payload.CompanyExclusionLines.Count -eq 0 -and $payload.SegmentExclusionLines.Count -eq 0) {
    throw 'No usable content or exclusion rules were found in the Word file.'
}

$app = Get-InDesignApp
$document = $null

try {
    $document = Open-InDesignDocument -App $app -Path $DocumentPath
    $story = Get-GuideStory -Document $document
    $existingLines = Get-StoryLines -Story $story
    $cities = Get-CityListFromIndex -Lines $existingLines
    if ($cities.Count -eq 0) {
        $cities = Get-CityListFromStyledParagraphs -Story $story
    }
    $model = Parse-ExistingGuideModel -Lines $existingLines -Cities $cities

    $removedSegments = Remove-ExcludedSegmentsFromModel -Model $model -SegmentExclusionLines $payload.SegmentExclusionLines
    $removedCompanies = Remove-ExcludedEntriesFromModel -Model $model -ExclusionLines $payload.CompanyExclusionLines
    $segmentAdditionEntries = Parse-SegmentAdditionEntries -Lines $payload.SegmentAdditionLines
    $segmentMergeStats = Merge-SegmentAdditions -Model $model -SegmentAdditionEntries $segmentAdditionEntries
    $additionEntries = Parse-AdditionEntries -Lines $payload.ContentLines
    $mergeStats = Merge-AdditionEntries -Model $model -AdditionEntries $additionEntries
    $companyAlterationEntries = Parse-CompanyAlterationEntries -Lines $payload.CompanyAlterationLines
    $companyAlterationStats = Apply-CompanyAlterations -Model $model -CompanyAlterationEntries $companyAlterationEntries
    $segmentAlterationEntries = Parse-SegmentAlterationEntries -Lines $payload.SegmentAlterationLines
    $segmentAlterationStats = Apply-SegmentAlterations -Model $model -SegmentAlterationEntries $segmentAlterationEntries
    Sort-ModelEntries -Model $model

    $finalLines = Render-GuideModel -Model $model
    $bodyLines = @()
    for ($lineIndex = $model.PrefixLines.Count; $lineIndex -lt $finalLines.Count; $lineIndex++) {
        $bodyLines += $finalLines[$lineIndex]
    }
    Replace-GuideBodyPreservingOpening -Story $story -Cities $cities -BodyLines $bodyLines
    [void]$document.Save()
} finally {
    Close-InDesignDocumentNoSave -Document $document
}

Write-Output "IMPORTED_WORD=$WordFilePath"
Write-Output "TARGET_DOCUMENT=$DocumentPath"
Write-Output "ADDITION_BLOCKS=$($additionEntries.Count)"
Write-Output "SEGMENT_ADDITION_BLOCKS=$($segmentAdditionEntries.Count)"
Write-Output "COMPANY_ALTERATION_BLOCKS=$($companyAlterationEntries.Count)"
Write-Output "SEGMENT_ALTERATION_BLOCKS=$($segmentAlterationEntries.Count)"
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
foreach ($segment in $removedSegments) {
    Write-Output "REMOVED_SEGMENT=$segment"
}
foreach ($company in $removedCompanies) {
    Write-Output "REMOVED_COMPANY=$company"
}
