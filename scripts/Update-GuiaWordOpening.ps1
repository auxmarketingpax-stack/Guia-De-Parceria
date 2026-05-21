param(
    [Parameter(Mandatory = $true)]
    [string]$DocumentPath,
    [datetime]$ReleaseDate = (Get-Date)
)

$ErrorActionPreference = 'Stop'

$script:WdStyleNormal = -1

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

$DocumentPath = (Resolve-Path -LiteralPath $DocumentPath -ErrorAction Stop).Path

$word = $null
$document = $null
$versionUpdated = $false
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($DocumentPath, $false, $false)

    $versionUpdated = Update-WordVersionParagraph -Document $document -ReleaseDate $ReleaseDate
    Update-WordFieldsBestEffort -Document $document
    [void]$document.Save()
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

Write-Output "UPDATED_OPENING=$DocumentPath"
Write-Output "UPDATED_VERSION=$versionUpdated"
