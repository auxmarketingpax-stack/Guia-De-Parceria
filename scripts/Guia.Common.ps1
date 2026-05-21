$script:GuiaLocationBefore = 1650812527
$script:GuiaLocationAfter = 1634104421
$script:GuiaLocationAtBeginning = 1650945639
$script:GuiaLocationAtEnd = 1701733408
$script:GuiaUserInteractionNever = 1699640946
$script:GuiaSaveNo = 1852776480

function Wait-InDesignAppReady {
    param(
        $App,
        [int]$Attempts = 10,
        [int]$DelayMilliseconds = 1000
    )

    $lastError = $null

    for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
        try {
            $null = $App.Name
            $null = $App.Documents.Count
            return
        } catch {
            $lastError = $_
            Start-Sleep -Milliseconds $DelayMilliseconds
        }
    }

    if ($null -ne $lastError) {
        throw $lastError
    }

    throw 'InDesign COM app did not become ready.'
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

function Open-InDesignDocument {
    param(
        $App,
        [string]$Path
    )

    $lastError = $null

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $preferences = $null
        $oldLevel = $null
        $restoreLevel = $false

        try {
            $preferences = $App.ScriptPreferences
            $oldLevel = $preferences.UserInteractionLevel
            $preferences.UserInteractionLevel = $script:GuiaUserInteractionNever
            $restoreLevel = $true
        } catch {
        }

        try {
            $document = $App.Open($Path, $false)
            if ($null -eq $document) {
                throw "InDesign returned null while opening: $Path"
            }

            Update-InDesignLinksBestEffort -Document $document
            return $document
        } catch {
            $lastError = $_
            if ($attempt -lt 3) {
                Start-Sleep -Milliseconds 1500
            }
        } finally {
            if ($restoreLevel -and $null -ne $preferences) {
                try {
                    $preferences.UserInteractionLevel = $oldLevel
                } catch {
                }
            }
        }
    }

    if ($null -ne $lastError) {
        throw $lastError
    }

    throw "Could not open InDesign document: $Path"
}

function Update-InDesignLinksBestEffort {
    param($Document)

    if ($null -eq $Document) {
        return
    }

    try {
        for ($l = 1; $l -le $Document.Links.Count; $l++) {
            $link = $Document.Links.Item($l)
            try {
                [void]$link.Update()
            } catch {
            }
        }
    } catch {
    }
}

function Close-InDesignDocumentNoSave {
    param($Document)
    if ($null -ne $Document) {
        [void]$Document.Close($script:GuiaSaveNo)
    }
}

function Get-PageItemSnapshot {
    param($Page)

    $items = New-Object System.Collections.Generic.List[object]
    for ($i = 1; $i -le $Page.PageItems.Count; $i++) {
        $items.Add($Page.PageItems.Item($i))
    }

    return $items
}

function Move-PageItemVertical {
    param(
        $Item,
        [double]$Offset
    )

    $bounds = $Item.GeometricBounds
    $top = [double]($bounds[0])
    $left = [double]($bounds[1])
    $bottom = [double]($bounds[2])
    $right = [double]($bounds[3])
    $newBounds = @(
        ($top + $Offset),
        ($left),
        ($bottom + $Offset),
        ($right)
    )
    $Item.GeometricBounds = $newBounds
}

function Copy-PageItemsToPage {
    param(
        $SourcePage,
        $TargetPage
    )

    for ($i = 1; $i -le $SourcePage.PageItems.Count; $i++) {
        [void]$SourcePage.PageItems.Item($i).Duplicate($TargetPage)
    }
}

function Get-PdfPreset {
    param(
        $App,
        [string]$PreferredName = '[Impressão de alta qualidade]'
    )

    for ($i = 1; $i -le $App.PDFExportPresets.Count; $i++) {
        $preset = $App.PDFExportPresets.Item($i)
        if ([string]$preset.Name -eq $PreferredName) {
            return $preset
        }
    }

    return $App.PDFExportPresets.Item(1)
}

function Get-DateStampFromName {
    param([string]$Name)

    $match = [regex]::Match($Name, '\d{2}\.\d{2}\.\d{4}')
    if ($match.Success) {
        return $match.Value
    }

    return $null
}

function Get-DateFolderName {
    param([datetime]$Date)
    return '{0:dd}.{0:MM}' -f $Date
}

function Get-DateStamp {
    param([datetime]$Date)
    return '{0:dd}.{0:MM}.{0:yyyy}' -f $Date
}

function Resolve-SinglePath {
    param([string]$Pattern)

    $resolved = Resolve-Path -Path $Pattern -ErrorAction Stop
    if ($resolved.Count -ne 1) {
        throw "Pattern did not resolve to exactly one path: $Pattern"
    }

    return $resolved[0].Path
}

function Resolve-ExistingPathSafe {
    param([string]$Path)

    return (Resolve-Path -LiteralPath $Path -ErrorAction Stop).Path
}

function Resolve-PathForOutput {
    param([string]$Path)

    if ([IO.Path]::IsPathRooted($Path)) {
        return $Path
    }

    return Join-Path (Get-Location) $Path
}

function Get-DefaultYearFolderPath {
    return Resolve-SinglePath 'G:\Marketing\Material*e Artes\Materiais gr*ficos\Guia digital e conv*nios\Guia Atualizado\2026'
}

function Get-DefaultPabxReferencePath {
    return Resolve-SinglePath 'G:\Marketing\Material*e Artes\Materiais gr*ficos\Guia digital e conv*nios\Guia Atualizado\2026\08.01\Guia Completo PABX - 08.01.2026.indd'
}

function Get-DefaultCartaoReferencePath {
    return Resolve-SinglePath 'G:\Marketing\Material*e Artes\Materiais gr*ficos\Guia digital e conv*nios\Guia Atualizado\2026\08.01\Guia Completo Cart*o Digital com Capa - 08.01.2026.indd'
}

function Get-LatestReleaseFolderBeforeDate {
    param(
        [string]$YearFolderPath,
        [datetime]$ReleaseDate
    )

    $folders = Get-ChildItem -LiteralPath $YearFolderPath -Directory | Where-Object {
        $_.Name -match '^\d{2}\.\d{2}$'
    }

    $candidates = foreach ($folder in $folders) {
        try {
            $parsed = [datetime]::ParseExact(
                "$($folder.Name).$($ReleaseDate.Year)",
                'dd.MM.yyyy',
                [Globalization.CultureInfo]::InvariantCulture
            )
            [pscustomobject]@{
                Folder = $folder
                Date   = $parsed
            }
        } catch {
        }
    }

    $latest = $candidates |
        Where-Object { $_.Date -lt $ReleaseDate.Date } |
        Sort-Object Date -Descending |
        Select-Object -First 1

    if ($null -eq $latest) {
        throw "No previous release folder was found before $($ReleaseDate.ToString('yyyy-MM-dd'))."
    }

    return $latest.Folder
}

