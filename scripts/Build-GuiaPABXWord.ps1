param(
    [Parameter(Mandatory = $true)]
    [string]$SourceDocxPath,
    [Parameter(Mandatory = $true)]
    [string]$TargetDocxPath
)

$ErrorActionPreference = 'Stop'

$SourceDocxPath = (Resolve-Path -LiteralPath $SourceDocxPath -ErrorAction Stop).Path
$targetDirectory = Split-Path -Parent $TargetDocxPath
if (-not (Test-Path -LiteralPath $targetDirectory)) {
    [void](New-Item -ItemType Directory -Path $targetDirectory -Force)
}

Copy-Item -LiteralPath $SourceDocxPath -Destination $TargetDocxPath -Force

Write-Output "PABX_SOURCE=$SourceDocxPath"
Write-Output "PABX_TARGET=$TargetDocxPath"
