param(
    [string]$Root = ".",
    [switch]$DeleteWorkDirs,
    [switch]$DryRun
)

$ErrorActionPreference = "Stop"

$rootPath = (Resolve-Path -LiteralPath $Root).Path
$scratchDirNames = @("_tmp", "_work")
$scratchFilePatterns = @("*.pdf", "*.png", "*.jpg", "*.jpeg", "*.log", "*.tmp", "*.bak", "*.xml", "*.txt")
$profilePatterns = @("lo_profile*", "LibreOffice*", "soffice*")

function Remove-Candidate {
    param([string]$Path)

    if ($DryRun) {
        Write-Output "Would remove: $Path"
        return
    }

    if (Test-Path -LiteralPath $Path) {
        Remove-Item -LiteralPath $Path -Recurse -Force
        Write-Output "Removed: $Path"
    }
}

foreach ($dirName in $scratchDirNames) {
    $dir = Join-Path $rootPath $dirName
    if (-not (Test-Path -LiteralPath $dir)) {
        continue
    }

    if ($DeleteWorkDirs) {
        Remove-Candidate -Path $dir
        continue
    }

    foreach ($pattern in $scratchFilePatterns) {
        Get-ChildItem -LiteralPath $dir -Recurse -File -Filter $pattern -ErrorAction SilentlyContinue |
            ForEach-Object { Remove-Candidate -Path $_.FullName }
    }

    foreach ($pattern in $profilePatterns) {
        Get-ChildItem -LiteralPath $dir -Recurse -Directory -Filter $pattern -ErrorAction SilentlyContinue |
            ForEach-Object { Remove-Candidate -Path $_.FullName }
    }
}

Write-Output "Cleanup scan complete under $rootPath"
