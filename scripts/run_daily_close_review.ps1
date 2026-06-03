param(
    [string]$Date = (Get-Date -Format "yyyyMMdd"),
    [string]$PythonExe = "C:\Python314\python.exe",
    [switch]$SkipFetch
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ProjectRoot = Split-Path -Parent (Split-Path -Parent $PSCommandPath)
$DataDir = Join-Path $ProjectRoot "data\raw"
$OutputDir = Join-Path $ProjectRoot "output"
$LogDir = Join-Path $ProjectRoot "data\logs"

New-Item -ItemType Directory -Force -Path $DataDir, $OutputDir, $LogDir | Out-Null

$RunLog = Join-Path $LogDir "daily_close_review_$Date.log"
Start-Transcript -Path $RunLog -Append | Out-Null

try {
    Set-Location $ProjectRoot

    if (-not (Test-Path -LiteralPath $PythonExe)) {
        $ResolvedPython = (Get-Command python -ErrorAction Stop).Source
        $PythonExe = $ResolvedPython
    }

$MarketFile = Join-Path $DataDir "market_$Date.xlsx"
$ClassicImageFile = Join-Path $OutputDir "收盘复盘_$Date.png"
$ShareImageFile = Join-Path $OutputDir "收盘复盘_${Date}_分享图.png"

    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Start close review pipeline for $Date"
    Write-Host "ProjectRoot: $ProjectRoot"
    Write-Host "PythonExe: $PythonExe"

    if (-not $SkipFetch) {
        & $PythonExe "scripts\fetch_market_data.py" --date $Date
        if ($LASTEXITCODE -ne 0) {
            throw "fetch_market_data.py failed with exit code $LASTEXITCODE"
        }
    } else {
        Write-Host "SkipFetch enabled; using existing market file."
    }

    if (-not (Test-Path -LiteralPath $MarketFile)) {
        throw "Market data file was not created: $MarketFile"
    }

    & $PythonExe "scripts\generate_close_review.py" --date $Date
    if ($LASTEXITCODE -ne 0) {
        throw "generate_close_review.py failed with exit code $LASTEXITCODE"
    }

    & $PythonExe "scripts\render_review_image.py" --date $Date
    if ($LASTEXITCODE -ne 0) {
        throw "render_review_image.py failed with exit code $LASTEXITCODE"
    }

    & $PythonExe "scripts\render_share_review_image.py" --date $Date
    if ($LASTEXITCODE -ne 0) {
        throw "render_share_review_image.py failed with exit code $LASTEXITCODE"
    }

    Write-Host "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Pipeline completed."
    Write-Host "Market data: $MarketFile"
    Write-Host "Classic image: $ClassicImageFile"
    Write-Host "Share image: $ShareImageFile"
} catch {
    Write-Error $_
    exit 1
} finally {
    Stop-Transcript | Out-Null
}
