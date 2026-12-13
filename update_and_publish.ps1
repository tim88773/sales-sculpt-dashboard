param(
    [string]$BaseExcel  = "C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx",
    [string]$DeltaExcel = "C:\Users\User\Pictures\明成\櫃別交易明細表1.xlsx",
    [switch]$NoPush
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$PythonExe = "C:\Users\User\AppData\Local\Python\pythoncore-3.14-64\python.exe"
$SiteDir   = $PSScriptRoot
$UpdatePy  = Join-Path $SiteDir "update_site_data.py"

if (-not (Test-Path -LiteralPath $BaseExcel)) {
    Write-Error "找不到主檔 Excel：$BaseExcel"
    exit 2
}

$env:PYTHONUTF8 = "1"
if ($NoPush) {
    & $PythonExe $UpdatePy --input $BaseExcel --delta $DeltaExcel --site-dir $SiteDir
} else {
    & $PythonExe $UpdatePy --input $BaseExcel --delta $DeltaExcel --site-dir $SiteDir --push
}
exit $LASTEXITCODE
