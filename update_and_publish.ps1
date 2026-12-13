param(
    [string]$ExcelPath = "C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx",
    [switch]$NoPush
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$PythonExe = "C:\Users\User\AppData\Local\Python\pythoncore-3.14-64\python.exe"
$SiteDir   = $PSScriptRoot
$UpdatePy  = Join-Path $SiteDir "update_site_data.py"

if (-not (Test-Path -LiteralPath $ExcelPath)) {
    Write-Error "找不到來源 Excel：$ExcelPath"
    exit 2
}

$env:PYTHONUTF8 = "1"
if ($NoPush) {
    & $PythonExe $UpdatePy --input $ExcelPath --site-dir $SiteDir
} else {
    & $PythonExe $UpdatePy --input $ExcelPath --site-dir $SiteDir --push
}
exit $LASTEXITCODE
