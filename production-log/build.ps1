# Builds the production log: "Production data.accdb" (made-up data), Operator.xlsm and PPIC.xlsm in .\dist
# Needs Excel (Windows) with "Trust access to the VBA project object model" switched on.
param([string]$Out = (Join-Path $PSScriptRoot 'dist'))
$ErrorActionPreference = 'Stop'

$root = $PSScriptRoot
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('production-log-' + [guid]::NewGuid().ToString('N'))
$ansi = [Text.Encoding]::GetEncoding(1252)

# The VBA editor reads source files as ANSI: copy everything to a temp folder as Windows-1252 with CRLF.
foreach ($dir in 'src', 'src\operator', 'src\ppic', 'build') {
    New-Item -ItemType Directory -Force (Join-Path $tmp $dir) | Out-Null
    Get-ChildItem (Join-Path $root $dir) -File | Where-Object { $_.Extension -in '.bas', '.vb' } | ForEach-Object {
        $text = [IO.File]::ReadAllText($_.FullName, [Text.Encoding]::UTF8) -replace "`r?`n", "`r`n"
        [IO.File]::WriteAllText((Join-Path (Join-Path $tmp $dir) $_.Name), $text, $ansi)
    }
}

New-Item -ItemType Directory -Force $Out | Out-Null
$db = Join-Path $Out 'Production data.accdb'
foreach ($f in $db, (Join-Path $Out 'Operator.xlsm'), (Join-Path $Out 'PPIC.xlsm')) {
    if (Test-Path $f) { Remove-Item $f -Force }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.SheetsInNewWorkbook = 1

function Import-Modules($wb, [string[]]$files) {
    foreach ($f in $files) { [void]$wb.VBProject.VBComponents.Import((Join-Path $tmp $f)) }
}

function Remove-Modules($wb, [string[]]$names) {
    foreach ($n in $names) { $wb.VBProject.VBComponents.Remove($wb.VBProject.VBComponents.Item($n)) }
}

try {
    # 1. The data file, with 45 days of made-up production up to now.
    $wb = $xl.Workbooks.Add()
    Import-Modules $wb 'src\modDb.bas', 'src\modShared.bas', 'build\modBuildDb.bas'
    $xl.Run("'$($wb.Name)'!BuildDb", $db, [DateTime]::Now)
    $wb.Close($false)
    Write-Host "Data file:  $db"

    # 2. The two workbooks: saved next to the data file first, so the build can read it.
    $books = @(
        @{ Name = 'Operator'; Code = 'src\operator'; Modules = 'src\modDb.bas', 'src\modShared.bas', 'src\modSpk.bas', 'src\operator\modOperator.bas' },
        @{ Name = 'PPIC'; Code = 'src\ppic'; Modules = 'src\modDb.bas', 'src\modShared.bas', 'src\modSpk.bas', 'src\ppic\modLists.bas',
            'src\ppic\modDashboard.bas', 'src\ppic\modWorkOrders.bas', 'src\ppic\modSearch.bas', 'src\ppic\modMonthly.bas' }
    )
    foreach ($b in $books) {
        $file = Join-Path $Out "$($b.Name).xlsm"
        $wb = $xl.Workbooks.Add()
        $wb.SaveAs($file, 52)
        Import-Modules $wb ($b.Modules + 'build\modBuildCommon.bas', "build\modBuild$($b.Name).bas")
        $xl.Run("'$($wb.Name)'!Build$($b.Name)", (Join-Path $tmp $b.Code))
        Remove-Modules $wb 'modBuildCommon', "modBuild$($b.Name)"
        $wb.Save()
        $wb.Close($false)
        Write-Host "Workbook:   $file"
    }
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [IO.Directory]::Delete($tmp, $true)
}

# Take this PC's user name out of the files before they are shared.
& (Join-Path $root 'clean.ps1') -Dir $Out
