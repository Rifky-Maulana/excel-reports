# Takes the details of the PC that built or saved the workbooks out of them before they are shared:
# the author in the file properties, the user folder Excel writes into the VBA project
# (the path of its MSForms cache, C:\Users\<name>\AppData\Local\Temp\VBE\MSForms.exd),
# the printer settings (printer and network names) and any add-in task panes.
param(
    [string]$Dir = (Join-Path $PSScriptRoot 'dist'),
    [string]$Author = 'Rifky Maulana Pasaribu'
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

# The user folder's long and short (8.3) name, e.g. "jane.doe" and "JANE~1.DOE". Each part is replaced by the same
# number of X (the VBA streams keep their length): the long name's parts of 4+ letters, the short name's part before
# "~" and its extension with the dot (".DOE"), so short, common letter runs are left alone.
$fso = New-Object -ComObject Scripting.FileSystemObject
$long = Split-Path $env:USERPROFILE -Leaf
$short = Split-Path $fso.GetFolder($env:USERPROFILE).ShortPath -Leaf
$words = @($long -split '[^A-Za-z0-9]' | Where-Object { $_.Length -ge 4 })
if ($short -match '^(.+)~\d+(\.(.+))?$') {
    $words += $Matches[1]
    if ($Matches[3]) { $words += '.' + $Matches[3] }
}
$patterns = foreach ($w in ($words | Sort-Object -Unique -CaseSensitive)) {
    foreach ($v in @($w, $w.ToUpper(), $w.ToLower()) | Sort-Object -Unique -CaseSensitive) {
        $x = -join ($v.ToCharArray() | ForEach-Object { if ($_ -eq '.') { '.' } else { 'X' } })
        foreach ($enc in [Text.Encoding]::ASCII, [Text.Encoding]::Unicode) {
            , @($enc.GetBytes($v), $enc.GetBytes($x))
        }
    }
}

function Set-Bytes([byte[]]$data) {
    $n = 0
    foreach ($pair in $patterns) {
        $find = $pair[0]; $with = $pair[1]
        for ($i = 0; $i -le $data.Length - $find.Length; $i++) {
            $hit = $true
            for ($j = 0; $j -lt $find.Length; $j++) { if ($data[$i + $j] -ne $find[$j]) { $hit = $false; break } }
            if ($hit) { [Array]::Copy($with, 0, $data, $i, $with.Length); $n++ }
        }
    }
    $n
}

function Read-Entry($zip, $name) {
    $e = $zip.GetEntry($name)
    $ms = New-Object IO.MemoryStream
    $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    , $ms.ToArray()
}

function Write-Entry($zip, $name, [byte[]]$data) {
    $zip.GetEntry($name).Delete()
    $s = $zip.CreateEntry($name).Open(); $s.Write($data, 0, $data.Length); $s.Close()
}

function Edit-Text($zip, $name, [scriptblock]$change) {
    $old = [Text.Encoding]::UTF8.GetString((Read-Entry $zip $name))
    $new = & $change $old
    if ($new -ne $old) { Write-Entry $zip $name ([Text.Encoding]::UTF8.GetBytes($new)) }
}

foreach ($file in Get-ChildItem $Dir -Filter *.xlsm) {
    $zip = [IO.Compression.ZipFile]::Open($file.FullName, 'Update')
    try {
        # Printer settings (they hold this PC's printer and its network name) and add-in task panes.
        $drop = @($zip.Entries | Where-Object { $_.FullName -like 'xl/printerSettings/*' -or $_.FullName -like 'xl/webextensions/*' } | ForEach-Object FullName)
        foreach ($d in $drop) { $zip.GetEntry($d).Delete() }
        foreach ($r in @($zip.Entries | Where-Object { $_.FullName -like '*.rels' } | ForEach-Object FullName)) {
            Edit-Text $zip $r { param($t) $t -replace '<Relationship [^>]*Target="[^"]*(printerSettings|webextensions)/[^"]*"[^>]*/>', '' }
        }
        foreach ($s in @($zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/sheet*.xml' } | ForEach-Object FullName)) {
            Edit-Text $zip $s { param($t) [regex]::Replace($t, '<pageSetup [^>]*/>', { param($m) $m.Value -replace ' r:id="[^"]*"', '' }) }
        }
        Edit-Text $zip '[Content_Types].xml' { param($t) $t -replace '<Override PartName="/xl/(printerSettings|webextensions)/[^"]*"[^>]*/>', '' }

        $core = [Text.Encoding]::UTF8.GetString((Read-Entry $zip 'docProps/core.xml'))
        $core = $core -replace '<dc:creator>[^<]*</dc:creator>', "<dc:creator>$Author</dc:creator>" `
                      -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', "<cp:lastModifiedBy>$Author</cp:lastModifiedBy>"
        Write-Entry $zip 'docProps/core.xml' ([Text.Encoding]::UTF8.GetBytes($core))
        $vba = Read-Entry $zip 'xl/vbaProject.bin'
        $n = Set-Bytes $vba
        Write-Entry $zip 'xl/vbaProject.bin' $vba
        Write-Host "Cleaned:    $($file.Name) ($n replaced, $($drop.Count) parts removed)"
    }
    finally { $zip.Dispose() }
}
