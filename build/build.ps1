# Build TienIchExcel.xlam from the sources in src\
#   powershell -ExecutionPolicy Bypass -File build\build.ps1
# Needs Microsoft Excel (2010 or later) and the Excel option
# "Trust access to the VBA project object model" (File > Options > Trust Center >
# Trust Center Settings > Macro Settings). Pass -TemporarilyTrustVbom to let the
# script switch that option on for the build and restore it afterwards.
param([switch]$TemporarilyTrustVbom)

$ErrorActionPreference = 'Stop'
$root    = Split-Path -Parent $PSScriptRoot
$srcVba  = Join-Path $root 'src\vba'
$ribbon  = Join-Path $root 'src\ribbon\customUI14.xml'
$dist    = Join-Path $root 'dist'
$siteDl  = Join-Path $root 'site\download'
$tmp     = Join-Path $env:TEMP ('TienIchExcel_build_' + [guid]::NewGuid().ToString('N'))
$utf8    = New-Object System.Text.UTF8Encoding($false)
New-Item -ItemType Directory -Force $tmp, $dist, $siteDl | Out-Null

# ---------- 1. UTF-8 VBA source -> ASCII .bas ----------
function Convert-VbaLine([string]$line) {
    $sb = New-Object System.Text.StringBuilder
    $i = 0; $n = $line.Length
    while ($i -lt $n) {
        $ch = $line[$i]
        if ($ch -eq [char]'"') {
            $j = $i + 1
            $lit = New-Object System.Text.StringBuilder
            while ($j -lt $n) {
                if ($line[$j] -eq [char]'"') {
                    if (($j + 1) -lt $n -and $line[$j + 1] -eq [char]'"') { [void]$lit.Append('""'); $j += 2; continue }
                    break
                }
                [void]$lit.Append($line[$j]); $j++
            }
            $text = $lit.ToString()
            if ($text -match '[^\x00-\x7F]') {
                $esc = New-Object System.Text.StringBuilder
                foreach ($c in $text.ToCharArray()) {
                    $code = [int]$c
                    if ($code -gt 127 -or $c -eq [char]'\') { [void]$esc.Append(('\u{0:X4}' -f $code)) }
                    else { [void]$esc.Append($c) }
                }
                [void]$sb.Append('U("' + $esc.ToString() + '")')
            } else {
                [void]$sb.Append('"' + $text + '"')
            }
            $i = $j + 1
        } elseif ($ch -eq [char]"'") {
            [void]$sb.Append(($line.Substring($i) -replace '[^\x00-\x7F]', '?'))
            break
        } else {
            [void]$sb.Append($ch); $i++
        }
    }
    return $sb.ToString()
}

$modules = @(Get-ChildItem (Join-Path $srcVba '*.bas')) + @(Get-ChildItem (Join-Path $srcVba '*.form.vba'))
foreach ($m in $modules) {
    $lines = [IO.File]::ReadAllLines($m.FullName, [Text.Encoding]::UTF8)
    $out = foreach ($l in $lines) { Convert-VbaLine $l }
    foreach ($l in $out) {
        if ($l.Length -gt 1000) { throw "Line too long for VBA in $($m.Name): $($l.Substring(0,60))..." }
    }
    [IO.File]::WriteAllText((Join-Path $tmp $m.Name), (($out -join "`r`n") + "`r`n"), [Text.Encoding]::ASCII)
}
Write-Host "Converted $($modules.Count) modules."

# ---------- 2. Excel: import modules, save as .xlam ----------
$secKey = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
$oldVbom = $null; $changedVbom = $false
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$cur = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
if ($cur -ne 1) {
    if (-not $TemporarilyTrustVbom) {
        throw 'Excel option "Trust access to the VBA project object model" is off. Turn it on in Excel, or rerun with -TemporarilyTrustVbom.'
    }
    $oldVbom = $cur
    Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord
    $changedVbom = $true
    Write-Host 'AccessVBOM temporarily set to 1.'
}

$xlam = Join-Path $tmp 'TienIchExcel.xlam'
$xl = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $wb = $xl.Workbooks.Add()
    $vbp = $wb.VBProject
    $vbp.Name = 'TienIchExcel'
    foreach ($m in Get-ChildItem (Join-Path $tmp '*.bas')) { [void]$vbp.VBComponents.Import($m.FullName) }
    # UserForms: empty form + code; controls are created at run time
    foreach ($m in Get-ChildItem (Join-Path $tmp '*.form.vba')) {
        $c = $vbp.VBComponents.Add(3)   # vbext_ct_MSForm
        $c.Name = ($m.Name -replace '\.form\.vba$', '')
        $cm = $c.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString([IO.File]::ReadAllText($m.FullName, [Text.Encoding]::ASCII))
    }
    $wb.SaveAs($xlam, 55)   # xlOpenXMLAddIn
    $wb.Close($false)
} finally {
    if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if ($changedVbom) {
        if ($null -eq $oldVbom) { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVbom -Type DWord }
        Write-Host 'AccessVBOM restored.'
    }
}

# ---------- 3. add ribbon + clean metadata ----------
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function Read-Entry($zip, $name) {
    $e = $zip.GetEntry($name); if (-not $e) { return $null }
    $r = New-Object IO.StreamReader($e.Open()); $t = $r.ReadToEnd(); $r.Close(); return $t
}
function Write-Entry($zip, $name, $text) {
    $e = $zip.GetEntry($name); if ($e) { $e.Delete() }
    $w = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $utf8)
    $w.Write($text); $w.Close()
}
$title = [regex]::Unescape('Ti\u1ec7n \u00edch Excel')
$desc  = [regex]::Unescape('B\u1ed9 ti\u1ec7n \u00edch x\u1eed l\u00fd d\u1eef li\u1ec7u ti\u1ebfng Vi\u1ec7t cho Excel - mi\u1ec5n ph\u00ed, m\u00e3 ngu\u1ed3n m\u1edf')

$zip = [IO.Compression.ZipFile]::Open($xlam, 'Update')
try {
    Write-Entry $zip 'customUI/customUI14.xml' ([IO.File]::ReadAllText($ribbon, [Text.Encoding]::UTF8))
    $rels = Read-Entry $zip '_rels/.rels'
    if ($rels -notmatch 'customUI14') {
        $rels = $rels.Replace('</Relationships>', '<Relationship Id="rTienIchUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')
        Write-Entry $zip '_rels/.rels' $rels
    }
    $core = Read-Entry $zip 'docProps/core.xml'
    $core = $core -replace '<dc:creator>.*?</dc:creator>', '<dc:creator>TienIchExcel</dc:creator>'
    $core = $core -replace '<cp:lastModifiedBy>.*?</cp:lastModifiedBy>', '<cp:lastModifiedBy>TienIchExcel</cp:lastModifiedBy>'
    $core = $core -replace '<dc:title>.*?</dc:title>', '' -replace '<dc:description>.*?</dc:description>', ''
    $core = $core -replace '(<cp:coreProperties[^>]*>)', "`$1<dc:title>$title</dc:title><dc:description>$desc</dc:description>"
    Write-Entry $zip 'docProps/core.xml' $core
    $app = Read-Entry $zip 'docProps/app.xml'
    if ($app) { Write-Entry $zip 'docProps/app.xml' ($app -replace '<Company>.*?</Company>', '<Company></Company>') }
} finally { $zip.Dispose() }

Copy-Item $xlam (Join-Path $dist 'TienIchExcel.xlam') -Force
Copy-Item $xlam (Join-Path $siteDl 'TienIchExcel.xlam') -Force
Remove-Item $tmp -Recurse -Force
Write-Host "Built: $(Join-Path $dist 'TienIchExcel.xlam')"
