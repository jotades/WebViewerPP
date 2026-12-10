<#
  Builds WebViewer.ppam from the sources in this folder:
    modWebViewer.bas, clsAppEvents.cls, customUI14.xml

  Usage (PowerShell, from this folder):
    .\build.ps1              build, install in PowerPoint and load the add-in
    .\build.ps1 -NoInstall   only create WebViewer.ppam in this folder

  Requires PowerPoint (Microsoft 365 / 2016+) with
  "Trust access to the VBA project object model" enabled
  (File > Options > Trust Center > Trust Center Settings > Macro Settings).
#>
param(
  [string]$Src = $PSScriptRoot,
  [switch]$NoInstall
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

# VBA modules must be imported as ANSI (1252) with CRLF line endings
$enc = [System.Text.Encoding]::GetEncoding(1252)
foreach ($f in 'modWebViewer.bas', 'clsAppEvents.cls') {
  $p = Join-Path $Src $f
  $t = [IO.File]::ReadAllText($p, $enc) -replace "`r?`n", "`r`n"
  [IO.File]::WriteAllText($p, $t, $enc)
}

$installed = "$env:APPDATA\Microsoft\AddIns\WebViewer.ppam"
$out = if ($NoInstall) { Join-Path $env:TEMP 'WebViewer_build.ppam' } else { $installed }

$app = New-Object -ComObject PowerPoint.Application
if (-not $NoInstall) {
  # the installed file is locked while the add-in is loaded
  foreach ($a in $app.AddIns) { if ($a.FullName -eq $installed -and $a.Loaded) { $a.Loaded = 0 } }
  try { $app.AddIns.Remove('WebViewer') } catch {}
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep 1
}

# 1. Empty presentation + VBA modules, saved as an add-in (.ppam = 30).
#    Saving compiles the VBA: a compile error makes it fail.
$pres = $app.Presentations.Add(0)
try {
  $vbp = $pres.VBProject
  $vbp.VBComponents.Import((Join-Path $Src 'clsAppEvents.cls')) | Out-Null
  $vbp.VBComponents.Import((Join-Path $Src 'modWebViewer.bas')) | Out-Null
  $vbp.Name = 'WebViewer'
  if (Test-Path $out) { Remove-Item $out -Force }
  $pres.SaveAs($out, 30)
} finally { $pres.Close() }

# 2. Add the "Web Viewer" ribbon tab (customUI14.xml) to the .ppam package
$tmp = "$out.new"
if (Test-Path $tmp) { Remove-Item $tmp -Force }
$srcZip = [System.IO.Compression.ZipFile]::OpenRead($out)
$dstZip = [System.IO.Compression.ZipFile]::Open($tmp, 'Create')
try {
  foreach ($e in $srcZip.Entries) {
    if ($e.FullName -eq 'customUI/customUI14.xml') { continue }
    $ms = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    $bytes = $ms.ToArray()
    if ($e.FullName -eq '_rels/.rels') {
      $rels = [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF)
      if ($rels -notmatch 'customUI14\.xml') {
        $rels = $rels.Replace('</Relationships>', '<Relationship Id="rIdWVRibbon" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')
      }
      $bytes = (New-Object Text.UTF8Encoding($false)).GetBytes($rels)
    }
    $ne = $dstZip.CreateEntry($e.FullName); $ws = $ne.Open(); $ws.Write($bytes, 0, $bytes.Length); $ws.Close()
  }
  [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($dstZip, (Join-Path $Src 'customUI14.xml'), 'customUI/customUI14.xml')
} finally { $dstZip.Dispose(); $srcZip.Dispose() }
Move-Item $tmp $out -Force

# 3. Copy into the source folder and optionally install
Copy-Item $out (Join-Path $Src 'WebViewer.ppam') -Force
if ($NoInstall) {
  Remove-Item $out -Force
  "Created: $(Join-Path $Src 'WebViewer.ppam')"
} else {
  $a = $app.AddIns.Add($out); $a.Registered = -1; $a.Loaded = -1
  # load automatically when PowerPoint starts
  Set-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\WebViewer' -Name AutoLoad -Value 1 -Type DWord
  "Installed and loaded: $out (Loaded=$($a.Loaded))"
}
