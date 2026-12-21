# Rebuilds an Office add-in (.xlam) from source by driving real Excel, so the VBA is
# compiled and a code error fails the build:
#   <src>/*.bas and non-document *.cls  -> standard / class modules (imported fresh)
#   <src>/*.cls with Attribute VB_Base   -> document modules (ThisWorkbook, Sheet1): code replaced in place
#   the single <src>/*.xml               -> the ribbon, written in as customUI/customUI14.xml
# The committed .xlam is the shell, so its sheets, defined names and references are kept.
# Needs Excel with "Trust access to the VBA project object model" enabled.
# The .xlam is only replaced when every step, including a VBA compile, succeeds.
# Sealing (scripts/vbaseal.py) is a separate step run by CI after this.
param(
    [Parameter(Mandatory = $true)][string]$SrcDir,
    [Parameter(Mandatory = $true)][string]$Xlam,
    [int]$CompileTimeoutSeconds = 120
)

$ErrorActionPreference = "Stop"
$ribbonPart = "customUI/customUI14.xml"
$ctStd = 1; $ctClass = 2; $ctDocument = 100

$xlamPath = (Resolve-Path $Xlam).Path
$srcPath = (Resolve-Path $SrcDir).Path

# ---- Gather the sources ------------------------------------------------------
$codeFiles = @(Get-ChildItem -Path $srcPath -File | Where-Object { $_.Extension -in ".bas", ".cls" } | Sort-Object Name)
if ($codeFiles.Count -eq 0) { throw "No .bas/.cls files in $SrcDir" }
$xmls = @(Get-ChildItem -Path $srcPath -File -Filter *.xml)
if ($xmls.Count -ne 1) { throw "Expected exactly one .xml (the ribbon) in $SrcDir, found $($xmls.Count)." }
$ribbonFile = $xmls[0].FullName

$modules = @()   # each: Name, Kind (std|class|doc), Code (Attribute lines stripped)
foreach ($f in $codeFiles) {
    $text = [IO.File]::ReadAllText($f.FullName, [Text.UTF8Encoding]::new($false))
    $name = ([regex]::Match($text, '(?m)^Attribute\s+VB_Name\s*=\s*"([^"]+)"')).Groups[1].Value
    if (-not $name) { $name = $f.BaseName }
    $kind = if ($text -match '(?m)^Attribute\s+VB_Base') { "doc" } elseif ($f.Extension -ieq ".cls") { "class" } else { "std" }
    $lines = @($text -split "`r`n|`n|`r" | Where-Object { $_ -notmatch '^Attribute VB_' })
    $modules += [pscustomobject]@{ Name = $name; Kind = $kind; Code = ($lines -join "`r`n").TrimEnd() }
}
Write-Host "Sources: $(( $modules | ForEach-Object { '{0}({1})' -f $_.Name, $_.Kind }) -join ', ')"

# ---- Check the ribbon: well-formed, and every callback has its macro ----------
$ribbonText = [IO.File]::ReadAllText($ribbonFile)
[xml]$ribbonXml = $ribbonText
$subs = @{}
foreach ($m in $modules) {
    foreach ($mm in [regex]::Matches($m.Code, '(?im)^[ \t]*(?:Public[ \t]+|Private[ \t]+|Friend[ \t]+)?(?:Sub|Function)[ \t]+(\w+)')) {
        $subs[$mm.Groups[1].Value] = $true
    }
}
$missing = @()
$walk = {
    param($node)
    foreach ($a in $node.Attributes) {
        if ($a.Name -match '^(on|get)') {
            $target = if ($a.Value -eq 'RunByName') {
                $tag = $node.GetAttribute('tag'); if ($tag) { $tag } else { $node.GetAttribute('id') }
            } else { $a.Value }
            if ($target -and -not $subs.ContainsKey($target)) {
                $missing += ('{0} {1}="{2}" -> {3}' -f $node.LocalName, $a.Name, $a.Value, $target)
            }
        }
    }
    foreach ($c in $node.ChildNodes) { if ($c.NodeType -eq 'Element') { & $walk $c } }
}
& $walk $ribbonXml.DocumentElement
if ($missing.Count -gt 0) { throw "Ribbon callbacks with no macro in ${SrcDir}:`n  $($missing -join "`n  ")" }

# ---- Work on a copy; put the ribbon in first --------------------------------
$work = Join-Path ([IO.Path]::GetTempPath()) ("xlam-build-" + [guid]::NewGuid().ToString("N") + [IO.Path]::GetExtension($xlamPath))
Copy-Item $xlamPath $work

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($work, [IO.Compression.ZipArchiveMode]::Update)
try {
    $old = $zip.GetEntry($ribbonPart)
    if ($old) { $old.Delete() }
    $entry = $zip.CreateEntry($ribbonPart, [IO.Compression.CompressionLevel]::Optimal)
    $s = $entry.Open()
    try { $b = [IO.File]::ReadAllBytes($ribbonFile); $s.Write($b, 0, $b.Length) } finally { $s.Dispose() }
} finally { $zip.Dispose() }
Write-Host "Ribbon: wrote $ribbonPart"

# ---- Rebuild the VBA project in Excel ---------------------------------------
$xl = New-Object -ComObject Excel.Application
$ok = $false
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3   # msoAutomationSecurityForceDisable: no Workbook_Open / auto macros
    $wb = $xl.Workbooks.Open($work, 0, $false)
    try { $proj = $wb.VBProject } catch {
        throw "Cannot reach the VBA project. Enable 'Trust access to the VBA project object model' in Excel. ($($_.Exception.Message))"
    }

    # Reconcile modules by name, replacing code in place (never Import, whose
    # name handling races with a just-removed same-named module).
    $want = @{}; foreach ($m in $modules) { $want[$m.Name] = $true }
    # Drop standard/class modules that are no longer in the source (documents stay).
    foreach ($c in @($proj.VBComponents)) {
        if (($c.Type -eq $ctStd -or $c.Type -eq $ctClass) -and -not $want.ContainsKey($c.Name)) {
            Write-Host "Module: remove  $($c.Name) (no source)"
            $proj.VBComponents.Remove($c)
        }
    }
    foreach ($m in $modules) {
        $comp = $null
        foreach ($c in $proj.VBComponents) { if ($c.Name -ieq $m.Name) { $comp = $c } }
        if ($m.Kind -eq "doc") {
            if (-not $comp) { throw "Document module '$($m.Name)' not found in the shell add-in." }
            if ($comp.Type -ne $ctDocument) { throw "'$($m.Name)' is not a document module in the shell." }
        } else {
            $wantType = if ($m.Kind -eq "class") { $ctClass } else { $ctStd }
            if ($comp -and $comp.Type -ne $wantType) { $proj.VBComponents.Remove($comp); $comp = $null }
            if (-not $comp) {
                $comp = $proj.VBComponents.Add($wantType)
                $comp.Name = $m.Name
            }
        }
        $cm = $comp.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString($m.Code)
        Write-Host ("Module: {0,-6} {1}" -f $m.Kind, $m.Name)
    }

    # Compile. A compile error opens a dialog nobody can answer, so a watchdog
    # kills Excel after a while and the build fails instead of hanging.
    $vbe = $xl.VBE
    try { $vbe.ActiveVBProject = $proj } catch { Write-Host "Note: could not select the project ($($_.Exception.Message))" }
    $compile = $vbe.CommandBars.FindControl(1, 578)
    if (-not $compile) { throw "Could not find the VBA editor's Compile command." }
    Write-Host "Compile: needed before = $($compile.Enabled)"
    $watchdog = Start-Job -ArgumentList $CompileTimeoutSeconds -ScriptBlock {
        param($s); Start-Sleep -Seconds $s
        Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
    }
    try {
        if ($compile.Enabled) { $compile.Execute() }
        $stillNeeded = $compile.Enabled
    } catch {
        throw "VBA compile failed or timed out: the code in $SrcDir has a compile error. ($($_.Exception.Message))"
    } finally {
        Stop-Job $watchdog -ErrorAction SilentlyContinue
        Remove-Job $watchdog -Force -ErrorAction SilentlyContinue
    }
    Write-Host "Compile: needed after  = $stillNeeded"
    if ($stillNeeded) { throw "VBA compile failed: the code in $SrcDir has a compile error." }

    $names = @(); foreach ($c in $proj.VBComponents) { $names += "$($c.Name)[$($c.Type)]" }
    Write-Host "VBA project now holds: $($names -join ', ')"

    $wb.Save()
    $wb.Close($false)
    $ok = $true
} finally {
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (-not $ok) { Remove-Item $work -Force -ErrorAction SilentlyContinue }
}

# ---- Check the result, then put it in place ----------------------------------
$zip = [IO.Compression.ZipFile]::OpenRead($work)
try {
    $e = $zip.GetEntry($ribbonPart)
    if (-not $e) { throw "The saved add-in lost its ribbon part." }
    $r = New-Object IO.StreamReader($e.Open())
    try { $saved = $r.ReadToEnd() } finally { $r.Dispose() }
    if ($saved -ne $ribbonText) { throw "The ribbon in the saved add-in differs from $ribbonFile." }
    $hasVba = $false
    foreach ($n in $zip.Entries) { if ($n.FullName -match 'vbaProject\.bin$') { $hasVba = $true } }
    if (-not $hasVba) { throw "The saved add-in has no VBA project." }
} finally { $zip.Dispose() }

Move-Item $work $xlamPath -Force
Write-Host "Built $Xlam ($((Get-Item $xlamPath).Length) bytes)"
