# Purpose: Install, update or remove the excelUI, excelEY and wordUI Office add-ins
# =============================================================================
# Usage:
#   <name>setup.cmd  double-click (from the release zip): this script for one add-in
#   1 = Install      or Update when it is installed
#   2 = Remove
#   0 = Exit
#   -Product <name>  that add-in's menu; with -Action install|remove no menu at all
#   no parameters    a menu of all three add-ins
#
# Note:
#   No admin. Downloads the add-in from its latest GitHub release. Excel add-ins go to the AddIns folder
#   and are set to load at start (Options OPEN value); wordUI goes to Word's STARTUP folder.
#   The Office app must be closed. This is the only copy of the installer: each release packs it into
#   <name>setup.cmd with scripts/mksetup.ps1 (wordUI's release fetches it from here).
# =============================================================================
param([string]$Product = '', [string]$Action = '')

$Version   = '2026.12.21'
$ScriptUrl = 'https://github.com/therepos/excelUI/raw/main/scripts/setup.ps1'
$Title     = 'OFFICE ADD-INS'
$ToolDir   = Join-Path $env:LOCALAPPDATA 'uisetup'
$StateFile = Join-Path $ToolDir 'installed.json'
$OfficeVersions = @('16.0', '15.0', '14.0')
$Addins = @(
    [pscustomobject]@{ Name = 'excelUI'; File = 'excelUI.xlam'; App = 'Excel'; Process = 'EXCEL'
                       Repo = 'therepos/excelUI'; TagPrefix = 'excelUI-v'; Fallback = '' }
    [pscustomobject]@{ Name = 'excelEY'; File = 'excelEY.xlam'; App = 'Excel'; Process = 'EXCEL'
                       Repo = 'therepos/excelUI'; TagPrefix = 'excelEY-v'; Fallback = '' }
    [pscustomobject]@{ Name = 'wordUI'; File = 'wordUI.dotm'; App = 'Word'; Process = 'WINWORD'
                       Repo = 'therepos/wordUI'; TagPrefix = 'wordUI-v'
                       Fallback = 'https://github.com/therepos/wordUI/raw/main/src/dotm/wordUI.dotm' }
)

# The say and menukey blocks are copied from therepos/windows (scripts/sync-blocks.sh), so the look matches
# >>> say
function Say($msg, $color = 'Gray') { Write-Host $msg -ForegroundColor $color }
# <<< say

# >>> menukey
# Option rows on screen since the banner (key, text, line), for Read-MenuKey's White key
$script:MenuRows = New-Object System.Collections.ArrayList
function Read-MenuKey([string]$Prompt, [string]$Valid, [string]$Default = '') {
    $rows = @($script:MenuRows | Where-Object { $Valid.Contains($_.Key) })
    $script:MenuRows.Clear()
    # Back and More show < and > instead of their key, so the prompt leaves their keys out: 'Choose 0-5' -> 'Choose 0-4'
    $navKeys = @($rows | Where-Object { $_.Show -ne $_.Key } | ForEach-Object { $_.Key.ToLower() })
    if ($navKeys.Count -and $Prompt -match '^Choose (\d)-') {
        $from = $Matches[1]
        $ks = @($Valid.ToLower().ToCharArray() | ForEach-Object { "$_" } | Where-Object { $_ -ne $from -and $navKeys -notcontains $_ } | Select-Object -Unique | Sort-Object)
        $d = @($ks | Where-Object { $_ -match '\d' }); $l = @($ks | Where-Object { $_ -match '[a-z]' })
        $Prompt = "Choose $from$(if ($d.Count) { "-$($d[-1])" })$(if ($l.Count) { ", a-$($l[-1])" })"
    }
    $shown = $Default; foreach ($r in $rows) { if ($r.Key -eq $Default) { $shown = $r.Show } }
    $cur = -1
    for ($i = 0; $i -lt $rows.Count; $i++) { if ($rows[$i].Key -eq $Default) { $cur = $i } }
    # The rows can be redrawn only while none has scrolled: the cursor is above the last line
    $top = -1
    try {
        $y = [Console]::CursorTop
        if ($rows.Count -and $y -lt [Console]::BufferHeight - 1 -and $rows[-1].Top -lt $y) { $top = $y }
    } catch {}
    Write-Host "  $Prompt$(if ($Default) { " [$shown]" }): " -ForegroundColor White -NoNewline
    if ($top -ge 0 -and $cur -ge 0 -and -not (Write-MenuPick $rows -1 $cur $Prompt $top)) { $top = -1 }
    while ($true) {
        try {
            $k = [Console]::ReadKey($true)
            if ($top -ge 0 -and ($k.Key -eq 'UpArrow' -or $k.Key -eq 'DownArrow')) {
                $n = $cur
                if ($k.Key -eq 'UpArrow') { if ($cur -lt 0) { $n = $rows.Count - 1 } elseif ($cur -gt 0) { $n = $cur - 1 } }
                elseif ($cur -lt $rows.Count - 1) { $n = $cur + 1 }
                if ($n -ne $cur) {
                    if (Write-MenuPick $rows $cur $n $Prompt $top) { $cur = $n; $Default = $rows[$n].Key } else { $top = -1 }
                }
                continue
            }
            # Left arrow or Esc picks the Back row, Right arrow the More row; ignored where the menu has none
            $nav = @{ LeftArrow = 'Back'; Escape = 'Back'; RightArrow = 'More' }["$($k.Key)"]
            if ($nav) {
                $r = @($rows | Where-Object { $_.Text -eq $nav }) | Select-Object -First 1
                if (-not $r) { continue }
                $c = $r.Key
            } else {
                $c = if ($k.Key -eq 'Enter') { $Default } elseif ($k.Key -eq 'Spacebar' -and $cur -ge 0) { $rows[$cur].Key } else { "$($k.KeyChar)" }
                # The hidden key of Back or More does nothing; only the arrows, Esc, Enter or Space pick them
                if ($k.Key -notin 'Enter', 'Spacebar' -and $navKeys -contains $c.ToLower()) { continue }
            }
        } catch {
            # No keyboard (input redirected): fall back to a typed line
            $line = [Console]::ReadLine()
            if ($null -eq $line) { throw 'No keyboard input available' }
            $c = $line.Trim(); if (-not $c) { $c = $Default }
        }
        if ($c.Length -eq 1 -and $Valid.Contains($c)) {
            Write-Host $c
            # Swallow an Enter typed out of habit so it does not reach the next prompt
            Start-Sleep -Milliseconds 300
            try { while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) } } catch {}
            return $c
        }
    }
}
# Moves the White key from row Old to row New (-1 = none) and shows New's key in the prompt; false if the console cannot
function Write-MenuPick($Rows, [int]$Old, [int]$New, [string]$Prompt, [int]$Top) {
    try {
        foreach ($i in $Old, $New) {
            if ($i -lt 0) { continue }
            [Console]::SetCursorPosition(0, $Rows[$i].Top)
            Write-MenuRow $Rows[$i].Show $Rows[$i].Text ($i -eq $New)
        }
        $text = "  $Prompt [$($Rows[$New].Show)]: "
        [Console]::SetCursorPosition(0, $Top)
        Write-Host $text -ForegroundColor White -NoNewline
        [Console]::SetCursorPosition($text.Length, $Top)
        return $true
    } catch { return $false }
}
function Write-Banner([string]$Title) {
    $script:MenuRows.Clear()
    $line = '  ' + ('=' * 45)
    Write-Host ''
    Write-Host $line -ForegroundColor Cyan
    Write-Host "        $Title" -ForegroundColor Cyan
    Write-Host $line -ForegroundColor Cyan
    Write-Host ''
}
# "  [ 1 ] Text   [value]": key as a DarkGray block (Read-MenuKey turns the key Enter picks White),
# a trailing [value] in DarkGray ([on ...] in Green); Back, More and Exit dimmed. Back shows < and More >
# in place of their key (Left/Esc and Right pick them), unless $script:MenuTyped (typed menus keep the key)
function Write-Option([string]$Key, [string]$Text) {
    $show = $Key
    if (-not $script:MenuTyped) { if ($Text -eq 'Back') { $show = '<' } elseif ($Text -eq 'More') { $show = '>' } }
    try { if ($Key -ne '0') { [void]$script:MenuRows.Add([pscustomobject]@{ Key = $Key; Show = $show; Text = $Text; Top = [Console]::CursorTop }) } } catch {}
    Write-MenuRow $show $Text $false
}
function Write-MenuRow([string]$Key, [string]$Text, [bool]$On) {
    Write-Host '  ' -NoNewline
    if ($On) { Write-Host " $Key " -BackgroundColor White -ForegroundColor Black -NoNewline }
    else     { Write-Host " $Key " -BackgroundColor DarkGray -ForegroundColor White -NoNewline }
    $label = $Text; $value = ''
    if ($Text -match '^(.*?\S)(\s+\[[^\]]*\])\s*$') { $label = $Matches[1]; $value = $Matches[2] }
    Write-Host " $label" -ForegroundColor $(if ($Text -in 'Back', 'More', 'Exit') { 'DarkGray' } else { 'White' }) -NoNewline
    Write-Host $value -ForegroundColor $(if ($value -match '^\s+\[on\b') { 'Green' } else { 'DarkGray' })
}
# End of a result screen: rule, then 1 = back to the menu (Enter too), 0 = exit. -Again '<Action>' puts the
# action first: 1 = run it again (Enter too), 2 = menu, 0 = exit. -Typed for PowerShell ISE.
function Read-Footer([switch]$Typed, [string]$Again) {
    $labels = @(if ($Again) { $Again, 'Menu' } else { 'Menu' })
    Write-Host ''
    Write-Host ('  ' + ('-' * 45)) -ForegroundColor DarkGray
    Write-Host '  ' -NoNewline
    for ($i = 0; $i -lt $labels.Count; $i++) {
        if ($i -eq 0) { Write-Host ' 1 ' -BackgroundColor White -ForegroundColor Black -NoNewline }
        else          { Write-Host " $($i + 1) " -BackgroundColor DarkGray -ForegroundColor White -NoNewline }
        Write-Host " $($labels[$i])   " -ForegroundColor White -NoNewline
    }
    Write-Host ' 0 ' -BackgroundColor DarkGray -ForegroundColor White -NoNewline
    Write-Host ' Exit' -ForegroundColor DarkGray
    Write-Host ''
    # Keys pressed while the result was coming would skip it
    try { while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) } } catch {}
    $max = $labels.Count
    $valid = '012'.Substring(0, $max + 1)
    if (-not $Typed) { return (Read-MenuKey "Choose 0-$max" $valid '1') }
    while ($true) {
        $a = "$(Read-Host "  Choose 0-$max [1]")".Trim()
        if (-not $a) { $a = '1' }
        if ($a.Length -eq 1 -and $valid.Contains($a)) { return $a }
    }
}
# Critical y/N (delete, replace, uninstall): typed and confirmed with Enter; only y or yes is a yes
function Read-Confirm([string]$Prompt) {
    Write-Host "  $Prompt [y/N]: " -ForegroundColor Red -NoNewline
    return ("$(Read-Host)".Trim() -in 'y', 'yes')
}
# <<< menukey

# =====================================================================
#  STATE
# =====================================================================
function Get-DestDir($a) {
    if ($a.App -eq 'Word') { return (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP') }
    return (Join-Path $env:APPDATA 'Microsoft\AddIns')
}
function Get-Dest($a) { return (Join-Path (Get-DestDir $a) $a.File) }
function Test-Installed($a) { return (Test-Path -LiteralPath (Get-Dest $a)) }

# The version this script last installed, '' when unknown (installed another way)
function Get-InstalledVersion($a) {
    try {
        $s = Get-Content -LiteralPath $StateFile -Raw -ErrorAction Stop | ConvertFrom-Json
        return "$($s.($a.Name))"
    } catch { return '' }
}
function Set-InstalledVersion($a, [string]$Ver) {
    $h = @{}
    try {
        $s = Get-Content -LiteralPath $StateFile -Raw -ErrorAction Stop | ConvertFrom-Json
        foreach ($p in $s.PSObject.Properties) { $h[$p.Name] = "$($p.Value)" }
    } catch {}
    if ($Ver) { $h[$a.Name] = $Ver } else { $h.Remove($a.Name) }
    try {
        New-Item -ItemType Directory -Path $ToolDir -Force -ErrorAction Stop | Out-Null
        ($h | ConvertTo-Json) | Set-Content -LiteralPath $StateFile -Encoding ASCII -ErrorAction Stop
    } catch {}
}

# Latest release of the add-in (Version, Url); $null when GitHub cannot be reached or has none
$script:Releases = @{}
function Get-Latest($a) {
    if (-not $script:Releases.ContainsKey($a.Repo)) {
        $script:Releases[$a.Repo] = $null
        try {
            try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
            $list = Invoke-RestMethod -Uri "https://api.github.com/repos/$($a.Repo)/releases?per_page=100" -Headers @{ 'User-Agent' = 'addin-setup' } -TimeoutSec 20 -ErrorAction Stop
            $script:Releases[$a.Repo] = $list
        } catch {}
    }
    $all = $script:Releases[$a.Repo]
    if (-not $all) { return $null }
    $best = $null; $bestV = $null
    foreach ($r in $all) {
        $tag = "$($r.tag_name)"
        if ($tag -notlike "$($a.TagPrefix)*" -or $r.draft -or $r.prerelease) { continue }
        $v = $null
        try { $v = [version]$tag.Substring($a.TagPrefix.Length) } catch { continue }
        if ($null -eq $bestV -or $v -gt $bestV) { $best = $r; $bestV = $v }
    }
    if (-not $best) { return $null }
    $url = ''
    foreach ($as in $best.assets) { if ($as.name -eq $a.File) { $url = "$($as.browser_download_url)" } }
    if (-not $url) { $url = $a.Fallback }
    return [pscustomobject]@{ Version = "v$bestV"; Url = $url }
}
function Get-StatusText($a) {
    $latest = Get-Latest $a
    if (-not (Test-Installed $a)) {
        if ($latest) { return "not installed, latest $($latest.Version)" }
        return 'not installed'
    }
    $have = Get-InstalledVersion $a
    $t = if ($have) { "installed $have" } else { 'installed' }
    if ($latest -and $have -ne $latest.Version) { $t += ", latest $($latest.Version)" }
    return $t
}

# =====================================================================
#  REGISTRY (Excel loads an add-in at start from an OPEN, OPEN1, ... value)
# =====================================================================
function Get-OpenValues([string]$RegPath) {
    $props = Get-ItemProperty -Path $RegPath -ErrorAction SilentlyContinue
    if (-not $props) { return }
    foreach ($pn in $props.PSObject.Properties.Name) {
        if ($pn -match '^OPEN\d*$') { [pscustomobject]@{ Name = $pn; Data = "$($props.$pn)" } }
    }
}
# File name in an OPEN value: '/R "C:\...\x.xlam"', a quoted or a bare path
function Get-FileLeaf([string]$Data) {
    $file = (($Data.Trim() -replace '^(/[A-Za-z]+\s*)+', '') -replace '\|.*$', '').Trim().Trim('"').Trim()
    if (-not $file) { return '' }
    try { return [IO.Path]::GetFileName($file) } catch { return '' }
}
function New-RegKey([string]$Path) {
    if (Test-Path -LiteralPath $Path) { return }
    New-RegKey ($Path -replace '\\[^\\]+$', '')
    New-Item -Path $Path -ErrorAction Stop | Out-Null
}
function Get-NextOpenName([string]$RegPath) {
    $used = @(Get-OpenValues $RegPath | ForEach-Object { $_.Name })
    if ($used -notcontains 'OPEN') { return 'OPEN' }
    $n = 1
    while ($used -contains "OPEN$n") { $n++ }
    return "OPEN$n"
}
# Renames the OPEN values in order to OPEN, OPEN1, OPEN2, ... with no gap: Excel stops reading at the first gap
function Update-OpenNumbers([string]$RegPath) {
    $vals = @(Get-OpenValues $RegPath | Sort-Object { if ($_.Name -eq 'OPEN') { 0 } else { [int]$_.Name.Substring(4) } })
    for ($i = 0; $i -lt $vals.Count; $i++) {
        $want = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
        if ($vals[$i].Name -eq $want) { continue }
        Set-ItemProperty -LiteralPath $RegPath -Name $want -Value $vals[$i].Data -ErrorAction Stop
        Remove-ItemProperty -LiteralPath $RegPath -Name $vals[$i].Name -Force -ErrorAction Stop
    }
}
function Get-ExcelOptionKeys { foreach ($v in $OfficeVersions) { "HKCU:\Software\Microsoft\Office\$v\Excel\Options" } }
function Test-ExcelRegistered([string]$Leaf) {
    foreach ($k in @(Get-ExcelOptionKeys)) {
        foreach ($o in @(Get-OpenValues $k)) { if ((Get-FileLeaf $o.Data) -ieq $Leaf) { return $true } }
    }
    return $false
}
# Adds the OPEN value under the newest Office version on this PC (16.0 when none is found)
function Register-Excel([string]$Dest) {
    if (Test-ExcelRegistered ([IO.Path]::GetFileName($Dest))) { return }
    $keys = @(Get-ExcelOptionKeys)
    $key = $keys[0]
    foreach ($k in $keys) { if (Test-Path -Path ($k -replace '\\[^\\]+$', '')) { $key = $k; break } }
    New-RegKey $key
    # The full path in quotes, as Excel writes it
    Set-ItemProperty -LiteralPath $key -Name (Get-NextOpenName $key) -Value "`"$Dest`"" -ErrorAction Stop
}
function Unregister-Excel([string]$Leaf) {
    foreach ($k in @(Get-ExcelOptionKeys)) {
        $hit = $false
        foreach ($o in @(Get-OpenValues $k)) {
            if ((Get-FileLeaf $o.Data) -ieq $Leaf) {
                Remove-ItemProperty -LiteralPath $k -Name $o.Name -Force -ErrorAction Stop
                $hit = $true
            }
        }
        if ($hit) { Update-OpenNumbers $k }
    }
}
# The add-in folder as a trusted location of the app, in every Office version that has the key
function Add-TrustedLocation($a) {
    $want = (Get-DestDir $a).TrimEnd('\') + '\'
    foreach ($ver in $OfficeVersions) {
        $base = "HKCU:\Software\Microsoft\Office\$ver\$($a.App)\Security\Trusted Locations"
        if (-not (Test-Path -Path $base)) { continue }
        $found = $false
        foreach ($loc in @(Get-ChildItem -Path $base -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -Path $loc.PSPath -ErrorAction SilentlyContinue
            if ($p.Path -and (("$($p.Path)".TrimEnd('\') + '\') -ieq $want)) { $found = $true }
        }
        if ($found) { continue }
        $n = 1
        while (Test-Path -Path "$base\Location$n") { $n++ }
        $k = "$base\Location$n"
        New-Item -Path $k -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $k -Name Path -Value $want -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name AllowSubFolders -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $k -Name Description -Value "$($a.Name) Add-in" -PropertyType String -Force | Out-Null
    }
}
# Removes the trusted location this script added, unless another of these add-ins still uses the folder
function Remove-TrustedLocation($a) {
    $dir = Get-DestDir $a
    foreach ($other in $Addins) {
        if ($other.Name -ne $a.Name -and (Get-DestDir $other) -eq $dir -and (Test-Installed $other)) { return }
    }
    $want = $dir.TrimEnd('\') + '\'
    $ours = @($Addins | ForEach-Object { "$($_.Name) Add-in" })
    foreach ($ver in $OfficeVersions) {
        $base = "HKCU:\Software\Microsoft\Office\$ver\$($a.App)\Security\Trusted Locations"
        if (-not (Test-Path -Path $base)) { continue }
        foreach ($loc in @(Get-ChildItem -Path $base -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -Path $loc.PSPath -ErrorAction SilentlyContinue
            if ($p.Path -and (("$($p.Path)".TrimEnd('\') + '\') -ieq $want) -and ($ours -contains "$($p.Description)")) {
                Remove-Item -Path $loc.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

# =====================================================================
#  INSTALL / REMOVE
# =====================================================================
function Test-AppRunning($a) { return [bool](Get-Process -Name $a.Process -ErrorAction SilentlyContinue) }

# Waits while the Office app is running; returns 'ok', 'back' or 'quit'
function Wait-AppClosed([string]$Screen, $a) {
    while ($true) {
        if (-not (Test-AppRunning $a)) { return 'ok' }
        Clear-Host
        Write-Banner $Screen
        Say "  Close $($a.App) first." 'Yellow'
        Say '  A change made while it runs is undone when it closes, or fails.' 'Gray'
        Write-Host ''
        Write-Option '1' 'Retry'
        Write-Option '2' 'Back'
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = Read-MenuKey 'Choose 0-2' '012' '1'
        if ($k -eq '2') { return 'back' }
        if ($k -eq '0') { return 'quit' }
    }
}

# True when the add-in is in place and set to load
function Install-Addin($a) {
    if (Test-AppRunning $a) { Say "  [FAIL] Close $($a.App) first." 'Red'; return $false }
    Say "  [ OK ] $($a.App) is closed" 'Green'
    $latest = Get-Latest $a
    $url = if ($latest) { $latest.Url } else { $a.Fallback }
    $ver = if ($latest) { $latest.Version } else { '' }
    if (-not $url) { Say "  [FAIL] Cannot reach GitHub, or no release has $($a.File)." 'Red'; return $false }
    $dir = Get-DestDir $a
    $dest = Get-Dest $a
    $tmp = Join-Path $ToolDir ($a.File + '.download')
    try {
        New-Item -ItemType Directory -Path $ToolDir -Force -ErrorAction Stop | Out-Null
        $ProgressPreference = 'SilentlyContinue'
        Invoke-WebRequest -Uri $url -OutFile $tmp -UseBasicParsing -ErrorAction Stop
        $head = [IO.File]::ReadAllBytes($tmp)
        if ($head.Length -lt 1000 -or $head[0] -ne 0x50 -or $head[1] -ne 0x4B) { throw 'the file is not an Office add-in' }
        Say "  [ OK ] Downloaded $($a.File)  $ver" 'Green'
    } catch {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        Say "  [FAIL] Download: $($_.Exception.Message)" 'Red'
        return $false
    }
    try {
        New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        Move-Item -LiteralPath $tmp -Destination $dest -Force -ErrorAction Stop
        Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue
        Say "  [ OK ] Copied to $dir" 'Green'
        if ($a.App -eq 'Excel') { Register-Excel $dest }
        Add-TrustedLocation $a
        Say "  [ OK ] Set to load when $($a.App) starts" 'Green'
    } catch {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        Say "  [FAIL] $($_.Exception.Message)" 'Red'
        return $false
    }
    Set-InstalledVersion $a $ver
    Write-Host ''
    Say "  Open $($a.App): the $($a.Name) tab is on the ribbon." 'Gray'
    return $true
}

function Remove-Addin($a) {
    if (Test-AppRunning $a) { Say "  [FAIL] Close $($a.App) first." 'Red'; return $false }
    try {
        $dest = Get-Dest $a
        if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force -ErrorAction Stop }
        if ($a.App -eq 'Excel') { Unregister-Excel $a.File }
        Remove-TrustedLocation $a
        Set-InstalledVersion $a ''
        Say "  [ OK ] $($a.Name) removed" 'Green'
        return $true
    } catch {
        Say "  [FAIL] $($_.Exception.Message)" 'Red'
        return $false
    }
}

# =====================================================================
#  MENUS
# =====================================================================
# Returns 'quit' when Exit was chosen
# -Root: the add-in's menu is the main menu (started for one add-in), so it has no Back
function Show-Addin($a, [bool]$Root) {
    $last = '1'
    $head = if ($Root) { $Title } else { "$Title > $($a.Name)" }
    while ($true) {
        $installed = Test-Installed $a
        $latest = Get-Latest $a
        $verb = if ($installed) { 'Update' } else { 'Install' }
        Clear-Host
        Write-Banner $head
        if ($Root) { Say "  Version $Version" 'Gray' }
        Say "  $($a.Name) for $($a.App): $(Get-StatusText $a)" 'Gray'
        Write-Host ''
        Write-Option '1' "$verb$(if ($latest) { "   [$($latest.Version)]" })"
        Write-Option '2' 'Remove'
        if (-not $Root) { Write-Option '3' 'Back' }
        Write-Option '0' 'Exit'
        Write-Host ''
        $k = if ($Root) { Read-MenuKey 'Choose 0-2' '012' $last } else { Read-MenuKey 'Choose 0-3' '0123' $last }
        if ($k -eq '0') { return 'quit' }
        if ($k -eq '3') { return }
        $last = $k
        if ($k -eq '1') {
            $screen = "$head > $verb"
            $w = Wait-AppClosed $screen $a
            if ($w -eq 'quit') { return 'quit' }
            if ($w -eq 'back') { continue }
            Clear-Host
            Write-Banner $screen
            [void](Install-Addin $a)
        } else {
            $screen = "$head > Remove"
            Clear-Host
            Write-Banner $screen
            if (-not $installed) { Say "  $($a.Name) is not installed." 'Yellow' }
            else {
                $w = Wait-AppClosed $screen $a
                if ($w -eq 'quit') { return 'quit' }
                if ($w -eq 'back') { continue }
                Clear-Host
                Write-Banner $screen
                Say "  $(Get-Dest $a)" 'Gray'
                Write-Host ''
                if (Read-Confirm "Remove $($a.Name)?") { [void](Remove-Addin $a) } else { Say '  Nothing removed.' 'Gray' }
            }
        }
        if ((Read-Footer) -eq '0') { return 'quit' }
        if (-not $Root) { return }
    }
}

if ($Product) {
    $a = $Addins | Where-Object { $_.Name -ieq $Product } | Select-Object -First 1
    if (-not $a) { Say "  Unknown add-in '$Product'. Use: $(($Addins | ForEach-Object { $_.Name }) -join ', ')" 'Red' }
    elseif ($Action -ieq 'remove') { [void](Remove-Addin $a) }
    elseif ($Action -ieq 'install' -or $Action -ieq 'update') { [void](Install-Addin $a) }
    elseif ($Action) { Say "  Unknown action '$Action'. Use: install, remove" 'Red' }
    else {
        # Started for one add-in (<name>setup.cmd): its menu is the whole tool
        $Title = "$($a.Name.ToUpper()) SETUP"
        try { $Host.UI.RawUI.WindowTitle = "$($a.Name) Setup" } catch {}
        [void](Show-Addin $a $true)
    }
} else {
    $last = ''
    while ($true) {
        Clear-Host
        Write-Banner $Title
        Say "  Version $Version" 'Gray'
        Write-Host ''
        $width = ($Addins | ForEach-Object { $_.Name.Length } | Measure-Object -Maximum).Maximum
        for ($i = 0; $i -lt $Addins.Count; $i++) {
            Write-Option "$($i + 1)" ("{0}   [{1}]" -f $Addins[$i].Name.PadRight($width), (Get-StatusText $Addins[$i]))
        }
        Write-Option '0' 'Exit'
        Write-Host ''
        $choice = Read-MenuKey "Choose 0-$($Addins.Count)" '0123'.Substring(0, $Addins.Count + 1) $last
        if ($choice -eq '0') { break }
        $last = $choice
        $result = Show-Addin $Addins[[int]$choice - 1] $false
        if (@($result) -contains 'quit') { break }
    }
}
