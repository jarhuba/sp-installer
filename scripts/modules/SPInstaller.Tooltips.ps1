#Requires -Version 5.1
<#
.SYNOPSIS
    Shared rich WinForms hover-tooltip helpers and catalog loader for sp-installer GUIs.
.DESCRIPTION
    Loads localized configuration-field explanations and usage examples lazily from the active
    49-language dictionary (config\languages\<culture>.json -> strings.Tooltips), falling back to
    config\tooltips.json (pl/en) if unavailable, and attaches crisp multi-line hover tooltips to
    WinForms input/selection controls and their labels. Includes Win32 ToolTip re-arming hooks so
    tooltips reliably re-appear after AutoPopDelay, clicks, or re-hovering the same control.
#>

if (-not (Get-Variable -Name "CachedSPTooltipsCatalog" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:CachedSPTooltipsCatalog = $null
}
if (-not (Get-Variable -Name "CachedFormattedSPTooltips" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:CachedFormattedSPTooltips = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}
if (-not (Get-Variable -Name "SPToolTipStateMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPToolTipStateMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPHookedToolTipControls" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPHookedToolTipControls = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPGridToolTipStateMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPGridToolTipStateMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPGridToolTipMenuMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPGridToolTipMenuMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPGridToolTipFormMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPGridToolTipFormMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPDisabledToolTipContainerMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPDisabledToolTipContainerMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}
if (-not (Get-Variable -Name "SPDisabledToolTipFormMap" -Scope Script -ErrorAction SilentlyContinue)) {
    $script:SPDisabledToolTipFormMap = New-Object 'System.Runtime.CompilerServices.ConditionalWeakTable[object, object]'
}

function Format-SPTooltipText {
    [CmdletBinding()]
    param(
        [string]$Text,
        [int]$MaxLineLength = 82
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $normalized = $Text -replace "`r`n", "`n" -replace "`r", "`n"
    $outLines = New-Object 'System.Collections.Generic.List[string]'
    foreach ($rawLine in ($normalized -split "`n")) {
        $line = $rawLine.TrimEnd()
        if ($line.Length -le $MaxLineLength -or $line.Length -eq 0) {
            $outLines.Add($line)
            continue
        }
        $words = $line -split '\s+'
        $cur = ""
        foreach ($w in $words) {
            if ([string]::IsNullOrEmpty($cur)) {
                $cur = $w
            } elseif (($cur.Length + 1 + $w.Length) -le $MaxLineLength) {
                $cur = "$cur $w"
            } else {
                $outLines.Add($cur)
                $cur = $w
            }
        }
        if (-not [string]::IsNullOrEmpty($cur)) {
            $outLines.Add($cur)
        }
    }
    return ($outLines -join "`r`n")
}

function Get-SPTooltipsCatalog {
    [CmdletBinding()]
    param([switch]$ForceReload)

    if (-not $ForceReload -and $null -ne $script:CachedSPTooltipsCatalog) {
        return $script:CachedSPTooltipsCatalog
    }

    $candidates = New-Object 'System.Collections.Generic.List[string]'
    if ($PSScriptRoot) {
        $scriptsDir = Split-Path -Parent $PSScriptRoot
        if ($scriptsDir) {
            $repoRoot = Split-Path -Parent $scriptsDir
            if ($repoRoot) { $candidates.Add((Join-Path $repoRoot "config\tooltips.json")) }
        }
    }
    if (Get-Command Get-SPProjectRoot -ErrorAction SilentlyContinue) {
        try {
            $pr = Get-SPProjectRoot
            if (-not [string]::IsNullOrWhiteSpace($pr)) {
                $candidates.Add((Join-Path $pr "config\tooltips.json"))
            }
        } catch { $null = $_ }
    }
    $candidates.Add("C:\ProgramData\sp-install\config\tooltips.json")

    foreach ($cand in ($candidates | Select-Object -Unique)) {
        if (-not [string]::IsNullOrWhiteSpace($cand) -and (Test-Path -LiteralPath $cand -ErrorAction SilentlyContinue)) {
            try {
                $raw = [System.IO.File]::ReadAllText($cand, [System.Text.Encoding]::UTF8)
                $parsed = ConvertFrom-Json -InputObject $raw -ErrorAction Stop
                if ($parsed) {
                    $script:CachedSPTooltipsCatalog = $parsed
                    return $script:CachedSPTooltipsCatalog
                }
            } catch { $null = $_ }
        }
    }
    return $null
}

function Get-SPFieldTooltipText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Key,
        [string]$Language = "",
        [string]$Fallback = ""
    )
    $effLang = $Language
    if ([string]::IsNullOrWhiteSpace($effLang)) {
        if ($script:CurrentSelectedLanguage) { $effLang = [string]$script:CurrentSelectedLanguage }
        else { $effLang = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" } }
    }

    $tipCacheKey = "$effLang|$Key|$Fallback"
    if ($script:CachedFormattedSPTooltips -and $script:CachedFormattedSPTooltips.ContainsKey($tipCacheKey)) {
        return [string]$script:CachedFormattedSPTooltips[$tipCacheKey]
    }

    # 1. Prefer the active 49-language lazy dictionary (strings.Tooltips.<Key>) cached in AppDomain
    if (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        try {
            $locStrings = Get-SPLanguageStrings -Culture $effLang
            if ($locStrings -and $locStrings.PSObject.Properties["Tooltips"] -and $locStrings.Tooltips) {
                $ttDict = $locStrings.Tooltips
                $locVal = $null
                if ($ttDict -is [System.Collections.IDictionary]) {
                    if ($ttDict.Contains($Key)) { $locVal = [string]$ttDict[$Key] }
                } elseif ($ttDict.PSObject.Properties[$Key]) {
                    $locVal = [string]$ttDict.$Key
                }
                if (-not [string]::IsNullOrWhiteSpace($locVal)) {
                    $fmtLoc = Format-SPTooltipText -Text $locVal
                    if ($script:CachedFormattedSPTooltips) { $script:CachedFormattedSPTooltips[$tipCacheKey] = $fmtLoc }
                    return $fmtLoc
                }
            }
        } catch { $null = $_ }
    }

    # 2. Fallback to bilingual config\tooltips.json (pl / en)
    $langSlot = if ($effLang -match '^(?i)pl') { "pl" } else { "en" }

    $cat = Get-SPTooltipsCatalog
    if ($cat -and $cat.PSObject.Properties[$Key]) {
        $entry = $cat.$Key
        if ($entry) {
            $val = $null
            if ($entry.PSObject.Properties[$langSlot] -and -not [string]::IsNullOrWhiteSpace([string]$entry.$langSlot)) {
                $val = [string]$entry.$langSlot
            } elseif ($entry.PSObject.Properties["en"] -and -not [string]::IsNullOrWhiteSpace([string]$entry.en)) {
                $val = [string]$entry.en
            } elseif ($entry.PSObject.Properties["pl"] -and -not [string]::IsNullOrWhiteSpace([string]$entry.pl)) {
                $val = [string]$entry.pl
            }
            if ($val) {
                $fmtCat = Format-SPTooltipText -Text $val
                if ($script:CachedFormattedSPTooltips) { $script:CachedFormattedSPTooltips[$tipCacheKey] = $fmtCat }
                return $fmtCat
            }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($Fallback)) {
        $fmtFb = Format-SPTooltipText -Text $Fallback
        if ($script:CachedFormattedSPTooltips) { $script:CachedFormattedSPTooltips[$tipCacheKey] = $fmtFb }
        return $fmtFb
    }
    if ($script:CachedFormattedSPTooltips) { $script:CachedFormattedSPTooltips[$tipCacheKey] = "" }
    return ""
}

function Reset-SPToolTipArmState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$ToolTip,
        $Control = $null
    )
    if ($null -eq $ToolTip) { return }
    try {
        if ($null -ne $Control) {
            try { $ToolTip.Hide($Control) } catch { $null = $_ }
        }
        $ToolTip.Active = $false
        $ToolTip.Active = $true
        $st = $null
        if ($script:SPToolTipStateMap.TryGetValue($ToolTip, [ref]$st) -and $st) {
            $st.LastControlRef = $null
            $st.LastPopupMs = 0L
        }
    } catch { $null = $_ }
}

function Initialize-SPToolTip {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$ToolTip
    )
    if ($null -eq $ToolTip) { return $null }
    try {
        $ToolTip.AutoPopDelay = 30000
        $ToolTip.InitialDelay = 250
        $ToolTip.ReshowDelay  = 100
        $ToolTip.ShowAlways   = $true
        $ToolTip.IsBalloon    = $false

        $existingState = $null
        if (-not $script:SPToolTipStateMap.TryGetValue($ToolTip, [ref]$existingState)) {
            $stObj = [PSCustomObject]@{
                Clock          = [System.Diagnostics.Stopwatch]::StartNew()
                LastControlRef = $null
                LastPopupMs    = 0L
                RearmMs        = 30200L
            }
            $script:SPToolTipStateMap.Add($ToolTip, $stObj)
            $ToolTip.Add_Popup({
                param($ttSender, $e)
                try {
                    $st = $null
                    if ($script:SPToolTipStateMap.TryGetValue($ttSender, [ref]$st) -and $st) {
                        $st.LastControlRef = if ($null -ne $e.AssociatedControl) { New-Object System.WeakReference($e.AssociatedControl) } else { $null }
                        $st.LastPopupMs = $st.Clock.ElapsedMilliseconds
                    }
                } catch { $null = $_ }
            })
        }
    } catch { $null = $_ }
    return $ToolTip
}

function New-SPFieldToolTip {
    [CmdletBinding()]
    param()
    $tt = New-Object System.Windows.Forms.ToolTip
    return (Initialize-SPToolTip -ToolTip $tt)
}

function Register-SPToolTipReArm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$ToolTip,
        [Parameter(Mandatory = $true)]$Control
    )
    if ($null -eq $ToolTip -or $null -eq $Control) { return }
    if (-not ($Control -is [System.Windows.Forms.Control])) { return }

    # Ensure ToolTip state/Popup hook exists even for legacy ToolTip instances
    $null = Initialize-SPToolTip -ToolTip $ToolTip

    $already = $null
    if ($script:SPHookedToolTipControls.TryGetValue($Control, [ref]$already)) {
        return
    }
    $script:SPHookedToolTipControls.Add($Control, $ToolTip)

    # 1. On MouseLeave: cleanly dismiss & cycle Active so re-hovering the SAME control always pops up immediately
    $Control.Add_MouseLeave({
        param($src, $e)
        try {
            $tt = $null
            if ($script:SPHookedToolTipControls.TryGetValue($src, [ref]$tt) -and $tt) {
                Reset-SPToolTipArmState -ToolTip $tt -Control $src
            }
        } catch { $null = $_ }
    })

    # 2. On MouseDown: Win32 silences a ToolTip permanently on the clicked control until Active is toggled
    $Control.Add_MouseDown({
        param($src, $e)
        try {
            $tt = $null
            if ($script:SPHookedToolTipControls.TryGetValue($src, [ref]$tt) -and $tt) {
                Reset-SPToolTipArmState -ToolTip $tt -Control $src
            }
        } catch { $null = $_ }
    })

    # 3. On KeyDown: typing dismisses the tooltip in Win32; re-arm silently if it was popped on this control
    $Control.Add_KeyDown({
        param($src, $e)
        try {
            $tt = $null
            if ($script:SPHookedToolTipControls.TryGetValue($src, [ref]$tt) -and $tt) {
                $st = $null
                if ($script:SPToolTipStateMap.TryGetValue($tt, [ref]$st) -and $st -and $st.LastControlRef -and $st.LastControlRef.IsAlive -and ($st.LastControlRef.Target -eq $src)) {
                    Reset-SPToolTipArmState -ToolTip $tt -Control $src
                }
            }
        } catch { $null = $_ }
    })

    # 4. On MouseMove: if AutoPopDelay expired while cursor remained on the same control, re-arm on next slight move
    $Control.Add_MouseMove({
        param($src, $e)
        try {
            $tt = $null
            if ($script:SPHookedToolTipControls.TryGetValue($src, [ref]$tt) -and $tt) {
                $st = $null
                if ($script:SPToolTipStateMap.TryGetValue($tt, [ref]$st) -and $st -and $st.LastControlRef -and $st.LastControlRef.IsAlive -and ($st.LastControlRef.Target -eq $src) -and ($st.LastPopupMs -gt 0)) {
                    if (($st.Clock.ElapsedMilliseconds - $st.LastPopupMs) -ge $st.RearmMs) {
                        Reset-SPToolTipArmState -ToolTip $tt -Control $src
                    }
                }
            }
        } catch { $null = $_ }
    })
}

function Set-SPFieldToolTip {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$ToolTip,
        [Parameter(Mandatory = $true)][object[]]$Controls,
        [Parameter(Mandatory = $true)][string]$Key,
        [string]$Language = "",
        [string]$Fallback = ""
    )
    if ($null -eq $ToolTip) { return }
    $txt = Get-SPFieldTooltipText -Key $Key -Language $Language -Fallback $Fallback
    if ([string]::IsNullOrWhiteSpace($txt)) { return }
    foreach ($ctrl in $Controls) {
        if ($null -ne $ctrl) {
            try {
                $ToolTip.SetToolTip($ctrl, $txt)
                Register-SPToolTipReArm -ToolTip $ToolTip -Control $ctrl
            } catch { $null = $_ }
        }
    }
}

function Get-SPDataGridViewCellToolTipText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Grid,
        [int]$RowIndex = -99,
        [int]$ColumnIndex = -99
    )
    if ($null -eq $Grid -or $Grid.IsDisposed) { return "" }
    if ($ColumnIndex -lt 0 -or $ColumnIndex -ge $Grid.Columns.Count) { return "" }
    try {
        if ($RowIndex -eq -1) {
            $hdrTip = [string]$Grid.Columns[$ColumnIndex].HeaderCell.ToolTipText
            return $hdrTip
        }
        if ($RowIndex -ge 0 -and $RowIndex -lt $Grid.Rows.Count) {
            $cellTip = [string]$Grid.Rows[$RowIndex].Cells[$ColumnIndex].ToolTipText
            return $cellTip
        }
    } catch { $null = $_ }
    return ""
}

function Hide-SPDataGridViewCellToolTip {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Grid,
        [int]$SuppressMs = 0
    )
    if ($null -eq $Grid) { return }
    try {
        $st = $null
        if ($script:SPGridToolTipStateMap.TryGetValue($Grid, [ref]$st) -and $st) {
            if ($st.Timer) { $st.Timer.Stop() }
            if ($st.ToolTip -and (-not $Grid.IsDisposed)) {
                try { $st.ToolTip.Hide($Grid) } catch { $null = $_ }
            }
            $st.ShownRow = -99
            $st.ShownCol = -99
            $st.ShownText = ""
            $st.ShownAtMs = 0L
            $st.PendingRow = -99
            $st.PendingCol = -99
            if ($SuppressMs -gt 0 -and $st.Clock) {
                $st.SuppressUntilMs = $st.Clock.ElapsedMilliseconds + [long]$SuppressMs
            }
        }
    } catch { $null = $_ }
}

function Enable-SPDataGridViewCellToolTips {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Grid,
        [int]$HoverDelayMs = 280,
        [int]$AutoPopDelayMs = 30000,
        [int]$MaxLineLength = 82,
        [object[]]$ContextMenus = @()
    )
    if ($null -eq $Grid -or (-not ($Grid -is [System.Windows.Forms.DataGridView]))) { return $null }

    $existing = $null
    if ($script:SPGridToolTipStateMap.TryGetValue($Grid, [ref]$existing) -and $existing) {
        return $existing
    }

    $Grid.ShowCellToolTips = $false

    $tt = New-Object System.Windows.Forms.ToolTip
    $tt.AutoPopDelay = $AutoPopDelayMs
    $tt.InitialDelay = $HoverDelayMs
    $tt.ReshowDelay  = 100
    $tt.ShowAlways   = $true
    $tt.IsBalloon    = $false

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = [math]::Max(80, $HoverDelayMs)
    $timer.Tag = $Grid

    $menuList = New-Object 'System.Collections.Generic.List[object]'
    foreach ($cm in $ContextMenus) {
        if ($null -ne $cm) {
            $menuList.Add($cm)
            try {
                $mappedGrid = $null
                if (-not $script:SPGridToolTipMenuMap.TryGetValue($cm, [ref]$mappedGrid)) {
                    $script:SPGridToolTipMenuMap.Add($cm, $Grid)
                    $cm.Add_Opening({
                        param($mSrc, $e)
                        try {
                            $g = $null
                            if ($script:SPGridToolTipMenuMap.TryGetValue($mSrc, [ref]$g) -and $g) {
                                Hide-SPDataGridViewCellToolTip -Grid $g -SuppressMs 400
                            }
                        } catch { $null = $_ }
                    })
                }
            } catch { $null = $_ }
        }
    }

    $st = [PSCustomObject]@{
        ToolTip         = $tt
        Timer           = $timer
        Clock           = [System.Diagnostics.Stopwatch]::StartNew()
        AutoPopDelayMs  = $AutoPopDelayMs
        MaxLineLength   = $MaxLineLength
        ContextMenus    = $menuList
        HookedForm      = $null
        PendingRow      = -99
        PendingCol      = -99
        ShownRow        = -99
        ShownCol        = -99
        ShownText       = ""
        ShownAtMs       = 0L
        SuppressUntilMs = 0L
    }
    $script:SPGridToolTipStateMap.Add($Grid, $st)

    $timer.Add_Tick({
        param($tmr, $e)
        try {
            $tmr.Stop()
            $g = $tmr.Tag
            if ($null -eq $g -or $g.IsDisposed -or (-not $g.Visible) -or (-not $g.IsHandleCreated)) { return }
            $state = $null
            if (-not $script:SPGridToolTipStateMap.TryGetValue($g, [ref]$state) -or (-not $state)) { return }
            if ($state.Clock.ElapsedMilliseconds -lt $state.SuppressUntilMs) { return }

            $ownerForm = $g.FindForm()
            if ($null -ne $ownerForm) {
                if ($state.HookedForm -ne $ownerForm) {
                    $state.HookedForm = $ownerForm
                    $formGrids = $null
                    if (-not $script:SPGridToolTipFormMap.TryGetValue($ownerForm, [ref]$formGrids)) {
                        $formGrids = New-Object 'System.Collections.Generic.List[object]'
                        $script:SPGridToolTipFormMap.Add($ownerForm, $formGrids)
                        $ownerForm.Add_Deactivate({
                            param($fSrc, $fe)
                            try {
                                $gList = $null
                                if ($script:SPGridToolTipFormMap.TryGetValue($fSrc, [ref]$gList) -and $gList) {
                                    foreach ($itemGrid in $gList) {
                                        if ($itemGrid) { Hide-SPDataGridViewCellToolTip -Grid $itemGrid }
                                    }
                                }
                            } catch { $null = $_ }
                        })
                    }
                    if (-not $formGrids.Contains($g)) { $formGrids.Add($g) }
                }
                if ([System.Windows.Forms.Form]::ActiveForm -ne $ownerForm) { return }
            }

            foreach ($cmItem in $state.ContextMenus) {
                if ($cmItem -and $cmItem.Visible) { return }
            }

            $scrPt = [System.Windows.Forms.Cursor]::Position
            $clPt  = $g.PointToClient($scrPt)
            if (-not $g.ClientRectangle.Contains($clPt)) { return }

            $ht = $g.HitTest($clPt.X, $clPt.Y)
            if ($ht.Type -ne [System.Windows.Forms.DataGridViewHitTestType]::Cell -and $ht.Type -ne [System.Windows.Forms.DataGridViewHitTestType]::ColumnHeader) {
                return
            }

            $rawTip = Get-SPDataGridViewCellToolTipText -Grid $g -RowIndex $ht.RowIndex -ColumnIndex $ht.ColumnIndex
            if ([string]::IsNullOrWhiteSpace($rawTip)) { return }

            $tipTxt = Format-SPTooltipText -Text $rawTip -MaxLineLength $state.MaxLineLength
            if ([string]::IsNullOrWhiteSpace($tipTxt)) { return }

            $estSz = [System.Windows.Forms.TextRenderer]::MeasureText($tipTxt, [System.Drawing.SystemFonts]::StatusFont)
            $estW  = [int]$estSz.Width + 20
            $estH  = [int]$estSz.Height + 16
            $workArea = [System.Windows.Forms.Screen]::FromPoint($scrPt).WorkingArea

            $scrX = $scrPt.X + 14
            $scrY = $scrPt.Y + 20
            if (($scrX + $estW) -gt ($workArea.Right - 8)) {
                $scrX = [math]::Max(($workArea.Left + 8), ($workArea.Right - $estW - 8))
            }
            if (($scrY + $estH) -gt ($workArea.Bottom - 8)) {
                $scrY = $scrPt.Y - $estH - 10
                if ($scrY -lt ($workArea.Top + 8)) {
                    $scrY = $workArea.Top + 8
                }
            }
            $showPt = $g.PointToClient((New-Object System.Drawing.Point($scrX, $scrY)))
            $state.ToolTip.Show($tipTxt, $g, $showPt.X, $showPt.Y, $state.AutoPopDelayMs)
            $state.ShownRow  = $ht.RowIndex
            $state.ShownCol  = $ht.ColumnIndex
            $state.ShownText = $tipTxt
            $state.ShownAtMs = $state.Clock.ElapsedMilliseconds
        } catch { $null = $_ }
    })

    $Grid.Add_CellMouseEnter({
        param($src, $e)
        try {
            $state = $null
            if (-not $script:SPGridToolTipStateMap.TryGetValue($src, [ref]$state) -or (-not $state)) { return }
            if ($e.RowIndex -eq $state.ShownRow -and $e.ColumnIndex -eq $state.ShownCol) { return }

            $state.Timer.Stop()
            if ($state.ShownRow -ne -99) {
                try { $state.ToolTip.Hide($src) } catch { $null = $_ }
                $state.ShownRow  = -99
                $state.ShownCol  = -99
                $state.ShownText = ""
            }

            $state.PendingRow = $e.RowIndex
            $state.PendingCol = $e.ColumnIndex
            $rawTip = Get-SPDataGridViewCellToolTipText -Grid $src -RowIndex $e.RowIndex -ColumnIndex $e.ColumnIndex
            if (-not [string]::IsNullOrWhiteSpace($rawTip)) {
                $state.Timer.Start()
            }
        } catch { $null = $_ }
    })

    $Grid.Add_CellMouseLeave({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src
    })

    $Grid.Add_MouseMove({
        param($src, $e)
        try {
            $state = $null
            if (-not $script:SPGridToolTipStateMap.TryGetValue($src, [ref]$state) -or (-not $state)) { return }
            $ht = $src.HitTest($e.X, $e.Y)
            if ($ht.Type -ne [System.Windows.Forms.DataGridViewHitTestType]::Cell -and $ht.Type -ne [System.Windows.Forms.DataGridViewHitTestType]::ColumnHeader) {
                if ($state.ShownRow -ne -99 -or $state.Timer.Enabled) {
                    Hide-SPDataGridViewCellToolTip -Grid $src
                }
                return
            }
            if ($ht.RowIndex -eq $state.ShownRow -and $ht.ColumnIndex -eq $state.ShownCol -and $state.ShownAtMs -gt 0 -and (($state.Clock.ElapsedMilliseconds - $state.ShownAtMs) -ge ($state.AutoPopDelayMs + 200))) {
                $state.ShownRow  = -99
                $state.ShownCol  = -99
                $state.ShownText = ""
                $state.ShownAtMs = 0L
            }
            if ($ht.RowIndex -ne $state.ShownRow -or $ht.ColumnIndex -ne $state.ShownCol) {
                if ($ht.RowIndex -ne $state.PendingRow -or $ht.ColumnIndex -ne $state.PendingCol) {
                    Hide-SPDataGridViewCellToolTip -Grid $src
                    $state.PendingRow = $ht.RowIndex
                    $state.PendingCol = $ht.ColumnIndex
                    $rawTip = Get-SPDataGridViewCellToolTipText -Grid $src -RowIndex $ht.RowIndex -ColumnIndex $ht.ColumnIndex
                    if (-not [string]::IsNullOrWhiteSpace($rawTip)) {
                        $state.Timer.Start()
                    }
                } elseif ((-not $state.Timer.Enabled) -and ($state.ShownRow -eq -99) -and ($state.Clock.ElapsedMilliseconds -ge $state.SuppressUntilMs)) {
                    $rawTip = Get-SPDataGridViewCellToolTipText -Grid $src -RowIndex $ht.RowIndex -ColumnIndex $ht.ColumnIndex
                    if (-not [string]::IsNullOrWhiteSpace($rawTip)) {
                        $state.Timer.Start()
                    }
                }
            }
        } catch { $null = $_ }
    })

    $Grid.Add_MouseLeave({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src
    })

    $Grid.Add_CellMouseDown({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src -SuppressMs 500
    })

    $Grid.Add_MouseDown({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src -SuppressMs 500
    })

    $Grid.Add_Scroll({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src -SuppressMs 250
    })

    $Grid.Add_KeyDown({
        param($src, $e)
        Hide-SPDataGridViewCellToolTip -Grid $src -SuppressMs 250
    })

    $Grid.Add_VisibleChanged({
        param($src, $e)
        if (-not $src.Visible) {
            Hide-SPDataGridViewCellToolTip -Grid $src
        }
    })

    $Grid.Add_Disposed({
        param($src, $e)
        try {
            $state = $null
            if ($script:SPGridToolTipStateMap.TryGetValue($src, [ref]$state) -and $state) {
                if ($state.Timer) {
                    try { $state.Timer.Stop(); $state.Timer.Dispose() } catch { $null = $_ }
                }
                if ($state.ToolTip) {
                    try { $state.ToolTip.Dispose() } catch { $null = $_ }
                }
            }
        } catch { $null = $_ }
    })

    return $st
}

function Get-SPWeakTarget {
    param($WeakRef)
    if ($null -ne $WeakRef -and $WeakRef.IsAlive) { return $WeakRef.Target }
    return $null
}

function Hide-SPDisabledControlToolTip {
    [CmdletBinding()]
    param($State)
    if ($null -eq $State) { return }
    try {
        if ($State.Timer) { $State.Timer.Stop() }
        $shownCont = Get-SPWeakTarget $State.ShownContainerRef
        if ($State.DisabledToolTip -and $shownCont -and (-not $shownCont.IsDisposed)) {
            try { $State.DisabledToolTip.Hide($shownCont) } catch { $null = $_ }
        }
        $State.PendingContainerRef = $null
        $State.PendingControlRef   = $null
        $State.ShownContainerRef   = $null
        $State.ShownControlRef     = $null
        $State.ShownAtMs           = 0L
    } catch { $null = $_ }
}

function Enable-SPDisabledControlToolTips {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$RootControl,
        [Parameter(Mandatory = $true)]$SourceToolTip,
        [int]$HoverDelayMs = 280,
        [int]$AutoPopDelayMs = 30000
    )
    if ($null -eq $RootControl -or $null -eq $SourceToolTip) { return $null }
    if (-not ($RootControl -is [System.Windows.Forms.Control])) { return $null }

    $existing = $null
    if ($script:SPDisabledToolTipContainerMap.TryGetValue($RootControl, [ref]$existing) -and $existing) {
        return $existing
    }

    $tt = New-Object System.Windows.Forms.ToolTip
    $tt.AutoPopDelay = $AutoPopDelayMs
    $tt.InitialDelay = $HoverDelayMs
    $tt.ReshowDelay  = 100
    $tt.ShowAlways   = $true
    $tt.IsBalloon    = $false

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = [math]::Max(80, $HoverDelayMs)

    $ownerForm = if ($RootControl -is [System.Windows.Forms.Form]) { $RootControl } else { $RootControl.FindForm() }

    # Store WeakReferences for all Controls/Forms to avoid ConditionalWeakTable GC reference cycles
    $state = [PSCustomObject]@{
        SourceToolTip       = $SourceToolTip
        DisabledToolTip     = $tt
        Timer               = $timer
        Clock               = [System.Diagnostics.Stopwatch]::StartNew()
        AutoPopDelayMs      = $AutoPopDelayMs
        OwnerFormRef        = if ($null -ne $ownerForm) { New-Object System.WeakReference($ownerForm) } else { $null }
        PendingContainerRef = $null
        PendingControlRef   = $null
        ShownContainerRef   = $null
        ShownControlRef     = $null
        ShownAtMs           = 0L
    }
    $timer.Tag = $state

    $timer.Add_Tick({
        param($tmr, $e)
        try {
            $tmr.Stop()
            $st = $tmr.Tag
            if ($null -eq $st) { return }
            $cont = Get-SPWeakTarget $st.PendingContainerRef
            $ctrl = Get-SPWeakTarget $st.PendingControlRef
            if ($null -eq $cont -or $null -eq $ctrl -or $cont.IsDisposed -or $ctrl.IsDisposed) { return }
            if ((-not $cont.Visible) -or (-not $cont.IsHandleCreated) -or (-not $ctrl.Visible) -or $ctrl.Enabled) { return }

            $ownerFrm = Get-SPWeakTarget $st.OwnerFormRef
            $frm = if ($ownerFrm -and (-not $ownerFrm.IsDisposed)) { $ownerFrm } else { $cont.FindForm() }
            if ($null -ne $frm -and [System.Windows.Forms.Form]::ActiveForm -ne $frm) { return }

            $scrPt = [System.Windows.Forms.Cursor]::Position
            $clPt  = $cont.PointToClient($scrPt)
            if (-not $cont.ClientRectangle.Contains($clPt)) { return }
            $hit = $cont.GetChildAtPoint($clPt, [System.Windows.Forms.GetChildAtPointSkip]::Invisible)
            if ($hit -ne $ctrl) { return }

            $tipTxt = [string]$st.SourceToolTip.GetToolTip($ctrl)
            if ([string]::IsNullOrWhiteSpace($tipTxt)) { return }

            $estSz = [System.Windows.Forms.TextRenderer]::MeasureText($tipTxt, [System.Drawing.SystemFonts]::StatusFont)
            $estW  = [int]$estSz.Width + 20
            $estH  = [int]$estSz.Height + 16
            $workArea = [System.Windows.Forms.Screen]::FromPoint($scrPt).WorkingArea

            $scrX = $scrPt.X + 14
            $scrY = $scrPt.Y + 20
            if (($scrX + $estW) -gt ($workArea.Right - 8)) {
                $scrX = [math]::Max(($workArea.Left + 8), ($workArea.Right - $estW - 8))
            }
            if (($scrY + $estH) -gt ($workArea.Bottom - 8)) {
                $scrY = $scrPt.Y - $estH - 10
                if ($scrY -lt ($workArea.Top + 8)) {
                    $scrY = $workArea.Top + 8
                }
            }
            $showPt = $cont.PointToClient((New-Object System.Drawing.Point($scrX, $scrY)))
            $st.DisabledToolTip.Show($tipTxt, $cont, $showPt.X, $showPt.Y, $st.AutoPopDelayMs)
            $st.ShownContainerRef = New-Object System.WeakReference($cont)
            $st.ShownControlRef   = New-Object System.WeakReference($ctrl)
            $st.ShownAtMs         = $st.Clock.ElapsedMilliseconds
        } catch { $null = $_ }
    })

    $containers = New-Object 'System.Collections.Generic.List[object]'
    $visited = New-Object 'System.Collections.Generic.HashSet[object]'
    $queue = New-Object 'System.Collections.Generic.Queue[object]'
    $queue.Enqueue($RootControl)
    while ($queue.Count -gt 0) {
        $node = $queue.Dequeue()
        if ($null -eq $node -or (-not $visited.Add($node))) { continue }
        if ($node -is [System.Windows.Forms.TabControl]) {
            foreach ($tp in $node.TabPages) { $queue.Enqueue($tp) }
            continue
        }
        if ($node -is [System.Windows.Forms.SplitContainer]) {
            if ($node.Panel1) { $queue.Enqueue($node.Panel1) }
            if ($node.Panel2) { $queue.Enqueue($node.Panel2) }
            continue
        }
        if ($node -is [System.Windows.Forms.Form] -or
            $node -is [System.Windows.Forms.GroupBox] -or
            $node -is [System.Windows.Forms.Panel] -or
            $node -is [System.Windows.Forms.TabPage] -or
            $node -is [System.Windows.Forms.UserControl] -or
            $node -is [System.Windows.Forms.ContainerControl]) {
            $containers.Add($node)
            foreach ($ch in $node.Controls) {
                $queue.Enqueue($ch)
            }
        }
    }

    foreach ($cont in $containers) {
        $mapped = $null
        if ($script:SPDisabledToolTipContainerMap.TryGetValue($cont, [ref]$mapped)) { continue }
        $script:SPDisabledToolTipContainerMap.Add($cont, $state)

        $cont.Add_MouseMove({
            param($src, $e)
            try {
                $st = $null
                if (-not $script:SPDisabledToolTipContainerMap.TryGetValue($src, [ref]$st) -or (-not $st)) { return }
                if ($null -eq $st.SourceToolTip -or $src.IsDisposed) { return }
                $child = $src.GetChildAtPoint($e.Location, [System.Windows.Forms.GetChildAtPointSkip]::Invisible)
                $shownCtrl = Get-SPWeakTarget $st.ShownControlRef
                $pendCtrl  = Get-SPWeakTarget $st.PendingControlRef
                if ($null -ne $child -and (-not $child.Enabled)) {
                    $tipTxt = [string]$st.SourceToolTip.GetToolTip($child)
                    if (-not [string]::IsNullOrWhiteSpace($tipTxt)) {
                        if ($shownCtrl -eq $child -and $st.ShownAtMs -gt 0 -and (($st.Clock.ElapsedMilliseconds - $st.ShownAtMs) -ge ($st.AutoPopDelayMs + 200))) {
                            $st.ShownControlRef   = $null
                            $st.ShownContainerRef = $null
                            $st.ShownAtMs         = 0L
                            $shownCtrl            = $null
                        }
                        if ($shownCtrl -ne $child) {
                            if ($pendCtrl -ne $child) {
                                Hide-SPDisabledControlToolTip -State $st
                                $st.PendingContainerRef = New-Object System.WeakReference($src)
                                $st.PendingControlRef   = New-Object System.WeakReference($child)
                                $st.Timer.Start()
                            } elseif (-not $st.Timer.Enabled) {
                                $st.Timer.Start()
                            }
                        }
                        return
                    }
                }
                if ($null -ne $shownCtrl -or $null -ne $pendCtrl -or $st.Timer.Enabled) {
                    Hide-SPDisabledControlToolTip -State $st
                }
            } catch { $null = $_ }
        })

        $cont.Add_MouseLeave({
            param($src, $e)
            try {
                $st = $null
                if ($script:SPDisabledToolTipContainerMap.TryGetValue($src, [ref]$st) -and $st) {
                    $shownCont = Get-SPWeakTarget $st.ShownContainerRef
                    $pendCont  = Get-SPWeakTarget $st.PendingContainerRef
                    if ($shownCont -eq $src -or $pendCont -eq $src) {
                        Hide-SPDisabledControlToolTip -State $st
                    }
                }
            } catch { $null = $_ }
        })

        $cont.Add_MouseDown({
            param($src, $e)
            try {
                $st = $null
                if ($script:SPDisabledToolTipContainerMap.TryGetValue($src, [ref]$st) -and $st) {
                    Hide-SPDisabledControlToolTip -State $st
                }
            } catch { $null = $_ }
        })
    }

    if ($null -ne $ownerForm) {
        $existingStates = $null
        if ($script:SPDisabledToolTipFormMap.TryGetValue($ownerForm, [ref]$existingStates) -and $existingStates) {
            $existingStates.Add($state)
        } else {
            $stateList = New-Object 'System.Collections.Generic.List[object]'
            $stateList.Add($state)
            $script:SPDisabledToolTipFormMap.Add($ownerForm, $stateList)
            $ownerForm.Add_Deactivate({
                param($fSrc, $fe)
                try {
                    $stList = $null
                    if ($script:SPDisabledToolTipFormMap.TryGetValue($fSrc, [ref]$stList) -and $stList) {
                        foreach ($st in $stList) { Hide-SPDisabledControlToolTip -State $st }
                    }
                } catch { $null = $_ }
            })
            $ownerForm.Add_FormClosing({
                param($fSrc, $fe)
                try {
                    $stList = $null
                    if ($script:SPDisabledToolTipFormMap.TryGetValue($fSrc, [ref]$stList) -and $stList) {
                        foreach ($st in $stList) { Hide-SPDisabledControlToolTip -State $st }
                    }
                } catch { $null = $_ }
            })
            $ownerForm.Add_Disposed({
                param($fSrc, $fe)
                try {
                    $stList = $null
                    if ($script:SPDisabledToolTipFormMap.TryGetValue($fSrc, [ref]$stList) -and $stList) {
                        foreach ($st in $stList) {
                            if ($st.Timer) {
                                try { $st.Timer.Stop(); $st.Timer.Dispose() } catch { $null = $_ }
                            }
                            if ($st.DisabledToolTip) {
                                try { $st.DisabledToolTip.Dispose() } catch { $null = $_ }
                            }
                        }
                        $stList.Clear()
                    }
                } catch { $null = $_ }
            })
        }
    }

    return $state
}
