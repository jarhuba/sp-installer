<#
.SYNOPSIS
    GDI+ vector pictograms, pill badges, and SharePoint edition logos.

.NOTES
    Module:   SPInstaller.Drawing.ps1
    Encoding: UTF-8 with BOM
#>

function Get-SPStatusBadgeStyle {
    [CmdletBinding()]
    param(
        [string]$StatusText = "",
        [bool]$IsSxsRow = $false
    )
    if ($StatusText -match '(?i)(APPLIED BY SYSTEM)') {
        return @{
            IconType  = "check"
            BackRgb   = @(204, 251, 241)
            BorderRgb = @(45, 212, 191)
            ForeRgb   = @(17, 94, 89)
        }
    }
    elseif ($StatusText -match '(?i)(^CONFIG WINDOW$|^READY \[CONFIG UI\]$)') {
        return @{
            IconType  = "wrench"
            BackRgb   = @(238, 242, 255)
            BorderRgb = @(129, 140, 248)
            ForeRgb   = @(67, 56, 202)
        }
    }
    elseif ($StatusText -match '(?i)(^APPLIED(\s*\[CONFIG UI\])?$|Gotowy|Ready|Wyodr.bniony|Extracted|Zako.czono|Done|\[OK\])' -and $StatusText -notmatch '(?i)READY TO APPLY') {
        return @{
            IconType  = "check"
            BackRgb   = @(220, 252, 231)
            BorderRgb = @(134, 239, 172)
            ForeRgb   = @(22, 101, 52)
        }
    }
    elseif ($StatusText -match '(?i)(READY TO APPLY|\[WAIT\])') {
        return @{
            IconType  = "clock"
            BackRgb   = @(224, 242, 254)
            BorderRgb = @(125, 211, 252)
            ForeRgb   = @(3, 105, 161)
        }
    }
    elseif ($StatusText -match '(?i)(IN PROGRESS|Pobieranie|W toku|Downloading|In progress|Weryfikacja|Verifying|\[RUN\])') {
        return @{
            IconType  = "run"
            BackRgb   = @(224, 242, 254)
            BorderRgb = @(56, 189, 248)
            ForeRgb   = @(3, 105, 161)
        }
    }
    elseif ($StatusText -match '(?i)(^FAIL(\s*\[CONFIG UI\])?$|B..d|Blad|Error|\[FAIL\])') {
        return @{
            IconType  = "error"
            BackRgb   = @(254, 226, 226)
            BorderRgb = @(252, 165, 165)
            ForeRgb   = @(185, 28, 28)
        }
    }
    elseif ($StatusText -match '(?i)(BLOCKED)') {
        return @{
            IconType  = "warn"
            BackRgb   = @(255, 237, 213)
            BorderRgb = @(251, 146, 60)
            ForeRgb   = @(194, 65, 12)
        }
    }
    elseif ($IsSxsRow -or $StatusText -match '(?i)(SxS|DVD|ISO)') {
        return @{
            IconType  = "disc"
            BackRgb   = @(241, 245, 249)
            BorderRgb = @(148, 163, 184)
            ForeRgb   = @(71, 85, 105)
        }
    }
    elseif ($StatusText -match '(?i)(Brak w DL|Missing in DL|\[X\])') {
        return @{
            IconType  = "clock"
            BackRgb   = @(241, 245, 249)
            BorderRgb = @(148, 163, 184)
            ForeRgb   = @(100, 116, 139)
        }
    }
    elseif ($StatusText -match '(?i)(UNPREPARED|Do rozpakowania|Do wyodr.bnienia|To unpack|To Extract|Wymaga|Missing|\[SKIP\]|\[\.\.\.\])') {
        return @{
            IconType  = "warn"
            BackRgb   = @(254, 243, 199)
            BorderRgb = @(252, 211, 77)
            ForeRgb   = @(180, 83, 9)
        }
    }
    else {
        return @{
            IconType  = "clock"
            BackRgb   = @(241, 245, 249)
            BorderRgb = @(203, 213, 225)
            ForeRgb   = @(71, 85, 105)
        }
    }
}

function Get-SPRestartBadgeStyle {
    [CmdletBinding()]
    param([string]$RestartText = "")
    if ($RestartText -match '(?i)(^FORCE RESTART$|\[RESTART\])') {
        return @{
            IconType  = "warn"
            BackRgb   = @(254, 226, 226)
            BorderRgb = @(252, 165, 165)
            ForeRgb   = @(185, 28, 28)
        }
    }
    elseif ($RestartText -match '(?i)(FORCED RESTART)') {
        return @{
            IconType  = "warn"
            BackRgb   = @(255, 237, 213)
            BorderRgb = @(251, 146, 60)
            ForeRgb   = @(194, 65, 12)
        }
    }
    elseif ($RestartText -match '(?i)(FORCE SKIP)') {
        return @{
            IconType  = "clock"
            BackRgb   = @(243, 232, 255)
            BorderRgb = @(192, 132, 252)
            ForeRgb   = @(107, 33, 168)
        }
    }
    else {
        return @{
            IconType  = "clock"
            BackRgb   = @(241, 245, 249)
            BorderRgb = @(203, 213, 225)
            ForeRgb   = @(71, 85, 105)
        }
    }
}

function Get-SPModeBadgeInfo {
    [CmdletBinding()]
    param(
        [string]$ModeNumber = "",
        [bool]$IsPl = $false,
        [string]$UiCulture = ""
    )
    $effCult = if (-not [string]::IsNullOrWhiteSpace($UiCulture)) { $UiCulture } elseif ($IsPl) { "pl-PL" } else { "en-US" }
    $t = Get-SPLanguageStrings -Culture $effCult
    switch ($ModeNumber) {
        "1" {
            return @{
                Code      = "M1: FARM"
                Label     = $(if ($t -and $t.ModeBadge1) { [string]$t.ModeBadge1 } else { "[M1: FARM] Complete Farm" })
                IconType  = "farm"
                BackRgb   = @(224, 242, 254)
                BorderRgb = @(56, 189, 248)
                ForeRgb   = @(2, 132, 199)
            }
        }
        "2" {
            return @{
                Code      = "M2: AUTO"
                Label     = $(if ($t -and $t.ModeBadge2) { [string]$t.ModeBadge2 } else { "[M2: AUTO] Stand-alone" })
                IconType  = "standalone"
                BackRgb   = @(243, 232, 255)
                BorderRgb = @(192, 132, 252)
                ForeRgb   = @(126, 34, 206)
            }
        }
        "3" {
            return @{
                Code      = "M3: 1-SRV"
                Label     = $(if ($t -and $t.ModeBadge3) { [string]$t.ModeBadge3 } else { "[M3: 1-SRV] Single-Server Farm" })
                IconType  = "singleserver"
                BackRgb   = @(209, 250, 229)
                BorderRgb = @(52, 211, 153)
                ForeRgb   = @(5, 150, 105)
            }
        }
        default {
            return @{
                Code      = "M0: NONE"
                Label     = $(if ($t -and $t.ModeBadge0) { [string]$t.ModeBadge0 } else { "[M0] No mode selected" })
                IconType  = "warn"
                BackRgb   = @(241, 245, 249)
                BorderRgb = @(148, 163, 184)
                ForeRgb   = @(100, 116, 139)
            }
        }
    }
}

function Draw-SPVectorPictogram {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.Graphics]$Graphics,
        [string]$IconType = "puzzle",
        [int]$X = 0,
        [int]$Y = 0,
        [int]$Size = 12,
        [System.Drawing.Color]$Color = [System.Drawing.Color]::FromArgb(51, 65, 85)
    )
    $oldSmooth = $Graphics.SmoothingMode
    $Graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $pen = New-Object System.Drawing.Pen($Color, 1.5)
    $brush = New-Object System.Drawing.SolidBrush($Color)

    try {
        switch ($IconType) {
            "database" {
                # 3-tier SQL Server cylinder
                $w = $Size - 2
                $x0 = $X + 1
                $Graphics.DrawEllipse($pen, $x0, $Y + 1, $w, 4)
                $Graphics.DrawLine($pen, $x0, $Y + 3, $x0, $Y + $Size - 3)
                $Graphics.DrawLine($pen, $x0 + $w, $Y + 3, $x0 + $w, $Y + $Size - 3)
                $Graphics.DrawArc($pen, $x0, $Y + [int]($Size / 2) - 1, $w, 3, 0, 180)
                $Graphics.DrawArc($pen, $x0, $Y + $Size - 5, $w, 4, 0, 180)
            }
            "sharepoint" {
                # 3 connected SharePoint nodes / circles
                $r = [int]([math]::Max(3, $Size / 2.6))
                $Graphics.FillEllipse($brush, $X + 1, $Y + 1, $r, $r)
                $Graphics.FillEllipse($brush, $X + $Size - $r - 1, $Y + 2, $r, $r)
                $Graphics.FillEllipse($brush, $X + [int]($Size / 2) - [int]($r / 2), $Y + $Size - $r - 1, $r, $r)
                $Graphics.DrawLine($pen, $X + 3, $Y + 3, $X + $Size - 3, $Y + 4)
                $Graphics.DrawLine($pen, $X + 3, $Y + 3, $X + [int]($Size / 2), $Y + $Size - 3)
            }
            "shield" {
                # Cumulative Update shield
                $pts = @(
                    (New-Object System.Drawing.Point(($X + [int]($Size / 2)), ($Y + 1))),
                    (New-Object System.Drawing.Point(($X + $Size - 1), ($Y + 3))),
                    (New-Object System.Drawing.Point(($X + $Size - 2), ($Y + [int]($Size * 0.65)))),
                    (New-Object System.Drawing.Point(($X + [int]($Size / 2)), ($Y + $Size - 1))),
                    (New-Object System.Drawing.Point(($X + 2), ($Y + [int]($Size * 0.65)))),
                    (New-Object System.Drawing.Point(($X + 1), ($Y + 3)))
                )
                $Graphics.DrawPolygon($pen, $pts)
                $cx = $X + [int]($Size / 2)
                $cy = $Y + [int]($Size / 2)
                $Graphics.DrawLine($pen, $cx, $cy - 2, $cx, $cy + 2)
                $Graphics.DrawLine($pen, $cx - 2, $cy, $cx + 2, $cy)
            }
            "globe" {
                # Language Pack globe
                $d = $Size - 2
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $d, $d)
                $Graphics.DrawLine($pen, $X + 1, $Y + [int]($Size / 2), $X + $Size - 1, $Y + [int]($Size / 2))
                $Graphics.DrawEllipse($pen, $X + [int]($Size * 0.28), $Y + 1, [int]($Size * 0.44), $d)
            }
            "spellcheck" {
                # Proofing tools check + bar
                $Graphics.DrawLine($pen, $X + 2, $Y + 3, $X + $Size - 3, $Y + 3)
                $Graphics.DrawLine($pen, $X + 2, $Y + 6, $X + [int]($Size / 2), $Y + 6)
                $Graphics.DrawLine($pen, $X + 4, $Y + $Size - 3, $X + 6, $Y + $Size - 1)
                $Graphics.DrawLine($pen, $X + 6, $Y + $Size - 1, $X + $Size - 1, $Y + $Size - 6)
            }
            "windows" {
                # 4-pane Windows grid
                $half = [int](($Size - 4) / 2)
                $Graphics.FillRectangle($brush, $X + 1, $Y + 1, $half, $half)
                $Graphics.FillRectangle($brush, $X + 2 + $half, $Y + 1, $half, $half)
                $Graphics.FillRectangle($brush, $X + 1, $Y + 2 + $half, $half, $half)
                $Graphics.FillRectangle($brush, $X + 2 + $half, $Y + 2 + $half, $half, $half)
            }
            "wrench" {
                # Tools gear/box
                $Graphics.DrawRectangle($pen, $X + 2, $Y + 3, $Size - 4, $Size - 4)
                $Graphics.DrawLine($pen, $X + 4, $Y + 1, $X + $Size - 4, $Y + 1)
                $Graphics.DrawLine($pen, $X + 4, $Y + 6, $X + $Size - 4, $Y + 6)
            }
            "puzzle" {
                # Prerequisites module blocks
                $b = [int](($Size - 3) / 2)
                $Graphics.DrawRectangle($pen, $X + 1, $Y + 1, $b, $b)
                $Graphics.FillRectangle($brush, $X + 2 + $b, $Y + 1, $b, $b)
                $Graphics.FillRectangle($brush, $X + 1, $Y + 2 + $b, $b, $b)
                $Graphics.DrawRectangle($pen, $X + 2 + $b, $Y + 2 + $b, $b, $b)
            }
            "check" {
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $Size - 2, $Size - 2)
                $Graphics.DrawLine($pen, $X + 3, $Y + [int]($Size * 0.52), $X + [int]($Size * 0.45), $Y + $Size - 3)
                $Graphics.DrawLine($pen, $X + [int]($Size * 0.45), $Y + $Size - 3, $X + $Size - 3, $Y + 3)
            }
            "warn" {
                $pts = @(
                    (New-Object System.Drawing.Point(($X + [int]($Size / 2)), ($Y + 1))),
                    (New-Object System.Drawing.Point(($X + $Size - 1), ($Y + $Size - 1))),
                    (New-Object System.Drawing.Point(($X + 1), ($Y + $Size - 1)))
                )
                $Graphics.DrawPolygon($pen, $pts)
                $cx = $X + [int]($Size / 2)
                $Graphics.DrawLine($pen, $cx, $Y + 4, $cx, $Y + $Size - 4)
            }
            "error" {
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $Size - 2, $Size - 2)
                $Graphics.DrawLine($pen, $X + 3, $Y + 3, $X + $Size - 3, $Y + $Size - 3)
                $Graphics.DrawLine($pen, $X + $Size - 3, $Y + 3, $X + 3, $Y + $Size - 3)
            }
            "disc" {
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $Size - 2, $Size - 2)
                $Graphics.DrawEllipse($pen, $X + 4, $Y + 4, $Size - 8, $Size - 8)
            }
            "run" {
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $Size - 2, $Size - 2)
                $cx = $X + [int]($Size / 2)
                $cy = $Y + [int]($Size / 2)
                $Graphics.DrawLine($pen, $cx - 1, $cy - 2, $cx + 2, $cy)
                $Graphics.DrawLine($pen, $cx + 2, $cy, $cx - 1, $cy + 2)
            }
            "clock" {
                # Download / arrow down inside circle
                $Graphics.DrawEllipse($pen, $X + 1, $Y + 1, $Size - 2, $Size - 2)
                $cx = $X + [int]($Size / 2)
                $Graphics.DrawLine($pen, $cx, $Y + 3, $cx, $Y + $Size - 3)
                $Graphics.DrawLine($pen, $cx - 2, $Y + $Size - 5, $cx, $Y + $Size - 3)
                $Graphics.DrawLine($pen, $cx + 2, $Y + $Size - 5, $cx, $Y + $Size - 3)
            }
            "coffee" {
                # Vector coffee cup with handle, saucer, and two rising steam lines
                $s = [single]$Size
                $cupX = [single]($X + ($s * 0.14))
                $cupY = [single]($Y + ($s * 0.34))
                $cupW = [single]($s * 0.56)
                $cupH = [single]($s * 0.48)
                $Graphics.DrawRectangle($pen, $cupX, $cupY, $cupW, $cupH)
                # Handle on right side
                $Graphics.DrawArc($pen, [single]($cupX + $cupW - ($s * 0.10)), [single]($cupY + ($s * 0.08)), [single]($s * 0.28), [single]($s * 0.28), -90, 180)
                # Saucer line under cup
                $saucerY = [single]($Y + ($s * 0.90))
                $Graphics.DrawLine($pen, [single]($X + ($s * 0.10)), $saucerY, [single]($X + ($s * 0.80)), $saucerY)
                # Two steam wisps above cup
                $Graphics.DrawLine($pen, [single]($cupX + ($cupW * 0.34)), [single]($Y + ($s * 0.24)), [single]($cupX + ($cupW * 0.34)), [single]($Y + ($s * 0.08)))
                $Graphics.DrawLine($pen, [single]($cupX + ($cupW * 0.68)), [single]($Y + ($s * 0.24)), [single]($cupX + ($cupW * 0.68)), [single]($Y + ($s * 0.08)))
            }
            default {
                $Graphics.FillEllipse($brush, $X + 2, $Y + 2, $Size - 4, $Size - 4)
            }
        }
    }
    finally {
        $pen.Dispose()
        $brush.Dispose()
        $Graphics.SmoothingMode = $oldSmooth
    }
}

function Draw-SPBadgePill {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.Graphics]$Graphics,
        [System.Drawing.Rectangle]$CellBounds,
        [string]$Text = "",
        [string]$IconType = "puzzle",
        [array]$BackRgb = @(241, 245, 249),
        [array]$BorderRgb = @(203, 213, 225),
        [array]$ForeRgb = @(51, 65, 85),
        [System.Drawing.Font]$Font
    )
    $oldSmooth = $Graphics.SmoothingMode
    $Graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias

    $pillX = $CellBounds.X + 4
    $pillY = $CellBounds.Y + 3
    $pillW = [math]::Max(24, $CellBounds.Width - 9)
    $pillH = [math]::Max(14, $CellBounds.Height - 7)

    $bgColor = [System.Drawing.Color]::FromArgb($BackRgb[0], $BackRgb[1], $BackRgb[2])
    $bdColor = [System.Drawing.Color]::FromArgb($BorderRgb[0], $BorderRgb[1], $BorderRgb[2])
    $fgColor = [System.Drawing.Color]::FromArgb($ForeRgb[0], $ForeRgb[1], $ForeRgb[2])

    $bgBrush = New-Object System.Drawing.SolidBrush($bgColor)
    $bdPen = New-Object System.Drawing.Pen($bdColor, 1)

    try {
        $Graphics.FillRectangle($bgBrush, $pillX, $pillY, $pillW, $pillH)
        $Graphics.DrawRectangle($bdPen, $pillX, $pillY, $pillW, $pillH)

        $iconSz = 12
        $iconX = $pillX + 5
        $iconY = $pillY + [int](($pillH - $iconSz) / 2)
        Draw-SPVectorPictogram -Graphics $Graphics -IconType $IconType -X $iconX -Y $iconY -Size $iconSz -Color $fgColor

        $txtRect = New-Object System.Drawing.Rectangle(($iconX + $iconSz + 4), $pillY, ($pillW - $iconSz - 11), $pillH)
        $flags = [System.Windows.Forms.TextFormatFlags]::Left -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::EndEllipsis -bor [System.Windows.Forms.TextFormatFlags]::SingleLine
        [System.Windows.Forms.TextRenderer]::DrawText($Graphics, $Text, $Font, $txtRect, $fgColor, $flags)
    }
    finally {
        $bgBrush.Dispose()
        $bdPen.Dispose()
        $Graphics.SmoothingMode = $oldSmooth
    }
}

function New-SPModePictogramBitmap {
    [CmdletBinding()]
    param(
        [ValidateSet("1", "2", "3")]
        [string]$ModeNumber = "1"
    )
    $bmp = New-Object System.Drawing.Bitmap(38, 28)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.Clear([System.Drawing.Color]::Transparent)

    $info = Get-SPModeBadgeInfo -ModeNumber $ModeNumber
    $bg = [System.Drawing.Color]::FromArgb($info.BackRgb[0], $info.BackRgb[1], $info.BackRgb[2])
    $bd = [System.Drawing.Color]::FromArgb($info.BorderRgb[0], $info.BorderRgb[1], $info.BorderRgb[2])
    $fg = [System.Drawing.Color]::FromArgb($info.ForeRgb[0], $info.ForeRgb[1], $info.ForeRgb[2])

    $bgBrush = New-Object System.Drawing.SolidBrush($bg)
    $bdPen = New-Object System.Drawing.Pen($bd, 1.2)
    $fgPen = New-Object System.Drawing.Pen($fg, 1.6)
    $fgBrush = New-Object System.Drawing.SolidBrush($fg)
    $fnt = New-Object System.Drawing.Font("Segoe UI", 6.5, [System.Drawing.FontStyle]::Bold)

    try {
        $g.FillRectangle($bgBrush, 1, 1, 35, 25)
        $g.DrawRectangle($bdPen, 1, 1, 35, 25)

        switch ($ModeNumber) {
            "1" {
                # M1: Web/App Server <-> Remote SQL Server
                $g.DrawRectangle($fgPen, 4, 5, 9, 11)
                $g.DrawLine($fgPen, 13, 10, 21, 10)
                $g.DrawEllipse($fgPen, 21, 5, 11, 4)
                $g.DrawLine($fgPen, 21, 7, 21, 14)
                $g.DrawLine($fgPen, 32, 7, 32, 14)
                $g.DrawArc($fgPen, 21, 12, 11, 4, 0, 180)
                $g.DrawString("M1", $fnt, $fgBrush, 11, 15)
            }
            "2" {
                # M2: Single Box (Auto / Express)
                $g.DrawRectangle($fgPen, 10, 4, 18, 12)
                $g.FillEllipse($fgBrush, 16, 7, 6, 6)
                $g.DrawString("M2", $fnt, $fgBrush, 11, 15)
            }
            "3" {
                # M3: Single Server + Local SQL + AD
                $g.DrawRectangle($fgPen, 6, 5, 11, 11)
                $g.DrawEllipse($fgPen, 20, 5, 10, 4)
                $g.DrawLine($fgPen, 20, 7, 20, 14)
                $g.DrawLine($fgPen, 30, 7, 30, 14)
                $g.DrawArc($fgPen, 20, 12, 10, 4, 0, 180)
                $g.DrawString("M3", $fnt, $fgBrush, 11, 15)
            }
        }
    }
    finally {
        $fnt.Dispose()
        $bgBrush.Dispose()
        $bdPen.Dispose()
        $fgPen.Dispose()
        $fgBrush.Dispose()
        $g.Dispose()
    }
    return $bmp
}

function New-SPEditionLogoBitmap {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$EditionCode = "SPF2013",
        [Parameter(Mandatory = $false)]
        [int]$Size = 36
    )
    Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    $bmp = New-Object System.Drawing.Bitmap($Size, $Size)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    $cPrimary = [System.Drawing.ColorTranslator]::FromHtml($ed.PrimaryColor)
    $cAccent  = [System.Drawing.ColorTranslator]::FromHtml($ed.AccentColor)
    $bPrimary = New-Object System.Drawing.SolidBrush($cPrimary)
    $bAccent  = New-Object System.Drawing.SolidBrush($cAccent)
    $bWhite   = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)

    try {
        if ($EditionCode -ieq "SPF2010" -or $EditionCode -ieq "SPS2010") {
            # SharePoint 2010 4-segment wheel emblem + S center badge
            $wheelRect = New-Object System.Drawing.Rectangle([int]($Size * 0.08), [int]($Size * 0.06), [int]($Size * 0.80), [int]($Size * 0.80))
            $bOrange = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#E86C1F"))
            $bBlue   = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#0072BC"))
            $g.FillPie($bOrange, $wheelRect, 185, 80)
            $g.FillPie($bBlue,   $wheelRect, 275, 80)
            $g.FillPie($bPrimary,$wheelRect, 5,   80)
            $g.FillPie($bAccent, $wheelRect, 95,  80)
            $bOrange.Dispose()
            $bBlue.Dispose()

            $inX = [int]($Size * 0.24)
            $inY = [int]($Size * 0.22)
            $inW = [int]($Size * 0.48)
            $inH = [int]($Size * 0.48)
            $g.FillEllipse($bPrimary, $inX, $inY, $inW, $inH)
            $penRing = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1.5)
            $g.DrawEllipse($penRing, $inX, $inY, $inW, $inH)
            $penRing.Dispose()

            $fontS = New-Object System.Drawing.Font("Segoe UI", [float]($Size * 0.26), [System.Drawing.FontStyle]::Bold)
            $sf = New-Object System.Drawing.StringFormat
            $sf.Alignment = [System.Drawing.StringAlignment]::Center
            $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
            $rectF = New-Object System.Drawing.RectangleF($inX, $inY, $inW, $inH)
            $g.DrawString("S", $fontS, $bWhite, $rectF, $sf)
            $fontS.Dispose()
            $sf.Dispose()
        } elseif ($EditionCode -ieq "SPS2019" -or $EditionCode -ieq "SPS2016") {
            # Modern SharePoint overlapping circles + S tile
            $cBackCircle = if ($EditionCode -ieq "SPS2019") { [System.Drawing.ColorTranslator]::FromHtml("#015C5F") } else { [System.Drawing.ColorTranslator]::FromHtml("#004E8C") }
            $bBack = New-Object System.Drawing.SolidBrush($cBackCircle)
            $g.FillEllipse($bBack, [int]($Size * 0.28), [int]($Size * 0.04), [int]($Size * 0.54), [int]($Size * 0.54))
            $g.FillEllipse($bPrimary, [int]($Size * 0.42), [int]($Size * 0.34), [int]($Size * 0.50), [int]($Size * 0.50))
            $bBack.Dispose()
            if ($EditionCode -ieq "SPS2019") {
                $bBottom = New-Object System.Drawing.SolidBrush($cAccent)
                $g.FillEllipse($bBottom, [int]($Size * 0.26), [int]($Size * 0.54), [int]($Size * 0.40), [int]($Size * 0.40))
                $bBottom.Dispose()
            }
            # Foreground S badge
            $tileW = [int]($Size * 0.54)
            $tileH = [int]($Size * 0.54)
            $tileX = [int]($Size * 0.04)
            $tileY = [int]($Size * 0.23)
            $g.FillRectangle($bAccent, $tileX, $tileY, $tileW, $tileH)
            $penBorder = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1.2)
            $g.DrawRectangle($penBorder, $tileX, $tileY, $tileW, $tileH)
            $penBorder.Dispose()

            $fontS = New-Object System.Drawing.Font("Segoe UI", [float]($Size * 0.30), [System.Drawing.FontStyle]::Bold)
            $sf = New-Object System.Drawing.StringFormat
            $sf.Alignment = [System.Drawing.StringAlignment]::Center
            $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
            $rectF = New-Object System.Drawing.RectangleF($tileX, $tileY, $tileW, $tileH)
            $g.DrawString("S", $fontS, $bWhite, $rectF, $sf)
            $fontS.Dispose()
            $sf.Dispose()
        } else {
            # SharePoint 2013 angled perspective tile + right page lines
            $g.FillRectangle($bAccent, [int]($Size * 0.42), [int]($Size * 0.16), [int]($Size * 0.50), [int]($Size * 0.68))
            $penWhite = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1.5)
            $g.DrawEllipse($penWhite, [int]($Size * 0.56), [int]($Size * 0.26), [int]($Size * 0.16), [int]($Size * 0.16))
            $g.DrawLine($penWhite, [int]($Size * 0.54), [int]($Size * 0.54), [int]($Size * 0.82), [int]($Size * 0.54))
            $g.DrawLine($penWhite, [int]($Size * 0.54), [int]($Size * 0.66), [int]($Size * 0.82), [int]($Size * 0.66))
            $penWhite.Dispose()

            $pts = @(
                (New-Object System.Drawing.Point([int]($Size * 0.06), [int]($Size * 0.14))),
                (New-Object System.Drawing.Point([int]($Size * 0.54), [int]($Size * 0.06))),
                (New-Object System.Drawing.Point([int]($Size * 0.54), [int]($Size * 0.94))),
                (New-Object System.Drawing.Point([int]($Size * 0.06), [int]($Size * 0.86)))
            )
            $g.FillPolygon($bPrimary, $pts)

            $fontS = New-Object System.Drawing.Font("Segoe UI", [float]($Size * 0.32), [System.Drawing.FontStyle]::Bold)
            $sf = New-Object System.Drawing.StringFormat
            $sf.Alignment = [System.Drawing.StringAlignment]::Center
            $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
            $rectF = New-Object System.Drawing.RectangleF([int]($Size * 0.06), [int]($Size * 0.10), [int]($Size * 0.48), [int]($Size * 0.80))
            $g.DrawString("S", $fontS, $bWhite, $rectF, $sf)
            $fontS.Dispose()
            $sf.Dispose()
        }

        # Version / Edition mini badge in bottom-right corner
        $badgeW = [int]($Size * 0.46)
        $badgeH = [int]($Size * 0.30)
        $badgeX = $Size - $badgeW - 1
        $badgeY = $Size - $badgeH - 1
        $bBadgeBg = if ($ed.EditionType -eq "Foundation") {
            New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(235, 16, 124, 65))
        } else {
            New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(235, 216, 59, 1))
        }
        $g.FillRectangle($bBadgeBg, $badgeX, $badgeY, $badgeW, $badgeH)
        $fontBadge = New-Object System.Drawing.Font("Segoe UI", [float]([Math]::Max(6.5, $Size * 0.17)), [System.Drawing.FontStyle]::Bold)
        $sfBadge = New-Object System.Drawing.StringFormat
        $sfBadge.Alignment = [System.Drawing.StringAlignment]::Center
        $sfBadge.LineAlignment = [System.Drawing.StringAlignment]::Center
        $rectBadge = New-Object System.Drawing.RectangleF($badgeX, $badgeY, $badgeW, $badgeH)
        $g.DrawString($ed.BadgeText, $fontBadge, $bWhite, $rectBadge, $sfBadge)
        $fontBadge.Dispose()
        $sfBadge.Dispose()
        $bBadgeBg.Dispose()
    } finally {
        $bPrimary.Dispose()
        $bAccent.Dispose()
        $bWhite.Dispose()
        $g.Dispose()
    }
    return $bmp
}

function Get-SPSupportProjectUrl {
    [CmdletBinding()]
    param()
    return "https://buycoffee.to/jaroslaw-huba"
}

function Get-SPSupportQrMatrix {
    [CmdletBinding()]
    param()
    # Verified ISO/IEC 18004 QR Code Version 3-M (29x29, Mask 3) encoding:
    # https://buycoffee.to/jaroslaw-huba
    return @(
        "#######.#..#####..###.#######"
        "#.....#.#....#..##..#.#.....#"
        "#.###.#..#..#...#.#...#.###.#"
        "#.###.#.#.#.#.##.#.#..#.###.#"
        "#.###.#...#.#.#.####..#.###.#"
        "#.....#...##.#.###.##.#.....#"
        "#######.#.#.#.#.#.#.#.#######"
        "........#####..###.#........."
        "#.##.###..####.####...#..#.##"
        "###.....####.###.###.####...#"
        ".######.######..#.#..##.#.##."
        "....##..#.......#.#.##......#"
        "##.####.#.#.#.##.#.#.....##.."
        "####.#.###....######..#...###"
        "..#######.##.#..##.#.###..###"
        "####.#.##.###.#.....###....#."
        "#....##.#.###.#...#..#..##.#."
        "..####...####.##.#..#..#.###."
        "#....#####...####......##.#.."
        "..###...#....##.##.#..#...#.."
        ".###..#..###.##..##.#######.."
        "........#.#.....#.#.#...#####"
        "#######.##....#..#.##.#.##.#."
        "#.....#.##..###.#.###...##..."
        "#.###.#...##.....#..#####.##."
        "#.###.#.##.#.#.#######..##..#"
        "#.###.#.###..##..##....#..#.#"
        "#.....#..##.#####...#....#.#."
        "#######.###....#...###.#...#."
    )
}

function New-SPBuyCoffeeIconBitmap {
    [CmdletBinding()]
    param(
        [int]$Size = 16,
        [switch]$ColorWhite
    )
    Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue
    $sz = [math]::Max(12, $Size)
    $bmp = New-Object System.Drawing.Bitmap($sz, $sz)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Half
    $g.Clear([System.Drawing.Color]::Transparent)

    $strokeColor = if ($ColorWhite) {
        [System.Drawing.Color]::White
    } else {
        [System.Drawing.Color]::FromArgb(146, 64, 14)
    }
    $fillColor = if ($ColorWhite) {
        [System.Drawing.Color]::FromArgb(45, 255, 255, 255)
    } else {
        [System.Drawing.Color]::FromArgb(254, 243, 199)
    }
    $steamColor = if ($ColorWhite) {
        [System.Drawing.Color]::FromArgb(224, 242, 254)
    } else {
        [System.Drawing.Color]::FromArgb(217, 119, 6)
    }

    $pw = [single]([math]::Max(1.3, $sz * 0.095))
    $penStroke = New-Object System.Drawing.Pen($strokeColor, $pw)
    $penStroke.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $penStroke.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $penSteam = New-Object System.Drawing.Pen($steamColor, [single]([math]::Max(1.1, $sz * 0.08)))
    $penSteam.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $penSteam.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $brFill = New-Object System.Drawing.SolidBrush($fillColor)

    try {
        $s = [single]$sz
        $cupX = [single]($s * 0.14)
        $cupY = [single]($s * 0.34)
        $cupW = [single]($s * 0.54)
        $cupH = [single]($s * 0.44)

        $g.FillRectangle($brFill, $cupX, $cupY, $cupW, $cupH)
        $g.DrawRectangle($penStroke, $cupX, $cupY, $cupW, $cupH)
        # Cup handle
        $g.DrawArc($penStroke, [single]($cupX + $cupW - ($s * 0.08)), [single]($cupY + ($s * 0.07)), [single]($s * 0.25), [single]($s * 0.26), -90, 180)
        # Saucer
        $saucerY = [single]($s * 0.88)
        $g.DrawLine($penStroke, [single]($s * 0.09), $saucerY, [single]($s * 0.78), $saucerY)
        # Rising steam lines
        $g.DrawLine($penSteam, [single]($cupX + ($cupW * 0.33)), [single]($s * 0.24), [single]($cupX + ($cupW * 0.33)), [single]($s * 0.09))
        $g.DrawLine($penSteam, [single]($cupX + ($cupW * 0.67)), [single]($s * 0.24), [single]($cupX + ($cupW * 0.67)), [single]($s * 0.09))
    } finally {
        $penStroke.Dispose()
        $penSteam.Dispose()
        $brFill.Dispose()
        $g.Dispose()
    }
    return $bmp
}

function New-SPSupportQrBitmap {
    [CmdletBinding()]
    param(
        [int]$ModulePixels = 6,
        [int]$QuietZoneModules = 4
    )
    Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue
    $rows = @(Get-SPSupportQrMatrix)
    $n = $rows.Count
    $mp = [math]::Max(2, $ModulePixels)
    $qz = [math]::Max(2, $QuietZoneModules)
    $imgSize = ($n + (2 * $qz)) * $mp

    $bmp = New-Object System.Drawing.Bitmap($imgSize, $imgSize)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::None
    $g.Clear([System.Drawing.Color]::White)
    $brDark = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(15, 23, 42))

    try {
        for ($r = 0; $r -lt $n; $r++) {
            $line = [string]$rows[$r]
            for ($c = 0; $c -lt $line.Length; $c++) {
                if ($line[$c] -eq '#') {
                    $g.FillRectangle($brDark, (($c + $qz) * $mp), (($r + $qz) * $mp), $mp, $mp)
                }
            }
        }
    } finally {
        $brDark.Dispose()
        $g.Dispose()
    }
    return $bmp
}
