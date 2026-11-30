<#
.SYNOPSIS
    WinForms UI helpers, GDI flag rendering, centralized IDisposable tracking, and Runspace background worker.
.NOTES
    Module:   UI.Controls.ps1
    Encoding: UTF-8 with BOM
#>

function Enable-ControlDoubleBuffering([System.Windows.Forms.Control]$ctl) {
    try {
        $prop = [System.Windows.Forms.Control].GetProperty("DoubleBuffered", [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::NonPublic)
        if ($prop) { $prop.SetValue($ctl, $true, $null) }
    } catch { $null = $_ }
}

function New-LanguageFlagBitmap {
    param(
        [string]$Culture,
        [string]$FlagCode,
        [bool]$Selected,
        [bool]$IsBaseSelector = $false,
        [int]$Width = 58,
        [int]$Height = 39
    )
    $outW = [math]::Max(24, $Width)
    $outH = [math]::Max(16, $Height)
    $bmp = New-Object System.Drawing.Bitmap($outW, $outH)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Half
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit

    $c = $Culture.ToLower()
    $fl = if ($FlagCode) { $FlagCode.ToUpper() } else { "US" }

    # Draw all 50 vector flags on a high-precision 120x80 (3:2) logical canvas scaled smoothly to ($outW x $outH)
    $W = [single]120.0
    $H = [single]80.0
    $g.ScaleTransform([single]($outW / 120.0), [single]($outH / 80.0))

    $Col = {
        param([int]$r, [int]$gr, [int]$b)
        return [System.Drawing.Color]::FromArgb($r, $gr, $b)
    }
    $Pt = {
        param([single]$x, [single]$y)
        return (New-Object System.Drawing.PointF($x, $y))
    }
    $FillRect = {
        param($col, [single]$x, [single]$y, [single]$w, [single]$h)
        $br = New-Object System.Drawing.SolidBrush($col)
        $g.FillRectangle($br, $x, $y, $w, $h)
        $br.Dispose()
    }
    $FillEllipse = {
        param($col, [single]$x, [single]$y, [single]$w, [single]$h)
        $br = New-Object System.Drawing.SolidBrush($col)
        $g.FillEllipse($br, $x, $y, $w, $h)
        $br.Dispose()
    }
    $DrawEllipse = {
        param($col, [single]$pw, [single]$x, [single]$y, [single]$w, [single]$h)
        $pn = New-Object System.Drawing.Pen($col, $pw)
        $g.DrawEllipse($pn, $x, $y, $w, $h)
        $pn.Dispose()
    }
    $DrawLine = {
        param($col, [single]$pw, [single]$x1, [single]$y1, [single]$x2, [single]$y2)
        $pn = New-Object System.Drawing.Pen($col, $pw)
        $g.DrawLine($pn, $x1, $y1, $x2, $y2)
        $pn.Dispose()
    }
    $FillPoly = {
        param($col, [System.Drawing.PointF[]]$pts)
        $br = New-Object System.Drawing.SolidBrush($col)
        $g.FillPolygon($br, $pts)
        $br.Dispose()
    }
    $DrawPoly = {
        param($col, [single]$pw, [System.Drawing.PointF[]]$pts)
        $pn = New-Object System.Drawing.Pen($col, $pw)
        $pn.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Miter
        $g.DrawPolygon($pn, $pts)
        $pn.Dispose()
    }
    $DrawStar = {
        param($col, [single]$cx, [single]$cy, [single]$rOut, [single]$rIn, [int]$points = 5, [single]$startDeg = -90.0)
        $n = $points * 2
        $pts = New-Object 'System.Drawing.PointF[]' $n
        for ($i = 0; $i -lt $n; $i++) {
            $rad = (($startDeg + ($i * (180.0 / $points))) * [math]::PI) / 180.0
            $rr = if (($i % 2) -eq 0) { $rOut } else { $rIn }
            $pts[$i] = New-Object System.Drawing.PointF(([single]($cx + ($rr * [math]::Cos($rad)))), ([single]($cy + ($rr * [math]::Sin($rad)))))
        }
        & $FillPoly $col $pts
    }
    $NewShieldPath = {
        param([single]$x, [single]$y, [single]$w, [single]$h, [string]$style = "gothic")
        $path = New-Object System.Drawing.Drawing2D.GraphicsPath
        if ($style -eq "iberian") {
            $midY = [single]($y + ($h * 0.56))
            $arcH = [single](($y + $h - $midY) * 2.0)
            $path.AddLine($x, $y, [single]($x + $w), $y)
            $path.AddLine([single]($x + $w), $y, [single]($x + $w), $midY)
            $path.AddArc($x, [single]($midY - ($arcH / 2.0)), $w, $arcH, [single]0.0, [single]180.0)
            $path.CloseFigure()
        } else {
            $midY = [single]($y + ($h * 0.50))
            $cxS = [single]($x + ($w / 2.0))
            $botY = [single]($y + $h)
            $path.AddLine($x, $y, [single]($x + $w), $y)
            $path.AddLine([single]($x + $w), $y, [single]($x + $w), $midY)
            $path.AddBezier([single]($x + $w), $midY, [single]($x + $w), [single]($y + ($h * 0.84)), [single]($cxS + ($w * 0.16)), [single]($y + ($h * 0.94)), $cxS, $botY)
            $path.AddBezier($cxS, $botY, [single]($cxS - ($w * 0.16)), [single]($y + ($h * 0.94)), $x, [single]($y + ($h * 0.84)), $x, $midY)
            $path.CloseFigure()
        }
        return $path
    }
    $FillH2 = {
        param($c1, $c2)
        & $FillRect $c1 0.0 0.0 $W 40.6
        & $FillRect $c2 0.0 40.0 $W 40.0
    }
    $FillH3 = {
        param($c1, $c2, $c3)
        $s = [single]($H / 3.0)
        & $FillRect $c1 0.0 0.0 $W ([single]($s + 0.6))
        & $FillRect $c2 0.0 $s $W ([single]($s + 0.6))
        & $FillRect $c3 0.0 ([single]($s * 2.0)) $W ([single]($H - ($s * 2.0)))
    }
    $FillV3 = {
        param($c1, $c2, $c3)
        $s = [single]($W / 3.0)
        & $FillRect $c1 0.0 0.0 ([single]($s + 0.6)) $H
        & $FillRect $c2 $s 0.0 ([single]($s + 0.6)) $H
        & $FillRect $c3 ([single]($s * 2.0)) 0.0 ([single]($W - ($s * 2.0))) $H
    }
    $FillNordic = {
        param($bgCol, $crossCol, $innerCol, [single]$crossW = 14.0, [single]$innerW = 0.0)
        $cxN = [single]42.0
        $cyN = [single]40.0
        & $FillRect $bgCol 0.0 0.0 $W $H
        & $FillRect $crossCol ([single]($cxN - ($crossW / 2.0))) 0.0 $crossW $H
        & $FillRect $crossCol 0.0 ([single]($cyN - ($crossW / 2.0))) $W $crossW
        if ($innerCol -and $innerW -gt 0) {
            & $FillRect $innerCol ([single]($cxN - ($innerW / 2.0))) 0.0 $innerW $H
            & $FillRect $innerCol 0.0 ([single]($cyN - ($innerW / 2.0))) $W $innerW
        }
    }

    switch ($c) {
        "pl-pl" { & $FillH2 ([System.Drawing.Color]::White) (& $Col 220 20 60) }
        "id-id" { & $FillH2 (& $Col 206 17 38) ([System.Drawing.Color]::White) }
        "uk-ua" { & $FillH2 (& $Col 0 87 183) (& $Col 255 215 0) }
        "cs-cz" {
            & $FillH2 ([System.Drawing.Color]::White) (& $Col 215 20 26)
            & $FillPoly (& $Col 17 69 126) ([System.Drawing.PointF[]]@((& $Pt 0 0), (& $Pt 60 40), (& $Pt 0 80)))
        }
        "cy-gb" {
            # Wales: white over green with Y Ddraig Goch (Red Dragon passant facing left)
            & $FillH2 ([System.Drawing.Color]::White) (& $Col 0 171 57)
            $drRed = & $Col 211 7 49
            $drOut = & $Col 138 4 30
            # Main body, arched wing, horned head, open jaw, raised forepaw, walking legs & barbed tail
            $bodyPts = [System.Drawing.PointF[]]@(
                (& $Pt 22 25), (& $Pt 28 21), (& $Pt 33 20), (& $Pt 31 16), (& $Pt 37 21),
                (& $Pt 44 26), (& $Pt 52 28),
                (& $Pt 49 17), (& $Pt 57 12), (& $Pt 66 11), (& $Pt 74 14), (& $Pt 80 20),
                (& $Pt 73 22), (& $Pt 77 27), (& $Pt 70 28), (& $Pt 72 34), (& $Pt 65 34),
                (& $Pt 71 39), (& $Pt 80 41), (& $Pt 88 35), (& $Pt 94 27), (& $Pt 99 28),
                (& $Pt 95 34), (& $Pt 93 43), (& $Pt 86 50), (& $Pt 78 51),
                (& $Pt 82 61), (& $Pt 86 67), (& $Pt 78 67), (& $Pt 74 58), (& $Pt 69 53),
                (& $Pt 64 62), (& $Pt 60 67), (& $Pt 54 67), (& $Pt 58 56), (& $Pt 56 50),
                (& $Pt 45 50), (& $Pt 41 61), (& $Pt 35 67), (& $Pt 29 67), (& $Pt 35 55),
                (& $Pt 37 46), (& $Pt 28 45), (& $Pt 20 42), (& $Pt 23 36), (& $Pt 31 39),
                (& $Pt 36 37), (& $Pt 34 30), (& $Pt 27 31), (& $Pt 22 29), (& $Pt 26 27)
            )
            & $FillPoly $drRed $bodyPts
            & $DrawPoly $drOut 1.1 $bodyPts
            # Eye highlight
            & $FillEllipse ([System.Drawing.Color]::White) 28.5 22.8 2.2 2.2
        }
        "de-de" { & $FillH3 (& $Col 15 15 15) (& $Col 221 0 0) (& $Col 255 206 0) }
        "ru-ru" { & $FillH3 ([System.Drawing.Color]::White) (& $Col 0 57 166) (& $Col 213 43 30) }
        "sk-sk" {
            # Slovakia: white-blue-red tricolor + Coat of Arms (red gothic shield, 3 blue hills, white double cross)
            $skBlue = & $Col 11 78 162
            $skRed  = & $Col 238 28 37
            & $FillH3 ([System.Drawing.Color]::White) $skBlue $skRed
            $shPath = & $NewShieldPath 22.0 19.0 32.0 42.0 "gothic"
            $brRed = New-Object System.Drawing.SolidBrush($skRed)
            $g.FillPath($brRed, $shPath)
            $brRed.Dispose()
            $svClip = $g.Save()
            $g.SetClip($shPath, [System.Drawing.Drawing2D.CombineMode]::Intersect)
            # Three blue mountains (Tatra, Fatra, Matra) at bottom of shield with crisp valleys
            & $FillEllipse $skBlue 17.5 48.5 14.5 17.0
            & $FillEllipse $skBlue 44.0 48.5 14.5 17.0
            & $FillEllipse $skBlue 30.2 44.0 15.6 21.0
            # White patriarchal double cross rising from central peak
            & $FillRect ([System.Drawing.Color]::White) 35.8 23.0 4.4 23.5
            & $FillRect ([System.Drawing.Color]::White) 29.5 27.6 17.0 3.8
            & $FillRect ([System.Drawing.Color]::White) 27.0 34.8 22.0 4.1
            $g.Restore($svClip)
            $pnW = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [single]2.4)
            $g.DrawPath($pnW, $shPath)
            $pnW.Dispose()
            $shPath.Dispose()
        }
        "sl-si" {
            # Slovenia: white-blue-red tricolor + Coat of Arms in upper-left hoist (Triglav + 2 waves + 3 gold stars)
            $siBlue = & $Col 0 92 230
            $siRed  = & $Col 237 28 36
            $siGold = & $Col 255 221 0
            & $FillH3 ([System.Drawing.Color]::White) $siBlue $siRed
            $shPath = & $NewShieldPath 18.5 11.0 25.0 31.0 "gothic"
            $brB = New-Object System.Drawing.SolidBrush($siBlue)
            $g.FillPath($brB, $shPath)
            $brB.Dispose()
            $svClip = $g.Save()
            $g.SetClip($shPath, [System.Drawing.Drawing2D.CombineMode]::Intersect)
            # White three-peaked Mount Triglav
            $trigPts = [System.Drawing.PointF[]]@(
                (& $Pt 18.0 43.0), (& $Pt 18.0 33.0), (& $Pt 24.5 27.5), (& $Pt 27.5 30.0),
                (& $Pt 31.0 23.0), (& $Pt 34.5 30.0), (& $Pt 37.5 27.5), (& $Pt 44.0 33.0),
                (& $Pt 44.0 43.0)
            )
            & $FillPoly ([System.Drawing.Color]::White) $trigPts
            # Two blue wavy sea/river lines across Triglav base
            & $DrawLine $siBlue 1.9 21.0 35.0 41.0 35.0
            & $DrawLine $siBlue 1.9 23.0 38.6 39.0 38.6
            # Three 6-pointed golden stars (2 above 1)
            & $DrawStar $siGold 26.2 17.5 2.7 1.3 6 -90.0
            & $DrawStar $siGold 35.8 17.5 2.7 1.3 6 -90.0
            & $DrawStar $siGold 31.0 21.3 2.7 1.3 6 -90.0
            $g.Restore($svClip)
            # Red left/bottom/right shield border (official Slovenian coat of arms has open blue top edge)
            $siBorder = New-Object System.Drawing.Drawing2D.GraphicsPath
            $siBorder.AddLine([single]43.5, [single]11.0, [single]43.5, [single]26.5)
            $siBorder.AddBezier([single]43.5, [single]26.5, [single]43.5, [single]37.0, [single]35.0, [single]40.1, [single]31.0, [single]42.0)
            $siBorder.AddBezier([single]31.0, [single]42.0, [single]27.0, [single]40.1, [single]18.5, [single]37.0, [single]18.5, [single]26.5)
            $siBorder.AddLine([single]18.5, [single]26.5, [single]18.5, [single]11.0)
            $pnR = New-Object System.Drawing.Pen($siRed, [single]2.0)
            $g.DrawPath($pnR, $siBorder)
            $pnR.Dispose()
            $siBorder.Dispose()
            $shPath.Dispose()
        }
        "nl-nl" { & $FillH3 (& $Col 174 28 40) ([System.Drawing.Color]::White) (& $Col 33 70 139) }
        "hr-hr" {
            # Croatia: red-white-blue tricolor + central Sahovnica checkerboard shield & 5-shield crown
            $hrRed   = & $Col 235 20 30
            $hrBlue  = & $Col 23 23 150
            $hrSky   = & $Col 44 157 224
            $hrGold  = & $Col 255 215 0
            & $FillH3 $hrRed ([System.Drawing.Color]::White) $hrBlue
            # 5-shield arched crown on top
            $crownXs = @(47.0, 52.6, 58.2, 63.8, 69.4)
            $crownYs = @(18.8, 16.8, 16.0, 16.8, 18.8)
            for ($ci = 0; $ci -lt 5; $ci++) {
                $cc = if (($ci % 2) -eq 0) { $hrSky } else { $hrBlue }
                & $FillRect $cc ([single]$crownXs[$ci]) ([single]$crownYs[$ci]) 5.6 8.6
                & $FillEllipse $hrGold ([single]($crownXs[$ci] + 1.5)) ([single]($crownYs[$ci] + 2.2)) 2.6 2.6
            }
            # Sahovnica 5x5 red-and-white checkerboard inside Iberian shield
            $shPath = & $NewShieldPath 46.5 25.5 27.0 32.0 "iberian"
            $brW = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
            $g.FillPath($brW, $shPath)
            $brW.Dispose()
            $svClip = $g.Save()
            $g.SetClip($shPath, [System.Drawing.Drawing2D.CombineMode]::Intersect)
            $cw = [single](27.0 / 5.0)
            $ch = [single](32.0 / 5.0)
            for ($row = 0; $row -lt 5; $row++) {
                for ($colI = 0; $colI -lt 5; $colI++) {
                    if ((($row + $colI) % 2) -eq 0) {
                        & $FillRect $hrRed ([single](46.5 + ($colI * $cw))) ([single](25.5 + ($row * $ch))) ([single]($cw + 0.3)) ([single]($ch + 0.3))
                    }
                }
            }
            $g.Restore($svClip)
            $pnOut = New-Object System.Drawing.Pen($hrBlue, [single]1.4)
            $g.DrawPath($pnOut, $shPath)
            $pnOut.Dispose()
            $shPath.Dispose()
        }
        "hu-hu" { & $FillH3 (& $Col 206 41 57) ([System.Drawing.Color]::White) (& $Col 71 112 80) }
        "bg-bg" { & $FillH3 ([System.Drawing.Color]::White) (& $Col 0 150 110) (& $Col 214 38 18) }
        "et-ee" { & $FillH3 (& $Col 0 114 206) (& $Col 15 15 15) ([System.Drawing.Color]::White) }
        "lt-lt" { & $FillH3 (& $Col 253 185 19) (& $Col 0 106 68) (& $Col 193 39 45) }
        "az-latn-az" {
            # Azerbaijan: blue-red-green horizontal tricolor + white crescent & 8-pointed star
            $azRed = & $Col 239 51 64
            & $FillH3 (& $Col 0 181 226) $azRed (& $Col 80 158 47)
            & $FillEllipse ([System.Drawing.Color]::White) 46.5 29.0 22.0 22.0
            & $FillEllipse $azRed 51.5 31.2 17.6 17.6
            & $DrawStar ([System.Drawing.Color]::White) 69.5 40.0 6.2 2.7 8 -90.0
        }
        "bs-latn-ba" {
            # Bosnia & Herzegovina: royal blue, gold right triangle, diagonal row of crisp 5-pointed white stars
            & $FillRect (& $Col 0 35 149) 0.0 0.0 $W $H
            & $FillPoly (& $Col 254 203 0) ([System.Drawing.PointF[]]@((& $Pt 31 0), (& $Pt 95 0), (& $Pt 95 80)))
            foreach ($sp in @(@(21.5, 4.0), @(31.0, 16.0), @(40.5, 28.0), @(50.0, 40.0), @(59.5, 52.0), @(69.0, 64.0), @(78.5, 76.0))) {
                & $DrawStar ([System.Drawing.Color]::White) ([single]$sp[0]) ([single]$sp[1]) 5.6 2.2 5 -90.0
            }
        }
        "hi-in" {
            # India: saffron-white-green tricolor + navy blue Ashoka Chakra (ring + hub + 16 radial spokes)
            $inNavy = & $Col 0 0 128
            & $FillH3 (& $Col 255 153 51) ([System.Drawing.Color]::White) (& $Col 19 136 8)
            & $DrawEllipse $inNavy 2.0 49.0 29.0 22.0 22.0
            & $FillEllipse $inNavy 58.0 38.0 4.0 4.0
            for ($si = 0; $si -lt 16; $si++) {
                $ang = ($si * 22.5 * [math]::PI) / 180.0
                & $DrawLine $inNavy 1.0 60.0 40.0 ([single](60.0 + (10.5 * [math]::Cos($ang)))) ([single](40.0 + (10.5 * [math]::Sin($ang))))
            }
        }
        { $_ -in @("sr-cyrl-cs", "sr-latn-cs") } {
            # Serbia: red-blue-white tricolor + Coat of Arms (gold crown, red shield, white double-headed eagle + cross)
            $srRed  = & $Col 198 54 60
            $srBlue = & $Col 12 64 118
            $srGold = & $Col 237 185 46
            & $FillH3 $srRed $srBlue ([System.Drawing.Color]::White)
            # Royal golden crown
            & $FillPoly $srGold ([System.Drawing.PointF[]]@(
                (& $Pt 31 27), (& $Pt 29 19), (& $Pt 35 22), (& $Pt 40 16.5), (& $Pt 45 22), (& $Pt 51 19), (& $Pt 49 27)
            ))
            & $FillRect $srRed 31.5 24.0 17.0 2.8
            & $FillRect $srGold 38.8 12.8 2.4 5.2
            & $FillRect $srGold 37.2 14.4 5.6 2.0
            # Red shield with thin gold border
            $shPath = & $NewShieldPath 26.5 27.5 27.0 31.0 "iberian"
            $brR = New-Object System.Drawing.SolidBrush($srRed)
            $g.FillPath($brR, $shPath)
            $brR.Dispose()
            # White double-headed eagle silhouette
            $eaglePts = [System.Drawing.PointF[]]@(
                (& $Pt 40 35), (& $Pt 37 31), (& $Pt 33 30.5), (& $Pt 35 33.5), (& $Pt 37 35.5),
                (& $Pt 29 33), (& $Pt 28.5 41), (& $Pt 33 45), (& $Pt 36 45),
                (& $Pt 33 51), (& $Pt 37 52), (& $Pt 40 55), (& $Pt 43 52), (& $Pt 47 51),
                (& $Pt 44 45), (& $Pt 47 45), (& $Pt 51.5 41), (& $Pt 51 33),
                (& $Pt 43 35.5), (& $Pt 45 33.5), (& $Pt 47 30.5), (& $Pt 43 31)
            )
            & $FillPoly ([System.Drawing.Color]::White) $eaglePts
            # Central red shield with Serbian white cross
            & $FillRect $srRed 36.2 38.0 7.6 9.0
            & $FillRect ([System.Drawing.Color]::White) 39.0 38.5 2.0 8.0
            & $FillRect ([System.Drawing.Color]::White) 36.6 41.5 6.8 2.0
            # Gold fleurs-de-lis & shield outline
            & $FillEllipse $srGold 30.5 51.0 3.0 3.2
            & $FillEllipse $srGold 46.5 51.0 3.0 3.2
            $pnG = New-Object System.Drawing.Pen($srGold, 1.6)
            $g.DrawPath($pnG, $shPath)
            $pnG.Dispose()
            $shPath.Dispose()
        }
        "fr-fr" { & $FillV3 (& $Col 0 35 149) ([System.Drawing.Color]::White) (& $Col 237 41 57) }
        "it-it" { & $FillV3 (& $Col 0 146 70) ([System.Drawing.Color]::White) (& $Col 206 43 55) }
        "ga-ie" { & $FillV3 (& $Col 22 155 98) ([System.Drawing.Color]::White) (& $Col 255 136 62) }
        "ro-ro" { & $FillV3 (& $Col 0 43 127) (& $Col 252 209 22) (& $Col 206 17 38) }
        "prs-af" {
            # Dari / Afghanistan: black-red-green vertical tricolor + white national emblem in center
            & $FillV3 (& $Col 15 15 15) (& $Col 211 32 17) (& $Col 0 122 54)
            $pnW = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [single]2.2)
            $g.DrawArc($pnW, [single]47.0, [single]26.0, [single]26.0, [single]28.0, [single]320.0, [single]260.0)
            $pnW.Dispose()
            # Central mosque dome & arch
            & $FillEllipse ([System.Drawing.Color]::White) 54.5 31.0 11.0 9.0
            & $FillRect ([System.Drawing.Color]::White) 52.5 36.5 15.0 11.0
            & $FillRect (& $Col 211 32 17) 57.5 40.5 5.0 7.0
            & $FillRect ([System.Drawing.Color]::White) 50.0 47.5 20.0 2.6
            & $DrawLine ([System.Drawing.Color]::White) 1.8 60.0 26.0 60.0 32.0
        }
        "da-dk" { & $FillNordic (& $Col 200 16 46) ([System.Drawing.Color]::White) $null 12.0 0.0 }
        "sv-se" { & $FillNordic (& $Col 0 106 167) (& $Col 254 204 2) $null 15.0 0.0 }
        "fi-fi" { & $FillNordic ([System.Drawing.Color]::White) (& $Col 0 47 108) $null 18.0 0.0 }
        "nb-no" { & $FillNordic (& $Col 186 12 47) ([System.Drawing.Color]::White) (& $Col 0 32 91) 18.0 9.0 }
        "es-es" {
            # Spain: 1:2:1 red-gold-red + Coat of Arms (crown, quartered shield, Pillars of Hercules)
            $esRed  = & $Col 170 21 27
            $esGold = & $Col 241 191 0
            $esBlue = & $Col 0 80 164
            $esGrey = & $Col 195 202 212
            & $FillRect $esRed 0.0 0.0 $W $H
            & $FillRect $esGold 0.0 20.0 $W 40.0
            # Pillars of Hercules (left & right columns + small gold crowns + red banner wrap)
            & $FillRect $esGrey 24.5 30.0 4.0 22.0
            & $FillRect $esGrey 51.5 30.0 4.0 22.0
            & $FillRect $esGold 24.0 26.8 5.0 3.0
            & $FillRect $esGold 51.0 26.8 5.0 3.0
            & $DrawLine $esRed 1.8 23.5 38.0 29.5 42.0
            & $DrawLine $esRed 1.8 50.5 42.0 56.5 38.0
            # Royal crown
            & $FillPoly $esRed ([System.Drawing.PointF[]]@((& $Pt 32 29), (& $Pt 33 22.5), (& $Pt 40 20.5), (& $Pt 47 22.5), (& $Pt 48 29)))
            & $FillRect $esGold 31.5 26.8 17.0 2.6
            & $DrawLine $esGold 1.6 32.0 23.2 48.0 23.2
            # Quartered Iberian shield
            $shPath = & $NewShieldPath 30.5 30.0 19.0 22.5 "iberian"
            $svClip = $g.Save()
            $g.SetClip($shPath, [System.Drawing.Drawing2D.CombineMode]::Intersect)
            & $FillRect $esRed 30.5 30.0 9.5 11.2
            & $FillRect ([System.Drawing.Color]::White) 40.0 30.0 9.5 11.2
            & $FillRect $esGold 30.5 41.2 9.5 11.5
            & $FillRect $esRed 32.8 41.2 2.2 11.5
            & $FillRect $esRed 36.8 41.2 2.2 11.5
            & $FillRect $esRed 40.0 41.2 9.5 11.5
            & $FillEllipse $esGold 33.5 33.5 3.6 4.2
            & $FillEllipse (& $Col 186 45 102) 42.8 33.2 4.0 5.0
            & $FillEllipse $esBlue 37.3 38.2 5.4 6.6
            $g.Restore($svClip)
            $pnOut = New-Object System.Drawing.Pen((& $Col 120 72 12), [single]1.2)
            $g.DrawPath($pnOut, $shPath)
            $pnOut.Dispose()
            $shPath.Dispose()
        }
        "ca-es" {
            # Catalonia (Senyera): exact 9 equal stripes (5 gold, 4 red)
            $sh = [single]($H / 9.0)
            & $FillRect (& $Col 252 221 9) 0.0 0.0 $W $H
            foreach ($idxR in @(1, 3, 5, 7)) {
                & $FillRect (& $Col 218 18 26) 0.0 ([single]($idxR * $sh)) $W ([single]($sh + 0.3))
            }
        }
        "eu-es" {
            # Basque Country (Ikurrina): red field, green saltire, white upright cross
            & $FillRect (& $Col 213 43 30) 0.0 0.0 $W $H
            & $DrawLine (& $Col 0 155 72) 11.5 0.0 0.0 $W $H
            & $DrawLine (& $Col 0 155 72) 11.5 0.0 $H $W 0.0
            & $FillRect ([System.Drawing.Color]::White) 54.0 0.0 12.0 $H
            & $FillRect ([System.Drawing.Color]::White) 0.0 34.0 $W 12.0
        }
        "gl-es" {
            # Galicia: white field, sky-blue diagonal band + centered Coat of Arms (crown, blue shield, gold chalice)
            $glSky  = & $Col 0 153 204
            $glBlue = & $Col 0 82 165
            $glGold = & $Col 241 191 0
            $glRed  = & $Col 196 22 28
            $g.Clear([System.Drawing.Color]::White)
            & $DrawLine $glSky 18.0 -4.0 -3.0 124.0 83.0
            # Crown
            & $FillPoly $glRed ([System.Drawing.PointF[]]@((& $Pt 53 28), (& $Pt 54 22), (& $Pt 60 20), (& $Pt 66 22), (& $Pt 67 28)))
            & $FillRect $glGold 52.5 26.0 15.0 2.6
            # Blue shield with golden chalice
            $shPath = & $NewShieldPath 51.0 29.0 18.0 22.0 "iberian"
            $brB = New-Object System.Drawing.SolidBrush($glBlue)
            $g.FillPath($brB, $shPath)
            $brB.Dispose()
            & $FillEllipse ([System.Drawing.Color]::White) 57.5 31.2 5.0 5.0
            & $FillPoly $glGold ([System.Drawing.PointF[]]@((& $Pt 55.5 36), (& $Pt 64.5 36), (& $Pt 62 41.5), (& $Pt 58 41.5)))
            & $FillRect $glGold 58.9 41.0 2.2 5.5
            & $FillRect $glGold 56.0 46.0 8.0 2.4
            $pnG = New-Object System.Drawing.Pen($glGold, 1.4)
            $g.DrawPath($pnG, $shPath)
            $pnG.Dispose()
            $shPath.Dispose()
        }
        "lv-lv" {
            # Latvia: official 2:1:2 carmine-white-carmine
            & $FillRect (& $Col 158 48 57) 0.0 0.0 $W $H
            & $FillRect ([System.Drawing.Color]::White) 0.0 32.0 $W 16.0
        }
        "th-th" {
            # Thailand: official 1:1:2:1:1 horizontal stripes
            $u = [single]($H / 6.0)
            & $FillRect (& $Col 165 25 49) 0.0 0.0 $W $H
            & $FillRect ([System.Drawing.Color]::White) 0.0 $u $W ([single]($u * 4.0))
            & $FillRect (& $Col 45 42 74) 0.0 ([single]($u * 2.0)) $W ([single]($u * 2.0))
        }
        "pt-pt" {
            # Portugal: 40% green / 60% red + golden armillary sphere + red-and-white heraldic shield with 5 blue quinas
            $ptRed  = & $Col 230 0 0
            $ptGold = & $Col 255 204 0
            $ptBlue = & $Col 0 51 153
            & $FillRect (& $Col 0 102 0) 0.0 0.0 48.6 $H
            & $FillRect $ptRed 48.0 0.0 72.0 $H
            # Armillary sphere rings
            & $DrawEllipse $ptGold 2.6 31.0 23.0 34.0 34.0
            & $DrawEllipse $ptGold 1.8 39.5 23.5 17.0 33.0
            & $DrawLine $ptGold 2.0 32.0 40.0 64.0 40.0
            & $DrawLine $ptGold 2.0 35.0 28.0 61.0 52.0
            # Red outer shield + gold castle dots + white inner shield + 5 blue quinas
            $shOut = & $NewShieldPath 38.5 28.5 19.0 23.5 "iberian"
            $brR = New-Object System.Drawing.SolidBrush($ptRed)
            $g.FillPath($brR, $shOut)
            $brR.Dispose()
            $pnG = New-Object System.Drawing.Pen($ptGold, 1.3)
            $g.DrawPath($pnG, $shOut)
            $pnG.Dispose()
            $shOut.Dispose()
            foreach ($cp in @(@(40.2, 30.2), @(47.0, 30.2), @(53.8, 30.2), @(40.2, 38.5), @(53.8, 38.5), @(42.2, 46.5), @(51.8, 46.5))) {
                & $FillRect $ptGold ([single]$cp[0]) ([single]$cp[1]) 2.1 2.1
            }
            $shIn = & $NewShieldPath 42.5 33.0 11.0 14.0 "iberian"
            $brW = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
            $g.FillPath($brW, $shIn)
            $brW.Dispose()
            $shIn.Dispose()
            foreach ($qp in @(@(46.8, 34.6), @(46.8, 38.6), @(46.8, 42.6), @(43.6, 38.6), @(50.0, 38.6))) {
                & $FillRect $ptBlue ([single]$qp[0]) ([single]$qp[1]) 2.4 2.8
            }
        }
        "pt-br" {
            # Brazil: green field, yellow diamond, blue globe, curved white equatorial band & stars
            $brBlue = & $Col 0 39 118
            & $FillRect (& $Col 0 156 59) 0.0 0.0 $W $H
            & $FillPoly (& $Col 255 223 0) ([System.Drawing.PointF[]]@((& $Pt 60 8), (& $Pt 110 40), (& $Pt 60 72), (& $Pt 10 40)))
            $globePath = New-Object System.Drawing.Drawing2D.GraphicsPath
            $globePath.AddEllipse([single]41.0, [single]21.0, [single]38.0, [single]38.0)
            $brB = New-Object System.Drawing.SolidBrush($brBlue)
            $g.FillPath($brB, $globePath)
            $brB.Dispose()
            $svClip = $g.Save()
            $g.SetClip($globePath, [System.Drawing.Drawing2D.CombineMode]::Intersect)
            $pnBand = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [single]4.4)
            $g.DrawArc($pnBand, [single]13.0, [single]36.0, [single]76.0, [single]62.0, [single]215.0, [single]105.0)
            $pnBand.Dispose()
            # Stars (Spica above band + Southern Cross & constellation below)
            foreach ($st in @(@(64.5, 31.5), @(58.5, 45.0), @(58.5, 51.0), @(54.5, 48.0), @(62.5, 47.5), @(48.5, 44.5), @(69.0, 49.5))) {
                & $FillEllipse ([System.Drawing.Color]::White) ([single]$st[0]) ([single]$st[1]) 2.1 2.1
            }
            $g.Restore($svClip)
            $globePath.Dispose()
        }
        "ja-jp" {
            $g.Clear([System.Drawing.Color]::White)
            & $FillEllipse (& $Col 188 0 45) 37.0 17.0 46.0 46.0
        }
        "ko-kr" {
            # South Korea: white field, true S-curved red/blue Taegeuk + all 4 angled black corner trigrams
            $krRed   = & $Col 205 46 58
            $krBlue  = & $Col 0 71 160
            $krBlack = & $Col 15 15 15
            $g.Clear([System.Drawing.Color]::White)
            $stT = $g.Save()
            $g.TranslateTransform([single]60.0, [single]40.0)
            $g.RotateTransform([single]33.7)
            $brR = New-Object System.Drawing.SolidBrush($krRed)
            $brB = New-Object System.Drawing.SolidBrush($krBlue)
            $g.FillPie($brR, [single]-18.0, [single]-18.0, [single]36.0, [single]36.0, [single]180.0, [single]180.0)
            $g.FillPie($brB, [single]-18.0, [single]-18.0, [single]36.0, [single]36.0, [single]0.0, [single]180.0)
            $g.FillEllipse($brR, [single]-18.0, [single]-9.0, [single]18.0, [single]18.0)
            $g.FillEllipse($brB, [single]0.0, [single]-9.0, [single]18.0, [single]18.0)
            $brR.Dispose(); $brB.Dispose()
            $g.Restore($stT)

            # Helper to draw each 3-bar trigram rotated along the corner diagonal
            $DrawTrigram = {
                param([single]$tx, [single]$ty, [single]$rotDeg, [bool[]]$broken)
                $sv = $g.Save()
                $g.TranslateTransform($tx, $ty)
                $g.RotateTransform($rotDeg)
                for ($bi = 0; $bi -lt 3; $bi++) {
                    $by = [single](-5.2 + ($bi * 4.2))
                    if ($broken[$bi]) {
                        & $FillRect $krBlack -10.0 $by 8.6 2.6
                        & $FillRect $krBlack 1.4 $by 8.6 2.6
                    } else {
                        & $FillRect $krBlack -10.0 $by 20.0 2.6
                    }
                }
                $g.Restore($sv)
            }
            # TL Geon (3 solid), BR Gon (3 broken), TR Gam (broken-solid-broken), BL Ri (solid-broken-solid)
            & $DrawTrigram 29.0 20.5 -56.3 @($false, $false, $false)
            & $DrawTrigram 91.0 59.5 -56.3 @($true, $true, $true)
            & $DrawTrigram 91.0 20.5 56.3  @($true, $false, $true)
            & $DrawTrigram 29.0 59.5 56.3  @($false, $true, $false)
        }
        "kk-kz" {
            # Kazakhstan: sky blue, golden vertical hoist ornament, 16-rayed golden sun & soaring steppe eagle
            $kzGold = & $Col 254 197 12
            & $FillRect (& $Col 0 175 202) 0.0 0.0 $W $H
            # Left ornamental vertical motif
            & $FillRect $kzGold 6.0 4.0 2.2 72.0
            foreach ($oy in @(10.0, 22.0, 34.0, 46.0, 58.0, 70.0)) {
                & $FillPoly $kzGold ([System.Drawing.PointF[]]@((& $Pt 12.5 ($oy - 4.5)), (& $Pt 16.5 $oy), (& $Pt 12.5 ($oy + 4.5)), (& $Pt 8.5 $oy)))
            }
            # Sun with 16 rays
            & $DrawStar $kzGold 65.0 33.0 17.5 11.2 16 -90.0
            & $FillEllipse $kzGold 54.0 22.0 22.0 22.0
            # Soaring steppe eagle beneath sun (bold wings)
            $eaglePts = [System.Drawing.PointF[]]@(
                (& $Pt 65 54), (& $Pt 55 53), (& $Pt 44 47), (& $Pt 37 41), (& $Pt 41 53),
                (& $Pt 51 60), (& $Pt 60 62), (& $Pt 65 68), (& $Pt 70 62), (& $Pt 79 60),
                (& $Pt 89 53), (& $Pt 93 41), (& $Pt 86 47), (& $Pt 75 53)
            )
            & $FillPoly $kzGold $eaglePts
        }
        "mk-mk" {
            # North Macedonia: red field, 8 widening golden rays (wrapping corners symmetrically) + fimbriated sun
            $mkRed  = & $Col 210 0 0
            $mkGold = & $Col 255 230 0
            & $FillRect $mkRed 0.0 0.0 $W $H
            foreach ($ray in @(
                @((& $Pt 60 40), (& $Pt 0 13), (& $Pt 0 0), (& $Pt 19 0)),
                @((& $Pt 60 40), (& $Pt 101 0), (& $Pt 120 0), (& $Pt 120 13)),
                @((& $Pt 60 40), (& $Pt 120 67), (& $Pt 120 80), (& $Pt 101 80)),
                @((& $Pt 60 40), (& $Pt 19 80), (& $Pt 0 80), (& $Pt 0 67)),
                @((& $Pt 60 40), (& $Pt 53 0), (& $Pt 67 0)),
                @((& $Pt 60 40), (& $Pt 53 80), (& $Pt 67 80)),
                @((& $Pt 60 40), (& $Pt 0 33), (& $Pt 0 47)),
                @((& $Pt 60 40), (& $Pt 120 33), (& $Pt 120 47))
            )) {
                & $FillPoly $mkGold ([System.Drawing.PointF[]]$ray)
            }
            & $FillEllipse $mkRed 45.0 25.0 30.0 30.0
            & $FillEllipse $mkGold 48.0 28.0 24.0 24.0
        }
        "el-gr" {
            # Greece: 9 exact equal alternating stripes + square blue canton with white cross
            $grBlue = & $Col 13 94 175
            $sh = [single]($H / 9.0)
            & $FillRect $grBlue 0.0 0.0 $W $H
            foreach ($idxW in @(1, 3, 5, 7)) {
                & $FillRect ([System.Drawing.Color]::White) 0.0 ([single]($idxW * $sh)) $W ([single]($sh + 0.3))
            }
            $cant = [single]($sh * 5.0)
            & $FillRect $grBlue 0.0 0.0 $cant $cant
            & $FillRect ([System.Drawing.Color]::White) ([single]($sh * 2.0)) 0.0 $sh $cant
            & $FillRect ([System.Drawing.Color]::White) 0.0 ([single]($sh * 2.0)) $cant $sh
        }
        "he-il" {
            # Israel: white field, two blue horizontal bands + crisp 6-pointed Star of David
            $ilBlue = & $Col 0 56 184
            $g.Clear([System.Drawing.Color]::White)
            & $FillRect $ilBlue 0.0 9.0 $W 11.0
            & $FillRect $ilBlue 0.0 60.0 $W 11.0
            $rStar = [single]15.5
            $triUp = New-Object 'System.Drawing.PointF[]' 3
            $triDn = New-Object 'System.Drawing.PointF[]' 3
            for ($ti = 0; $ti -lt 3; $ti++) {
                $a1 = ((-90.0 + ($ti * 120.0)) * [math]::PI) / 180.0
                $a2 = ((90.0 + ($ti * 120.0)) * [math]::PI) / 180.0
                $triUp[$ti] = & $Pt ([single](60.0 + ($rStar * [math]::Cos($a1)))) ([single](40.0 + ($rStar * [math]::Sin($a1))))
                $triDn[$ti] = & $Pt ([single](60.0 + ($rStar * [math]::Cos($a2)))) ([single](40.0 + ($rStar * [math]::Sin($a2))))
            }
            & $DrawPoly $ilBlue 2.8 $triUp
            & $DrawPoly $ilBlue 2.8 $triDn
        }
        "ar-sa" {
            # Saudi Arabia: green field, organic stylized Thuluth Arabic calligraphy & white sword pointing left
            & $FillRect (& $Col 0 108 53) 0.0 0.0 $W $H
            $pnCal = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [single]2.4)
            $pnCal.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
            $pnCal.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
            $pnCal.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
            # Upper curved calligraphic flourishes (La ilaha illa Allah)
            $g.DrawCurve($pnCal, [System.Drawing.PointF[]]@((& $Pt 22 31), (& $Pt 28 35), (& $Pt 37 32), (& $Pt 45 35)))
            $g.DrawCurve($pnCal, [System.Drawing.PointF[]]@((& $Pt 49 34), (& $Pt 58 31), (& $Pt 66 35), (& $Pt 74 32)))
            $g.DrawCurve($pnCal, [System.Drawing.PointF[]]@((& $Pt 78 34), (& $Pt 86 31), (& $Pt 93 34), (& $Pt 98 30)))
            # Organic slanted & varied-height alif/lam ascenders
            foreach ($as in @(@(25,21,26,33), @(32,19,31,34), @(41,23,40,34), @(52,19,53,33), @(59,22,58,33), @(69,19,68,34), @(82,20,81,33), @(89,18,88,33), @(96,21,95,31))) {
                $g.DrawLine($pnCal, [single]$as[0], [single]$as[1], [single]$as[2], [single]$as[3])
            }
            # Lower calligraphic register (Muhammadur Rasulullah)
            $g.DrawCurve($pnCal, [System.Drawing.PointF[]]@((& $Pt 25 44), (& $Pt 34 41), (& $Pt 43 45), (& $Pt 52 42)))
            $g.DrawCurve($pnCal, [System.Drawing.PointF[]]@((& $Pt 57 44), (& $Pt 68 41), (& $Pt 79 45), (& $Pt 93 42)))
            foreach ($bs in @(@(30,38,31,43), @(46,37,45,43), @(63,37,62,43), @(76,38,75,44), @(88,37,87,43))) {
                $g.DrawLine($pnCal, [single]$bs[0], [single]$bs[1], [single]$bs[2], [single]$bs[3])
            }
            $pnCal.Dispose()
            # Delicate calligraphic diacritic marks
            foreach ($dt in @(@(36,24), @(47,25), @(63,25), @(75,24), @(37,47), @(69,47), @(83,47))) {
                & $FillEllipse ([System.Drawing.Color]::White) ([single]$dt[0]) ([single]$dt[1]) 2.4 2.0
            }
            # White sword pointing left (blade + crossguard + hilt)
            & $FillPoly ([System.Drawing.Color]::White) ([System.Drawing.PointF[]]@(
                (& $Pt 20 58.0), (& $Pt 27 55.8), (& $Pt 87 55.8), (& $Pt 87 60.0), (& $Pt 27 60.0)
            ))
            & $FillRect ([System.Drawing.Color]::White) 86.5 52.0 3.0 11.8
            & $FillRect ([System.Drawing.Color]::White) 89.5 56.2 8.5 3.4
        }
        "tr-tr" {
            # Turkey: red field, crisp white crescent & 5-pointed star pointing left into crescent opening
            $trRed = & $Col 227 10 23
            & $FillRect $trRed 0.0 0.0 $W $H
            & $FillEllipse ([System.Drawing.Color]::White) 23.0 20.0 40.0 40.0
            & $FillEllipse $trRed 32.5 24.0 32.0 32.0
            & $DrawStar ([System.Drawing.Color]::White) 66.0 40.0 10.5 4.1 5 180.0
        }
        "vi-vn" {
            # Vietnam: red field + large centered golden 5-pointed star
            & $FillRect (& $Col 218 37 29) 0.0 0.0 $W $H
            & $DrawStar (& $Col 255 255 0) 60.0 40.0 23.0 8.8 5 -90.0
        }
        "zh-cn" {
            # China: red field + 1 large 5-pointed star & 4 angled smaller 5-pointed stars
            $cnGold = & $Col 255 222 0
            & $FillRect (& $Col 238 28 37) 0.0 0.0 $W $H
            & $DrawStar $cnGold 21.0 21.0 11.8 4.5 5 -90.0
            & $DrawStar $cnGold 40.0 9.8  4.8 1.9 5 -67.0
            & $DrawStar $cnGold 48.0 18.5 4.8 1.9 5 -45.0
            & $DrawStar $cnGold 48.0 30.5 4.8 1.9 5 -90.0
            & $DrawStar $cnGold 40.0 39.2 4.8 1.9 5 -67.0
        }
        "zh-tw" {
            # Taiwan: red field, blue canton + 12-rayed White Sun with blue ring
            $twBlue = & $Col 0 0 149
            & $FillRect (& $Col 254 0 0) 0.0 0.0 $W $H
            & $FillRect $twBlue 0.0 0.0 60.0 40.0
            & $DrawStar ([System.Drawing.Color]::White) 30.0 20.0 15.0 7.6 12 -90.0
            & $FillEllipse $twBlue 21.5 11.5 17.0 17.0
            & $FillEllipse ([System.Drawing.Color]::White) 23.3 13.3 13.4 13.4
        }
        "ms-my" {
            # Malaysia: 14 exact red/white stripes + blue canton with golden crescent & 14-pointed Federal Star
            $myBlue = & $Col 1 0 102
            $myGold = & $Col 255 204 0
            $sh = [single]($H / 14.0)
            & $FillRect (& $Col 204 0 1) 0.0 0.0 $W $H
            foreach ($idxW in @(1, 3, 5, 7, 9, 11, 13)) {
                & $FillRect ([System.Drawing.Color]::White) 0.0 ([single]($idxW * $sh)) $W ([single]($sh + 0.3))
            }
            $cantH = [single]($sh * 8.0)
            & $FillRect $myBlue 0.0 0.0 60.0 $cantH
            & $FillEllipse $myGold 9.5 8.8 28.0 28.0
            & $FillEllipse $myBlue 15.8 11.2 23.2 23.2
            & $DrawStar $myGold 43.0 22.8 11.2 4.8 14 -90.0
        }
        default {
            # en-US: 13 exact alternating stripes + blue canton with staggered white star field
            $sh = [single]($H / 13.0)
            & $FillRect (& $Col 178 34 52) 0.0 0.0 $W $H
            foreach ($idxW in @(1, 3, 5, 7, 9, 11)) {
                & $FillRect ([System.Drawing.Color]::White) 0.0 ([single]($idxW * $sh)) $W ([single]($sh + 0.3))
            }
            $cantH = [single]($sh * 7.0)
            & $FillRect (& $Col 60 59 110) 0.0 0.0 54.0 $cantH
            # 5 staggered rows of crisp white stars (5-4-5-4-5)
            for ($r = 0; $r -lt 5; $r++) {
                $cols = if (($r % 2) -eq 0) { 5 } else { 4 }
                $sy = [single](5.4 + ($r * 8.0))
                $startX = if ($cols -eq 5) { [single]6.5 } else { [single]11.6 }
                for ($k = 0; $k -lt $cols; $k++) {
                    & $DrawStar ([System.Drawing.Color]::White) ([single]($startX + ($k * 10.2))) $sy 2.6 1.1 5 -90.0
                }
            }
        }
    }

    # Restore native pixel coordinates for crisp bottom-right code badge and tile borders
    $g.ResetTransform()
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Default
    $Width = $outW
    $Height = $outH

    # Short 2-letter code displayed in the bottom-right corner of the flag (e.g. US instead of en-US)
    $labelCode = switch ($c) {
        "ca-es"      { "CA" }
        "eu-es"      { "EU" }
        "gl-es"      { "GL" }
        "cy-gb"      { "CY" }
        "sr-latn-cs" { "SR" }
        "sr-cyrl-cs" { "RS" }
        default      { $fl }
    }

    $pillW = [math]::Min(($Width - 8), 23)
    $pillH = 14
    $pillPadR = 2
    $pillPadB = 2
    $pillX = [math]::Max(2, ($Width - $pillW - $pillPadR))
    $pillY = [math]::Max(2, ($Height - $pillH - $pillPadB))
    $pillMidY = $pillY + [int]($pillH / 2)

    if ($IsBaseSelector) {
        $bPillW = [math]::Min(($Width - 6), 31)
        $bPillX = [math]::Max(2, ($Width - $bPillW - $pillPadR))
        $bPill = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 15, 23, 42))
        $g.FillRectangle($bPill, $bPillX, $pillY, $bPillW, $pillH)
        $bPill.Dispose()

        $font = New-Object System.Drawing.Font("Segoe UI Bold", 7.8, [System.Drawing.FontStyle]::Bold)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = [System.Drawing.StringAlignment]::Center
        $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
        $bTxt = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(254, 240, 138))
        $rectF = New-Object System.Drawing.RectangleF($bPillX, $pillY, ($bPillW - 9), $pillH)
        $g.DrawString($labelCode, $font, $bTxt, $rectF, $sf)

        $triPts = [System.Drawing.Point[]]@(
            (New-Object System.Drawing.Point(($bPillX + $bPillW - 9), ($pillMidY - 2))),
            (New-Object System.Drawing.Point(($bPillX + $bPillW - 3), ($pillMidY - 2))),
            (New-Object System.Drawing.Point(($bPillX + $bPillW - 6), ($pillMidY + 2)))
        )
        $g.FillPolygon($bTxt, $triPts)
        $bTxt.Dispose(); $sf.Dispose(); $font.Dispose()

        $pInner = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(254, 240, 138), 1)
        $g.DrawRectangle($pInner, 2, 2, ($Width - 5), ($Height - 5))
        $pInner.Dispose()

        $pOuter = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(217, 119, 6), 2)
        $g.DrawRectangle($pOuter, 1, 1, ($Width - 2), ($Height - 2))
        $pOuter.Dispose()
    } elseif (-not $Selected) {
        # Unselected: slightly grayed out ("lekko wyszarzone")
        $bWash = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(145, 226, 232, 240))
        $g.FillRectangle($bWash, 0, 0, $Width, $Height)
        $bWash.Dispose()

        $bPill = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(155, 71, 85, 105))
        $g.FillRectangle($bPill, $pillX, $pillY, $pillW, $pillH)
        $bPill.Dispose()

        $font = New-Object System.Drawing.Font("Segoe UI Semibold", 7.8, [System.Drawing.FontStyle]::Bold)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = [System.Drawing.StringAlignment]::Center
        $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
        $bTxt = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(241, 245, 249))
        $rectF = New-Object System.Drawing.RectangleF($pillX, $pillY, $pillW, $pillH)
        $g.DrawString($labelCode, $font, $bTxt, $rectF, $sf)
        $bTxt.Dispose(); $sf.Dispose(); $font.Dispose()

        $pBorder = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(180, 192, 206), 1)
        $g.DrawRectangle($pBorder, 0, 0, ($Width - 1), ($Height - 1))
        $pBorder.Dispose()
    } else {
        # Selected: vivid flag, dark high-contrast bottom-right badge, and bold border
        $bPill = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(205, 15, 23, 42))
        $g.FillRectangle($bPill, $pillX, $pillY, $pillW, $pillH)
        $bPill.Dispose()

        $font = New-Object System.Drawing.Font("Segoe UI Bold", 8.0, [System.Drawing.FontStyle]::Bold)
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = [System.Drawing.StringAlignment]::Center
        $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
        $bTxt = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(254, 240, 138))
        $rectF = New-Object System.Drawing.RectangleF($pillX, $pillY, $pillW, $pillH)
        $g.DrawString($labelCode, $font, $bTxt, $rectF, $sf)
        $bTxt.Dispose(); $sf.Dispose(); $font.Dispose()

        $pInner = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1)
        $g.DrawRectangle($pInner, 2, 2, ($Width - 5), ($Height - 5))
        $pInner.Dispose()

        $pOuter = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(0, 114, 198), 2)
        $g.DrawRectangle($pOuter, 1, 1, ($Width - 2), ($Height - 2))
        $pOuter.Dispose()
    }

    $g.Dispose()
    return $bmp
}

# ==============================================================================
# CENTRALIZED GDI / IDISPOSABLE RESOURCE TRACKING & RECURSIVE CLEANUP
# ==============================================================================
function New-SPGuiDisposableRegistry {
    [CmdletBinding()]
    param()
    return (New-Object 'System.Collections.Generic.List[object]')
}

function Register-SPGuiDisposable {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]$Registry,
        [Parameter(Mandatory = $false)]$Resource
    )
    if ($null -ne $Registry -and $null -ne $Resource) {
        if (-not $Registry.Contains($Resource)) {
            $Registry.Add($Resource)
        }
    }
    return $Resource
}

function Dispose-SPGuiResources {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)][System.Windows.Forms.Form]$Form,
        [Parameter(Mandatory = $false)]$Disposables
    )
    $seen = New-Object 'System.Collections.Generic.HashSet[int]'
    $defFont = try { [System.Drawing.SystemFonts]::DefaultFont } catch { $null }

    $tryDispose = {
        param($Obj)
        if ($null -eq $Obj) { return }
        if ($defFont -and [object]::ReferenceEquals($Obj, $defFont)) { return }
        $hc = [System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($Obj)
        if (-not $seen.Add($hc)) { return }
        try {
            if ($Obj -is [System.Windows.Forms.Timer]) {
                try { $Obj.Stop() } catch { $null = $_ }
            }
            if ($Obj -is [System.IDisposable]) {
                $Obj.Dispose()
            }
        } catch { $null = $_ }
    }

    if ($Disposables) {
        for ($i = ($Disposables.Count - 1); $i -ge 0; $i--) {
            & $tryDispose $Disposables[$i]
        }
        try { $Disposables.Clear() } catch { $null = $_ }
    }

    if ($Form) {
        $queue = New-Object 'System.Collections.Generic.Queue[System.Windows.Forms.Control]'
        $queue.Enqueue($Form)
        $fontsToDispose = New-Object 'System.Collections.Generic.List[object]'
        $imagesToDispose = New-Object 'System.Collections.Generic.List[object]'
        $menusToDispose = New-Object 'System.Collections.Generic.List[object]'

        while ($queue.Count -gt 0) {
            $ctl = $queue.Dequeue()
            if (-not $ctl) { continue }
            try {
                if ($ctl.Font -and (-not [object]::ReferenceEquals($ctl.Font, $defFont))) {
                    $fontsToDispose.Add($ctl.Font)
                }
            } catch { $null = $_ }
            try {
                if ($ctl.BackgroundImage) { $imagesToDispose.Add($ctl.BackgroundImage) }
            } catch { $null = $_ }
            try {
                if ($ctl -is [System.Windows.Forms.PictureBox] -and $ctl.Image) { $imagesToDispose.Add($ctl.Image) }
                elseif ($ctl -is [System.Windows.Forms.ButtonBase] -and $ctl.Image) { $imagesToDispose.Add($ctl.Image) }
            } catch { $null = $_ }
            try {
                if ($ctl.ContextMenuStrip) { $menusToDispose.Add($ctl.ContextMenuStrip) }
            } catch { $null = $_ }
            try {
                foreach ($child in $ctl.Controls) {
                    $queue.Enqueue($child)
                }
            } catch { $null = $_ }
        }

        foreach ($m in $menusToDispose)   { & $tryDispose $m }
        foreach ($im in $imagesToDispose) { & $tryDispose $im }
        foreach ($fn in $fontsToDispose)  { & $tryDispose $fn }
    }
}

# ==============================================================================
# BACKGROUND RUNSPACE WORKER FOR NON-BLOCKING WINFORMS OPERATIONS
# ==============================================================================
function Start-SPGuiBackgroundWork {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][scriptblock]$WorkScript,
        [hashtable]$Parameters = @{},
        [scriptblock]$OnProgress = $null,
        [scriptblock]$OnCompleted = $null,
        [scriptblock]$OnError = $null,
        [scriptblock]$OnFinally = $null,
        [int]$PollIntervalMs = 50,
        $WorkerList = $null
    )
    $syncState = [hashtable]::Synchronized(@{
        Cancel      = $false
        ProgressPct = 0.0
        Status      = ""
        LogQueue    = (New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]')
    })

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions  = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable("SyncState", $syncState)
    foreach ($kv in $Parameters.GetEnumerator()) {
        $rs.SessionStateProxy.SetVariable([string]$kv.Key, $kv.Value)
    }

    $ps = [System.Management.Automation.PowerShell]::Create()
    $ps.Runspace = $rs
    $null = $ps.AddScript($WorkScript.ToString())
    $asyncResult = $ps.BeginInvoke()

    $pollTimer = New-Object System.Windows.Forms.Timer
    $pollTimer.Interval = [math]::Max(20, $PollIntervalMs)

    $handle = [PSCustomObject]@{
        SyncState   = $syncState
        Runspace    = $rs
        PowerShell  = $ps
        AsyncResult = $asyncResult
        PollTimer   = $pollTimer
        OnProgress  = $OnProgress
        OnCompleted = $OnCompleted
        OnError     = $OnError
        OnFinally   = $OnFinally
        WorkerList  = $WorkerList
        IsCompleted = $false
    }
    if ($WorkerList) { $null = $WorkerList.Add($handle) }

    $pollTimer.Tag = $handle
    $pollTimer.Add_Tick({
        param($senderObj, $e)
        $h = $senderObj.Tag
        if (-not $h -or $h.IsCompleted) { return }
        if ($h.OnProgress) {
            try { & $h.OnProgress $h.SyncState } catch { $null = $_ }
        }
        if ($h.AsyncResult.IsCompleted) {
            $h.IsCompleted = $true
            try { $h.PollTimer.Stop() } catch { $null = $_ }
            $resultOut = $null
            $caughtErr = $null
            try {
                $resultOut = $h.PowerShell.EndInvoke($h.AsyncResult)
                if ($h.PowerShell.HadErrors -and $h.PowerShell.Streams.Error.Count -gt 0) {
                    $caughtErr = $h.PowerShell.Streams.Error[0]
                }
            } catch {
                $caughtErr = $_
            } finally {
                try { $h.PowerShell.Dispose() } catch { $null = $_ }
                try { $h.Runspace.Close(); $h.Runspace.Dispose() } catch { $null = $_ }
                try { $h.PollTimer.Dispose() } catch { $null = $_ }
                if ($h.WorkerList) { try { $null = $h.WorkerList.Remove($h) } catch { $null = $_ } }
            }
            if ($caughtErr) {
                if ($h.OnError) { try { & $h.OnError $caughtErr } catch { $null = $_ } }
            } else {
                if ($h.OnCompleted) { try { & $h.OnCompleted $resultOut $h.SyncState } catch { $null = $_ } }
            }
            if ($h.OnFinally) { try { & $h.OnFinally $h.SyncState } catch { $null = $_ } }
        }
    })
    $pollTimer.Start()
    return $handle
}

function Stop-SPGuiBackgroundWork {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]$Handle
    )
    if (-not $Handle) { return }
    try {
        if ($Handle.SyncState) { $Handle.SyncState.Cancel = $true }
    } catch { $null = $_ }
    if (-not $Handle.IsCompleted) {
        $Handle.IsCompleted = $true
        try { if ($Handle.PollTimer) { $Handle.PollTimer.Stop(); $Handle.PollTimer.Dispose() } } catch { $null = $_ }
        try { if ($Handle.PowerShell) { $Handle.PowerShell.Stop(); $Handle.PowerShell.Dispose() } } catch { $null = $_ }
        try { if ($Handle.Runspace) { $Handle.Runspace.Close(); $Handle.Runspace.Dispose() } } catch { $null = $_ }
        if ($Handle.WorkerList) { try { $null = $Handle.WorkerList.Remove($Handle) } catch { $null = $_ } }
    }
}
