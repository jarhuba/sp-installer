<#
.SYNOPSIS
    Tab 2 (Component Downloads) & Tab 3 (.NET 3.5 SxS / ISO / 7-Zip) controls, methods, and events.
.NOTES
    Module:   Tab.Download.ps1 (dot-sourced inside New-SPInstallerWindow)
    Encoding: UTF-8 with BOM
#>

function Initialize-SPGuiTabDownloadControls {
    # ==============================================================================
    # TAB 3: .NET 3.5 SOURCE (SXS, ISO/IMG & 7-ZIP) (UNNUMBERED)
    # ==============================================================================
    $tabSxs = New-Object System.Windows.Forms.TabPage
    $tabSxs.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabSxs.AutoScroll = $true

    $pnlSxsNotice = New-Object System.Windows.Forms.Panel
    $pnlSxsNotice.Location = New-Object System.Drawing.Point(16, 12)
    $pnlSxsNotice.Size = New-Object System.Drawing.Size(1170, 76)
    $pnlSxsNotice.BackColor = [System.Drawing.Color]::FromArgb(239, 246, 255)
    $pnlSxsNotice.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $tabSxs.Controls.Add($pnlSxsNotice)

    $lblSxsNotice1 = New-Object System.Windows.Forms.Label
    $lblSxsNotice1.Location = New-Object System.Drawing.Point(14, 8)
    $lblSxsNotice1.Size = New-Object System.Drawing.Size(1140, 32)
    $lblSxsNotice1.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblSxsNotice1.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $pnlSxsNotice.Controls.Add($lblSxsNotice1)

    $lblSxsNotice2 = New-Object System.Windows.Forms.Label
    $lblSxsNotice2.Location = New-Object System.Drawing.Point(14, 44)
    $lblSxsNotice2.Size = New-Object System.Drawing.Size(1140, 22)
    $lblSxsNotice2.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSxsNotice2.ForeColor = [System.Drawing.Color]::FromArgb(15, 118, 110)
    $pnlSxsNotice.Controls.Add($lblSxsNotice2)

    $grp7z = New-Object System.Windows.Forms.GroupBox
    $grp7z.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grp7z.Location = New-Object System.Drawing.Point(16, 96)
    $grp7z.Size = New-Object System.Drawing.Size(1170, 78)
    $tabSxs.Controls.Add($grp7z)

    $lbl7zStatus = New-Object System.Windows.Forms.Label
    $lbl7zStatus.Location = New-Object System.Drawing.Point(16, 26)
    $lbl7zStatus.Size = New-Object System.Drawing.Size(780, 40)
    $lbl7zStatus.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $grp7z.Controls.Add($lbl7zStatus)

    $btnPrepare7z = New-Object System.Windows.Forms.Button
    $btnPrepare7z.Size = New-Object System.Drawing.Size(240, 32)
    $btnPrepare7z.Location = New-Object System.Drawing.Point(900, 26)
    $btnPrepare7z.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnPrepare7z.ForeColor = [System.Drawing.Color]::White
    $btnPrepare7z.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnPrepare7z.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPrepare7z.FlatAppearance.BorderSize = 0
    $btnPrepare7z.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grp7z.Controls.Add($btnPrepare7z)

    $grpIso = New-Object System.Windows.Forms.GroupBox
    $grpIso.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpIso.Location = New-Object System.Drawing.Point(16, 184)
    $grpIso.Size = New-Object System.Drawing.Size(1170, 140)
    $tabSxs.Controls.Add($grpIso)

    $lblIsoNotice = New-Object System.Windows.Forms.Label
    $lblIsoNotice.Location = New-Object System.Drawing.Point(16, 24)
    $lblIsoNotice.Size = New-Object System.Drawing.Size(800, 18)
    $lblIsoNotice.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblIsoNotice.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $grpIso.Controls.Add($lblIsoNotice)

    $lblIsoFile = New-Object System.Windows.Forms.Label
    $lblIsoFile.Location = New-Object System.Drawing.Point(16, 52)
    $lblIsoFile.AutoSize = $true
    $grpIso.Controls.Add($lblIsoFile)

    $txtIsoPath = New-Object System.Windows.Forms.TextBox
    $txtIsoPath.Location = New-Object System.Drawing.Point(180, 48)
    $txtIsoPath.Size = New-Object System.Drawing.Size(660, 23)
    $grpIso.Controls.Add($txtIsoPath)

    $btnBrowseIso = New-Object System.Windows.Forms.Button
    $btnBrowseIso.Location = New-Object System.Drawing.Point(850, 47)
    $btnBrowseIso.Size = New-Object System.Drawing.Size(110, 26)
    $btnBrowseIso.BackColor = [System.Drawing.Color]::White
    $btnBrowseIso.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnBrowseIso.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $grpIso.Controls.Add($btnBrowseIso)

    $btnExtractIso = New-Object System.Windows.Forms.Button
    $btnExtractIso.Size = New-Object System.Drawing.Size(260, 30)
    $btnExtractIso.Location = New-Object System.Drawing.Point(180, 84)
    $btnExtractIso.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnExtractIso.ForeColor = [System.Drawing.Color]::White
    $btnExtractIso.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnExtractIso.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExtractIso.FlatAppearance.BorderSize = 0
    $btnExtractIso.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpIso.Controls.Add($btnExtractIso)

    $lblIsoDetectedInfo = New-Object System.Windows.Forms.Label
    $lblIsoDetectedInfo.Location = New-Object System.Drawing.Point(455, 80)
    $lblIsoDetectedInfo.Size = New-Object System.Drawing.Size(700, 40)
    $lblIsoDetectedInfo.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblIsoDetectedInfo.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $grpIso.Controls.Add($lblIsoDetectedInfo)

    $grpManual = New-Object System.Windows.Forms.GroupBox
    $grpManual.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpManual.Location = New-Object System.Drawing.Point(16, 334)
    $grpManual.Size = New-Object System.Drawing.Size(1170, 90)
    $tabSxs.Controls.Add($grpManual)

    $lblManualPath = New-Object System.Windows.Forms.Label
    $lblManualPath.Location = New-Object System.Drawing.Point(16, 28)
    $lblManualPath.AutoSize = $true
    $grpManual.Controls.Add($lblManualPath)

    $txtManualPath = New-Object System.Windows.Forms.TextBox
    $txtManualPath.Location = New-Object System.Drawing.Point(180, 25)
    $txtManualPath.Size = New-Object System.Drawing.Size(660, 23)
    $grpManual.Controls.Add($txtManualPath)

    $btnBrowseManual = New-Object System.Windows.Forms.Button
    $btnBrowseManual.Location = New-Object System.Drawing.Point(850, 24)
    $btnBrowseManual.Size = New-Object System.Drawing.Size(110, 26)
    $btnBrowseManual.BackColor = [System.Drawing.Color]::White
    $btnBrowseManual.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnBrowseManual.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $grpManual.Controls.Add($btnBrowseManual)

    $btnCopyManual = New-Object System.Windows.Forms.Button
    $btnCopyManual.Size = New-Object System.Drawing.Size(260, 26)
    $btnCopyManual.Location = New-Object System.Drawing.Point(180, 56)
    $btnCopyManual.BackColor = [System.Drawing.Color]::White
    $btnCopyManual.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyManual.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnCopyManual.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpManual.Controls.Add($btnCopyManual)

    $lblManualDetectedInfo = New-Object System.Windows.Forms.Label
    $lblManualDetectedInfo.Location = New-Object System.Drawing.Point(455, 53)
    $lblManualDetectedInfo.Size = New-Object System.Drawing.Size(700, 32)
    $lblManualDetectedInfo.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblManualDetectedInfo.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $grpManual.Controls.Add($lblManualDetectedInfo)

    $grpSxsStatus = New-Object System.Windows.Forms.GroupBox
    $grpSxsStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Location = New-Object System.Drawing.Point(16, 434)
    $grpSxsStatus.Size = New-Object System.Drawing.Size(1170, 152)
    $tabSxs.Controls.Add($grpSxsStatus)

    $lblStatus2012 = New-Object System.Windows.Forms.Label
    $lblStatus2012.Location = New-Object System.Drawing.Point(20, 20)
    $lblStatus2012.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatus2012.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatus2012)

    $lblStatus2016 = New-Object System.Windows.Forms.Label
    $lblStatus2016.Location = New-Object System.Drawing.Point(395, 20)
    $lblStatus2016.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatus2016.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatus2016)

    $lblStatus2019 = New-Object System.Windows.Forms.Label
    $lblStatus2019.Location = New-Object System.Drawing.Point(770, 20)
    $lblStatus2019.Size = New-Object System.Drawing.Size(385, 38)
    $lblStatus2019.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatus2019)

    $lblStatus2022 = New-Object System.Windows.Forms.Label
    $lblStatus2022.Location = New-Object System.Drawing.Point(20, 62)
    $lblStatus2022.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatus2022.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatus2022)

    $lblStatus2025 = New-Object System.Windows.Forms.Label
    $lblStatus2025.Location = New-Object System.Drawing.Point(395, 62)
    $lblStatus2025.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatus2025.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatus2025)

    $lblStatusWin7 = New-Object System.Windows.Forms.Label
    $lblStatusWin7.Location = New-Object System.Drawing.Point(770, 62)
    $lblStatusWin7.Size = New-Object System.Drawing.Size(385, 38)
    $lblStatusWin7.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatusWin7)

    $lblStatusWin81 = New-Object System.Windows.Forms.Label
    $lblStatusWin81.Location = New-Object System.Drawing.Point(20, 104)
    $lblStatusWin81.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatusWin81.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatusWin81)

    $lblStatusWin10 = New-Object System.Windows.Forms.Label
    $lblStatusWin10.Location = New-Object System.Drawing.Point(395, 104)
    $lblStatusWin10.Size = New-Object System.Drawing.Size(365, 38)
    $lblStatusWin10.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatusWin10)

    $lblStatusWin11 = New-Object System.Windows.Forms.Label
    $lblStatusWin11.Location = New-Object System.Drawing.Point(770, 104)
    $lblStatusWin11.Size = New-Object System.Drawing.Size(385, 38)
    $lblStatusWin11.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $grpSxsStatus.Controls.Add($lblStatusWin11)

    $btnGoToDownload = New-Object System.Windows.Forms.Button
    $btnGoToDownload.Size = New-Object System.Drawing.Size(280, 36)
    $btnGoToDownload.Location = New-Object System.Drawing.Point(16, 594)
    $btnGoToDownload.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
    $btnGoToDownload.ForeColor = [System.Drawing.Color]::White
    $btnGoToDownload.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.5, [System.Drawing.FontStyle]::Bold)
    $btnGoToDownload.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnGoToDownload.FlatAppearance.BorderSize = 0
    $btnGoToDownload.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabSxs.Controls.Add($btnGoToDownload)

    # ==============================================================================
    # TAB 2: COMPONENT DOWNLOADS (UNNUMBERED)
    # ==============================================================================
    $tabDownload = New-Object System.Windows.Forms.TabPage
    $tabDownload.Size = New-Object System.Drawing.Size(1200, 660)
    $tabDownload.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabControl.TabPages.Add($tabDownload)
    $tabControl.TabPages.Add($tabSxs)

    $pnlDlFilter = New-Object System.Windows.Forms.Panel
    $pnlDlFilter.Size = New-Object System.Drawing.Size(1200, 68)
    $pnlDlFilter.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlDlFilter.Height = 68
    $pnlDlFilter.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $pnlDlFilter.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $pnlDlFilter.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 6)

    $lblFilterTitle = New-Object System.Windows.Forms.Label
    $lblFilterTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblFilterTitle.Location = New-Object System.Drawing.Point(12, 12)
    $lblFilterTitle.AutoSize = $true
    $pnlDlFilter.Controls.Add($lblFilterTitle)

    $chkFilter2012 = New-Object System.Windows.Forms.CheckBox
    $chkFilter2012.Text = "Windows 2012R2"
    $chkFilter2012.Checked = ($detectedOsCode -eq "WS2012R2")
    $chkFilter2012.Location = New-Object System.Drawing.Point(130, 10)
    $chkFilter2012.AutoSize = $true
    $chkFilter2012.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilter2012)

    $chkFilter2016 = New-Object System.Windows.Forms.CheckBox
    $chkFilter2016.Text = "Windows 2016"
    $chkFilter2016.Checked = ($detectedOsCode -eq "WS2016")
    $chkFilter2016.Location = New-Object System.Drawing.Point(255, 10)
    $chkFilter2016.AutoSize = $true
    $chkFilter2016.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilter2016)

    $chkFilter2019 = New-Object System.Windows.Forms.CheckBox
    $chkFilter2019.Text = "Windows 2019"
    $chkFilter2019.Checked = ($detectedOsCode -eq "WS2019")
    $chkFilter2019.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilter2019.AutoSize = $true
    $chkFilter2019.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilter2019)

    $chkFilter2022 = New-Object System.Windows.Forms.CheckBox
    $chkFilter2022.Text = "Windows 2022"
    $chkFilter2022.Checked = ($detectedOsCode -eq "WS2022")
    $chkFilter2022.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilter2022.AutoSize = $true
    $chkFilter2022.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilter2022)

    $chkFilter2025 = New-Object System.Windows.Forms.CheckBox
    $chkFilter2025.Text = "Windows 2025"
    $chkFilter2025.Checked = ($detectedOsCode -eq "WS2025")
    $chkFilter2025.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilter2025.AutoSize = $true
    $chkFilter2025.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilter2025)

    $chkFilterWin7 = New-Object System.Windows.Forms.CheckBox
    $chkFilterWin7.Text = "Windows 7 SP1"
    $chkFilterWin7.Checked = ($detectedOsCode -eq "WIN7SP1")
    $chkFilterWin7.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilterWin7.AutoSize = $true
    $chkFilterWin7.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterWin7)

    $chkFilterWin81 = New-Object System.Windows.Forms.CheckBox
    $chkFilterWin81.Text = "Windows 8.1"
    $chkFilterWin81.Checked = ($detectedOsCode -eq "WIN81")
    $chkFilterWin81.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilterWin81.AutoSize = $true
    $chkFilterWin81.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterWin81)

    $chkFilterWin10 = New-Object System.Windows.Forms.CheckBox
    $chkFilterWin10.Text = "Windows 10"
    $chkFilterWin10.Checked = ($detectedOsCode -eq "WIN10")
    $chkFilterWin10.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilterWin10.AutoSize = $true
    $chkFilterWin10.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterWin10)

    $chkFilterWin11 = New-Object System.Windows.Forms.CheckBox
    $chkFilterWin11.Text = "Windows 11"
    $chkFilterWin11.Checked = ($detectedOsCode -eq "WIN11")
    $chkFilterWin11.Location = New-Object System.Drawing.Point(365, 10)
    $chkFilterWin11.AutoSize = $true
    $chkFilterWin11.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterWin11)

    $chkFilterPrereq = New-Object System.Windows.Forms.CheckBox
    $chkFilterPrereq.Checked = $true
    $chkFilterPrereq.Location = New-Object System.Drawing.Point(475, 10)
    $chkFilterPrereq.AutoSize = $true
    $chkFilterPrereq.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterPrereq)

    $btnDlOsPicker = New-Object System.Windows.Forms.Button
    $btnDlOsPicker.Text = "Windows Server 2016 $([char]0x25BE)"
    $btnDlOsPicker.Size = New-Object System.Drawing.Size(210, 24)
    $btnDlOsPicker.Location = New-Object System.Drawing.Point(130, 8)
    $btnDlOsPicker.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnDlOsPicker.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnDlOsPicker.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnDlOsPicker.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDlOsPicker.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnDlOsPicker.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlFilter.Controls.Add($btnDlOsPicker)

    $ctxDlOsPicker = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxDlOsPicker.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $ctxDlOsPicker.ShowCheckMargin = $true
    $ctxDlOsPicker.ShowImageMargin = $false
    $osCatalogForDl = if (Get-Command Get-SPOsCatalog -ErrorAction SilentlyContinue) {
        @(Get-SPOsCatalog)
    } else {
        @(
            [PSCustomObject]@{ Code = "WS2012R2"; Title = "Windows Server 2012 R2"; TitlePl = "Windows Server 2012 R2"; TitleEn = "Windows Server 2012 R2" },
            [PSCustomObject]@{ Code = "WS2016";   Title = "Windows Server 2016";    TitlePl = "Windows Server 2016";    TitleEn = "Windows Server 2016" },
            [PSCustomObject]@{ Code = "WS2019";   Title = "Windows Server 2019";    TitlePl = "Windows Server 2019";    TitleEn = "Windows Server 2019" },
            [PSCustomObject]@{ Code = "WS2022";   Title = "Windows Server 2022";    TitlePl = "Windows Server 2022";    TitleEn = "Windows Server 2022" },
            [PSCustomObject]@{ Code = "WS2025";   Title = "Windows Server 2025";    TitlePl = "Windows Server 2025";    TitleEn = "Windows Server 2025" },
            [PSCustomObject]@{ Code = "WIN7SP1";  Title = "Windows 7 SP1 x64 (Konsumencki - SP2010 / SP2013)"; TitlePl = "Windows 7 SP1 x64 (Konsumencki - SP2010 / SP2013)"; TitleEn = "Windows 7 SP1 x64 (Client OS - SP2010 / SP2013)" },
            [PSCustomObject]@{ Code = "WIN81";    Title = "Windows 8.1 x64 (Konsumencki - SP2010 / SP2013)";   TitlePl = "Windows 8.1 x64 (Konsumencki - SP2010 / SP2013)";   TitleEn = "Windows 8.1 x64 (Client OS - SP2010 / SP2013)" },
            [PSCustomObject]@{ Code = "WIN10";    Title = "Windows 10 x64 (Konsumencki - SP2010 / SP2013)";    TitlePl = "Windows 10 x64 (Konsumencki - SP2010 / SP2013)";    TitleEn = "Windows 10 x64 (Client OS - SP2010 / SP2013)" },
            [PSCustomObject]@{ Code = "WIN11";    Title = "Windows 11 x64 (Konsumencki - SP2010 / SP2013)";    TitlePl = "Windows 11 x64 (Konsumencki - SP2010 / SP2013)";    TitleEn = "Windows 11 x64 (Client OS - SP2010 / SP2013)" }
        )
    }
    foreach ($osItemDl in $osCatalogForDl) {
        $miDlOs = New-Object System.Windows.Forms.ToolStripMenuItem
        $osTitleInit = if ($osItemDl.PSObject.Properties["Title"] -and -not [string]::IsNullOrWhiteSpace($osItemDl.Title)) {
            [string]$osItemDl.Title
        } elseif ($osItemDl.PSObject.Properties["TitlePl"] -and -not [string]::IsNullOrWhiteSpace($osItemDl.TitlePl)) {
            [string]$osItemDl.TitlePl
        } else {
            [string]$osItemDl.Code
        }
        $miDlOs.Text = $osTitleInit
        $miDlOs.Tag = [string]$osItemDl.Code
        $miDlOs.Checked = ($osItemDl.Code -ieq $detectedOsCode)
        $miDlOs.CheckOnClick = $true
        $null = $ctxDlOsPicker.Items.Add($miDlOs)
    }
    $null = $ctxDlOsPicker.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $miDlOsOnlyDetected = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlOsOnlyDetected.Text = "Tylko automatycznie wykryty system Windows"
    $miDlOsOnlyDetected.Tag = "__DETECTED_ONLY__"
    $null = $ctxDlOsPicker.Items.Add($miDlOsOnlyDetected)
    $miDlOsSelectAll = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlOsSelectAll.Text = "Zaznacz wszystkie systemy Windows"
    $miDlOsSelectAll.Tag = "__ALL_OS__"
    $null = $ctxDlOsPicker.Items.Add($miDlOsSelectAll)
    $null = $ctxDlOsPicker.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $miDlOsClientInfo = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlOsClientInfo.Text = "Info: Konsumenckie Windows wspieraj$([char]0x0105) SP2010 oraz SP2013 (7 SP1 / 8.1 / 10 / 11 x64)"
    $miDlOsClientInfo.Tag = "__INFO__"
    $miDlOsClientInfo.Enabled = $false
    $null = $ctxDlOsPicker.Items.Add($miDlOsClientInfo)

    $chkFilterCore = New-Object System.Windows.Forms.CheckBox
    $chkFilterCore.Checked = $true
    $chkFilterCore.Location = New-Object System.Drawing.Point(575, 10)
    $chkFilterCore.AutoSize = $true
    $pnlDlFilter.Controls.Add($chkFilterCore)

    $chkFilterLp = New-Object System.Windows.Forms.CheckBox
    $chkFilterLp.Checked = $true
    $chkFilterLp.Location = New-Object System.Drawing.Point(755, 10)
    $chkFilterLp.AutoSize = $true
    $pnlDlFilter.Controls.Add($chkFilterLp)

    $chkFilterSql = New-Object System.Windows.Forms.CheckBox
    $chkFilterSql.Checked = $true
    $chkFilterSql.Location = New-Object System.Drawing.Point(880, 10)
    $chkFilterSql.AutoSize = $true
    $pnlDlFilter.Controls.Add($chkFilterSql)

    $chkFilterAll = New-Object System.Windows.Forms.CheckBox
    $chkFilterAll.Checked = $false
    $chkFilterAll.Location = New-Object System.Drawing.Point(940, 10)
    $chkFilterAll.AutoSize = $true
    $chkFilterAll.Visible = $false
    $pnlDlFilter.Controls.Add($chkFilterAll)

    $btnDlAllFor = New-Object System.Windows.Forms.Button
    $btnDlAllFor.Text = "Zaznacz wszystko dla: $([char]0x25BE)"
    $btnDlAllFor.Size = New-Object System.Drawing.Size(175, 24)
    $btnDlAllFor.Location = New-Object System.Drawing.Point(940, 8)
    $btnDlAllFor.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnDlAllFor.ForeColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnDlAllFor.BackColor = [System.Drawing.Color]::White
    $btnDlAllFor.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDlAllFor.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $btnDlAllFor.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlFilter.Controls.Add($btnDlAllFor)

    $ctxDlAllEditions = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxDlAllEditions.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $ctxDlAllEditions.ShowCheckMargin = $true
    $ctxDlAllEditions.ShowImageMargin = $false
    $edCatalogForDlAll = if (Get-Command Get-SPEditionCatalog -ErrorAction SilentlyContinue) {
        @(Get-SPEditionCatalog)
    } else {
        @(
            [PSCustomObject]@{ Code = "SPF2010"; Title = "Microsoft SharePoint Foundation 2010"; ShortTitle = "SharePoint Foundation 2010" },
            [PSCustomObject]@{ Code = "SPS2010"; Title = "Microsoft SharePoint Server 2010"; ShortTitle = "SharePoint Server 2010" },
            [PSCustomObject]@{ Code = "SPF2013"; Title = "Microsoft SharePoint Foundation 2013"; ShortTitle = "SharePoint Foundation 2013" },
            [PSCustomObject]@{ Code = "SPS2013"; Title = "Microsoft SharePoint Server 2013"; ShortTitle = "SharePoint Server 2013" },
            [PSCustomObject]@{ Code = "SPS2016"; Title = "Microsoft SharePoint Server 2016"; ShortTitle = "SharePoint Server 2016" },
            [PSCustomObject]@{ Code = "SPS2019"; Title = "Microsoft SharePoint Server 2019"; ShortTitle = "SharePoint Server 2019" },
            [PSCustomObject]@{ Code = "SPSSE";   Title = "Microsoft SharePoint Server Subscription Edition"; ShortTitle = "SharePoint Server SE" }
        )
    }
    $fntDlAllHdr = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $miDlAllHdrMain = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllHdrMain.Text = "Full package (EN base + Language Packs, CU, SQL, OS)"
    $miDlAllHdrMain.Tag = "__HDR_MAIN__"
    $miDlAllHdrMain.Enabled = $false
    $miDlAllHdrMain.Font = $fntDlAllHdr
    $null = $ctxDlAllEditions.Items.Add($miDlAllHdrMain)
    foreach ($edItemDl in $edCatalogForDlAll) {
        $miDlEd = New-Object System.Windows.Forms.ToolStripMenuItem
        $miDlEd.Text = "$($edItemDl.ShortTitle) (EN base + LPs/CU)"
        $miDlEd.Tag = $edItemDl.Code
        $miDlEd.CheckOnClick = $true
        $null = $ctxDlAllEditions.Items.Add($miDlEd)
    }
    $null = $ctxDlAllEditions.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $miDlAllHdrNonEn = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllHdrNonEn.Text = "Additional non-EN localized base installers & Service Packs"
    $miDlAllHdrNonEn.Tag = "__HDR_NON_EN__"
    $miDlAllHdrNonEn.Enabled = $false
    $miDlAllHdrNonEn.Font = $fntDlAllHdr
    $null = $ctxDlAllEditions.Items.Add($miDlAllHdrNonEn)
    foreach ($edItemDl in $edCatalogForDlAll) {
        $miDlEdNonEn = New-Object System.Windows.Forms.ToolStripMenuItem
        $miDlEdNonEn.Text = "$($edItemDl.ShortTitle) - non-EN base installers"
        $miDlEdNonEn.Tag = "$($edItemDl.Code):NON_EN"
        $miDlEdNonEn.CheckOnClick = $true
        $null = $ctxDlAllEditions.Items.Add($miDlEdNonEn)
    }
    $null = $ctxDlAllEditions.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    $miDlAllSelectAll = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllSelectAll.Text = "Select all editions (EN base + Language Packs)"
    $miDlAllSelectAll.Tag = "__ALL__"
    $null = $ctxDlAllEditions.Items.Add($miDlAllSelectAll)
    $miDlAllSelectNonEn = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllSelectNonEn.Text = "Select all non-EN base installers (+ SP)"
    $miDlAllSelectNonEn.Tag = "__ALL_NON_EN__"
    $null = $ctxDlAllEditions.Items.Add($miDlAllSelectNonEn)
    $miDlAllSelectEverything = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllSelectEverything.Text = "Select everything (EN + all non-EN base installers)"
    $miDlAllSelectEverything.Tag = "__ALL_EVERYTHING__"
    $null = $ctxDlAllEditions.Items.Add($miDlAllSelectEverything)
    $miDlAllClear = New-Object System.Windows.Forms.ToolStripMenuItem
    $miDlAllClear.Text = "Clear selection"
    $miDlAllClear.Tag = "__NONE__"
    $null = $ctxDlAllEditions.Items.Add($miDlAllClear)

    $btnDlSelectAll = New-Object System.Windows.Forms.Button
    $btnDlSelectAll.Size = New-Object System.Drawing.Size(105, 24)
    $btnDlSelectAll.Location = New-Object System.Drawing.Point(975, 9)
    $btnDlSelectAll.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnDlSelectAll.BackColor = [System.Drawing.Color]::White
    $btnDlSelectAll.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDlSelectAll.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnDlSelectAll.Visible = $false
    $pnlDlFilter.Controls.Add($btnDlSelectAll)

    $btnDlDeselectDone = New-Object System.Windows.Forms.Button
    $btnDlDeselectDone.Size = New-Object System.Drawing.Size(115, 24)
    $btnDlDeselectDone.Location = New-Object System.Drawing.Point(1075, 9)
    $btnDlDeselectDone.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnDlDeselectDone.BackColor = [System.Drawing.Color]::White
    $btnDlDeselectDone.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDlDeselectDone.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnDlDeselectDone.Visible = $false
    $pnlDlFilter.Controls.Add($btnDlDeselectDone)

    $pnlDlNetDivider = New-Object System.Windows.Forms.Panel
    $pnlDlNetDivider.Location = New-Object System.Drawing.Point(12, 35)
    $pnlDlNetDivider.Size = New-Object System.Drawing.Size(1176, 1)
    $pnlDlNetDivider.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlDlNetDivider.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlDlFilter.Controls.Add($pnlDlNetDivider)

    $lblNetShareStatus = New-Object System.Windows.Forms.Label
    $lblNetShareStatus.Location = New-Object System.Drawing.Point(12, 42)
    $lblNetShareStatus.AutoSize = $true
    $lblNetShareStatus.UseMnemonic = $false
    $lblNetShareStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblNetShareStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $pnlDlFilter.Controls.Add($lblNetShareStatus)

    $btnRefreshNetShare = New-Object System.Windows.Forms.Button
    $btnRefreshNetShare.Size = New-Object System.Drawing.Size(92, 23)
    $btnRefreshNetShare.Location = New-Object System.Drawing.Point(520, 39)
    $btnRefreshNetShare.Text = "Od$([char]0x015B)wie$([char]0x017C)"
    $btnRefreshNetShare.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8, [System.Drawing.FontStyle]::Bold)
    $btnRefreshNetShare.BackColor = [System.Drawing.Color]::White
    $btnRefreshNetShare.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnRefreshNetShare.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRefreshNetShare.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnRefreshNetShare.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlFilter.Controls.Add($btnRefreshNetShare)

    $pnlDlBottom = New-Object System.Windows.Forms.Panel
    $pnlDlBottom.Size = New-Object System.Drawing.Size(1200, 96)
    $pnlDlBottom.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlDlBottom.Height = 96
    $pnlDlBottom.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $pnlDlBottom.Padding = New-Object System.Windows.Forms.Padding(12, 4, 12, 6)

    $lblDlStats = New-Object System.Windows.Forms.Label
    $lblDlStats.Location = New-Object System.Drawing.Point(12, 5)
    $lblDlStats.Size = New-Object System.Drawing.Size(1170, 20)
    $lblDlStats.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblDlStats.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblDlStats.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $pnlDlBottom.Controls.Add($lblDlStats)

    $btnStartDl = New-Object System.Windows.Forms.Button
    $btnStartDl.Size = New-Object System.Drawing.Size(195, 32)
    $btnStartDl.Location = New-Object System.Drawing.Point(12, 28)
    $btnStartDl.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
    $btnStartDl.ForeColor = [System.Drawing.Color]::White
    $btnStartDl.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnStartDl.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStartDl.FlatAppearance.BorderSize = 0
    $btnStartDl.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlBottom.Controls.Add($btnStartDl)

    $btnStopDl = New-Object System.Windows.Forms.Button
    $btnStopDl.Size = New-Object System.Drawing.Size(155, 32)
    $btnStopDl.Location = New-Object System.Drawing.Point(213, 28)
    $btnStopDl.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnStopDl.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $btnStopDl.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $btnStopDl.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStopDl.FlatAppearance.BorderSize = 0
    $btnStopDl.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnStopDl.Enabled = $false
    $btnStopDl.Text = "Zatrzymaj pobieranie"
    $pnlDlBottom.Controls.Add($btnStopDl)

    $chkFastVerify = New-Object System.Windows.Forms.CheckBox
    $chkFastVerify.Checked = $true
    $chkFastVerify.Location = New-Object System.Drawing.Point(376, 32)
    $chkFastVerify.AutoSize = $true
    $chkFastVerify.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $pnlDlBottom.Controls.Add($chkFastVerify)

    $btnOpenDl = New-Object System.Windows.Forms.Button
    $btnOpenDl.Size = New-Object System.Drawing.Size(125, 32)
    $btnOpenDl.Location = New-Object System.Drawing.Point(805, 28)
    $btnOpenDl.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnOpenDl.BackColor = [System.Drawing.Color]::White
    $btnOpenDl.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenDl.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnOpenDl.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlBottom.Controls.Add($btnOpenDl)

    $btnGoToExtract = New-Object System.Windows.Forms.Button
    $btnGoToExtract.Size = New-Object System.Drawing.Size(250, 32)
    $btnGoToExtract.Location = New-Object System.Drawing.Point(938, 28)
    $btnGoToExtract.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnGoToExtract.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
    $btnGoToExtract.ForeColor = [System.Drawing.Color]::White
    $btnGoToExtract.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnGoToExtract.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnGoToExtract.FlatAppearance.BorderSize = 0
    $btnGoToExtract.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlDlBottom.Controls.Add($btnGoToExtract)

    $pbDlOverall = New-Object RichDownloadProgressBar
    $pbDlOverall.Location = New-Object System.Drawing.Point(12, 64)
    $pbDlOverall.Size = New-Object System.Drawing.Size(1176, 24)
    $pbDlOverall.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlDlBottom.Controls.Add($pbDlOverall)

    $gridFiles = New-Object System.Windows.Forms.DataGridView
    $gridFiles.Dock = [System.Windows.Forms.DockStyle]::Fill
    $gridFiles.BackgroundColor = [System.Drawing.Color]::White
    $gridFiles.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $gridFiles.RowHeadersVisible = $false
    $gridFiles.AllowUserToAddRows = $false
    $gridFiles.AllowUserToDeleteRows = $false
    $gridFiles.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $gridFiles.MultiSelect = $false
    $gridFiles.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $gridFiles.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $gridFiles.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $gridFiles.EnableHeadersVisualStyles = $false
    Enable-ControlDoubleBuffering $gridFiles

    $colSel = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $colSel.Name = "Select"
    $colSel.HeaderText = "[v]"
    $colSel.Width = 38
    $null = $gridFiles.Columns.Add($colSel)

    $colName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colName.Name = "Name"
    $colName.MinimumWidth = 280
    $colName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colName.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colName)

    $colVer = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colVer.Name = "Version"
    $colVer.HeaderText = "Wersja / Build"
    $colVer.Width = 175
    $colVer.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colVer)

    $colFile = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colFile.Name = "FileName"
    $colFile.Width = 250
    $colFile.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colFile)

    $colCategory = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colCategory.Name = "Category"
    $colCategory.Width = 132
    $colCategory.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colCategory)

    $colSize = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colSize.Name = "Size"
    $colSize.Width = 82
    $colSize.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colSize)

    $colStatus = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStatus.Name = "Status"
    $colStatus.Width = 150
    $colStatus.ReadOnly = $true
    $null = $gridFiles.Columns.Add($colStatus)

    $badgeFont = New-Object System.Drawing.Font("Segoe UI Semibold", 7.75, [System.Drawing.FontStyle]::Bold)

    $script:SPGuiHasDrawBadgePill = [bool](Get-Command Draw-SPBadgePill -ErrorAction SilentlyContinue)
    $script:SPDlCatBadgeCache = @{}
    $script:SPDlStatusStyleCache = @{}

    # Custom CellPainting on GridFiles:
    # - Column 0 (Select): optical disc icon for SxS DVD items
    # - Column Category: compact pill badge with category vector pictogram
    # - Column Status: compact pill badge with status vector pictogram
    $gridFiles.Add_CellPainting({
        param($srcObj, $e)
        if ($e.RowIndex -lt 0) { return }
        $row = $srcObj.Rows[$e.RowIndex]
        $it = $row.Tag
        $colNameNow = $srcObj.Columns[$e.ColumnIndex].Name

        if ($e.ColumnIndex -eq 0) {
            if ($it -and ([string]::IsNullOrWhiteSpace($it.downloadUrl) -or $it.id -in @("ws2012r2-netfx35-sxs", "ws2016-netfx35-sxs"))) {
                $e.PaintBackground($e.ClipBounds, $true)
                $g = $e.Graphics
                $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
                $cx = $e.CellBounds.X + [int]($e.CellBounds.Width / 2)
                $cy = $e.CellBounds.Y + [int]($e.CellBounds.Height / 2)
                $isSel = [bool]$row.Cells[0].Value
                if ($isSel) {
                    $bDisc = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(186, 230, 253))
                    $pRim = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(2, 132, 199), 1.5)
                    $pShine = New-Object System.Drawing.Pen([System.Drawing.Color]::White, 1.5)
                    $bHole = New-Object System.Drawing.SolidBrush($e.CellStyle.BackColor)
                    $g.FillEllipse($bDisc, ($cx - 8), ($cy - 8), 16, 16)
                    $g.DrawLine($pShine, ($cx - 5), ($cy - 5), ($cx + 5), ($cy + 5))
                    $g.DrawEllipse($pRim, ($cx - 8), ($cy - 8), 16, 16)
                    $g.FillEllipse($bHole, ($cx - 3), ($cy - 3), 6, 6)
                    $g.DrawEllipse($pRim, ($cx - 3), ($cy - 3), 6, 6)
                    $bDisc.Dispose(); $pRim.Dispose(); $pShine.Dispose(); $bHole.Dispose()
                } else {
                    $pMuted = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(180, 190, 203), 1)
                    $g.DrawEllipse($pMuted, ($cx - 6), ($cy - 6), 12, 12)
                    $g.DrawEllipse($pMuted, ($cx - 2), ($cy - 2), 4, 4)
                    $pMuted.Dispose()
                }
                $e.Handled = $true
            }
        }
        elseif ($colNameNow -eq "Category" -and $it -and $script:SPGuiHasDrawBadgePill) {
            $e.PaintBackground($e.ClipBounds, $true)
            $catCacheKey = if ($it.id) { [string]$it.id } else { "$($it.category)|$($it.culture)" }
            $catBadge = $script:SPDlCatBadgeCache[$catCacheKey]
            if ($null -eq $catBadge) {
                $catBadge = Get-SPCatalogCategoryBadge -Item $it
                $script:SPDlCatBadgeCache[$catCacheKey] = $catBadge
            }
            Draw-SPBadgePill -Graphics $e.Graphics -CellBounds $e.CellBounds -Text $catBadge.Code -IconType $catBadge.IconType -BackRgb $catBadge.BackRgb -BorderRgb $catBadge.BorderRgb -ForeRgb $catBadge.ForeRgb -Font $srcObj.Font
            $e.Handled = $true
        }
        elseif ($colNameNow -eq "Status" -and $script:SPGuiHasDrawBadgePill) {
            $e.PaintBackground($e.ClipBounds, $true)
            $stText = [string]$e.FormattedValue
            $isSxs = [bool]($it -and ([string]::IsNullOrWhiteSpace($it.downloadUrl) -or $it.id -like "*-netfx35-sxs"))
            $stCacheKey = "$isSxs|$stText"
            $stStyle = $script:SPDlStatusStyleCache[$stCacheKey]
            if ($null -eq $stStyle) {
                $stStyle = Get-SPStatusBadgeStyle -StatusText $stText -IsSxsRow $isSxs
                $script:SPDlStatusStyleCache[$stCacheKey] = $stStyle
            }
            Draw-SPBadgePill -Graphics $e.Graphics -CellBounds $e.CellBounds -Text $stText -IconType $stStyle.IconType -BackRgb $stStyle.BackRgb -BorderRgb $stStyle.BorderRgb -ForeRgb $stStyle.ForeRgb -Font $srcObj.Font
            $e.Handled = $true
        }
    })

    $tabDownload.Controls.Add($pnlDlFilter)
    $tabDownload.Controls.Add($pnlDlBottom)
    $tabDownload.Controls.Add($gridFiles)
    $gridFiles.BringToFront()

}

function Initialize-SPGuiTabDownloadMethods {
    $controller | Add-Member -MemberType ScriptMethod -Name "InspectIsoSource" -Value {
        param([string]$RawPath)
        $emptyRes = [pscustomobject]@{
            Valid        = $false
            OsCode       = ""
            OsName       = ""
            Build        = ""
            ShortBuild   = ""
            Languages    = @()
            HasDirectSxs = $false
            IsSplitWim   = $false
            SourceType   = ""
            Editions     = 0
            ResolvedPath = ""
        }
        if ([string]::IsNullOrWhiteSpace($RawPath)) { return $emptyRes }
        $clean = $RawPath.Trim().Trim('"')
        $resolved = $this.ResolvePath($clean)

        $inspectBlock = {
            param([string]$IsoFilePath)
            $out = [ordered]@{
                Valid        = $false
                OsCode       = ""
                OsName       = ""
                Build        = ""
                ShortBuild   = ""
                Languages    = @()
                HasDirectSxs = $false
                IsSplitWim   = $false
                SourceType   = ""
                Editions     = 0
                ResolvedPath = $IsoFilePath
            }
            if (-not (Test-Path -LiteralPath $IsoFilePath -PathType Leaf -ErrorAction SilentlyContinue)) {
                return [pscustomobject]$out
            }
            $fs = $null
            try {
                $fs = [System.IO.File]::Open($IsoFilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                $readLen = [int][Math]::Min([int64](10 * 1024 * 1024), $fs.Length)
                $buf = New-Object byte[] $readLen
                $bytesRead = $fs.Read($buf, 0, $readLen)

                $asciiHdr = [System.Text.Encoding]::GetEncoding("iso-8859-1").GetString($buf, 0, $bytesRead).ToLowerInvariant()
                $u16beHdr = [System.Text.Encoding]::BigEndianUnicode.GetString($buf, 0, $bytesRead).ToLowerInvariant()
                $u16leHdr = [System.Text.Encoding]::Unicode.GetString($buf, 0, $bytesRead).ToLowerInvariant()
                if ($asciiHdr.Contains("netfx3-core") -or $asciiHdr.Contains("netfx3-ondemand") -or
                    $u16beHdr.Contains("netfx3-core") -or $u16beHdr.Contains("netfx3-ondemand") -or
                    $u16leHdr.Contains("netfx3-core") -or $u16leHdr.Contains("netfx3-ondemand")) {
                    $out.HasDirectSxs = $true
                }

                $partStart = [int64]0
                for ($s = 0; $s -le ($bytesRead - 2048); $s += 2048) {
                    $tag = [System.BitConverter]::ToUInt16($buf, $s)
                    if ($tag -eq 5) {
                        $partLoc = [System.BitConverter]::ToUInt32($buf, $s + 188)
                        $partStart = [int64]$partLoc * 2048L
                        break
                    }
                }

                $bestVer = $null
                $bestLangs = @()
                $bestParts = 1
                $bestEditions = 0
                $bestIsServer = $null

                for ($s = 0; $s -le ($bytesRead - 2048); $s += 2048) {
                    $tag = [System.BitConverter]::ToUInt16($buf, $s)
                    if ($tag -eq 261 -or $tag -eq 266) {
                        $infoLen = [System.BitConverter]::ToInt64($buf, $s + 56)
                        if ($infoLen -gt 150MB) {
                            $hdrSize = if ($tag -eq 261) { 176 } else { 216 }
                            $lEa = [System.BitConverter]::ToUInt32($buf, $s + $hdrSize - 8)
                            $lAd = [System.BitConverter]::ToUInt32($buf, $s + $hdrSize - 4)
                            $adPos = [int]($s + $hdrSize + $lEa)
                            if ($lAd -ge 8 -and ($adPos + 8) -le ($s + 2048)) {
                                $extLoc = [System.BitConverter]::ToUInt32($buf, $adPos + 4)
                                $fileOffset = $partStart + ([int64]$extLoc * 2048L)
                                if ($fileOffset -gt 0 -and ($fileOffset + 208) -lt $fs.Length) {
                                    $null = $fs.Seek($fileOffset, [System.IO.SeekOrigin]::Begin)
                                    $whdr = New-Object byte[] 208
                                    if ($fs.Read($whdr, 0, 208) -eq 208) {
                                        $sig = [System.Text.Encoding]::ASCII.GetString($whdr, 0, 5)
                                        if ($sig -eq "MSWIM") {
                                            $partNum = [System.BitConverter]::ToUInt16($whdr, 40)
                                            $totalParts = [System.BitConverter]::ToUInt16($whdr, 42)
                                            $xmlSize = [System.BitConverter]::ToInt64($whdr, 72) -band 0x00FFFFFFFFFFFFFFL
                                            $xmlOff = [System.BitConverter]::ToInt64($whdr, 80)
                                            if ($partNum -eq 1 -and $xmlSize -gt 0 -and $xmlSize -lt 2MB -and ($fileOffset + $xmlOff + $xmlSize) -le $fs.Length) {
                                                $null = $fs.Seek($fileOffset + $xmlOff, [System.IO.SeekOrigin]::Begin)
                                                $readXmlLen = [int][Math]::Min($xmlSize, 262144L)
                                                $xbuf = New-Object byte[] $readXmlLen
                                                $null = $fs.Read($xbuf, 0, $readXmlLen)
                                                $xml = [System.Text.Encoding]::Unicode.GetString($xbuf)
                                                $nameMatches = [regex]::Matches($xml, '<NAME>(.*?)</NAME>')
                                                $names = @($nameMatches | ForEach-Object { $_.Groups[1].Value })
                                                $isServerWim = ($names | Where-Object { $_ -match 'Server' -and $_ -notmatch 'Windows PE|Setup' }).Count -gt 0
                                                $verMatches = [regex]::Matches($xml, '<MAJOR>(\d+)</MAJOR><MINOR>(\d+)</MINOR><BUILD>(\d+)</BUILD><SPBUILD>(\d+)</SPBUILD>')
                                                $langMatches = [regex]::Matches($xml, '<LANGUAGE>(.*?)</LANGUAGE>')
                                                $langs = @($langMatches | ForEach-Object {
                                                    $v = $_.Groups[1].Value.Trim()
                                                    if ($v -match '^([a-zA-Z]{2})-([a-zA-Z]{2})$') { "$($matches[1].ToLower())-$($matches[2].ToUpper())" } else { $v }
                                                } | Select-Object -Unique | Sort-Object)
                                                if ($verMatches.Count -gt 0) {
                                                    $topVer = $null
                                                    $topSp = -1
                                                    foreach ($vm in $verMatches) {
                                                        $spb = [int]$vm.Groups[4].Value
                                                        if ($spb -gt $topSp) {
                                                            $topSp = $spb
                                                            $topVer = "$($vm.Groups[1].Value).$($vm.Groups[2].Value).$($vm.Groups[3].Value).$($vm.Groups[4].Value)"
                                                        }
                                                    }
                                                    if ($isServerWim -or -not $bestVer) {
                                                        $bestVer = $topVer
                                                        $bestLangs = $langs
                                                        $bestParts = [int]$totalParts
                                                        $bestEditions = $names.Count
                                                        if ($names.Count -gt 0) { $bestIsServer = [bool]$isServerWim }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                # Fallback to filename heuristics if WIM XML was not found
                $fn = [System.IO.Path]::GetFileName($IsoFilePath)
                if (-not $bestVer) {
                    if ($fn -match '(9600\.\d+)') { $bestVer = "6.3.$($matches[1])" }
                    elseif ($fn -match '(14393\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '(17763\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '(20348\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '(26100\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '((?:10240|15063|16299|17134|18362|18363|1904[1-5])\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '((?:22000|22621|22631|22635)\.\d+)') { $bestVer = "10.0.$($matches[1])" }
                    elseif ($fn -match '(7601\.\d+)') { $bestVer = "6.1.$($matches[1])" }
                    elseif ($fn -match '2012') { $bestVer = "6.3.9600.17415" }
                    elseif ($fn -match '2016') { $bestVer = "10.0.14393.0" }
                    elseif ($fn -match '2019') { $bestVer = "10.0.17763.1" }
                    elseif ($fn -match '2022') { $bestVer = "10.0.20348.1" }
                    elseif ($fn -match '2025') { $bestVer = "10.0.26100.1" }
                    elseif ($fn -match '(?i)win11|windows[_\-\s]*11') { $bestVer = "10.0.22631.1" }
                    elseif ($fn -match '(?i)win10|windows[_\-\s]*10') { $bestVer = "10.0.19045.1" }
                    elseif ($fn -match '(?i)win8|windows[_\-\s]*8') { $bestVer = "6.3.9600.17415" }
                    elseif ($fn -match '(?i)win7|windows[_\-\s]*7') { $bestVer = "6.1.7601.17514" }
                    if ($fn -match '^(pl|en|de|fr|es|it|ru|uk|cs|sk|hu|nl|pt|sv|fi|da|nb|tr)[-_]') {
                        $lc = $matches[1].ToLower()
                        $mapLc = @{ pl="pl-PL"; en="en-US"; de="de-DE"; fr="fr-FR"; es="es-ES"; it="it-IT"; ru="ru-RU"; uk="uk-UA"; cs="cs-CZ"; sk="sk-SK" }
                        if ($mapLc.ContainsKey($lc)) { $bestLangs = @($mapLc[$lc]) }
                    }
                }

                if ($bestVer) {
                    $out.Valid = $true
                    $out.Build = $bestVer
                    if ($bestVer -match '^\d+\.\d+\.(\d+\.\d+)$') {
                        $out.ShortBuild = $matches[1]
                    } else {
                        $out.ShortBuild = $bestVer
                    }
                    if ($bestVer -match '\.9600\.') {
                        if (($null -ne $bestIsServer -and -not $bestIsServer) -or $fn -match '(?i)win8|windows[_\-\s]*8') {
                            $out.OsCode = "WIN81"
                            $out.OsName = "Windows 8.1 (64-bit)"
                        } else {
                            $out.OsCode = "WS2012R2"
                            $out.OsName = "Windows Server 2012 R2"
                        }
                    } elseif ($bestVer -match '\.14393\.') {
                        $out.OsCode = "WS2016"
                        $out.OsName = "Windows Server 2016"
                    } elseif ($bestVer -match '\.17763\.') {
                        $out.OsCode = "WS2019"
                        $out.OsName = "Windows Server 2019"
                    } elseif ($bestVer -match '\.20348\.') {
                        $out.OsCode = "WS2022"
                        $out.OsName = "Windows Server 2022"
                    } elseif ($bestVer -match '\.26100\.') {
                        if (($null -ne $bestIsServer -and -not $bestIsServer) -or $fn -match '(?i)win11|windows[_\-\s]*11') {
                            $out.OsCode = "WIN11"
                            $out.OsName = "Windows 11 (64-bit)"
                        } else {
                            $out.OsCode = "WS2025"
                            $out.OsName = "Windows Server 2025"
                        }
                    } elseif ($bestVer -match '\.(22000|22621|22631|22635)\.') {
                        $out.OsCode = "WIN11"
                        $out.OsName = "Windows 11 (64-bit)"
                    } elseif ($bestVer -match '\.(10240|15063|16299|17134|18362|18363|1904[1-5])\.') {
                        $out.OsCode = "WIN10"
                        $out.OsName = "Windows 10 (64-bit)"
                    } elseif ($bestVer -match '\.7601\.') {
                        $out.OsCode = "WIN7SP1"
                        $out.OsName = "Windows 7 SP1 (64-bit)"
                    }
                    $out.Languages = @($bestLangs)
                    $out.IsSplitWim = ($bestParts -gt 1)
                    $out.Editions = $bestEditions
                    $out.SourceType = if ($out.HasDirectSxs) {
                        "Standard ISO (sources\sxs)"
                    } elseif ($out.IsSplitWim) {
                        "Adguard / Mod ISO (install.swm -> WinSxS)"
                    } else {
                        "WIM ISO (install.wim -> WinSxS)"
                    }
                }
            } catch {
                $null = $_
            } finally {
                if ($fs) { $fs.Dispose() }
            }
            return [pscustomobject]$out
        }

        if ($resolved -and (Test-Path -LiteralPath $resolved -PathType Leaf -ErrorAction SilentlyContinue)) {
            return (& $inspectBlock $resolved)
        }
        $iUser = $this.GetInteractiveUser()
        if ($iUser) {
            $safeIso = $clean.Replace("'", "''")
            $iScript = @"
`$ErrorActionPreference = 'Continue'
`$fn = { $($inspectBlock.ToString()) }
`$resObj = & `$fn '$safeIso'
(`$resObj | ConvertTo-Json -Compress -Depth 4) | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
"@
            $jsonOut = $this.InvokeAsInteractiveUser($iScript, 30)
            if (-not [string]::IsNullOrWhiteSpace($jsonOut) -and $jsonOut.StartsWith("{")) {
                try {
                    $parsed = $jsonOut | ConvertFrom-Json
                    if ($parsed) { return $parsed }
                } catch { $null = $_ }
            }
        }
        return $emptyRes
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ResolveWindowsDlFolder" -Value {
        param([string]$OsCode)
        $osInfo = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $OsCode } else { $null }
        if ($osInfo -and -not [string]::IsNullOrWhiteSpace($osInfo.DlFolder)) {
            return [string]$osInfo.DlFolder
        }
        switch ($OsCode) {
            "WS2012R2"       { return "windows-2012r2" }
            "windows-2012r2" { return "windows-2012r2" }
            "WS2016"         { return "windows-2016" }
            "windows-2016"   { return "windows-2016" }
            "WS2019"         { return "windows-2019" }
            "windows-2019"   { return "windows-2019" }
            "WS2022"         { return "windows-2022" }
            "windows-2022"   { return "windows-2022" }
            "WS2025"         { return "windows-2025" }
            "windows-2025"   { return "windows-2025" }
            "WIN7SP1"        { return "windows-7sp1" }
            "windows-7sp1"   { return "windows-7sp1" }
            "WIN81"          { return "windows-81" }
            "windows-81"     { return "windows-81" }
            "WIN10"          { return "windows-10" }
            "windows-10"     { return "windows-10" }
            "WIN11"          { return "windows-11" }
            "windows-11"     { return "windows-11" }
            "WINCLIENT"      { return "windows-10" }
            "windows-client" { return "windows-client" }
            default          { return "windows-2016" }
        }
    }

    # Format a clean SxS subfolder path "sxs-<Language>\<ShortBuild>" (e.g. "sxs-pl-PL\9600.17415", "sxs-en-US\14393.0", "sxs-neutral\17763.1")
    $controller | Add-Member -MemberType ScriptMethod -Name "FormatSxsSubfolderName" -Value {
        param([string]$OsCode, [string]$BuildStr, [array]$Languages, [bool]$IsNeutralCab = $false)
        $shortB = if (-not [string]::IsNullOrWhiteSpace($BuildStr) -and $BuildStr -match '^\d+\.\d+\.(\d+\.\d+)$') {
            $matches[1]
        } elseif (-not [string]::IsNullOrWhiteSpace($BuildStr)) {
            $BuildStr.Trim()
        } else {
            $osInfo = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $OsCode } else { $null }
            if ($osInfo -and -not [string]::IsNullOrWhiteSpace($osInfo.DefaultBuild)) {
                [string]$osInfo.DefaultBuild
            } else {
                switch ($OsCode) {
                    "WS2012R2"  { "9600.17415" }
                    "WS2016"    { "14393.0" }
                    "WS2019"    { "17763.1" }
                    "WS2022"    { "20348.1" }
                    "WS2025"    { "26100.1" }
                    "WIN7SP1"   { "7601.17514" }
                    "WIN81"     { "9600.17415" }
                    "WIN10"     { "19045.1" }
                    "WIN11"     { "22631.1" }
                    "WINCLIENT" { "19045.1" }
                    default     { "unknown" }
                }
            }
        }
        $cleanLangs = @($Languages | Where-Object { $_ -and $_ -notmatch '(?i)^neutral' } | ForEach-Object {
            $v = ([string]$_).Trim()
            if ($v -match '^([a-zA-Z]{2})-([a-zA-Z]{2})$') { "$($matches[1].ToLower())-$($matches[2].ToUpper())" } else { $v }
        } | Select-Object -Unique | Sort-Object)

        $langPart = if ($IsNeutralCab -and $cleanLangs.Count -eq 0) {
            "neutral"
        } elseif ($cleanLangs.Count -gt 0) {
            $cleanLangs -join "+"
        } elseif ($IsNeutralCab) {
            "neutral"
        } else {
            "neutral"
        }
        $safeLang = $langPart -replace '[^a-zA-Z0-9\._\+\-]', '_'
        $safeBuild = $shortB -replace '[^a-zA-Z0-9\._\+\-]', '_'
        return "sxs-${safeLang}\${safeBuild}"
    }

    # Inspect an SxS folder on disk (or sources\sxs subfolder) to detect OS version, Build, and available Language(s)
    $controller | Add-Member -MemberType ScriptMethod -Name "InspectSxsFolder" -Value {
        param([string]$RawFolderPath)
        $emptyRes = [pscustomobject]@{
            Valid         = $false
            EffectivePath = ""
            SubfolderName = ""
            OsCode        = ""
            Build         = ""
            ShortBuild    = ""
            Languages     = @()
            IsNeutralCab  = $false
            SourceType    = ""
            DirCount      = 0
            CabCount      = 0
        }
        if ([string]::IsNullOrWhiteSpace($RawFolderPath)) { return $emptyRes }
        $clean = $RawFolderPath.Trim().Trim('"')
        $resolved = $this.ResolvePath($clean)
        if (-not $resolved -or -not (Test-Path -LiteralPath $resolved -ErrorAction SilentlyContinue)) {
            return $emptyRes
        }
        $effDir = $resolved
        $subSxs = Join-Path $resolved "sources\sxs"
        if (Test-Path -LiteralPath $subSxs -ErrorAction SilentlyContinue) {
            $effDir = $subSxs
        }
        $leafName = Split-Path -Leaf $effDir
        $parentDirPath = Split-Path -Parent $effDir
        $parentLeafName = if ($parentDirPath) { Split-Path -Leaf $parentDirPath } else { "" }

        $metaBuilds = @()
        $metaLangs = @()
        $metaOs = ""
        $metaSource = ""
        $metaFile = Join-Path $effDir "sxs_metadata.json"
        if (Test-Path -LiteralPath $metaFile -ErrorAction SilentlyContinue) {
            try {
                $mObj = Get-Content -LiteralPath $metaFile -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($mObj.OsCode) { $metaOs = [string]$mObj.OsCode }
                if ($mObj.Builds) { $metaBuilds = @($mObj.Builds) }
                if ($mObj.Languages) { $metaLangs = @($mObj.Languages) }
                if ($mObj.SourceType) { $metaSource = [string]$mObj.SourceType }
            } catch { $null = $_ }
        }

        # Infer build and language from new "sxs-<Lang>\<ShortBuild>" or legacy "<ShortBuild>_<Lang>" folder convention
        if ($parentLeafName -match '^(?i)sxs-([a-zA-Z0-9\-\+_]+)$' -and $leafName -match '^(\d{4,5}\.\d+)$') {
            $fnShortBld = $matches[1]
            $fnLangPart = ($parentLeafName -replace '^(?i)sxs-', '')
            $fnFullBld = if ($fnShortBld -match '^7601\.') { "6.1.$fnShortBld" } elseif ($fnShortBld -match '^9600\.') { "6.3.$fnShortBld" } elseif ($fnShortBld -match '^(10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.') { "10.0.$fnShortBld" } else { $fnShortBld }
            if ($metaBuilds.Count -eq 0) { $metaBuilds = @($fnFullBld) }
            if ($metaLangs.Count -eq 0 -and $fnLangPart -notmatch '^(?i)neutral$') {
                $metaLangs = @($fnLangPart -split '\+' | Where-Object { $_ })
            }
        } elseif ($leafName -match '^(\d{4,5}\.\d+)_([a-zA-Z0-9\-\+]+)$') {
            $fnShortBld = $matches[1]
            $fnLangPart = $matches[2]
            $fnFullBld = if ($fnShortBld -match '^7601\.') { "6.1.$fnShortBld" } elseif ($fnShortBld -match '^9600\.') { "6.3.$fnShortBld" } elseif ($fnShortBld -match '^(10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.') { "10.0.$fnShortBld" } else { $fnShortBld }
            if ($metaBuilds.Count -eq 0) { $metaBuilds = @($fnFullBld) }
            if ($metaLangs.Count -eq 0 -and $fnLangPart -notmatch '^(?i)neutral$') {
                $metaLangs = @($fnLangPart -split '\+' | Where-Object { $_ })
            }
        }

        # 1. Check for OnDemand CAB files (*netfx3*.cab)
        $cabs = @(Get-ChildItem -LiteralPath $effDir -Filter "*netfx3*.cab" -File -ErrorAction SilentlyContinue)
        if ($cabs.Count -gt 0) {
            $cabBuild = ""
            try {
                $fsCab = [System.IO.File]::Open($cabs[0].FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                $rLen = [int][Math]::Min([int64]65536, $fsCab.Length)
                $bCab = New-Object byte[] $rLen
                $null = $fsCab.Read($bCab, 0, $rLen)
                $fsCab.Dispose()
                $txtCab = [System.Text.Encoding]::GetEncoding("iso-8859-1").GetString($bCab)
                $mCab = [regex]::Matches($txtCab, '(?<![0-9\.])(10\.0\.(?:10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.\d+|6\.3\.9600\.\d+|6\.1\.7601\.\d+)(?![0-9\.])')
                if ($mCab.Count -gt 0) { $cabBuild = $mCab[0].Groups[1].Value }
            } catch { $null = $_ }
            $allBuilds = @($metaBuilds + @($cabBuild) | Where-Object { $_ } | Select-Object -Unique)
            $topBuild = if ($allBuilds.Count -gt 0) { $allBuilds[0] } else { "" }
            $shortB = if ($topBuild -match '^\d+\.\d+\.(\d+\.\d+)$') { $matches[1] } else { $topBuild }
            $osCode = if ($topBuild -match '14393' -or $effDir -match '(?i)(WS2016|windows-2016)') {
                "WS2016"
            } elseif ($topBuild -match '17763' -or $effDir -match '(?i)(WS2019|windows-2019)') {
                "WS2019"
            } elseif ($topBuild -match '20348' -or $effDir -match '(?i)(WS2022|windows-2022)') {
                "WS2022"
            } elseif ($effDir -match '(?i)(WIN11|windows-11)' -or $topBuild -match '(22000|22621|22631|22635)') {
                "WIN11"
            } elseif ($topBuild -match '26100' -or $effDir -match '(?i)(WS2025|windows-2025)') {
                "WS2025"
            } elseif ($topBuild -match '7601' -or $effDir -match '(?i)(WIN7SP1|windows-7sp1)') {
                "WIN7SP1"
            } elseif ($effDir -match '(?i)(WIN81|windows-81)') {
                "WIN81"
            } elseif ($topBuild -match '(10240|15063|16299|17134|18362|18363|1904[1-5])' -or $effDir -match '(?i)(WIN10|windows-10|WINCLIENT|windows-client)') {
                "WIN10"
            } elseif ($topBuild -match '9600' -or $effDir -match '(?i)(WS2012R2|windows-2012r2)') {
                "WS2012R2"
            } else {
                $metaOs
            }
            $cabLangs = if ($metaLangs.Count -gt 0) {
                @($metaLangs + @("Neutral") | Select-Object -Unique)
            } else {
                @("Neutral (All)")
            }
            $subName = if ($parentLeafName -match '^(?i)sxs-' -and $leafName -match '^\d{4,5}\.\d+$') {
                "$parentLeafName\$leafName"
            } elseif ($leafName -match '^\d{4,5}\.\d+_') {
                $leafName
            } else {
                $this.FormatSxsSubfolderName($osCode, $topBuild, $metaLangs, $true)
            }
            return [pscustomobject]@{
                Valid         = $true
                EffectivePath = $effDir
                SubfolderName = $subName
                OsCode        = $osCode
                Build         = $topBuild
                ShortBuild    = $shortB
                Languages     = $cabLangs
                IsNeutralCab  = $true
                SourceType    = if ($metaSource) { $metaSource } else { "OnDemand CAB" }
                DirCount      = 0
                CabCount      = $cabs.Count
            }
        }

        # 2. Check for unpacked WinSxS component directories
        $dirs = @(Get-ChildItem -LiteralPath $effDir -Directory -ErrorAction SilentlyContinue)
        if ($dirs.Count -eq 0) { return $emptyRes }
        $langs = @()
        $builds = @()
        $noneCount = 0
        foreach ($dn in $dirs.Name) {
            if ($dn -match '_none_[0-9a-f]{16}$') { $noneCount++ }
            if ($dn -match '_(\d+\.\d+\.(?:7601|9600|10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.\d+)_') {
                $builds += $matches[1]
            }
            if ($dn -match '\.resources_.*_([a-zA-Z]{2}-[a-zA-Z]{2})_[0-9a-f]{16}$') {
                $parts = $matches[1].Split('-')
                $langs += "$($parts[0].ToLower())-$($parts[1].ToUpper())"
            }
        }
        $uLangs = @($langs | Select-Object -Unique | Sort-Object)
        if ($uLangs.Count -eq 0 -and $metaLangs.Count -gt 0) {
            $uLangs = @($metaLangs | Select-Object -Unique | Sort-Object)
        }
        $uBuilds = @($builds | Select-Object -Unique | Sort-Object -Descending)
        $allBuilds = @($metaBuilds + $uBuilds | Where-Object { $_ } | Select-Object -Unique)
        $topBuild = if ($allBuilds.Count -gt 0) { $allBuilds[0] } else { "" }
        $shortB = if ($topBuild -match '^\d+\.\d+\.(\d+\.\d+)$') { $matches[1] } else { $topBuild }
        $osCode = if ($topBuild -match '14393' -or $effDir -match '(?i)(WS2016|windows-2016)') {
            "WS2016"
        } elseif ($topBuild -match '17763' -or $effDir -match '(?i)(WS2019|windows-2019)') {
            "WS2019"
        } elseif ($topBuild -match '20348' -or $effDir -match '(?i)(WS2022|windows-2022)') {
            "WS2022"
        } elseif ($effDir -match '(?i)(WIN11|windows-11)' -or $topBuild -match '(22000|22621|22631|22635)') {
            "WIN11"
        } elseif ($topBuild -match '26100' -or $effDir -match '(?i)(WS2025|windows-2025)') {
            "WS2025"
        } elseif ($topBuild -match '7601' -or $effDir -match '(?i)(WIN7SP1|windows-7sp1)') {
            "WIN7SP1"
        } elseif ($effDir -match '(?i)(WIN81|windows-81)') {
            "WIN81"
        } elseif ($topBuild -match '(10240|15063|16299|17134|18362|18363|1904[1-5])' -or $effDir -match '(?i)(WIN10|windows-10|WINCLIENT|windows-client)') {
            "WIN10"
        } elseif ($topBuild -match '9600' -or $effDir -match '(?i)(WS2012R2|windows-2012r2)') {
            "WS2012R2"
        } else {
            $metaOs
        }

        $isValidWinSxs = ($noneCount -ge 100 -and $dirs.Count -ge 500)
        $subName = if ($parentLeafName -match '^(?i)sxs-' -and $leafName -match '^\d{4,5}\.\d+$') {
            "$parentLeafName\$leafName"
        } elseif ($leafName -match '^\d{4,5}\.\d+_') {
            $leafName
        } else {
            $this.FormatSxsSubfolderName($osCode, $topBuild, $uLangs, $false)
        }
        $catWord = if ($this.CurrentStrings -and $this.CurrentStrings.PSObject.Properties["CatShortAbbrev"] -and $this.CurrentStrings.CatShortAbbrev) {
            [string]$this.CurrentStrings.CatShortAbbrev
        } else {
            "dir."
        }
        return [pscustomobject]@{
            Valid         = $isValidWinSxs
            EffectivePath = $effDir
            SubfolderName = $subName
            OsCode        = $osCode
            Build         = $topBuild
            ShortBuild    = $shortB
            Languages     = $uLangs
            IsNeutralCab  = $false
            SourceType    = if ($metaSource) { $metaSource } else { "WinSxS ($($dirs.Count) $catWord)" }
            DirCount      = $dirs.Count
            CabCount      = 0
        }
    }

    # Get detailed SxS status for a target OS ("WS2012R2".."WIN11"), scanning all "sxs-<Lang>\<Build>" subfolders inside DL\windows-* and verifying build compatibility
    $controller | Add-Member -MemberType ScriptMethod -Name "GetSxsDetails" -Value {
        param([string]$OsFolder, [bool]$ForceRefresh = $false)
        if (-not $ForceRefresh -and $this.SxsDetailsCache -and $this.SxsDetailsCache.ContainsKey($OsFolder)) {
            return $this.SxsDetailsCache[$OsFolder]
        }
        $osInfo = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $OsFolder } else { $null }
        $sxsProf = if ($osInfo -and $osInfo.PSObject.Properties["SxsProfile"]) { $osInfo.SxsProfile } else { $null }
        $winFolder = $this.ResolveWindowsDlFolder($OsFolder)
        $folderNamesToScan = @($winFolder)
        if ($osInfo -and $osInfo.PSObject.Properties["FallbackDlFolders"] -and $osInfo.FallbackDlFolders) {
            $folderNamesToScan += @($osInfo.FallbackDlFolders | ForEach-Object { [string]$_ } | Where-Object { $_ })
        }
        $baseRoots = @()
        foreach ($fnScan in ($folderNamesToScan | Select-Object -Unique)) {
            $baseRoots += (Join-Path $this.DlDir $fnScan)
            if ($this.LocalDlDir -and $this.LocalDlDir -ne $this.DlDir) {
                $baseRoots += (Join-Path $this.LocalDlDir $fnScan)
            }
        }
        $candidateFolders = @()
        foreach ($bRoot in ($baseRoots | Select-Object -Unique)) {
            if (Test-Path -LiteralPath $bRoot -ErrorAction SilentlyContinue) {
                $subDirs = @(Get-ChildItem -LiteralPath $bRoot -Directory -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -notmatch '^(?i)(updates|amd64_|x86_|wow64_|msil_)' } |
                    Sort-Object Name -Descending)
                foreach ($sd in $subDirs) {
                    if ($sd.Name -match '^(?i)sxs') {
                        $buildDirs = @(Get-ChildItem -LiteralPath $sd.FullName -Directory -ErrorAction SilentlyContinue |
                            Where-Object { $_.Name -notmatch '^(?i)(amd64_|x86_|wow64_|msil_)' } |
                            Sort-Object Name -Descending)
                        foreach ($bd in $buildDirs) {
                            $candidateFolders += $bd.FullName
                        }
                    }
                    $candidateFolders += $sd.FullName
                }
                $candidateFolders += $bRoot
            }
        }

        $hostUi = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" }
        $isHostOs = ($OsFolder -eq $this.DetectedOsCode)
        $checkHostBuild = ($OsFolder -eq $this.AutoDetectedOsCode -and $this.DetectedOsCode -eq $this.AutoDetectedOsCode)
        $hostBuild = try { [int][Environment]::OSVersion.Version.Build } catch { 0 }
        $uiCult = if ($this.CurrentLanguage) { [string]$this.CurrentLanguage } else { "en-US" }

        $validPackages = @()
        foreach ($sxsDir in ($candidateFolders | Select-Object -Unique)) {
            $info = $this.InspectSxsFolder($sxsDir)
            if ($info -and $info.Valid) {
                $bldCompat = if (Get-Command Test-SPSxsBuildCompatibility -ErrorAction SilentlyContinue) {
                    Test-SPSxsBuildCompatibility -OsCode $OsFolder -SxsBuild $info.Build -HostOsBuild $hostBuild -CheckHostBuild:$checkHostBuild -UiCulture $uiCult
                } else {
                    [PSCustomObject]@{ IsCompatible = $true; MismatchType = "None"; AllowedBaseBuilds = @(); Reason = "" }
                }
                $info | Add-Member -MemberType NoteProperty -Name "BuildCompat" -Value $bldCompat -Force
                $validPackages += $info
            }
        }

        $bestInspected = $null
        $bestScore = -1
        foreach ($pkg in $validPackages) {
            $hasHost = ($pkg.IsNeutralCab -or ($pkg.Languages -contains $hostUi))
            $bldOk = [bool]($pkg.BuildCompat -and $pkg.BuildCompat.IsCompatible)
            $score = $(if ($bldOk) { 10 } else { 0 }) + $(if ($hasHost) { 5 } else { 0 })
            if ($score -gt $bestScore) {
                $bestScore = $score
                $bestInspected = $pkg
                if ($score -ge 15) { break }
            }
        }

        $res = if ($bestInspected) {
            $hasHost = ($bestInspected.IsNeutralCab -or ($bestInspected.Languages -contains $hostUi))
            $bldCompat = $bestInspected.BuildCompat
            $buildMismatch = if ($bldCompat) { (-not [bool]$bldCompat.IsCompatible) } else { $false }
            $buildMismatchReason = if ($bldCompat -and $bldCompat.Reason) { [string]$bldCompat.Reason } else { "" }
            $expectedBuildText = if ($bldCompat -and $bldCompat.AllowedBaseBuilds -and $bldCompat.AllowedBaseBuilds.Count -gt 0) {
                ($bldCompat.AllowedBaseBuilds -join "/")
            } else { "" }
            $isReady = ($bestInspected.Valid -and (-not $buildMismatch) -and (-not $isHostOs -or $hasHost))

            $allSubNames = @($validPackages | ForEach-Object { $_.SubfolderName } | Where-Object { $_ } | Select-Object -Unique | Sort-Object)
            $allShortBuilds = @($validPackages | ForEach-Object { if ($_.ShortBuild) { $_.ShortBuild } else { $_.Build } } | Where-Object { $_ } | Select-Object -Unique)
            $allLangs = @($validPackages | ForEach-Object { $_.Languages } | Where-Object { $_ } | Select-Object -Unique | Sort-Object)

            $langStr = if ($allLangs.Count -gt 0) { $allLangs -join ", " } else { "-" }
            $bldStr = if ($bestInspected.Build) { $bestInspected.Build } else { "-" }
            $shortBld = if ($bestInspected.ShortBuild) { $bestInspected.ShortBuild } elseif ($allShortBuilds.Count -gt 0) { $allShortBuilds -join ", " } else { $bldStr }
            $foldersText = if ($allSubNames.Count -gt 0) { $allSubNames -join ", " } else { $shortBld }

            [pscustomobject]@{
                OsFolder            = $OsFolder
                EffectivePath       = $bestInspected.EffectivePath
                SubfolderName       = $bestInspected.SubfolderName
                AllSubfolders       = $allSubNames
                FoldersText         = $foldersText
                HasFiles            = $true
                IsBuiltIn           = $false
                Present             = $isReady
                BuildMismatch       = $buildMismatch
                BuildMismatchReason = $buildMismatchReason
                ExpectedBuildText   = $expectedBuildText
                LangMismatch        = ($isHostOs -and -not $hasHost)
                HostUiLang          = $hostUi
                Build               = $bldStr
                BuildText           = $shortBld
                ShortBuild          = $shortBld
                Languages           = $allLangs
                LanguageText        = $langStr
                IsNeutralCab        = $bestInspected.IsNeutralCab
                DirCount            = $bestInspected.DirCount
                CabCount            = $bestInspected.CabCount
                SourceType          = $bestInspected.SourceType
            }
        } elseif ($sxsProf -and [string]$sxsProf.sxsMode -eq "builtIn") {
            $isPl = ($uiCult -like "pl*")
            $builtInTxt = if ($isPl) { "Wbudowany w system Windows 7 SP1 (DISM /Online)" } else { "Built into Windows 7 SP1 (DISM /Online)" }
            [pscustomobject]@{
                OsFolder            = $OsFolder
                EffectivePath       = ""
                SubfolderName       = if ($sxsProf.defaultSubfolder) { [string]$sxsProf.defaultSubfolder } else { "sxs-neutral\7601.17514" }
                AllSubfolders       = @()
                FoldersText         = $builtInTxt
                HasFiles            = $false
                IsBuiltIn           = $true
                Present             = $true
                BuildMismatch       = $false
                BuildMismatchReason = ""
                ExpectedBuildText   = "7601"
                LangMismatch        = $false
                HostUiLang          = $hostUi
                Build               = "6.1.7601.17514"
                BuildText           = "7601 (Built-in)"
                ShortBuild          = "7601 (Built-in)"
                Languages           = @("Neutral (All)")
                LanguageText        = "Neutral (All)"
                IsNeutralCab        = $true
                DirCount            = 0
                CabCount            = 0
                SourceType          = $builtInTxt
            }
        } else {
            $expBuilds = if ($sxsProf -and $sxsProf.allowedBaseBuilds) { (@($sxsProf.allowedBaseBuilds) -join "/") } else { "" }
            [pscustomobject]@{
                OsFolder            = $OsFolder
                EffectivePath       = ""
                SubfolderName       = ""
                AllSubfolders       = @()
                FoldersText         = ""
                HasFiles            = $false
                IsBuiltIn           = $false
                Present             = $false
                BuildMismatch       = $false
                BuildMismatchReason = ""
                ExpectedBuildText   = $expBuilds
                LangMismatch        = $false
                HostUiLang          = $hostUi
                Build               = ""
                BuildText           = ""
                ShortBuild          = ""
                Languages           = @()
                LanguageText        = ""
                IsNeutralCab        = $false
                DirCount            = 0
                CabCount            = 0
                SourceType          = ""
            }
        }
        if ($this.SxsDetailsCache) { $this.SxsDetailsCache[$OsFolder] = $res }
        if ($this.SxsPresentCache) { $this.SxsPresentCache[$OsFolder] = [bool]$res.Present }
        return $res
    }

    # Update live detection label for ISO file on Tab 2
    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateIsoDetectionPreview" -Value {
        if (-not $this.LblIsoDetectedInfo) { return $null }
        $raw = if ($this.TxtIsoPath) { $this.TxtIsoPath.Text.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($raw)) {
            $this.LblIsoDetectedInfo.Text = ""
            return $null
        }
        $info = $this.InspectIsoSource($raw)
        if ($info -and $info.Valid) {
            $langTxt = if ($info.Languages -and $info.Languages.Count -gt 0) { $info.Languages -join ", " } else { "Auto" }
            $osTxt = if ($info.OsCode) { "$($info.OsCode) ($($info.OsName))" } else { "Unknown OS" }
            $this.LblIsoDetectedInfo.Text = "ISO: $osTxt`r`nBuild: $($info.Build) | Lang: $langTxt | Type: $($info.SourceType)"
            $this.LblIsoDetectedInfo.ForeColor = if ($info.OsCode) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(194, 65, 12) }
        } else {
            $this.LblIsoDetectedInfo.Text = "Could not read ISO image metadata (verify file path)."
            $this.LblIsoDetectedInfo.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
        }
        return $info
    }

    # Update live detection label for Manual SxS folder on Tab 2
    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateManualDetectionPreview" -Value {
        if (-not $this.LblManualDetectedInfo) { return $null }
        $raw = if ($this.TxtManualPath) { $this.TxtManualPath.Text.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($raw)) {
            $this.LblManualDetectedInfo.Text = ""
            return $null
        }
        $info = $this.InspectSxsFolder($raw)
        if ($info -and $info.Valid) {
            $langTxt = if ($info.Languages -and $info.Languages.Count -gt 0) { $info.Languages -join ", " } else { "-" }
            $osTxt = if ($info.OsCode) { $info.OsCode } else { "Auto" }
            $this.LblManualDetectedInfo.Text = "SxS: $osTxt | Build: $($info.Build) | Lang: $langTxt | Source: $($info.SourceType)"
            $this.LblManualDetectedInfo.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        } else {
            $this.LblManualDetectedInfo.Text = "Selected folder does not contain a complete SxS source (.cab or >=500 WinSxS directories)."
            $this.LblManualDetectedInfo.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
        }
        return $info
    }

    # Synchronize SQL Client alias in 32/64-bit registry and format TxtSrv field as "alias (target)" for Mode 1 & Mode 3

    $controller | Add-Member -MemberType ScriptMethod -Name "Refresh7zStatus" -Value {
        $t = $this.CurrentStrings
        if (-not $t) { return }

        $has7z = [bool]($this.FindExistingPath("InstallersUnpacked\7zip\7z.exe"))
        if ($has7z) {
            $this.Lbl7zStatus.Text = $t.Lbl7zReady
            $this.Lbl7zStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            $this.GrpIso.Enabled = $true
            $this.LblIsoNotice.Text = $t.LblIsoNoticeReady
            $this.LblIsoNotice.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
            $this.BtnPrepare7z.Text = $t.Btn7zRecheck
            $this.BtnPrepare7z.BackColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        } else {
            $this.Lbl7zStatus.Text = $t.Lbl7zMissing
            $this.Lbl7zStatus.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
            $this.GrpIso.Enabled = $false
            $this.LblIsoNotice.Text = $t.LblIsoNoticeLocked
            $this.LblIsoNotice.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
            $this.BtnPrepare7z.Text = $t.Btn7zPrepare
            $this.BtnPrepare7z.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
        }

        $d2012  = $this.GetSxsDetails("WS2012R2")
        $d2016  = $this.GetSxsDetails("WS2016")
        $d2019  = $this.GetSxsDetails("WS2019")
        $d2022  = $this.GetSxsDetails("WS2022")
        $d2025  = $this.GetSxsDetails("WS2025")
        $dWin7  = $this.GetSxsDetails("WIN7SP1")
        $dWin81 = $this.GetSxsDetails("WIN81")
        $dWin10 = $this.GetSxsDetails("WIN10")
        $dWin11 = $this.GetSxsDetails("WIN11")
        $lblLangWord = if ($t.PSObject.Properties["SxsLangWord"] -and $t.SxsLangWord) { $t.SxsLangWord } else { "Language" }
        $lblMissLang = if ($t.PSObject.Properties["SxsMissingLangWord"] -and $t.SxsMissingLangWord) { $t.SxsMissingLangWord } else { "Missing" }
        $lblHasWord  = if ($t.PSObject.Properties["SxsFoundWord"] -and $t.SxsFoundWord) { $t.SxsFoundWord } else { "Found" }
        $isPl = ($this.CurrentLanguage -like "pl*")

        $sxsMap = @(
            @{ Code = "WS2012R2"; Det = $d2012;  Lbl = $this.LblStatus2012;  Required = $true }
            @{ Code = "WS2016";   Det = $d2016;  Lbl = $this.LblStatus2016;  Required = $true }
            @{ Code = "WS2019";   Det = $d2019;  Lbl = $this.LblStatus2019;  Required = $false }
            @{ Code = "WS2022";   Det = $d2022;  Lbl = $this.LblStatus2022;  Required = $true }
            @{ Code = "WS2025";   Det = $d2025;  Lbl = $this.LblStatus2025;  Required = $true }
            @{ Code = "WIN7SP1";  Det = $dWin7;  Lbl = $this.LblStatusWin7;  Required = $false }
            @{ Code = "WIN81";    Det = $dWin81; Lbl = $this.LblStatusWin81; Required = $true }
            @{ Code = "WIN10";    Det = $dWin10; Lbl = $this.LblStatusWin10; Required = $true }
            @{ Code = "WIN11";    Det = $dWin11; Lbl = $this.LblStatusWin11; Required = $false }
        )
        foreach ($sm in $sxsMap) {
            if (-not $sm.Lbl) { continue }
            $d = $sm.Det
            $code = $sm.Code
            if ($d.BuildMismatch) {
                $mismatchHdr = if ($isPl) { "[!] Niezgodny build SxS: $($d.ShortBuild)" } else { "[!] SxS Build mismatch: $($d.ShortBuild)" }
                $reqTxt = if ($isPl) { "Wymagany: $($d.ExpectedBuildText)" } else { "Required: $($d.ExpectedBuildText)" }
                $sm.Lbl.Text = "${code}: $mismatchHdr`r`n[$reqTxt]"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            } elseif ($d.Present) {
                $sub = if ($d.FoldersText) { $d.FoldersText } else { "Build: $($d.ShortBuild) | ${lblLangWord}: $($d.LanguageText)" }
                $sm.Lbl.Text = "${code}: $($t.SxsPresent)`r`n[$sub]"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } elseif ($d.LangMismatch) {
                $sub = if ($d.FoldersText) { $d.FoldersText } else { "Build: $($d.ShortBuild), ${lblHasWord}: $($d.LanguageText)" }
                $sm.Lbl.Text = "${code}: [!] $lblMissLang $($d.HostUiLang)`r`n[$sub]"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
            } elseif ($sm.Required -and $code -eq $this.DetectedOsCode) {
                $sm.Lbl.Text = "${code}: $($t.SxsMissing)"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            } elseif ($sm.Required) {
                $sm.Lbl.Text = "${code}: $($t.SxsMissing)"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
            } else {
                $sm.Lbl.Text = "${code}: $($t.SxsOptional)"
                $sm.Lbl.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            }
        }

        $null = $this.UpdateIsoDetectionPreview()
        $null = $this.UpdateManualDetectionPreview()
    }

    # Resolve target download path for an item from links-*.json
    $controller | Add-Member -MemberType ScriptMethod -Name "ResolveItemDestinationPath" -Value {
        param($it, [bool]$ForWrite = $false)
        $cat = $it.category
        $fn = $it.downloadFileName
        $edSub = if ($this.SpDlSubfolder) { $this.SpDlSubfolder } else { "sharePointFundation-2013" }

        $relDir = if ($it.id -eq "ws2012r2-netfx35-sxs" -or ($cat -in @("windows_server_2012r2", "windows_updates_2012r2") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WS2012R2")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\9600.17415" }
            "DL\windows-2012r2\$sub"
        } elseif ($it.id -eq "ws2016-netfx35-sxs" -or ($cat -in @("windows_server_2016", "windows_updates_2016") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WS2016")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\14393.0" }
            "DL\windows-2016\$sub"
        } elseif ($it.id -eq "ws2019-netfx35-sxs" -or ($cat -in @("windows_server_2019", "windows_updates_2019") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WS2019")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\17763.1" }
            "DL\windows-2019\$sub"
        } elseif ($it.id -eq "ws2022-netfx35-sxs" -or ($cat -in @("windows_server_2022", "windows_updates_2022") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WS2022")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\20348.1" }
            "DL\windows-2022\$sub"
        } elseif ($it.id -eq "ws2025-netfx35-sxs" -or ($cat -in @("windows_server_2025", "windows_updates_2025") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WS2025")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\26100.1" }
            "DL\windows-2025\$sub"
        } elseif ($it.id -eq "win7sp1-netfx35-sxs" -or ($cat -eq "windows_client_win7sp1" -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WIN7SP1")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\7601.17514" }
            "DL\windows-7sp1\$sub"
        } elseif ($it.id -eq "win81-netfx35-sxs" -or ($cat -eq "windows_client_win81" -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WIN81")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\9600.17415" }
            "DL\windows-81\$sub"
        } elseif ($it.id -in @("win10-netfx35-sxs", "winclient-netfx35-sxs") -or ($cat -in @("windows_client_win10", "windows_client_sp2010", "windows_updates_client") -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WIN10")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\19045.1" }
            "DL\windows-10\$sub"
        } elseif ($it.id -eq "win11-netfx35-sxs" -or ($cat -eq "windows_client_win11" -and $fn -match "netfx3-ondemand")) {
            $det = $this.GetSxsDetails("WIN11")
            $sub = if ($det -and $det.SubfolderName) { $det.SubfolderName } else { "sxs-neutral\22631.1" }
            "DL\windows-11\$sub"
        } elseif (Get-Command Get-SPExpectedDlRelativeDir -ErrorAction SilentlyContinue) {
            Get-SPExpectedDlRelativeDir -Item $it -DefaultEditionSubfolder $edSub
        } else {
            "DL\tools"
        }
        $relPath = Join-Path $relDir $fn
        $dlWriteBase = if ($this.IsShareWritable -and -not [string]::IsNullOrWhiteSpace($this.NetworkSourceRoot)) {
            $this.NetworkSourceRoot
        } elseif ($this.LocalWorkRoot) {
            $this.LocalWorkRoot
        } else {
            $this.ParentDir
        }
        if ($ForWrite) {
            return Join-Path $dlWriteBase $relPath
        }
        $existing = $this.FindExistingPath($relPath)
        if ($existing) { return $existing }
        return Join-Path $dlWriteBase $relPath
    }

    # Persist BaseSpLanguage and SelectedSpLanguages to config/state/

    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateDlOsPickerButtonLabel" -Value {
        if (-not $this.BtnDlOsPicker) { return }
        $isPl = ($this.CurrentLanguage -like "pl*")
        $edCode = if ($this.SpEdition) { [string]$this.SpEdition } else { "SPF2013" }
        $autoOs = if ($this.PSObject.Properties["AutoDetectedOsCode"] -and -not [string]::IsNullOrWhiteSpace($this.AutoDetectedOsCode)) {
            [string]$this.AutoDetectedOsCode
        } elseif ($this.DetectedOsCode) {
            [string]$this.DetectedOsCode
        } else {
            "WS2016"
        }

        $osFilterMap = @{
            "WS2012R2" = $this.ChkFilter2012
            "WS2016"   = $this.ChkFilter2016
            "WS2019"   = $this.ChkFilter2019
            "WS2022"   = $this.ChkFilter2022
            "WS2025"   = $this.ChkFilter2025
            "WIN7SP1"  = $this.ChkFilterWin7
            "WIN81"    = $this.ChkFilterWin81
            "WIN10"    = $this.ChkFilterWin10
            "WIN11"    = $this.ChkFilterWin11
        }

        # Collect checked OSes in chronological order (oldest first)
        $checkedOsCodes = @()
        foreach ($k in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")) {
            $chkCtl = $osFilterMap[$k]
            if ($chkCtl -and $chkCtl.Checked) {
                $checkedOsCodes += $k
            }
        }

        # Effective OS: if auto-detected OS is checked, use it; otherwise if other OSes are checked, use the oldest checked OS
        $effectiveOs = if ($checkedOsCodes -contains $autoOs) {
            $autoOs
        } elseif ($checkedOsCodes.Count -gt 0) {
            [string]$checkedOsCodes[0]
        } else {
            $autoOs
        }

        $autoTitle = $this.ResolveOsTitle($autoOs)
        $effectiveTitle = $this.ResolveOsTitle($effectiveOs)

        # Update DetectedOsCode and OsCaption so the active selected OS is treated as the detected OS for TabMode & TabInstall
        $this.DetectedOsCode = $effectiveOs
        if ($effectiveOs -eq $autoOs -and $this.PSObject.Properties["AutoDetectedOsCaption"] -and -not [string]::IsNullOrWhiteSpace($this.AutoDetectedOsCaption)) {
            $this.OsCaption = [string]$this.AutoDetectedOsCaption
        } else {
            $this.OsCaption = $effectiveTitle
        }
        $wasUpdating = $this.IsUpdatingFilters
        $this.IsUpdatingFilters = $true
        try {
            if ($this.RbOs2012)  { $this.RbOs2012.Checked  = ($effectiveOs -eq "WS2012R2") }
            if ($this.RbOs2016)  { $this.RbOs2016.Checked  = ($effectiveOs -eq "WS2016") }
            if ($this.RbOs2019)  { $this.RbOs2019.Checked  = ($effectiveOs -eq "WS2019") }
            if ($this.RbOs2022)  { $this.RbOs2022.Checked  = ($effectiveOs -eq "WS2022") }
            if ($this.RbOs2025)  { $this.RbOs2025.Checked  = ($effectiveOs -eq "WS2025") }
            if ($this.RbOsWin7)  { $this.RbOsWin7.Checked  = ($effectiveOs -eq "WIN7SP1") }
            if ($this.RbOsWin81) { $this.RbOsWin81.Checked = ($effectiveOs -eq "WIN81") }
            if ($this.RbOsWin10) { $this.RbOsWin10.Checked = ($effectiveOs -eq "WIN10") }
            if ($this.RbOsWin11) { $this.RbOsWin11.Checked = ($effectiveOs -eq "WIN11") }
        } finally {
            $this.IsUpdatingFilters = $wasUpdating
        }

        $extraCount = [Math]::Max(0, $checkedOsCodes.Count - 1)
        $btnText = if ($checkedOsCodes.Count -eq 1) {
            "$effectiveTitle $([char]0x25BE)"
        } elseif ($checkedOsCodes.Count -gt 1) {
            "$effectiveTitle (+$extraCount) $([char]0x25BE)"
        } else {
            "$effectiveTitle (0) $([char]0x25BE)"
        }

        $effectiveCompat = if (Get-Command Test-SPOsEditionCompatibility -ErrorAction SilentlyContinue) {
            Test-SPOsEditionCompatibility -OsCode $effectiveOs -EditionCode $edCode -UiCulture $this.CurrentLanguage
        } else {
            [PSCustomObject]@{ IsSupported = $true; Reason = "" }
        }

        $this.BtnDlOsPicker.Text = $btnText
        if (-not $effectiveCompat.IsSupported) {
            $this.BtnDlOsPicker.BackColor = [System.Drawing.Color]::FromArgb(254, 242, 242)
            $this.BtnDlOsPicker.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
        } elseif ($extraCount -gt 0) {
            $this.BtnDlOsPicker.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
            $this.BtnDlOsPicker.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        } else {
            $this.BtnDlOsPicker.BackColor = [System.Drawing.Color]::FromArgb(240, 249, 255)
            $this.BtnDlOsPicker.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        }

        if ($this.CtxDlOsPicker) {
            foreach ($mi in $this.CtxDlOsPicker.Items) {
                if ($mi -is [System.Windows.Forms.ToolStripMenuItem]) {
                    $tagStr = [string]$mi.Tag
                    if ($tagStr -in @("__DETECTED_ONLY__", "__DETECTED__")) {
                        $mi.Tag = "__DETECTED_ONLY__"
                        $mi.Text = if ($isPl) {
                            "Tylko automatycznie wykryty system ($autoTitle)"
                        } else {
                            "Only auto-detected OS ($autoTitle)"
                        }
                    } elseif ($tagStr -eq "__ALL_OS__") {
                        $mi.Text = if ($isPl) {
                            "Zaznacz wszystkie systemy Windows"
                        } else {
                            "Select all Windows OS versions"
                        }
                    } elseif ($tagStr -eq "__INFO__") {
                        $mi.Text = if ($isPl) {
                            "Info: Konsumenckie Windows wspieraj$([char]0x0105) SP2010 oraz SP2013 (7 SP1 / 8.1 / 10 / 11 x64)"
                        } else {
                            "Info: Client Windows supports SP2010 and SP2013 (7 SP1 / 8.1 / 10 / 11 x64)"
                        }
                    } elseif ($osFilterMap.ContainsKey($tagStr)) {
                        $chkCtl = $osFilterMap[$tagStr]
                        $mi.Checked = [bool]($chkCtl -and $chkCtl.Checked)
                        $osObj = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) {
                            Get-SPOsInfo -OsCode $tagStr
                        } else {
                            $null
                        }
                        $osTitle = if ($osObj) {
                            if ($isPl -and $osObj.PSObject.Properties["TitlePl"] -and -not [string]::IsNullOrWhiteSpace($osObj.TitlePl)) {
                                [string]$osObj.TitlePl
                            } elseif (-not $isPl -and $osObj.PSObject.Properties["TitleEn"] -and -not [string]::IsNullOrWhiteSpace($osObj.TitleEn)) {
                                [string]$osObj.TitleEn
                            } elseif ($osObj.PSObject.Properties["Title"] -and -not [string]::IsNullOrWhiteSpace($osObj.Title)) {
                                [string]$osObj.Title
                            } else { "" }
                        } else { "" }
                        if ([string]::IsNullOrWhiteSpace($osTitle)) {
                            $osTitle = $this.ResolveOsTitle($tagStr)
                        }
                        $osCompat = if (Get-Command Test-SPOsEditionCompatibility -ErrorAction SilentlyContinue) {
                            Test-SPOsEditionCompatibility -OsCode $tagStr -EditionCode $edCode -UiCulture $this.CurrentLanguage
                        } else {
                            [PSCustomObject]@{ IsSupported = $true; Reason = "" }
                        }
                        $detSuffix = if ($tagStr -eq $autoOs) {
                            if ($isPl) { " [Wykryty system]" } else { " [Detected OS]" }
                        } elseif ($tagStr -eq $effectiveOs -and $effectiveOs -ne $autoOs) {
                            if ($isPl) { " [Aktywny]" } else { " [Active]" }
                        } else { "" }
                        $compatSuffix = if (-not $osCompat.IsSupported) {
                            if ($isPl) {
                                "  -- brak mo$([char]0x017C)liwo$([char]0x015B)ci instalacji $($this.SpShortTitle)"
                            } else {
                                "  -- cannot install $($this.SpShortTitle)"
                            }
                        } else {
                            ""
                        }
                        $mi.Text = "$osTitle$detSuffix$compatSuffix"
                        $mi.ForeColor = if (-not $osCompat.IsSupported) {
                            [System.Drawing.Color]::FromArgb(185, 28, 28)
                        } elseif ($tagStr -eq $effectiveOs) {
                            [System.Drawing.Color]::FromArgb(21, 128, 61)
                        } else {
                            [System.Drawing.Color]::FromArgb(30, 41, 59)
                        }
                    }
                }
            }
        }
        $this.RelayoutDownloadFilterBar()
    }

    # Verify remembered network share availability and Read/Write vs Read-Only status, and update TabDownload UI
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshNetworkShareStatus" -Value {
        param([bool]$ForceProbe = $false)
        if ($ForceProbe -and $this.Form) {
            $this.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            $this.DoEvents()
        }
        try {
            if ($ForceProbe) {
                if (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
                    $netObj = Get-SPNetworkSourceInfo -LocalWorkRoot $this.LocalWorkRoot
                    if ($netObj) {
                        $candRoot = if ($netObj.PSObject.Properties["NetworkRoot"] -and $netObj.NetworkRoot) {
                            [string]$netObj.NetworkRoot
                        } elseif ($netObj.PSObject.Properties["NetworkSourcePath"] -and $netObj.NetworkSourcePath) {
                            [string]$netObj.NetworkSourcePath
                        } else {
                            ""
                        }
                        if (-not [string]::IsNullOrWhiteSpace($candRoot)) {
                            $this.NetworkSourceRoot = $candRoot
                        }
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($this.NetworkSourceRoot)) {
                    $isAvail = [bool](Test-Path -LiteralPath $this.NetworkSourceRoot -ErrorAction SilentlyContinue)
                    $this.IsNetworkShareAvailable = $isAvail
                    if ($isAvail) {
                        $netDl = Join-Path $this.NetworkSourceRoot "DL"
                        $this.DlDir = $netDl
                        $this.IsShareWritable = if (Get-Command Test-SPDirectoryWritable -ErrorAction SilentlyContinue) {
                            [bool](Test-SPDirectoryWritable -DirectoryPath $netDl)
                        } else {
                            $false
                        }
                        $this.LocalDlDir = if ($this.IsShareWritable) { $netDl } else { Join-Path $this.LocalWorkRoot "DL" }
                    } else {
                        $this.DlDir = Join-Path $this.LocalWorkRoot "DL"
                        $this.IsShareWritable = $false
                        $this.LocalDlDir = $this.DlDir
                    }
                } else {
                    $this.IsNetworkShareAvailable = $false
                    $this.DlDir = Join-Path $this.LocalWorkRoot "DL"
                    $this.IsShareWritable = $false
                    $this.LocalDlDir = $this.DlDir
                }
            }

            if (-not $this.LblNetShareStatus) { return }
            $t = $this.CurrentStrings
            $isPl = ($this.CurrentLanguage -like "pl*")

            if ($this.BtnRefreshNetShare) {
                $btnTxt = if ($t -and $t.PSObject.Properties["BtnRefreshNetShare"] -and $t.BtnRefreshNetShare) {
                    [string]$t.BtnRefreshNetShare
                } elseif ($isPl) {
                    "Od$([char]0x015B)wie$([char]0x017C)"
                } else {
                    "Refresh"
                }
                $this.BtnRefreshNetShare.Text = $btnTxt
                $btnW = [Math]::Max(86, [System.Windows.Forms.TextRenderer]::MeasureText($btnTxt, $this.BtnRefreshNetShare.Font).Width + 22)
                $this.BtnRefreshNetShare.Size = New-Object System.Drawing.Size($btnW, 23)
            }

            if ([string]::IsNullOrWhiteSpace($this.NetworkSourceRoot)) {
                $this.LblNetShareStatus.Text = if ($t -and $t.PSObject.Properties["LblNetShareNoneFmt"] -and $t.LblNetShareNoneFmt) {
                    [string]::Format($t.LblNetShareNoneFmt, $this.LocalDlDir)
                } elseif ($isPl) {
                    "Zas$([char]0x00F3)b sieciowy: Brak zapami$([char]0x0119)tanego zasobu (tryb lokalny -> $($this.LocalDlDir))"
                } else {
                    "Network share: No remembered network share (local mode -> $($this.LocalDlDir))"
                }
                $this.LblNetShareStatus.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            } elseif ($this.IsNetworkShareAvailable) {
                if ($this.IsShareWritable) {
                    $this.LblNetShareStatus.Text = if ($t -and $t.PSObject.Properties["LblNetShareRwFmt"] -and $t.LblNetShareRwFmt) {
                        [string]::Format($t.LblNetShareRwFmt, $this.NetworkSourceRoot, $this.DlDir)
                    } elseif ($isPl) {
                        "Zas$([char]0x00F3)b sieciowy [$($this.NetworkSourceRoot)]: DOST$([char]0x0118)PNY (Zapis i odczyt -> $($this.DlDir))"
                    } else {
                        "Network share [$($this.NetworkSourceRoot)]: AVAILABLE (Read & Write -> $($this.DlDir))"
                    }
                    $this.LblNetShareStatus.ForeColor = [System.Drawing.Color]::FromArgb(21, 128, 61)
                } else {
                    $this.LblNetShareStatus.Text = if ($t -and $t.PSObject.Properties["LblNetShareRoFmt"] -and $t.LblNetShareRoFmt) {
                        [string]::Format($t.LblNetShareRoFmt, $this.NetworkSourceRoot, $this.LocalDlDir)
                    } elseif ($isPl) {
                        "Zas$([char]0x00F3)b sieciowy [$($this.NetworkSourceRoot)]: DOST$([char]0x0118)PNY (Tylko do odczytu - zapis nowych plik$([char]0x00F3)w w $($this.LocalDlDir))"
                    } else {
                        "Network share [$($this.NetworkSourceRoot)]: AVAILABLE (Read-Only - saving new downloads in $($this.LocalDlDir))"
                    }
                    $this.LblNetShareStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
                }
            } else {
                $this.LblNetShareStatus.Text = if ($t -and $t.PSObject.Properties["LblNetShareOfflineFmt"] -and $t.LblNetShareOfflineFmt) {
                    [string]::Format($t.LblNetShareOfflineFmt, $this.NetworkSourceRoot, $this.LocalDlDir)
                } elseif ($isPl) {
                    "Zas$([char]0x00F3)b sieciowy [$($this.NetworkSourceRoot)]: NIEDOST$([char]0x0118)PNY (praca offline z lokalnym folderem $($this.LocalDlDir))"
                } else {
                    "Network share [$($this.NetworkSourceRoot)]: UNAVAILABLE (offline mode using local folder $($this.LocalDlDir))"
                }
                $this.LblNetShareStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            }

            if ($this.BtnRefreshNetShare -and $this.PnlDlFilter) {
                $lblW = [System.Windows.Forms.TextRenderer]::MeasureText($this.LblNetShareStatus.Text, $this.LblNetShareStatus.Font).Width
                $maxX = [Math]::Max(220, ($this.PnlDlFilter.ClientSize.Width - $this.BtnRefreshNetShare.Width - 12))
                $btnX = [Math]::Min($maxX, (12 + $lblW + 12))
                $this.BtnRefreshNetShare.Location = New-Object System.Drawing.Point($btnX, 39)
            }

            if ($ForceProbe) {
                $this.InvalidateDiskCache()
                $this.PopulateDownloadGrid()
                $this.UpdateDownloadStats()
                $this.UpdateIsoDetectionPreview()
                $this.UpdateManualDetectionPreview()
                $this.RefreshStepsGrid()
                $this.RefreshInstallReadiness()
            }
        } finally {
            if ($ForceProbe -and $this.Form) {
                $this.Form.Cursor = [System.Windows.Forms.Cursors]::Default
            }
        }
    }

    # Dynamically arrange filter controls on Tab 3 so localized labels never overlap
    $controller | Add-Member -MemberType ScriptMethod -Name "RelayoutDownloadFilterBar" -Value {
        if (-not $this.PnlDlFilter) { return }
        $x = 10
        if ($this.LblFilterTitle) {
            $this.LblFilterTitle.Location = New-Object System.Drawing.Point($x, 10)
            $lblW = [System.Windows.Forms.TextRenderer]::MeasureText($this.LblFilterTitle.Text, $this.LblFilterTitle.Font).Width + 2
            $x += $lblW + 8
        }
        if ($this.BtnDlOsPicker) {
            $osBtnW = [System.Windows.Forms.TextRenderer]::MeasureText($this.BtnDlOsPicker.Text, $this.BtnDlOsPicker.Font).Width + 18
            $this.BtnDlOsPicker.Size = New-Object System.Drawing.Size([Math]::Max(195, $osBtnW), 24)
            $this.BtnDlOsPicker.Location = New-Object System.Drawing.Point($x, 6)
            $x += $this.BtnDlOsPicker.Width + 10
        }
        $chks = @(
            $this.ChkFilterCore,
            $this.ChkFilterLp,
            $this.ChkFilterSql
        )
        foreach ($chk in $chks) {
            if ($chk -and $chk.Visible) {
                $chk.Location = New-Object System.Drawing.Point($x, 8)
                $chkW = [System.Windows.Forms.TextRenderer]::MeasureText($chk.Text, $chk.Font).Width + 22
                $x += $chkW + 6
            }
        }
        if ($this.BtnDlAllFor) {
            $btnW = [System.Windows.Forms.TextRenderer]::MeasureText($this.BtnDlAllFor.Text, $this.BtnDlAllFor.Font).Width + 18
            $this.BtnDlAllFor.Size = New-Object System.Drawing.Size([Math]::Max(165, $btnW), 24)
            $this.BtnDlAllFor.Location = New-Object System.Drawing.Point($x, 6)
            $x += $this.BtnDlAllFor.Width + 4
        }
        $this.RefreshNetworkShareStatus($false)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateDlAllButtonLabel" -Value {
        if (-not $this.BtnDlAllFor) { return }
        $t = $this.CurrentStrings
        $isPl = ($this.CurrentLanguage -like "pl*")
        $baseLbl = if ($isPl) {
            "Zaznacz wszystko dla:"
        } elseif ($t -and $t.ChkFilterAll) {
            "$($t.ChkFilterAll.TrimEnd(':')):"
        } else {
            "Select all for:"
        }
        $nonEnTag = if ($t -and $t.PSObject.Properties["DlAllBtnNonEnTag"] -and $t.DlAllBtnNonEnTag) {
            [string]$t.DlAllBtnNonEnTag
        } elseif ($isPl) { "nie-EN" } else { "non-EN" }

        $selKeys = if ($this.DownloadAllEditions) { @($this.DownloadAllEditions.Keys) } else { @() }
        if ($selKeys.Count -eq 0) {
            $this.BtnDlAllFor.Text = "$baseLbl $([char]0x25BE)"
            $this.BtnDlAllFor.BackColor = [System.Drawing.Color]::White
            $this.BtnDlAllFor.ForeColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
        } elseif ($selKeys.Count -eq 1) {
            $onlyKey = [string]$selKeys[0]
            $isNonEnOnly = ($onlyKey.ToUpper().EndsWith(":NON_EN"))
            $onlyCode = ($onlyKey.ToUpper() -replace ':NON_EN$', '')
            $edShort = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
                (Get-SPEditionInfo -EditionCode $onlyCode).ShortTitle
            } else { $onlyCode }
            $suffixTag = if ($isNonEnOnly) { " ($nonEnTag)" } else { " (EN)" }
            $this.BtnDlAllFor.Text = "$baseLbl $edShort$suffixTag $([char]0x25BE)"
            $this.BtnDlAllFor.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
            $this.BtnDlAllFor.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        } else {
            $this.BtnDlAllFor.Text = "$baseLbl ($($selKeys.Count)) $([char]0x25BE)"
            $this.BtnDlAllFor.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
            $this.BtnDlAllFor.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        }
        if ($this.CtxDlAllEditions) {
            $hdrMainTxt = if ($t -and $t.PSObject.Properties["DlAllSectionMain"] -and $t.DlAllSectionMain) {
                [string]$t.DlAllSectionMain
            } elseif ($isPl) { "Pe$([char]0x0142)ny pakiet (baza EN + pakiety j$([char]0x0119)zykowe, CU, SQL, OS)" } else { "Full package (EN base + Language Packs, CU, SQL, OS)" }
            $hdrNonEnTxt = if ($t -and $t.PSObject.Properties["DlAllSectionNonEn"] -and $t.DlAllSectionNonEn) {
                [string]$t.DlAllSectionNonEn
            } elseif ($isPl) { "Dodatkowe instalatory bazowe w innych j$([char]0x0119)zykach (nie-EN + SP)" } else { "Additional non-EN localized base installers & Service Packs" }
            $fmtMain = if ($t -and $t.PSObject.Properties["DlAllEditionMainFmt"] -and $t.DlAllEditionMainFmt) {
                [string]$t.DlAllEditionMainFmt
            } elseif ($isPl) { "{0} (baza EN + LPK/CU)" } else { "{0} (EN base + LPs/CU)" }
            $fmtNonEn = if ($t -and $t.PSObject.Properties["DlAllEditionNonEnFmt"] -and $t.DlAllEditionNonEnFmt) {
                [string]$t.DlAllEditionNonEnFmt
            } elseif ($isPl) { "{0} - instalatory bazowe (inne j$([char]0x0119)zyki, nie-EN)" } else { "{0} - non-EN localized base installers" }
            $fmtNonEnSp = if ($t -and $t.PSObject.Properties["DlAllEditionNonEnSpFmt"] -and $t.DlAllEditionNonEnSpFmt) {
                [string]$t.DlAllEditionNonEnSpFmt
            } elseif ($isPl) { "{0} - instalatory bazowe i Service Packi (nie-EN)" } else { "{0} - non-EN base installers & Service Packs" }
            $spEditionsWithSeparateSp = @("SPS2010", "SPF2013", "SPS2013")

            foreach ($mi in $this.CtxDlAllEditions.Items) {
                if ($mi -is [System.Windows.Forms.ToolStripMenuItem]) {
                    $tagStr = [string]$mi.Tag
                    if ($tagStr -eq "__HDR_MAIN__") {
                        $mi.Text = $hdrMainTxt
                    } elseif ($tagStr -eq "__HDR_NON_EN__") {
                        $mi.Text = $hdrNonEnTxt
                    } elseif ($tagStr -eq "__ALL__") {
                        $mi.Text = if ($t -and $t.PSObject.Properties["DlAllSelectAllMain"] -and $t.DlAllSelectAllMain) {
                            [string]$t.DlAllSelectAllMain
                        } elseif ($isPl) { "Zaznacz wszystkie wersje (baza EN + pakiety j$([char]0x0119)zykowe)" } else { "Select all editions (EN base + Language Packs)" }
                    } elseif ($tagStr -eq "__ALL_NON_EN__") {
                        $mi.Text = if ($t -and $t.PSObject.Properties["DlAllSelectAllNonEn"] -and $t.DlAllSelectAllNonEn) {
                            [string]$t.DlAllSelectAllNonEn
                        } elseif ($isPl) { "Zaznacz wszystkie instalatory bazowe nie-EN (+ SP)" } else { "Select all non-EN base installers (+ SP)" }
                    } elseif ($tagStr -eq "__ALL_EVERYTHING__") {
                        $mi.Text = if ($t -and $t.PSObject.Properties["DlAllSelectEverything"] -and $t.DlAllSelectEverything) {
                            [string]$t.DlAllSelectEverything
                        } elseif ($isPl) { "Zaznacz absolutnie wszystko (EN + wszystkie bazy nie-EN)" } else { "Select everything (EN + all non-EN base installers)" }
                    } elseif ($tagStr -eq "__NONE__") {
                        $mi.Text = if ($t -and $t.PSObject.Properties["DlAllClearSelection"] -and $t.DlAllClearSelection) {
                            [string]$t.DlAllClearSelection
                        } elseif ($isPl) { "Wyczy$([char]0x015B)$([char]0x0107) zaznaczenie" } else { "Clear selection" }
                    } elseif ($tagStr) {
                        $tagUp = $tagStr.ToUpper()
                        $isNonEnTag = $tagUp.EndsWith(":NON_EN")
                        $edCodeKey = ($tagUp -replace ':NON_EN$', '')
                        $edTitle = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
                            (Get-SPEditionInfo -EditionCode $edCodeKey).ShortTitle
                        } else { $edCodeKey }
                        if ($isNonEnTag) {
                            $chosenFmt = if ($edCodeKey -in $spEditionsWithSeparateSp) { $fmtNonEnSp } else { $fmtNonEn }
                            $mi.Text = [string]::Format($chosenFmt, $edTitle)
                        } else {
                            $mi.Text = [string]::Format($fmtMain, $edTitle)
                        }
                        $mi.Checked = [bool]($this.DownloadAllEditions -and $this.DownloadAllEditions.ContainsKey($tagUp))
                    }
                }
            }
        }
        $this.RelayoutDownloadFilterBar()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ApplyDownloadAllEditions" -Value {
        $selKeys = if ($this.DownloadAllEditions) { @($this.DownloadAllEditions.Keys) } else { @() }
        $hasAny = ($selKeys.Count -gt 0)
        $mainKeys = @($selKeys | Where-Object { ([string]$_).ToUpper() -notlike '*:NON_EN' })
        $hasMain = ($mainKeys.Count -gt 0)
        $this.IsUpdatingFilters = $true
        try {
            if ($this.ChkFilterAll) { $this.ChkFilterAll.Checked = $hasAny }
            if ($hasMain) {
                $this.ChkFilter2012.Checked = $true
                $this.ChkFilter2016.Checked = $true
                $this.ChkFilter2019.Checked = $true
                if ($this.ChkFilter2022)  { $this.ChkFilter2022.Checked = $true }
                if ($this.ChkFilter2025)  { $this.ChkFilter2025.Checked = $true }
                if ($this.ChkFilterWin7)  { $this.ChkFilterWin7.Checked = $true }
                if ($this.ChkFilterWin81) { $this.ChkFilterWin81.Checked = $true }
                if ($this.ChkFilterWin10) { $this.ChkFilterWin10.Checked = $true }
                if ($this.ChkFilterWin11) { $this.ChkFilterWin11.Checked = $true }
                $this.ChkFilterPrereq.Checked = $true
                $this.ChkFilterCore.Checked = $true
                $this.ChkFilterLp.Checked = $true
                $this.ChkFilterSql.Checked = $true
            } elseif ($hasAny) {
                # Only non-EN localized base installer sets selected: check Core only
                $this.ChkFilter2012.Checked = $false
                $this.ChkFilter2016.Checked = $false
                $this.ChkFilter2019.Checked = $false
                if ($this.ChkFilter2022)  { $this.ChkFilter2022.Checked = $false }
                if ($this.ChkFilter2025)  { $this.ChkFilter2025.Checked = $false }
                if ($this.ChkFilterWin7)  { $this.ChkFilterWin7.Checked = $false }
                if ($this.ChkFilterWin81) { $this.ChkFilterWin81.Checked = $false }
                if ($this.ChkFilterWin10) { $this.ChkFilterWin10.Checked = $false }
                if ($this.ChkFilterWin11) { $this.ChkFilterWin11.Checked = $false }
                $this.ChkFilterPrereq.Checked = $false
                $this.ChkFilterCore.Checked = $true
                $this.ChkFilterLp.Checked = $false
                $this.ChkFilterSql.Checked = $false
            } else {
                $this.ChkFilter2012.Checked = ($this.DetectedOsCode -eq "WS2012R2")
                $this.ChkFilter2016.Checked = ($this.DetectedOsCode -eq "WS2016")
                $this.ChkFilter2019.Checked = ($this.DetectedOsCode -eq "WS2019")
                if ($this.ChkFilter2022)  { $this.ChkFilter2022.Checked = ($this.DetectedOsCode -eq "WS2022") }
                if ($this.ChkFilter2025)  { $this.ChkFilter2025.Checked = ($this.DetectedOsCode -eq "WS2025") }
                if ($this.ChkFilterWin7)  { $this.ChkFilterWin7.Checked = ($this.DetectedOsCode -eq "WIN7SP1") }
                if ($this.ChkFilterWin81) { $this.ChkFilterWin81.Checked = ($this.DetectedOsCode -eq "WIN81") }
                if ($this.ChkFilterWin10) { $this.ChkFilterWin10.Checked = ($this.DetectedOsCode -eq "WIN10") }
                if ($this.ChkFilterWin11) { $this.ChkFilterWin11.Checked = ($this.DetectedOsCode -eq "WIN11") }
                $this.ChkFilterPrereq.Checked = $true
                $this.ChkFilterCore.Checked = $true
                $this.ChkFilterLp.Checked = $true
                $this.ChkFilterSql.Checked = $true
            }
        } finally {
            $this.IsUpdatingFilters = $false
        }
        $this.UpdateDlOsPickerButtonLabel()

        if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
            try {
                $resolvedExtraEds = if ($hasAny -and (Get-Command Resolve-SPDownloadAllEditionCodes -ErrorAction SilentlyContinue)) {
                    @(Resolve-SPDownloadAllEditionCodes -SelectionKeys $selKeys)
                } elseif ($hasAny) {
                    @($selKeys | ForEach-Object { ([string]$_).ToUpper() -replace ':NON_EN$', '' } | Select-Object -Unique)
                } else {
                    @()
                }
                $edCodesToLoad = if ($hasAny) {
                    @(@($this.SpEdition) + $resolvedExtraEds | Select-Object -Unique)
                } else {
                    @($this.SpEdition)
                }
                $allRaw = @(Get-SPLinksManifestItems -ConfigDir $this.ConfigDir -EditionCodes $edCodesToLoad -PreferredOsCode $this.DetectedOsCode | Where-Object { $null -ne $_ -and $_.PSObject.Properties['category'] })
                foreach ($ci in $allRaw) {
                    if (-not $ci.PSObject.Properties['cultureCodes'] -and $ci.PSObject.Properties['culture'] -and $ci.culture) {
                        $ci | Add-Member -MemberType NoteProperty -Name "cultureCodes" -Value @([string]$ci.culture) -Force
                    }
                }
                $this.AllCatalogItems = $allRaw
                $this.CatalogItemIndex = $null
                $this.InvalidateSelectionCache()
            } catch { $null = $_ }
        }

        if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
            try {
                $null = Save-SPInstallerSettings -StateDir $this.StateDir -Updates @{ DownloadAllEditions = $selKeys }
            } catch { $null = $_ }
        }

        $this.UpdateDlAllButtonLabel()
        $this.PopulateDownloadGrid($true)
        $this.RefreshExtractGrid()
        $this.ResetInstallTabSettingsToDefault($true)
    }

    # Return free and total disk space on the default Windows installation drive ($env:SystemDrive, e.g. C:)
    $controller | Add-Member -MemberType ScriptMethod -Name "GetDefaultInstallDriveSpace" -Value {
        if ($null -ne $this.CachedDriveSpace -and (([datetime]::UtcNow - $this.CachedDriveSpaceTime).TotalSeconds -lt 5.0)) {
            return $this.CachedDriveSpace
        }
        $sysDrive = if ($env:SystemDrive) { [string]$env:SystemDrive } else { "" }
        if ([string]::IsNullOrWhiteSpace($sysDrive)) {
            $probePath = if ($this.LocalWorkRoot) { $this.LocalWorkRoot } elseif ($this.ParentDir) { $this.ParentDir } else { [System.IO.Directory]::GetCurrentDirectory() }
            try {
                $sysDrive = [System.IO.Path]::GetPathRoot($probePath)
            } catch {
                $sysDrive = "C:"
            }
        }
        $driveLabel = $sysDrive.TrimEnd('\', '/')
        if ([string]::IsNullOrWhiteSpace($driveLabel)) { $driveLabel = "C:" }

        $freeBytes = [int64]0
        $totalBytes = [int64]0
        try {
            $driveRoot = if ($driveLabel -match '^[A-Za-z]:$') { "$driveLabel\" } else { $sysDrive }
            $di = New-Object System.IO.DriveInfo($driveRoot)
            if ($di -and $di.IsReady) {
                $freeBytes = [int64]$di.AvailableFreeSpace
                $totalBytes = [int64]$di.TotalSize
            }
        } catch { $null = $_ }

        $freeMb = [math]::Round(($freeBytes / 1MB), 0)
        $freeGb = [math]::Round(($freeBytes / 1GB), 1)
        $totalGb = [math]::Round(($totalBytes / 1GB), 1)

        $resObj = [PSCustomObject]@{
            DriveLabel = $driveLabel
            FreeBytes  = $freeBytes
            TotalBytes = $totalBytes
            FreeMb     = $freeMb
            FreeGb     = $freeGb
            TotalGb    = $totalGb
        }
        $this.CachedDriveSpace = $resObj
        $this.CachedDriveSpaceTime = [datetime]::UtcNow
        return $resObj
    }

    # Estimate unpacked disk space (in MB) required in edition-specific unpacked folders / InstallersUnpacked (reads unpackedSizeMb from config/links-*.json)
    $controller | Add-Member -MemberType ScriptMethod -Name "GetItemEstimatedUnpackedMb" -Value {
        param($Item)
        if (-not $Item) { return 0.0 }
        if ($Item.PSObject.Properties['unpackedSizeMb'] -and $null -ne $Item.unpackedSizeMb -and [double]$Item.unpackedSizeMb -gt 0) {
            return [double]$Item.unpackedSizeMb
        }
        if ($Item.PSObject.Properties['unpackedSizeBytes'] -and $null -ne $Item.unpackedSizeBytes -and [double]$Item.unpackedSizeBytes -gt 0) {
            return [math]::Round(([double]$Item.unpackedSizeBytes / 1MB), 1)
        }
        $id = if ($Item.id) { ([string]$Item.id).ToLower() } else { "" }
        $cat = if ($Item.category) { ([string]$Item.category).ToLower() } else { "" }

        if ($id -like "spf2013-sp1-rtm-*") { return 1025.0 }
        if ($id -like "spf2013-sp1-mark2-*-kb2880551") { return 555.0 }
        if ($id -in @("wsssetup-15-0-4709-1000", "svrsetup-15-0-4709-1000")) { return 20.0 }
        if ($id -eq "sql2014-express-adv") { return 2650.0 }
        if ($id -eq "sql2014-full-iso") { return 3350.0 }
        if ($id -eq "sql2017-express-adv") { return 2350.0 }
        if ($id -eq "sql2017-full-iso") { return 3450.0 }
        if ($id -eq "sql2022-express-adv") { return 2250.0 }
        if ($id -eq "sql2022-full-iso") { return 3250.0 }
        if ($id -eq "sql2025-express-adv") { return 2450.0 }
        if ($id -eq "sql2025-full-iso") { return 3650.0 }
        if ($cat -eq "sharepoint_language_packs") {
            if ($id -match "kb2880553") { return 235.0 }
            return 70.0
        }
        if ($cat -eq "proofing_tools") { return 8.0 }
        if ($id -in @("msipc-client", "msipc-client-sp2016", "msipc-client-sp2019")) { return 26.0 }
        if ($id -eq "7zip-2603-x64-installer") { return 6.0 }
        if ($id -in @("sqlncli-2008r2-sp3", "sqlncli-2012-package", "sqlncli-2012-sp2016", "sqlncli-2012-sp2019")) { return 5.0 }
        if ($id -in @("sync-framework-v1-package", "sync-framework-v1-sp2010", "sync-framework-v1-sp2016", "sync-framework-v1-sp2019")) { return 2.0 }
        if ($id -eq "uls-viewer") { return 2.0 }

        $dlMb = if ($Item.downloadFileSizeBytes) { [double]$Item.downloadFileSizeBytes / 1MB } else { 0.0 }
        return [math]::Round(($dlMb * 2.2), 1)
    }

    # Look up post-installation disk space (in MB) for an installation step from config/links-*.json (installedSizeMb / installedSizeBytes)
    $controller | Add-Member -MemberType ScriptMethod -Name "GetCatalogItemInstalledMb" -Value {
        param([string]$ItemId = "", [string]$KbId = "")
        if ($this.AllCatalogItems -and $this.AllCatalogItems.Count -gt 0) {
            foreach ($ci in $this.AllCatalogItems) {
                $match = $false
                if (-not [string]::IsNullOrWhiteSpace($ItemId) -and $ci.id -ieq $ItemId) { $match = $true }
                elseif (-not [string]::IsNullOrWhiteSpace($KbId) -and $ci.kb -ieq $KbId) { $match = $true }
                if ($match) {
                    if ($ci.PSObject.Properties['installedSizeMb'] -and $null -ne $ci.installedSizeMb -and [double]$ci.installedSizeMb -gt 0) {
                        return [double]$ci.installedSizeMb
                    }
                    if ($ci.PSObject.Properties['installedSizeBytes'] -and $null -ne $ci.installedSizeBytes -and [double]$ci.installedSizeBytes -gt 0) {
                        return [math]::Round(([double]$ci.installedSizeBytes / 1MB), 1)
                    }
                }
            }
        }
        return 0.0
    }

    # Update download statistics line above BtnStartDl in Tab 3
    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateDownloadStats" -Value {
        $t = $this.CurrentStrings
        if (-not $t -or -not $this.LblDlStats -or -not $this.GridFiles) { return }

        $selCount = 0
        $selMb = 0.0
        $readyCount = 0
        $readyMb = 0.0
        $todoCount = 0
        $todoMb = 0.0

        foreach ($row in $this.GridFiles.Rows) {
            $it = $row.Tag
            if (-not $it) { continue }
            $isSel = [bool]$row.Cells[0].Value
            if (-not $isSel) { continue }

            $sz = if ($it.downloadFileSizeBytes) { [double]$it.downloadFileSizeBytes / 1MB } else { 0.0 }
            $selCount++
            $selMb += $sz

            $prep = $this.GetItemPreparationInfo($it)
            $fExists = if ($prep) { [bool]$prep.SourceExists } else { $false }

            if ($fExists) {
                $readyCount++
                $readyMb += $sz
            } else {
                $todoCount++
                $todoMb += $sz
            }
        }

        $totalCount = $this.GridFiles.Rows.Count
        $selMbRound = [math]::Round($selMb, 1)
        $readyMbRound = [math]::Round($readyMb, 1)
        $todoMbRound = [math]::Round($todoMb, 1)

        $baseStatsText = if ($t.PSObject.Properties["StatsTemplate"] -and $t.StatsTemplate) {
            ($t.StatsTemplate -f $selCount, $totalCount, $selMbRound, $readyCount, $readyMbRound, $todoCount, $todoMbRound)
        } else {
            "Selected: $selCount / $totalCount ($selMbRound MB) | Downloaded: $readyCount ($readyMbRound MB) | To download: $todoCount ($todoMbRound MB)"
        }

        $driveInfo = $this.GetDefaultInstallDriveSpace()
        $diskFreeFmt = if ($t.PSObject.Properties["DiskFreeSuffixFmt"] -and $t.DiskFreeSuffixFmt) {
            $t.DiskFreeSuffixFmt
        } else {
            " | Free disk space ({0}): {1} MB ({2} GB)"
        }
        $diskSuffix = [string]::Format($diskFreeFmt, $driveInfo.DriveLabel, $driveInfo.FreeMb, $driveInfo.FreeGb)
        $isDiskLow = ($todoMbRound -gt 0 -and $driveInfo.FreeMb -lt $todoMbRound)
        if ($isDiskLow) {
            $lowTag = if ($t.PSObject.Properties["DiskSpaceLowTag"] -and $t.DiskSpaceLowTag) { $t.DiskSpaceLowTag } else { " [INSUFFICIENT DISK SPACE!]" }
            $diskSuffix += $lowTag
        }

        $this.LblDlStats.Text = $baseStatsText + $diskSuffix
        if ($isDiskLow) {
            $this.LblDlStats.ForeColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
        } elseif ($todoCount -eq 0 -and $selCount -gt 0) {
            $this.LblDlStats.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        } else {
            $this.LblDlStats.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
        }
    }

    # Update custom download progress bar (item fill %, left-aligned item name, right-aligned item % / total % / instantaneous speed)
    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateDownloadProgressBar" -Value {
        param(
            [double]$ItemPercent = 0.0,
            [double]$OverallPercent = 0.0,
            [double]$SpeedBytesPerSec = 0.0,
            [string]$ItemName = ""
        )
        if (-not $this.PbDlOverall) { return }
        $t = $this.CurrentStrings
        $numCult = try {
            if ($this.CurrentLanguage) {
                [System.Globalization.CultureInfo]::GetCultureInfo([string]$this.CurrentLanguage)
            } else {
                [System.Globalization.CultureInfo]::CurrentCulture
            }
        } catch {
            [System.Globalization.CultureInfo]::InvariantCulture
        }

        $clampedItem = [math]::Max(0.0, [math]::Min(100.0, $ItemPercent))
        $clampedTotal = [math]::Max(0.0, [math]::Min(100.0, $OverallPercent))

        $itemPctStr = $clampedItem.ToString("00.00", $numCult)
        $totalPctStr = $clampedTotal.ToString("00.00", $numCult)

        $speedStr = if ($SpeedBytesPerSec -ge 1048576.0) {
            ($SpeedBytesPerSec / 1048576.0).ToString("0.00", $numCult) + " MB/s"
        } elseif ($SpeedBytesPerSec -ge 1024.0) {
            ($SpeedBytesPerSec / 1024.0).ToString("0.0", $numCult) + " KB/s"
        } elseif ($SpeedBytesPerSec -gt 0.0) {
            ([math]::Round($SpeedBytesPerSec)).ToString() + " B/s"
        } else {
            (0.0).ToString("0.00", $numCult) + " MB/s"
        }

        $rightFmt = if ($t -and $t.DlBarRightFormat) { $t.DlBarRightFormat } else { "{0}% ({1}% total)   {2}" }
        $rightText = [string]::Format($rightFmt, $itemPctStr, $totalPctStr, $speedStr)
        $this.PbDlOverall.SetProgressState($clampedItem, $ItemName, $rightText)
    }

    # Sync Tab 2 download category checkboxes & row selections based on selected installation mode and detected OS
    $controller | Add-Member -MemberType ScriptMethod -Name "SyncModeDownloadCategories" -Value {
        param([bool]$SkipModeBadges = $false)
        $this.IsUpdatingFilters = $true
        try {
            if ($this.ChkFilterAll) { $this.ChkFilterAll.Checked = $false }
            $anyOsChecked = [bool](
                ($this.ChkFilter2012 -and $this.ChkFilter2012.Checked) -or
                ($this.ChkFilter2016 -and $this.ChkFilter2016.Checked) -or
                ($this.ChkFilter2019 -and $this.ChkFilter2019.Checked) -or
                ($this.ChkFilter2022 -and $this.ChkFilter2022.Checked) -or
                ($this.ChkFilter2025 -and $this.ChkFilter2025.Checked) -or
                ($this.ChkFilterWin7 -and $this.ChkFilterWin7.Checked) -or
                ($this.ChkFilterWin81 -and $this.ChkFilterWin81.Checked) -or
                ($this.ChkFilterWin10 -and $this.ChkFilterWin10.Checked) -or
                ($this.ChkFilterWin11 -and $this.ChkFilterWin11.Checked)
            )
            if (-not $anyOsChecked) {
                if ($this.ChkFilter2012)  { $this.ChkFilter2012.Checked = ($this.DetectedOsCode -eq "WS2012R2") }
                if ($this.ChkFilter2016)  { $this.ChkFilter2016.Checked = ($this.DetectedOsCode -eq "WS2016") }
                if ($this.ChkFilter2019)  { $this.ChkFilter2019.Checked = ($this.DetectedOsCode -eq "WS2019") }
                if ($this.ChkFilter2022)  { $this.ChkFilter2022.Checked = ($this.DetectedOsCode -eq "WS2022") }
                if ($this.ChkFilter2025)  { $this.ChkFilter2025.Checked = ($this.DetectedOsCode -eq "WS2025") }
                if ($this.ChkFilterWin7)  { $this.ChkFilterWin7.Checked = ($this.DetectedOsCode -eq "WIN7SP1") }
                if ($this.ChkFilterWin81) { $this.ChkFilterWin81.Checked = ($this.DetectedOsCode -eq "WIN81") }
                if ($this.ChkFilterWin10) { $this.ChkFilterWin10.Checked = ($this.DetectedOsCode -eq "WIN10") }
                if ($this.ChkFilterWin11) { $this.ChkFilterWin11.Checked = ($this.DetectedOsCode -eq "WIN11") }
            }

            # Standalone (RbStandalone) -> Prerequisites, SharePoint, Language Packs, SQL (2008 R2 SP3 + SQL 2016 + SSMS)
            # Complete Farm (RbComplete) -> Prerequisites, SharePoint, Language Packs, SQL (SSMS)
            # Single-Server Farm (RbSingleServer) -> Prerequisites, SharePoint, Language Packs, SQL (SQL 2016 + SSMS)
            if ($this.ChkFilterPrereq) { $this.ChkFilterPrereq.Checked = $true }
            if ($this.ChkFilterCore)   { $this.ChkFilterCore.Checked   = $true }
            if ($this.ChkFilterLp)     { $this.ChkFilterLp.Checked     = $true }
            if ($this.ChkFilterSql)    { $this.ChkFilterSql.Checked    = $true }
        }
        finally {
            $this.IsUpdatingFilters = $false
        }
        $this.UpdateDlOsPickerButtonLabel()
        $this.RefreshOsCompatibilityStatus()
        if (-not $SkipModeBadges) {
            $this.RefreshModeAndBadges()
        }
        $this.ApplyCategorySelection("ALL")
        $this.RefreshExtractGrid($true)
        if ($this.TabControl -and $this.TabInstall -and ($this.TabControl.SelectedTab -eq $this.TabInstall)) {
            $this.RefreshStepsGrid()
        } else {
            $this.IsStepsGridDirty = $true
        }
    }

    # Flush any deferred SharePoint language selection changes (coalesced from rapid flag clicks on Tab 1)

    # Precomputed static category lookup maps (O(1) per row instead of scriptblock switch allocations!)
    $script:SPCatToFilterKey = @{
        "windows_server_2012r2"        = "WS2012R2"
        "windows_updates_2012r2"       = "WS2012R2"
        "windows_server_2016"          = "WS2016"
        "windows_updates_2016"         = "WS2016"
        "windows_server_2019"          = "WS2019"
        "windows_updates_2019"         = "WS2019"
        "windows_server_2022"          = "WS2022"
        "windows_updates_2022"         = "WS2022"
        "windows_server_2025"          = "WS2025"
        "windows_updates_2025"         = "WS2025"
        "windows_client_win7sp1"       = "WIN7SP1"
        "windows_client_win81"         = "WIN81"
        "windows_client_win10"         = "WIN10"
        "windows_client_sp2010"        = "WIN10"
        "windows_updates_client"       = "WIN10"
        "windows_client_win11"         = "WIN11"
        "prereq-SP_2010"               = "PREREQ_OS"
        "prereq-SP_2013"               = "PREREQ_OS"
        "prereq-SP_2016"               = "PREREQ_OS"
        "prereq-SP_2019"               = "PREREQ_OS"
        "prereq-SP_SE"                 = "PREREQ_OS"
        "sharepoint_prerequisites"     = "PREREQ_OS"
        "preliminary_tools"            = "PREREQ_TOOL"
        "diagnostic_tools"             = "PREREQ_TOOL"
        "sharepoint_core"              = "SP_CORE"
        "sharepoint_cu"                = "SP_CU"
        "sharepoint_cumulative_updates"= "SP_CU"
        "sharepoint_language_packs"    = "SP_LP"
        "proofing_tools"               = "PROOFING"
        "sql_server"                   = "SQL"
    }

    $script:SPModeReqPrereqIdSet = @{
        "sqlncli-2008r2-sp3"        = $true
        "sqlncli-2012-package"      = $true
        "sqlncli-2012-sp2016"       = $true
        "sqlncli-2012-sp2019"       = $true
        "sync-framework-v1-package" = $true
        "sync-framework-v1-sp2010"  = $true
        "sync-framework-v1-sp2016"  = $true
        "sync-framework-v1-sp2019"  = $true
        "msipc-client"              = $true
        "msipc-client-sp2016"       = $true
        "msipc-client-sp2019"       = $true
        "filterpack-2010-x64"       = $true
    }
    $script:SPModeReqCoreCuIdSet = @{
        "wsssetup-15-0-4709-1000"         = $true
        "svrsetup-15-0-4709-1000"         = $true
        "spf2010-cu-april2021-kb4504709"  = $true
        "sps2010-wss-cu-april2021-kb4504709" = $true
        "sps2010-cu-april2021-kb4504701"  = $true
        "sps2010-cu-nov2020-kb4486736"    = $true
    }

    # Snapshot current Tab 3 filter checkboxes & SQL/proofing requirements ONCE per batch pass
    $controller | Add-Member -MemberType ScriptMethod -Name "GetSelectionEvalContext" -Value {
        $chk2012  = [bool]($this.ChkFilter2012 -and $this.ChkFilter2012.Checked)
        $chk2016  = [bool]($this.ChkFilter2016 -and $this.ChkFilter2016.Checked)
        $chk2019  = [bool]($this.ChkFilter2019 -and $this.ChkFilter2019.Checked)
        $chk2022  = [bool]($this.ChkFilter2022 -and $this.ChkFilter2022.Checked)
        $chk2025  = [bool]($this.ChkFilter2025 -and $this.ChkFilter2025.Checked)
        $chkWin7  = [bool]($this.ChkFilterWin7 -and $this.ChkFilterWin7.Checked)
        $chkWin81 = [bool]($this.ChkFilterWin81 -and $this.ChkFilterWin81.Checked)
        $chkWin10 = [bool]($this.ChkFilterWin10 -and $this.ChkFilterWin10.Checked)
        $chkWin11 = [bool]($this.ChkFilterWin11 -and $this.ChkFilterWin11.Checked)
        $anyOs = ($chk2012 -or $chk2016 -or $chk2019 -or $chk2022 -or $chk2025 -or $chkWin7 -or $chkWin81 -or $chkWin10 -or $chkWin11)
        $chkPrereq = [bool]($this.ChkFilterPrereq -and $this.ChkFilterPrereq.Checked)
        $chkCore   = [bool]($this.ChkFilterCore -and $this.ChkFilterCore.Checked)
        $chkLp     = [bool]($this.ChkFilterLp -and $this.ChkFilterLp.Checked)
        $chkSql    = [bool]($this.ChkFilterSql -and $this.ChkFilterSql.Checked)
        $chkAll    = [bool]($this.ChkFilterAll -and $this.ChkFilterAll.Checked)
        $isCompleteMode = [bool]($this.RbComplete -and $this.RbComplete.Checked)
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }

        $checkedOsList = New-Object System.Collections.Generic.List[string]
        if ($chk2012)  { $checkedOsList.Add("WS2012R2") }
        if ($chk2016)  { $checkedOsList.Add("WS2016") }
        if ($chk2019)  { $checkedOsList.Add("WS2019") }
        if ($chk2022)  { $checkedOsList.Add("WS2022") }
        if ($chk2025)  { $checkedOsList.Add("WS2025") }
        if ($chkWin7)  { $checkedOsList.Add("WIN7SP1") }
        if ($chkWin81) { $checkedOsList.Add("WIN81") }
        if ($chkWin10) { $checkedOsList.Add("WIN10") }
        if ($chkWin11) { $checkedOsList.Add("WIN11") }
        if ($checkedOsList.Count -eq 0) {
            $checkedOsList.Add($(if ($this.DetectedOsCode) { [string]$this.DetectedOsCode } else { "WS2012R2" }))
        }
        $needSsms18 = $false
        $needSsms20 = $false
        $reqSqlIds = @{}
        $hasMatrixCmd = [bool](Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue)
        foreach ($osCandidate in $checkedOsList) {
            if ($osCandidate -eq "WIN7SP1" -or $osCandidate -eq "WIN81" -or $osCandidate -eq "WS2012R2") {
                $needSsms18 = $true
            } else {
                $needSsms20 = $true
            }
            if ($chkSql -and (-not $isCompleteMode) -and $hasMatrixCmd) {
                $mat = Get-SPPipelineExceptionMatrix -EditionCode $this.SpEdition -OsCode $osCandidate -ModeInput "3" -ConfigDir $this.ConfigDir
                $prof = if ($mat) { $mat.SqlProfile } else { $null }
                if ($prof -and $prof.InstallerItemId) { $reqSqlIds[[string]$prof.InstallerItemId] = $true }
                if ($prof -and $prof.UpdateItemId)    { $reqSqlIds[[string]$prof.UpdateItemId]    = $true }
            }
        }
        $reqProofSet = if ($chkLp) { $this.GetRequiredProofingCultureSet() } else { @{} }

        return @{
            OsChecked      = @{
                "WS2012R2" = $chk2012
                "WS2016"   = $chk2016
                "WS2019"   = $chk2019
                "WS2022"   = $chk2022
                "WS2025"   = $chk2025
                "WIN7SP1"  = $chkWin7
                "WIN81"    = $chkWin81
                "WIN10"    = $chkWin10
                "WIN11"    = $chkWin11
            }
            AnyOs          = $anyOs
            ChkPrereq      = $chkPrereq
            ChkCore        = $chkCore
            ChkLp          = $chkLp
            ChkSql         = $chkSql
            ChkAll         = $chkAll
            IsCompleteMode = $isCompleteMode
            BaseKey        = $baseKey
            HasMultiEd     = [bool]($this.DownloadAllEditions -and $this.DownloadAllEditions.Count -gt 0)
            NeedSsms18     = $needSsms18
            NeedSsms20     = $needSsms20
            ReqSqlIds      = $reqSqlIds
            ReqProofSet    = $reqProofSet
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ShouldItemBeChecked" -Value {
        param($it, $SelectionCtx = $null)
        if (-not $it) { return $false }
        $ctx = if ($null -ne $SelectionCtx) { $SelectionCtx } else { $this.GetSelectionEvalContext() }
        $cat = [string]$it.category
        $catKind = $script:SPCatToFilterKey[$cat]

        if ($ctx.HasMultiEd) {
            $selAllKeys = if ($this.DownloadAllEditions) { @($this.DownloadAllEditions.Keys) } else { @() }
            if (Get-Command Test-SPDownloadAllItemChecked -ErrorAction SilentlyContinue) {
                return (Test-SPDownloadAllItemChecked -Item $it -SelectionKeys $selAllKeys -CategoryKind $catKind -OsCheckedMap $ctx.OsChecked -AnyOs ([bool]$ctx.AnyOs) -IncludePrereq ([bool]$ctx.ChkPrereq) -IncludeCore ([bool]$ctx.ChkCore) -IncludeLp ([bool]$ctx.ChkLp) -IncludeSql ([bool]$ctx.ChkSql))
            }
            $edCodes = if ($it.PSObject.Properties['editionCodes'] -and $it.editionCodes) { @($it.editionCodes) } else { @("ALL") }
            $matchesSelectedEdition = ($edCodes -contains "ALL")
            if (-not $matchesSelectedEdition) {
                foreach ($ec in $edCodes) {
                    if ($this.DownloadAllEditions.ContainsKey($ec.ToUpper())) {
                        $matchesSelectedEdition = $true
                        break
                    }
                }
            }
            if ($matchesSelectedEdition) {
                if ($catKind -and $ctx.OsChecked.ContainsKey($catKind)) { return [bool]$ctx.OsChecked[$catKind] }
                switch ($catKind) {
                    "PREREQ_OS"   { return [bool]($ctx.ChkPrereq -and $ctx.AnyOs) }
                    "PREREQ_TOOL" { return [bool]$ctx.ChkPrereq }
                    "SP_CORE"     { return [bool]$ctx.ChkCore }
                    "SP_CU"       { return [bool]$ctx.ChkCore }
                    "SP_LP"       { return [bool]$ctx.ChkLp }
                    "PROOFING"    { return [bool]$ctx.ChkLp }
                    "SQL"         { return [bool]$ctx.ChkSql }
                    default       { return $true }
                }
            }
            return $false
        }
        if ($ctx.ChkAll) { return $true }
        if ($catKind -and $ctx.OsChecked.ContainsKey($catKind)) { return [bool]$ctx.OsChecked[$catKind] }

        $baseKey = $ctx.BaseKey
        switch ($catKind) {
            "PREREQ_OS"   { return [bool]($ctx.ChkPrereq -and $ctx.AnyOs) }
            "PREREQ_TOOL" { return [bool]$ctx.ChkPrereq }
            "SP_CORE" {
                if (-not $ctx.ChkCore) { return $false }
                if (-not $it.cultureCodes -or ($it.cultureCodes -contains "universal")) { return $true }
                foreach ($cc in $it.cultureCodes) {
                    if ($cc.ToLower() -eq $baseKey) { return $true }
                }
                return $false
            }
            "SP_CU" { return [bool]$ctx.ChkCore }
            "SP_LP" {
                if (-not $ctx.ChkLp) { return $false }
                $is2010MuiCab = ($it.id -match "^sps?2010-kb4504709-mui-")
                if ($it.cultureCodes) {
                    foreach ($cc in $it.cultureCodes) {
                        $ccKey = $cc.ToLower()
                        if ($is2010MuiCab -and $ccKey -eq $baseKey) {
                            return $true
                        }
                        if ($ccKey -ne $baseKey -and $this.SelectedSpLanguages.ContainsKey($ccKey)) {
                            return $true
                        }
                    }
                }
                return $false
            }
            "PROOFING" {
                if (-not $ctx.ChkLp) { return $false }
                $reqProofSet = $ctx.ReqProofSet
                if ($it.cultureCodes) {
                    foreach ($cc in $it.cultureCodes) {
                        if ($reqProofSet.ContainsKey([string]$cc)) {
                            return $true
                        }
                    }
                }
                return $false
            }
            "SQL" {
                if (-not $ctx.ChkSql) { return $false }
                $itId = [string]$it.id
                if ($itId -eq "ssms-18-12-1") { return [bool]$ctx.NeedSsms18 }
                if ($itId -eq "ssms-20-2-1")  { return [bool]$ctx.NeedSsms20 }
                if ($ctx.IsCompleteMode) { return $false }
                return [bool]$ctx.ReqSqlIds.ContainsKey($itId)
            }
            default { return $false }
        }
    }

    # Sort Tab 3 download rows so checked items appear at the top while preserving their original relative catalog order
    $controller | Add-Member -MemberType ScriptMethod -Name "SortDownloadGridBySelection" -Value {
        if (-not $this.GridFiles -or $this.GridFiles.Rows.Count -le 1) { return }
        try {
            if (([System.Management.Automation.PSTypeName]'SPDownloadGridRowComparer').Type) {
                $firstRowIdx = try { $this.GridFiles.FirstDisplayedScrollingRowIndex } catch { -1 }
                $this.GridFiles.Sort((New-Object SPDownloadGridRowComparer))
                if ($firstRowIdx -ge 0 -and $firstRowIdx -lt $this.GridFiles.Rows.Count) {
                    try { $this.GridFiles.FirstDisplayedScrollingRowIndex = $firstRowIdx } catch { $null = $_ }
                }
            }
        } catch { $null = $_ }
    }

    # Update ONLY the first column (Select) for rows matching the toggled category checkbox
    $controller | Add-Member -MemberType ScriptMethod -Name "ApplyCategorySelection" -Value {
        param([string]$CategoryGroup)
        if (-not $this.GridFiles -or $this.GridFiles.Rows.Count -eq 0) { return }
        $this.InvalidateSelectionCache()
        $selCtx = $this.GetSelectionEvalContext()
        $matchAll = ($CategoryGroup -eq "ALL")
        $matchKinds = switch ($CategoryGroup) {
            "WS2012R2" { @{ "WS2012R2" = $true; "PREREQ_OS" = $true } }
            "WS2016"   { @{ "WS2016"   = $true; "PREREQ_OS" = $true } }
            "WS2019"   { @{ "WS2019"   = $true; "PREREQ_OS" = $true } }
            "WS2022"   { @{ "WS2022"   = $true; "PREREQ_OS" = $true } }
            "WS2025"   { @{ "WS2025"   = $true; "PREREQ_OS" = $true } }
            "WIN7SP1"  { @{ "WIN7SP1"  = $true; "PREREQ_OS" = $true } }
            "WIN81"    { @{ "WIN81"    = $true; "PREREQ_OS" = $true } }
            "WIN10"    { @{ "WIN10"    = $true; "PREREQ_OS" = $true } }
            "WIN11"    { @{ "WIN11"    = $true; "PREREQ_OS" = $true } }
            "Prereq"   { @{ "PREREQ_OS"= $true; "PREREQ_TOOL" = $true } }
            "Core"     { @{ "SP_CORE"  = $true; "SP_CU"     = $true } }
            "LP"       { @{ "SP_LP"    = $true; "PROOFING"  = $true } }
            "SQL"      { @{ "SQL"      = $true } }
            default    { @{} }
        }
        $this.IsUpdatingFilters = $true
        $this.GridFiles.SuspendLayout()
        try {
            foreach ($row in $this.GridFiles.Rows) {
                $it = $row.Tag
                if (-not $it) { continue }
                $matchGroup = $matchAll
                if (-not $matchGroup) {
                    $ck = $script:SPCatToFilterKey[[string]$it.category]
                    $matchGroup = ($null -ne $ck -and $matchKinds.ContainsKey($ck))
                }
                if ($matchGroup) {
                    $newVal = $this.ShouldItemBeChecked($it, $selCtx)
                    if ([bool]$row.Cells[0].Value -ne $newVal) {
                        $row.Cells[0].Value = $newVal
                    }
                }
            }
            $this.SortDownloadGridBySelection()
            $this.GridFiles.InvalidateColumn(0)
        }
        finally {
            $this.GridFiles.ResumeLayout($false)
            $this.IsUpdatingFilters = $false
        }
        $this.UpdateDownloadStats()
    }

    # Populate Tab 3 DataGridView safely (shows all sharepoint_core installers and SP1 Mark 2 updates, checking only the active BaseSpLanguage)
    $controller | Add-Member -MemberType ScriptMethod -Name "PopulateDownloadGrid" -Value {
        param([bool]$ForceRebuild = $false)
        $t = $this.CurrentStrings
        if (-not $t -or -not $this.GridFiles) { return }
        $sxsItemIds = @("ws2012r2-netfx35-sxs", "ws2016-netfx35-sxs", "ws2019-netfx35-sxs", "ws2022-netfx35-sxs", "ws2025-netfx35-sxs", "win7sp1-netfx35-sxs", "win81-netfx35-sxs", "win10-netfx35-sxs", "win11-netfx35-sxs", "winclient-netfx35-sxs")

        if ($ForceRebuild -and $this.GridFiles.Rows.Count -gt 0) {
            $this.GridFiles.Rows.Clear()
        }

        if ($this.GridFiles.Rows.Count -gt 0) {
            # Rows already exist: update translated category & status text in-place without removing/re-adding rows
            $this.IsUpdatingFilters = $true
            $this.GridFiles.SuspendLayout()
            try {
                foreach ($row in $this.GridFiles.Rows) {
                    $it = $row.Tag
                    if (-not $it) { continue }
                    $cat = $it.category
                    $fn = $it.downloadFileName
                    $isSxsRow = ([string]::IsNullOrWhiteSpace($it.downloadUrl) -or $it.id -in $sxsItemIds)

                    $prep = $this.GetItemPreparationInfo($it)
                    $fExists = if ($prep) { [bool]$prep.SourceExists } else { $false }
                    $sxsDet = switch ($it.id) {
                        "ws2012r2-netfx35-sxs"  { $this.GetSxsDetails("WS2012R2") }
                        "ws2016-netfx35-sxs"    { $this.GetSxsDetails("WS2016") }
                        "ws2019-netfx35-sxs"    { $this.GetSxsDetails("WS2019") }
                        "ws2022-netfx35-sxs"    { $this.GetSxsDetails("WS2022") }
                        "ws2025-netfx35-sxs"    { $this.GetSxsDetails("WS2025") }
                        "win7sp1-netfx35-sxs"   { $this.GetSxsDetails("WIN7SP1") }
                        "win81-netfx35-sxs"     { $this.GetSxsDetails("WIN81") }
                        "win10-netfx35-sxs"     { $this.GetSxsDetails("WIN10") }
                        "winclient-netfx35-sxs" { $this.GetSxsDetails("WIN10") }
                        "win11-netfx35-sxs"     { $this.GetSxsDetails("WIN11") }
                        default                 { $null }
                    }

                    $statusTxt = if ($sxsDet -and $sxsDet.BuildMismatch) { "[!] Build $($sxsDet.ShortBuild) != $($sxsDet.ExpectedBuildText)" }
                                 elseif ($fExists) { $t.StatusDlReady }
                                 elseif ($sxsDet -and $sxsDet.LangMismatch) { "[!] Missing lang $($sxsDet.HostUiLang) ($($sxsDet.LanguageText))" }
                                 elseif ($isSxsRow) { $t.StatusDlSxs }
                                 else { $t.StatusDlTodo }
                    $catFull = $it.categoryName
                    if ($t.Categories -and $t.Categories.PSObject.Properties[$cat]) {
                        $catFull = $t.Categories.$cat
                    }
                    $catCode = if (Get-Command Get-SPCatalogCategoryBadge -ErrorAction SilentlyContinue) {
                        (Get-SPCatalogCategoryBadge -Item $it -FullCategoryName $catFull).Code
                    } else { $catFull }
                    $verDisplay = if ($sxsDet -and ($sxsDet.HasFiles -or $sxsDet.IsBuiltIn)) {
                        "$($sxsDet.ShortBuild) ($($sxsDet.LanguageText))"
                    } elseif (Get-Command Format-SPCatalogItemVersion -ErrorAction SilentlyContinue) {
                        Format-SPCatalogItemVersion -Item $it
                    } elseif ($it.build) { [string]$it.build } elseif ($it.kb) { [string]$it.kb } else { "-" }

                    $row.Cells["Version"].Value = $verDisplay
                    $row.Cells["Category"].Value = $catCode
                    $row.Cells["Category"].ToolTipText = $catFull
                    $row.Cells["Status"].Value = $statusTxt

                    if ($isSxsRow) {
                        $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(238, 242, 246)
                        $row.DefaultCellStyle.ForeColor = if ($sxsDet -and $sxsDet.BuildMismatch) { [System.Drawing.Color]::FromArgb(185, 28, 28) } elseif ($fExists) { [System.Drawing.Color]::FromArgb(22, 101, 52) } elseif ($sxsDet -and $sxsDet.LangMismatch) { [System.Drawing.Color]::FromArgb(194, 65, 12) } else { [System.Drawing.Color]::FromArgb(120, 132, 148) }
                        $row.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(215, 224, 234)
                        $row.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
                    } elseif ($fExists) {
                        $row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    }
                }
                $this.SortDownloadGridBySelection()
                $this.GridFiles.InvalidateColumn(0)
            }
            finally {
                $this.GridFiles.ResumeLayout($false)
                $this.IsUpdatingFilters = $false
            }
            $this.UpdateDownloadStats()
            return
        }

        $this.IsUpdatingFilters = $true
        $this.GridFiles.SuspendLayout()
        try {
            $selCtxPop = $this.GetSelectionEvalContext()
            $checkedEntries = New-Object System.Collections.Generic.List[object] ($this.AllCatalogItems.Count)
            $uncheckedEntries = New-Object System.Collections.Generic.List[object] ($this.AllCatalogItems.Count)
            $catalogSortIndex = 0
            foreach ($it in $this.AllCatalogItems) {
                if (-not $it.downloadFileName) { continue }
                $shouldCheck = [bool]$this.ShouldItemBeChecked($it, $selCtxPop)
                $entryObj = [PSCustomObject]@{
                    CatalogIdx = [int]$catalogSortIndex
                    Checked    = $shouldCheck
                    Item       = $it
                }
                if ($shouldCheck) {
                    $checkedEntries.Add($entryObj)
                } else {
                    $uncheckedEntries.Add($entryObj)
                }
                $catalogSortIndex++
            }
            $checkedEntries.AddRange($uncheckedEntries)
            $orderedEntries = $checkedEntries

            foreach ($entry in $orderedEntries) {
                $it = $entry.Item
                $shouldCheck = [bool]$entry.Checked
                $origSortIdx = [int]$entry.CatalogIdx
                $cat = $it.category
                $fn = $it.downloadFileName

                $isSxsRow = ([string]::IsNullOrWhiteSpace($it.downloadUrl) -or $it.id -in $sxsItemIds)
                $prep = $this.GetItemPreparationInfo($it)
                $fExists = if ($prep) { [bool]$prep.SourceExists } else { $false }

                $sxsDet = switch ($it.id) {
                    "ws2012r2-netfx35-sxs"  { $this.GetSxsDetails("WS2012R2") }
                    "ws2016-netfx35-sxs"    { $this.GetSxsDetails("WS2016") }
                    "ws2019-netfx35-sxs"    { $this.GetSxsDetails("WS2019") }
                    "ws2022-netfx35-sxs"    { $this.GetSxsDetails("WS2022") }
                    "ws2025-netfx35-sxs"    { $this.GetSxsDetails("WS2025") }
                    "win7sp1-netfx35-sxs"   { $this.GetSxsDetails("WIN7SP1") }
                    "win81-netfx35-sxs"     { $this.GetSxsDetails("WIN81") }
                    "win10-netfx35-sxs"     { $this.GetSxsDetails("WIN10") }
                    "winclient-netfx35-sxs" { $this.GetSxsDetails("WIN10") }
                    "win11-netfx35-sxs"     { $this.GetSxsDetails("WIN11") }
                    default                 { $null }
                }

                $szMb = if ($it.downloadFileSizeBytes) { [math]::Round($it.downloadFileSizeBytes / 1MB, 2) } else { 0 }
                $statusTxt = if ($sxsDet -and $sxsDet.BuildMismatch) { "[!] Build $($sxsDet.ShortBuild) != $($sxsDet.ExpectedBuildText)" }
                             elseif ($fExists) { $t.StatusDlReady }
                             elseif ($sxsDet -and $sxsDet.LangMismatch) { "[!] Missing lang $($sxsDet.HostUiLang) ($($sxsDet.LanguageText))" }
                             elseif ($isSxsRow) { $t.StatusDlSxs }
                             else { $t.StatusDlTodo }

                $catFull = $it.categoryName
                if ($t.Categories -and $t.Categories.PSObject.Properties[$cat]) {
                    $catFull = $t.Categories.$cat
                }
                $catCode = if (Get-Command Get-SPCatalogCategoryBadge -ErrorAction SilentlyContinue) {
                    (Get-SPCatalogCategoryBadge -Item $it -FullCategoryName $catFull).Code
                } else { $catFull }
                $verDisplay = if ($sxsDet -and ($sxsDet.HasFiles -or $sxsDet.IsBuiltIn)) {
                    "$($sxsDet.ShortBuild) ($($sxsDet.LanguageText))"
                } elseif (Get-Command Format-SPCatalogItemVersion -ErrorAction SilentlyContinue) {
                    Format-SPCatalogItemVersion -Item $it
                } elseif ($it.build) { [string]$it.build } elseif ($it.kb) { [string]$it.kb } else { "-" }

                $rowIdx = $this.GridFiles.Rows.Add($shouldCheck, $it.displayName, $verDisplay, $fn, $catCode, "$szMb MB", $statusTxt)
                $row = $this.GridFiles.Rows[$rowIdx]
                $row.Tag = $it
                $row.Cells[0].Tag = $origSortIdx
                $row.Cells["Category"].ToolTipText = $catFull
                if ($isSxsRow) {
                    $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(238, 242, 246)
                    $row.DefaultCellStyle.ForeColor = if ($sxsDet -and $sxsDet.BuildMismatch) { [System.Drawing.Color]::FromArgb(185, 28, 28) } elseif ($fExists) { [System.Drawing.Color]::FromArgb(22, 101, 52) } elseif ($sxsDet -and $sxsDet.LangMismatch) { [System.Drawing.Color]::FromArgb(194, 65, 12) } else { [System.Drawing.Color]::FromArgb(120, 132, 148) }
                    $row.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(215, 224, 234)
                    $row.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
                } elseif ($fExists) {
                    $row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                }
            }
            if ($this.GridFiles.Rows.Count -gt 0) {
                try { $this.GridFiles.FirstDisplayedScrollingRowIndex = 0 } catch { $null = $_ }
            }
        }
        finally {
            $this.GridFiles.ResumeLayout($false)
            $this.IsUpdatingFilters = $false
        }
        $this.UpdateDownloadStats()
    }

    # Resolve preparation details (Name, Target, FileDisplay, Ready, RequiresExtract, SourceExists) for any catalog item used by Installation steps
    $controller | Add-Member -MemberType ScriptMethod -Name "GetItemPreparationInfo" -Value {
        param($it, [bool]$ForceRefresh = $false)
        if (-not $it) { return $null }
        $id = $it.id
        if (-not $ForceRefresh -and $this.ItemPrepCache -and $this.ItemPrepCache.ContainsKey($id)) {
            return $this.ItemPrepCache[$id]
        }

        $cat = $it.category
        $fn = $it.downloadFileName
        $cult = if ($it.cultureCodes -and $it.cultureCodes.Count -gt 0) { $it.cultureCodes[0].ToLower() } else { "en-us" }
        $destPath = $this.ResolveItemDestinationPath($it)
        $srcExists = [bool]($this.FindExistingPath("DL\$fn"))
        if (-not $srcExists -and $destPath) {
            foreach ($baseCand in @($this.NetworkSourceRoot, $this.LocalWorkRoot, $this.ParentDir) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
                if ($destPath.StartsWith($baseCand, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $relDest = $destPath.Substring($baseCand.Length).TrimStart('\', '/')
                    if ($this.FindExistingPath($relDest)) {
                        $srcExists = $true
                        break
                    }
                }
            }
        }

        $res = $null
        switch ($id) {
            "7zip-2603-x64-installer" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\7zip\7z.exe"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\7zip"
                    FileDisplay     = "7z.exe"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "uls-viewer" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\ulsviewer.exe"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "ulsviewer.exe"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sqlncli-2008r2-sp3" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\sqlncli_2008r2.msi"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "sqlncli_2008r2.msi"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -in @("sqlncli-2012-package", "sqlncli-2012-sp2016", "sqlncli-2012-sp2019") } {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\sqlncli.msi"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "sqlncli.msi"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -in @("sync-framework-v1-package", "sync-framework-v1-sp2010", "sync-framework-v1-sp2016", "sync-framework-v1-sp2019") } {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\Synchronization.msi"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "Synchronization.msi"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -in @("msipc-client", "msipc-client-sp2016", "msipc-client-sp2019") } {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\setup_msipc.msi"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "setup_msipc.msi"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "filterpack-2010-x64" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\FilterPack.msi") -and $this.FindExistingPath("InstallersUnpacked\FilterPk.cab"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked"
                    FileDisplay     = "FilterPack.msi"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -like "spf2010-sp2-rtm-*" -or $_ -like "sps2010-rtm-*" -or $_ -like "spf2013-sp1-rtm-*" -or $_ -like "sps2013-sp1-rtm-*" -or $_ -like "sps2016-rtm-*" -or $_ -like "sps2019-rtm-*" -or $_ -like "spsse-rtm-*" } {
                $spFolder = if ($id -like "spf2010-*") { "SharePointFundation2010" } elseif ($id -like "sps2010-*") { "SharePointServer2010" } elseif ($id -like "spf2013-*") { "SharePointFundation2013" } elseif ($id -like "sps2013-*") { "SharePointServer2013" } elseif ($id -like "sps2016-*") { "SharePointServer2016" } elseif ($id -like "sps2019-*") { "SharePointServer2019" } elseif ($id -like "spsse-*") { "SharePointServerSE" } elseif ($this.SpFolderName) { $this.SpFolderName } else { "SharePointFundation2013" }
                $cultFolder = if ($cult -match '^([a-z]{2,3})-([a-z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $cult }
                $rdy = if ($id -like "spf2013-*" -or $id -like "sps2013-*") {
                    [bool]($this.FindExistingPath("$spFolder\$cultFolder\setup.exe") -and $this.FindExistingPath("$spFolder\$cultFolder\osrv.$cult\setup.xml"))
                } else {
                    [bool]($this.FindExistingPath("$spFolder\$cultFolder\setup.exe"))
                }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "$spFolder\$cultFolder"
                    FileDisplay     = "setup.exe ($cultFolder)"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -like "sps2010-sp2-*-kb2687453" } {
                $spFolder = "SharePointServer2010"
                $cultFolder = if ($cult -match '^([a-z]{2,3})-([a-z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $cult }
                $rdy = [bool]($this.FindExistingPath("$spFolder\$cultFolder\updates\wsssp-x-none.msp") -or $this.FindExistingPath("$spFolder\$cultFolder\updates\osrvsp-x-none.msp"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "$spFolder\$cultFolder\updates"
                    FileDisplay     = "osrvsp-x-none.msp / *.msp"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -in @("spf2010-cu-april2021-kb4504709", "sps2010-wss-cu-april2021-kb4504709", "sps2010-cu-april2021-kb4504701", "sps2010-cu-nov2020-kb4486736") -or $_ -match "^sps?2010-kb4504709-mui-" } {
                $mspName = if ($it.extractedInternalPath) { [string]$it.extractedInternalPath } else { ($fn -replace '_[0-9a-f]+\.cab$', '.msp') }
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SP2010_CU_cabs\$mspName"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SP2010_CU_cabs"
                    FileDisplay     = $mspName
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "wsssetup-15-0-4709-1000" {
                $spFolder = if ($this.SpFolderName) { $this.SpFolderName } else { "SharePointFundation2013" }
                $baseCultNow = if ($this.BaseSpLanguage) { $this.BaseSpLanguage } else { "en-US" }
                $baseCultFolder = if ($baseCultNow -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $baseCultNow }
                $rdy = [bool]($this.FindExistingPath("$spFolder\$baseCultFolder\updates\wsssetup.dll") -or $this.FindExistingPath("$spFolder\en-US\updates\wsssetup.dll"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "$spFolder\$baseCultFolder\updates"
                    FileDisplay     = "wsssetup.dll"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "svrsetup-15-0-4709-1000" {
                $spFolder = if ($this.SpFolderName) { $this.SpFolderName } else { "SharePointServer2013" }
                $baseCultNow = if ($this.BaseSpLanguage) { $this.BaseSpLanguage } else { "en-US" }
                $baseCultFolder = if ($baseCultNow -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $baseCultNow }
                $rdy = [bool]($this.FindExistingPath("$spFolder\$baseCultFolder\updates\svrsetup.dll") -or $this.FindExistingPath("$spFolder\en-US\updates\svrsetup.dll"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "$spFolder\$baseCultFolder\updates"
                    FileDisplay     = "svrsetup.dll"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -like "spf2013-sp1-mark2-*-kb2880551" -or $_ -like "sps2013-sp1-mark2-*-kb2880552" } {
                $spFolder = if ($id -like "sps2013-*") { "SharePointServer2013" } elseif ($id -like "spf2013-*") { "SharePointFundation2013" } elseif ($this.SpFolderName) { $this.SpFolderName } else { "SharePointFundation2013" }
                $cultFolder = if ($cult -match '^([a-z]{2,3})-([a-z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $cult }
                $rdy = [bool]($this.FindExistingPath("$spFolder\$cultFolder\updates\coreserversp-x-none.msp") -and $this.FindExistingPath("$spFolder\$cultFolder\updates\coreservermuisp-$cult.msp"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "$spFolder\$cultFolder\updates"
                    FileDisplay     = "coreservermuisp-$cult.msp"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2014-express-adv" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLEXPR_2014_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLEXPR_2014_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2014-full-iso" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLFULL_2014_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLFULL_2014_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2017-express-adv" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLEXPR_2017_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLEXPR_2017_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2017-full-iso" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLFULL_2017_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLFULL_2017_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2022-express-adv" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLEXPR_2022_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLEXPR_2022_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2022-full-iso" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLFULL_2022_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLFULL_2022_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2025-express-adv" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLEXPR_2025_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLEXPR_2025_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2025-full-iso" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLFULL_2025_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLFULL_2025_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "sql2014-sp3-express" {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\SQLEXPR_2014_x64_ENU\SETUP.EXE"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\SQLEXPR_2014_x64_ENU"
                    FileDisplay     = "SETUP.EXE"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
            "ssms-20-2-1" {
                $isReady = [bool]($this.FindExistingPath("DL\sql\SSMS-Setup-ENU.exe") -or $this.FindExistingPath("DL\SSMS-Setup-ENU.exe"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "DL\sql"
                    FileDisplay     = "SSMS-Setup-ENU.exe"
                    Ready           = $isReady
                    RequiresExtract = $false
                    SourceExists    = $isReady
                    Category        = $cat
                    Item            = $it
                }
            }
            "ssms-18-12-1" {
                $isReady = [bool]($this.FindExistingPath("DL\sql\SSMS-Setup-ENU-18.12.1.exe") -or $this.FindExistingPath("DL\SSMS-Setup-ENU-18.12.1.exe"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "DL\sql"
                    FileDisplay     = "SSMS-Setup-ENU-18.12.1.exe"
                    Ready           = $isReady
                    RequiresExtract = $false
                    SourceExists    = $isReady
                    Category        = $cat
                    Item            = $it
                }
            }
            "ws2012r2-netfx35-sxs" {
                $det = $this.GetSxsDetails("WS2012R2")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-2012r2\$($det.SubfolderName)" } else { "DL\windows-2012r2\sxs-neutral\9600.17415" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "ws2016-netfx35-sxs" {
                $det = $this.GetSxsDetails("WS2016")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-2016\$($det.SubfolderName)" } else { "DL\windows-2016\sxs-neutral\14393.0" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "ws2019-netfx35-sxs" {
                $det = $this.GetSxsDetails("WS2019")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-2019\$($det.SubfolderName)" } else { "DL\windows-2019\sxs-neutral\17763.1" }
                $fDisp = if ($det.HasFiles) { "netfx3-ondemand [$($det.FoldersText)]" } else { "microsoft-windows-netfx3-ondemand-package.cab" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "ws2022-netfx35-sxs" {
                $det = $this.GetSxsDetails("WS2022")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-2022\$($det.SubfolderName)" } else { "DL\windows-2022\sxs-neutral\20348.1" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "ws2025-netfx35-sxs" {
                $det = $this.GetSxsDetails("WS2025")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-2025\$($det.SubfolderName)" } else { "DL\windows-2025\sxs-neutral\26100.1" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "win7sp1-netfx35-sxs" {
                $det = $this.GetSxsDetails("WIN7SP1")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-7sp1\$($det.SubfolderName)" } else { "DL\windows-7sp1\sxs-neutral\7601.17514" }
                $fDisp = if ($det.HasFiles -or $det.IsBuiltIn) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "win81-netfx35-sxs" {
                $det = $this.GetSxsDetails("WIN81")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-81\$($det.SubfolderName)" } else { "DL\windows-81\sxs-neutral\9600.17415" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            { $_ -in @("win10-netfx35-sxs", "winclient-netfx35-sxs") } {
                $det = $this.GetSxsDetails("WIN10")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-10\$($det.SubfolderName)" } else { "DL\windows-10\sxs-neutral\19045.1" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
            "win11-netfx35-sxs" {
                $det = $this.GetSxsDetails("WIN11")
                $rdy = [bool]$det.Present
                $tgt = if ($det.SubfolderName) { "DL\windows-11\$($det.SubfolderName)" } else { "DL\windows-11\sxs-neutral\22631.1" }
                $fDisp = if ($det.HasFiles) { "sources\sxs [$($det.FoldersText)]" } else { "sources\sxs" }
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = $tgt
                    FileDisplay     = $fDisp
                    Ready           = $rdy
                    RequiresExtract = $false
                    SourceExists    = $rdy
                    Category        = $cat
                    Item            = $it
                }
            }
        }

        if (-not $res -and $cat -eq "sharepoint_language_packs") {
            $lpFolder = if ($id -like "spf2010-lp-*") {
                "spf2010_lpk_sp2_x64_$cult"
            } elseif ($id -like "sps2010-lp-*") {
                "sps2010_lpk_sp2_x64_$cult"
            } elseif ($id -like "sps2013-lp-*") {
                "svr_lpk_sp1_x64_$cult"
            } elseif ($id -like "sps2016-lp-*") {
                "sps2016_lpk_x64_$cult"
            } elseif ($id -like "sps2019-lp-*") {
                "sps2019_lpk_x64_$cult"
            } elseif ($id -like "spsse-lp-*") {
                "spsse_lpk_x64_$cult"
            } else {
                "spf_lpk_sp1_x64_$cult"
            }
            $isSp1Mark2Update = ($id -match "-sp1-mark2-" -or $fn -match "(?i)(kb2880555|kb2880554)")
            if (-not $isSp1Mark2Update) {
                $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\$lpFolder\setup.exe"))
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\$lpFolder"
                    FileDisplay     = "setup.exe"
                    Ready           = $rdy
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            } else {
                $updDir1 = Join-Path $this.UnpackedDir "$lpFolder\updates"
                $mspFiles = @(Get-ChildItem -Path $updDir1 -Filter "*.msp" -File -ErrorAction SilentlyContinue)
                if ($mspFiles.Count -eq 0 -and $this.LocalUnpackedDir -and $this.LocalUnpackedDir -ne $this.UnpackedDir) {
                    $updDir2 = Join-Path $this.LocalUnpackedDir "$lpFolder\updates"
                    $mspFiles = @(Get-ChildItem -Path $updDir2 -Filter "*.msp" -File -ErrorAction SilentlyContinue)
                }
                $rdyMark2 = ($mspFiles.Count -gt 0)
                $res = @{
                    Id              = $id
                    Name            = $it.displayName
                    Target          = "InstallersUnpacked\$lpFolder\updates"
                    FileDisplay     = "svrproofsp-$cult.msp / *.msp"
                    Ready           = $rdyMark2
                    RequiresExtract = $true
                    SourceExists    = [bool]$srcExists
                    Category        = $cat
                    Item            = $it
                }
            }
        }

        if (-not $res -and $cat -eq "proofing_tools") {
            $rdy = [bool]($this.FindExistingPath("InstallersUnpacked\KB2920730_cabs\svrproof-$cult.msp"))
            $res = @{
                Id              = $id
                Name            = $it.displayName
                Target          = "InstallersUnpacked\KB2920730_cabs"
                FileDisplay     = "svrproof-$cult.msp"
                Ready           = $rdy
                RequiresExtract = $true
                SourceExists    = [bool]$srcExists
                Category        = $cat
                Item            = $it
            }
        }

        if (-not $res) {
            # Default direct-install package (OS updates, Prerequisites .msi/.exe, Cumulative Updates, SQL patches)
            $relTarget = "DL"
            if ($this.NetworkSourceRoot -and $destPath.StartsWith($this.NetworkSourceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                $relTarget = Split-Path ( $destPath.Substring($this.NetworkSourceRoot.Length).TrimStart('\', '/') ) -Parent
            } elseif ($destPath.StartsWith($this.ParentDir, [System.StringComparison]::OrdinalIgnoreCase)) {
                $relTarget = Split-Path ( $destPath.Substring($this.ParentDir.Length).TrimStart('\', '/') ) -Parent
            } elseif ($this.LocalWorkRoot -and $destPath.StartsWith($this.LocalWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                $relTarget = Split-Path ( $destPath.Substring($this.LocalWorkRoot.Length).TrimStart('\', '/') ) -Parent
            }
            if ([string]::IsNullOrWhiteSpace($relTarget)) { $relTarget = "DL" }
            $res = @{
                Id              = $id
                Name            = $it.displayName
                Target          = $relTarget
                FileDisplay     = $fn
                Ready           = [bool]$srcExists
                RequiresExtract = $false
                SourceExists    = [bool]$srcExists
                Category        = $cat
                Item            = $it
            }
        }

        if ($this.ItemPrepCache) { $this.ItemPrepCache[$id] = $res }
        return $res
    }

    # Snapshot edition/mode/SQL/proofing state ONCE per RefreshInstallReadiness pass
    $controller | Add-Member -MemberType ScriptMethod -Name "GetModeRequirementContext" -Value {
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        $activePrereqCat = switch ($this.SpEdition) {
            "SPF2010" { "prereq-SP_2010" }
            "SPS2010" { "prereq-SP_2010" }
            "SPF2013" { "prereq-SP_2013" }
            "SPS2013" { "prereq-SP_2013" }
            "SPS2016" { "prereq-SP_2016" }
            "SPS2019" { "prereq-SP_2019" }
            "SPSSE"   { "prereq-SP_SE" }
            default   { "prereq-SP_2013" }
        }
        $isMode2Or3 = [bool](($this.RbStandalone -and $this.RbStandalone.Checked) -or ($this.RbSingleServer -and $this.RbSingleServer.Checked))
        $sqlInstallerId = ""
        if ($isMode2Or3) {
            $sqlProf = $this.GetActiveSqlTargetProfile()
            $sqlInstallerId = if ($sqlProf -and $sqlProf.InstallerItemId) { [string]$sqlProf.InstallerItemId } else { "sql2017-express-adv" }
        }
        return @{
            BaseKey         = $baseKey
            ActivePrereqCat = $activePrereqCat
            IsMode2Or3      = $isMode2Or3
            SqlInstallerId  = $sqlInstallerId
            ReqProofSet     = $this.GetRequiredProofingCultureSet()
        }
    }

    # Evaluate whether an extraction package is required for the active Mode (1, 2, or 3), BaseSpLanguage, and selected SharePoint language packs
    $controller | Add-Member -MemberType ScriptMethod -Name "IsItemRequiredForCurrentMode" -Value {
        param($it, $ModeCtx = $null)
        if (-not $it) { return $false }
        $ctx = if ($null -ne $ModeCtx) { $ModeCtx } else { $this.GetModeRequirementContext() }
        $id = [string]$it.id
        $cat = [string]$it.category
        if ($id -eq "7zip-2603-x64-installer" -or $id -eq "uls-viewer") {
            return $true
        }
        if (($cat -eq $ctx.ActivePrereqCat -or $cat -eq "sharepoint_prerequisites") -and $script:SPModeReqPrereqIdSet.ContainsKey($id)) {
            return $true
        }
        if ($script:SPModeReqCoreCuIdSet.ContainsKey($id)) {
            return $true
        }
        $baseKey = $ctx.BaseKey
        if ($cat -eq "sharepoint_core") {
            if ($it.cultureCodes) {
                foreach ($cc in $it.cultureCodes) {
                    if ($cc.ToLower() -eq $baseKey) { return $true }
                }
            }
            return $false
        }
        if ($cat -eq "sharepoint_language_packs") {
            $is2010MuiCab = ($id -match "^sps?2010-kb4504709-mui-")
            if ($it.cultureCodes) {
                foreach ($cc in $it.cultureCodes) {
                    $ccKey = $cc.ToLower()
                    if ($is2010MuiCab -and $ccKey -eq $baseKey) {
                        return $true
                    }
                    if ($ccKey -ne $baseKey -and $this.SelectedSpLanguages.ContainsKey($ccKey)) {
                        return $true
                    }
                }
            }
            return $false
        }
        if ($cat -eq "proofing_tools") {
            $reqProofSet = $ctx.ReqProofSet
            if ($it.cultureCodes) {
                foreach ($cc in $it.cultureCodes) {
                    if ($reqProofSet.ContainsKey([string]$cc)) {
                        return $true
                    }
                }
            }
            return $false
        }
        if ($cat -eq "sql_server") {
            if (-not $ctx.IsMode2Or3) { return $false }
            return ($id -eq $ctx.SqlInstallerId)
        }
        return $false
    }

    # Compatibility shim: legacy Tab 4 Extract was merged into unified Tab Install steps grid.
    # Defer expensive Tab 4 grid rebuilds until Tab Install is actually visible!
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshExtractGrid" -Value {
        param([bool]$SkipReadiness = $false)
        $this.IsExtractGridDirty = $false
        if (-not $SkipReadiness) {
            if ($this.TabControl -and $this.TabInstall -and ($this.TabControl.SelectedTab -ne $this.TabInstall)) {
                $this.IsStepsGridDirty = $true
                return
            }
            if ($this.GridSteps) {
                $this.RefreshStepsGrid()
            } else {
                $this.RefreshInstallReadiness()
            }
        }
    }

    # Re-verify live membership of the installing account in the local Administrators group
}

function Initialize-SPGuiTabDownloadEvents {
    # Tab 2: Prepare 7-Zip OR Re-check Status (without re-extracting if already ready!)
    $btnPrepare7z.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $t = $c.CurrentStrings

        $has7zAlready = [bool]($c.FindExistingPath("InstallersUnpacked\7zip\7z.exe"))
        if ($has7zAlready) {
            # Re-check ONLY (do NOT extract again!)
            $c.InvalidateDiskCache()
            $c.Refresh7zStatus()
            $c.PopulateDownloadGrid()
            $c.RefreshExtractGrid()
            $d2012 = $c.GetSxsDetails("WS2012R2")
            $d2016 = $c.GetSxsDetails("WS2016")
            $d2019 = $c.GetSxsDetails("WS2019")
            $missWord = if ($t.PSObject.Properties["SxsMissingLangWord"] -and $t.SxsMissingLangWord) { $t.SxsMissingLangWord } else { "Missing" }
            $s2012 = if ($d2012.Present) { "$($t.SxsPresent) [$($d2012.FoldersText)]" } elseif ($d2012.LangMismatch) { "[!] $missWord $($d2012.HostUiLang) [$($d2012.FoldersText)]" } else { $t.SxsMissing }
            $s2016 = if ($d2016.Present) { "$($t.SxsPresent) [$($d2016.FoldersText)]" } elseif ($d2016.LangMismatch) { "[!] $missWord $($d2016.HostUiLang) [$($d2016.FoldersText)]" } else { $t.SxsMissing }
            $s2019 = if ($d2019.Present) { "$($t.SxsPresent) [$($d2019.FoldersText)]" } elseif ($d2019.LangMismatch) { "[!] $missWord $($d2019.HostUiLang) [$($d2019.FoldersText)]" } else { $t.SxsOptional }
            $c.ShowMessage(
                [string]::Format($t.Msg7zCheckOk, $s2012, $s2016, $s2019),
                $t.Msg7zCheckTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
            return
        }

        $c.BtnPrepare7z.Enabled = $false
        $c.BtnPrepare7z.Text = $t.Btn7zDownloading
        $c.DoEvents()
        try {
            $targetDl = $c.GetWriteDlDir()
            $targetUnpacked = $c.GetWriteUnpackedDir()
            if (-not (Test-Path $targetDl)) { New-Item -ItemType Directory -Path $targetDl -Force | Out-Null }

            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            $7zArch = $c.FindExistingPath("DL\tools\7z2603-x64.exe")
            if (-not $7zArch) { $7zArch = $c.FindExistingPath("DL\7z2603-x64.exe") }
            if (-not $7zArch) {
                $toolsDlDir = Join-Path $targetDl "tools"
                if (-not (Test-Path $toolsDlDir)) { New-Item -ItemType Directory -Path $toolsDlDir -Force | Out-Null }
                $7zArch = Join-Path $toolsDlDir "7z2603-x64.exe"
            }
            $expected7zSha2 = "0859C524B8A63551848F0C246ABDDCB1D0B7B656B0FBFE879F8D85E61A9E6EDD"
            $7zArchUrl = "https://github.com/ip7z/7zip/releases/download/26.03/7z2603-x64.exe"
            if (-not (Test-Path -LiteralPath $7zArch)) {
                $7zPart = "$7zArch.part"
                $wc2 = New-Object System.Net.WebClient
                try {
                    $wc2.DownloadFile($7zArchUrl, $7zPart)
                } finally {
                    $wc2.Dispose()
                }
                $dlSha2 = (Get-FileHash -LiteralPath $7zPart -Algorithm SHA256).Hash
                if ($dlSha2 -ine $expected7zSha2) {
                    Remove-Item -LiteralPath $7zPart -Force -ErrorAction SilentlyContinue
                    throw "7z2603-x64.exe SHA-256 verification failed (expected $expected7zSha2, got $dlSha2)."
                }
                Move-Item -LiteralPath $7zPart -Destination $7zArch -Force
            } else {
                $existingSha2 = (Get-FileHash -LiteralPath $7zArch -Algorithm SHA256).Hash
                if ($existingSha2 -ine $expected7zSha2) {
                    throw "7z2603-x64.exe SHA-256 mismatch at '$7zArch' (expected $expected7zSha2, got $existingSha2). Refusing to execute."
                }
            }

            $7zFullDir = Join-Path $targetUnpacked "7zip"
            if (-not (Test-Path $7zFullDir)) { New-Item -ItemType Directory -Path $7zFullDir -Force | Out-Null }

            $run7zArch = $7zArch
            if ($7zArch.StartsWith("\\")) {
                $tmp7z = Join-Path $env:TEMP "7z2603-x64.exe"
                Copy-Item -LiteralPath $7zArch -Destination $tmp7z -Force -ErrorAction SilentlyContinue
                if (Test-Path -LiteralPath $tmp7z) { $run7zArch = $tmp7z }
            }
            $null = Start-Process -FilePath $run7zArch -ArgumentList "/S /D=`"$7zFullDir`"" -Wait -PassThru -NoNewWindow
            $c.ShowMessage(
                $t.Msg7zSuccess,
                $t.Msg7zSuccessTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
        }
        catch {
            $c.ShowMessage(
                "7-Zip error: $($_.Exception.Message)",
                "Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            ) | Out-Null
        }
        finally {
            $c.BtnPrepare7z.Enabled = $true
            $c.InvalidateDiskCache()
            $c.Refresh7zStatus()
            $c.PopulateDownloadGrid()
            $c.RefreshExtractGrid()
        }
    })

    $txtIsoPath.Add_Leave({
        $c = $script:ActiveGUIController
        if ($c) { $null = $c.UpdateIsoDetectionPreview() }
    })

    $txtManualPath.Add_Leave({
        $c = $script:ActiveGUIController
        if ($c) { $null = $c.UpdateManualDetectionPreview() }
    })

    # Tab 2: Browse ISO/IMG
    $btnBrowseIso.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $iUser = $c.GetInteractiveUser()
        $hasUnmappedUserDrives = $false
        if ($iUser) {
            $netKeys = @(Get-ChildItem "Registry::HKEY_USERS\*\Network\*" -ErrorAction SilentlyContinue)
            foreach ($nk in $netKeys) {
                $drvLetter = "$($nk.PSChildName):\"
                if (-not (Test-Path -LiteralPath $drvLetter -ErrorAction SilentlyContinue)) {
                    $hasUnmappedUserDrives = $true
                    break
                }
            }
        }
        if ($iUser -and $hasUnmappedUserDrives) {
            $scriptDlg = @"
Add-Type -AssemblyName System.Windows.Forms
`$f = New-Object System.Windows.Forms.Form
`$f.TopMost = `$true
`$f.Opacity = 0
`$f.ShowInTaskbar = `$false
`$f.Width = 1; `$f.Height = 1
`$f.Show()
`$dlg = New-Object System.Windows.Forms.OpenFileDialog
`$dlg.Filter = 'Disk Images (*.iso;*.img)|*.iso;*.img|All Files (*.*)|*.*'
try {
    if (`$dlg.ShowDialog(`$f) -eq [System.Windows.Forms.DialogResult]::OK) {
        `$dlg.FileName | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    } else {
        '' | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    }
} finally {
    `$dlg.Dispose()
    `$f.Close()
    `$f.Dispose()
}
"@
            $picked = $c.InvokeAsInteractiveUser($scriptDlg, 300)
            if (-not [string]::IsNullOrWhiteSpace($picked)) {
                $c.TxtIsoPath.Text = $picked
                $null = $c.UpdateIsoDetectionPreview()
            }
            return
        }
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = "Disk Images (*.iso;*.img)|*.iso;*.img|All Files (*.*)|*.*"
        try {
            if ($dlg.ShowDialog($c.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $c.TxtIsoPath.Text = $dlg.FileName
                $null = $c.UpdateIsoDetectionPreview()
            }
        } finally {
            $dlg.Dispose()
        }
    })

    # Tab 2: Extract SxS from ISO/IMG (auto-detects OS/Build/Languages, supports both Standard sources\sxs ISOs and Modified Adguard install.swm ISOs, and merges languages!)
    $btnExtractIso.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $t = $c.CurrentStrings

        $rawIso = $c.TxtIsoPath.Text.Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($rawIso)) {
            $c.ShowMessage(
                "$($t.MsgIsoMissing)`n($rawIso)",
                $t.MsgIsoMissingTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        $isoFile = $c.ResolvePath($rawIso)
        $directAccessible = ($isoFile -and (Test-Path -LiteralPath $isoFile -ErrorAction SilentlyContinue))
        $iUser = $c.GetInteractiveUser()

        if (-not $directAccessible -and [string]::IsNullOrWhiteSpace($iUser)) {
            $c.ShowMessage(
                "$($t.MsgIsoMissing)`n($rawIso)",
                $t.MsgIsoMissingTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        $7zExe = $c.FindExistingPath("InstallersUnpacked\7zip\7z.exe")

        # Ensure full 7z.exe is unpacked if 7z2603-x64.exe exists in DL
        if (-not $7zExe) {
            $7zArch = $c.FindExistingPath("DL\tools\7z2603-x64.exe")
            if (-not $7zArch) { $7zArch = $c.FindExistingPath("DL\7z2603-x64.exe") }
            $7zFullDir = Join-Path ($c.GetWriteUnpackedDir()) "7zip"
            if ($7zArch) {
                if (-not (Test-Path $7zFullDir)) { New-Item -ItemType Directory -Path $7zFullDir -Force | Out-Null }
                $run7zArch = $7zArch
                if ($7zArch.StartsWith("\\")) {
                    $tmp7z = Join-Path $env:TEMP "7z2603-x64.exe"
                    Copy-Item -LiteralPath $7zArch -Destination $tmp7z -Force -ErrorAction SilentlyContinue
                    if (Test-Path -LiteralPath $tmp7z) { $run7zArch = $tmp7z }
                }
                $null = Start-Process -FilePath $run7zArch -ArgumentList "/S /D=`"$7zFullDir`"" -Wait -PassThru -NoNewWindow
                if (Test-Path (Join-Path $7zFullDir "7z.exe")) {
                    $7zExe = Join-Path $7zFullDir "7z.exe"
                }
            }
        }

        $isoInfo = $c.UpdateIsoDetectionPreview()
        $osFolder = if ($isoInfo -and $isoInfo.Valid -and $isoInfo.OsCode) {
            [string]$isoInfo.OsCode
        } elseif ($rawIso -match '(?i)win11|windows[_\-\s]*11|22000|22621|22631|22635') {
            "WIN11"
        } elseif ($rawIso -match '2025|26100') {
            "WS2025"
        } elseif ($rawIso -match '2022|20348') {
            "WS2022"
        } elseif ($rawIso -match '2016|14393') {
            "WS2016"
        } elseif ($rawIso -match '2019|17763') {
            "WS2019"
        } elseif ($rawIso -match '(?i)win8|windows[_\-\s]*8') {
            "WIN81"
        } elseif ($rawIso -match '2012|9600') {
            "WS2012R2"
        } elseif ($rawIso -match '7601|(?i)win7|windows[_\-\s]*7') {
            "WIN7SP1"
        } elseif ($rawIso -match '10240|15063|16299|17134|18362|18363|1904|(?i)win10|windows[_\-\s]*10') {
            "WIN10"
        } else {
            $c.DetectedOsCode
        }
        $isoBld = if ($isoInfo -and $isoInfo.Valid -and $isoInfo.Build) { [string]$isoInfo.Build } else { "" }
        $isoLangs = if ($isoInfo -and $isoInfo.Valid -and $isoInfo.Languages) { @($isoInfo.Languages) } else { @() }
        $subFolderName = $c.FormatSxsSubfolderName($osFolder, $isoBld, $isoLangs, $false)
        $winFolder = $c.ResolveWindowsDlFolder($osFolder)
        $destSxs = Join-Path ($c.GetWriteDlDir()) "$winFolder\$subFolderName"
        if (-not (Test-Path $destSxs)) { New-Item -ItemType Directory -Path $destSxs -Force | Out-Null }

        $c.BtnExtractIso.Enabled = $false
        $c.BtnExtractIso.Text = $t.BtnExtractingIso
        $c.DoEvents()

        # 22 wildcard patterns that match all .NET Framework 3.5 WinSxS component directories inside install.wim / install.swm (Adguard / modified ISOs)
        $netfxWimPatterns = @(
            '"1\Windows\WinSxS\*_b03f5f7f11d50a3a_*"',
            '"1\Windows\WinSxS\*_b77a5c561934e089_*"',
            '"1\Windows\WinSxS\*_netfx*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_microsoft-windows-netfx*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_microsoft-windows-n..*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_microsoft-windows-*corecomp*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_wpf-*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_wcf-*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_wwf-*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_presentation*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_reachframework*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_uiautomation*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_windowsbase*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_windowsformsintegration*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.componentmod*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.printing*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.servicemodel*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.speech*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.web*31bf3856ad364e35_*"',
            '"1\Windows\WinSxS\*_system.workflow*31bf3856ad364e35_*"'
        ) -join " "

        # Use $env:PUBLIC for temp extraction so both elevated admin and interactive user session have full read/write access
        $tempExtract = Join-Path $env:PUBLIC ("sp_sxs_iso_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
        try {
            New-Item -ItemType Directory -Path $tempExtract -Force | Out-Null
            $extractedOk = $false
            $hasStandardSxs = (-not $isoInfo -or -not $isoInfo.Valid -or $isoInfo.HasDirectSxs)

            # 1. Standard ISO: extract sources\sxs\*
            if ($hasStandardSxs) {
                if ($directAccessible) {
                    if ($7zExe -and (Test-Path $7zExe)) {
                        $args7z = "x `"$isoFile`" -o`"$tempExtract`" `"sources\sxs\*`" `"SOURCES\SXS\*`" -y -aoa"
                        $p7z = Start-Process -FilePath $7zExe -ArgumentList $args7z -WindowStyle Hidden -PassThru
                        $c.WaitProcessResponsive($p7z)
                    }
                } elseif ($iUser -and $7zExe -and (Test-Path $7zExe)) {
                    $safeIso = $rawIso.Replace("'", "''")
                    $safe7z = $7zExe.Replace("'", "''")
                    $safeOut = $tempExtract.Replace("'", "''")
                    $iScript = @"
`$ErrorActionPreference = 'Continue'
if (-not (Test-Path -LiteralPath '$safeIso')) {
    'MISSING_ISO' | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    exit 2
}
`$p = Start-Process -FilePath '$safe7z' -ArgumentList 'x "$safeIso" -o"$safeOut" "sources\sxs\*" "SOURCES\SXS\*" -y -aoa' -Wait -PassThru -NoNewWindow
"EXIT:`$(`$p.ExitCode)" | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
"@
                    $iResult = $c.InvokeAsInteractiveUser($iScript, 240)
                    if ($iResult -eq "MISSING_ISO") {
                        $c.ShowMessage(
                            "$($t.MsgIsoMissing)`n($rawIso)",
                            $t.MsgIsoMissingTitle,
                            [System.Windows.Forms.MessageBoxButtons]::OK,
                            [System.Windows.Forms.MessageBoxIcon]::Warning
                        ) | Out-Null
                        return
                    }
                }
            }

            $extractedSxsSub = Join-Path $tempExtract "sources\sxs"
            if (-not (Test-Path $extractedSxsSub)) {
                $extractedSxsSub = Join-Path $tempExtract "SOURCES\SXS"
            }

            # 2. Modified / Adguard ISO without sources\sxs: extract .NET 3.5 WinSxS folders from sources\install.swm / sources\install.wim
            if (-not (Test-Path $extractedSxsSub)) {
                $wimOutDir = Join-Path $tempExtract "wimout"
                New-Item -ItemType Directory -Path $wimOutDir -Force | Out-Null
                $wimExtracted = $false

                # Try Mount-DiskImage first if directly accessible (avoids copying multi-GB .swm/.wim to temp if OS can mount the ISO directly)
                if ($directAccessible -and $7zExe -and (Test-Path $7zExe)) {
                    $mounted = $null
                    try {
                        $mounted = Mount-DiskImage -ImagePath $isoFile -PassThru -ErrorAction Stop
                        $vol = $mounted | Get-Volume -ErrorAction Stop
                        if ($vol -and $vol.DriveLetter) {
                            $drvRoot = "$($vol.DriveLetter):\"
                            $isoSxs = Join-Path $drvRoot "sources\sxs"
                            $isoSwm = Join-Path $drvRoot "sources\install.swm"
                            $isoWim = Join-Path $drvRoot "sources\install.wim"
                            if (Test-Path $isoSxs) {
                                Copy-Item -Path (Join-Path $isoSxs "*") -Destination $destSxs -Recurse -Force -ErrorAction Stop
                                $extractedOk = $true
                                $wimExtracted = $true
                            } elseif (Test-Path $isoSwm) {
                                $pSwm = Start-Process -FilePath $7zExe -ArgumentList "x `"$isoSwm`" -o`"$wimOutDir`" $netfxWimPatterns -y -aoa" -WindowStyle Hidden -PassThru
                                $c.WaitProcessResponsive($pSwm)
                                $wimExtracted = $true
                            } elseif (Test-Path $isoWim) {
                                $pWim = Start-Process -FilePath $7zExe -ArgumentList "x `"$isoWim`" -o`"$wimOutDir`" $netfxWimPatterns -y -aoa" -WindowStyle Hidden -PassThru
                                $c.WaitProcessResponsive($pWim)
                                $wimExtracted = $true
                            }
                        }
                    } catch {
                        $null = $_
                    } finally {
                        if ($mounted) {
                            Dismount-DiskImage -ImagePath $isoFile -ErrorAction SilentlyContinue | Out-Null
                        }
                    }
                }

                # Fallback when Mount-DiskImage is unavailable (e.g. ISO over SMB network share or interactive user drive Y:):
                # extract sources\install*.swm / install.wim via 7z.exe, then extract .NET 3.5 WinSxS folders from it
                if (-not $wimExtracted -and $7zExe -and (Test-Path $7zExe)) {
                    $swmStageDir = Join-Path $tempExtract "swm"
                    New-Item -ItemType Directory -Path $swmStageDir -Force | Out-Null
                    if ($directAccessible) {
                        $pStage = Start-Process -FilePath $7zExe -ArgumentList "x `"$isoFile`" -o`"$swmStageDir`" `"sources\install*.swm`" `"sources\install.wim`" `"SOURCES\INSTALL*.SWM`" `"SOURCES\INSTALL.WIM`" -y -aoa" -WindowStyle Hidden -PassThru
                        $c.WaitProcessResponsive($pStage)
                    } elseif ($iUser) {
                        $safeIso = $rawIso.Replace("'", "''")
                        $safe7z = $7zExe.Replace("'", "''")
                        $safeSwm = $swmStageDir.Replace("'", "''")
                        $iScriptSwm = @"
`$ErrorActionPreference = 'Continue'
`$p = Start-Process -FilePath '$safe7z' -ArgumentList 'x "$safeIso" -o"$safeSwm" "sources\install*.swm" "sources\install.wim" "SOURCES\INSTALL*.SWM" "SOURCES\INSTALL.WIM" -y -aoa' -Wait -PassThru -NoNewWindow
"EXIT:`$(`$p.ExitCode)" | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
"@
                        $null = $c.InvokeAsInteractiveUser($iScriptSwm, 300)
                    }
                    $stagedWim = Get-ChildItem -Path $swmStageDir -Recurse -File -ErrorAction SilentlyContinue |
                        Where-Object { $_.Name -match '^(?i)install\.(swm|wim)$' } | Select-Object -First 1
                    if ($stagedWim) {
                        $pUnpackWim = Start-Process -FilePath $7zExe -ArgumentList "x `"$($stagedWim.FullName)`" -o`"$wimOutDir`" $netfxWimPatterns -y -aoa" -WindowStyle Hidden -PassThru
                        $c.WaitProcessResponsive($pUnpackWim)
                    }
                }

                $wimWinSxs = Join-Path $wimOutDir "1\Windows\WinSxS"
                if (Test-Path $wimWinSxs) {
                    $extractedSxsSub = $wimWinSxs
                }
            }

            if (Test-Path $extractedSxsSub) {
                Get-ChildItem -Path $extractedSxsSub -Force -ErrorAction SilentlyContinue | ForEach-Object {
                    $targetItem = Join-Path $destSxs $_.Name
                    if (Test-Path $targetItem) {
                        Remove-Item -Path $targetItem -Recurse -Force -ErrorAction SilentlyContinue
                    }
                    Move-Item -Path $_.FullName -Destination $destSxs -Force -ErrorAction SilentlyContinue
                }
            }

            # Save metadata into sxs_metadata.json inside $destSxs so exact Build & Languages are preserved
            if ($isoInfo -and $isoInfo.Valid) {
                try {
                    $metaFile = Join-Path $destSxs "sxs_metadata.json"
                    $newMeta = [ordered]@{
                        OsCode     = $osFolder
                        Builds     = @($isoInfo.Build)
                        Languages  = @($isoInfo.Languages)
                        SourceType = $isoInfo.SourceType
                        UpdatedAt  = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    }
                    $newMeta | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath $metaFile -Encoding UTF8 -Force
                } catch { $null = $_ }
            }

            $c.InvalidateDiskCache()
            $pkgDet = $c.InspectSxsFolder($destSxs)
            $finalDet = $c.GetSxsDetails($osFolder, $true)
            $extractedOk = [bool]($pkgDet -and $pkgDet.Valid)

            if ($extractedOk) {
                if ($osFolder -eq $c.DetectedOsCode) {
                    if (-not (Test-Path $c.StateDir)) { New-Item -ItemType Directory -Path $c.StateDir -Force | Out-Null }
                    Set-Content -Path (Join-Path $c.StateDir "sxs_path.txt") -Value $destSxs -Force -Encoding UTF8
                }
                $infoSuffix = "`n`nSubfolder: $subFolderName`nOS: $osFolder | Build: $($pkgDet.ShortBuild) | Lang: $($pkgDet.Languages -join ', ')"
                $c.ShowMessage(
                    ([string]::Format($t.MsgIsoSuccess, $destSxs) + $infoSuffix),
                    $t.MsgIsoSuccessTitle,
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                ) | Out-Null
            } else {
                $c.ShowMessage(
                    [string]::Format($t.MsgIsoWarn, $destSxs),
                    $t.MsgIsoWarnTitle,
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
            }
        } catch {
            $c.ShowMessage(
                "ISO extraction error: $($_.Exception.Message)",
                "Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            ) | Out-Null
        } finally {
            if (Test-Path $tempExtract) {
                Remove-Item -Path $tempExtract -Recurse -Force -ErrorAction SilentlyContinue
            }
            $c.BtnExtractIso.Enabled = $true
            $c.BtnExtractIso.Text = $c.CurrentStrings.BtnExtractIso
            $c.InvalidateDiskCache()
            $c.Refresh7zStatus()
            $c.PopulateDownloadGrid()
            $c.RefreshExtractGrid()
        }
    })

    # Tab 2: Manual SxS Browse & Copy
    $btnBrowseManual.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $iUser = $c.GetInteractiveUser()
        $hasUnmappedUserDrives = $false
        if ($iUser) {
            $netKeys = @(Get-ChildItem "Registry::HKEY_USERS\*\Network\*" -ErrorAction SilentlyContinue)
            foreach ($nk in $netKeys) {
                $drvLetter = "$($nk.PSChildName):\"
                if (-not (Test-Path -LiteralPath $drvLetter -ErrorAction SilentlyContinue)) {
                    $hasUnmappedUserDrives = $true
                    break
                }
            }
        }
        if ($iUser -and $hasUnmappedUserDrives) {
            $scriptDlg = @"
Add-Type -AssemblyName System.Windows.Forms
`$f = New-Object System.Windows.Forms.Form
`$f.TopMost = `$true
`$f.Opacity = 0
`$f.ShowInTaskbar = `$false
`$f.Width = 1; `$f.Height = 1
`$f.Show()
`$dlg = New-Object System.Windows.Forms.FolderBrowserDialog
`$dlg.Description = 'Select folder containing SxS files (sources\sxs)'
try {
    if (`$dlg.ShowDialog(`$f) -eq [System.Windows.Forms.DialogResult]::OK) {
        `$dlg.SelectedPath | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    } else {
        '' | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    }
} finally {
    `$dlg.Dispose()
    `$f.Close()
    `$f.Dispose()
}
"@
            $picked = $c.InvokeAsInteractiveUser($scriptDlg, 300)
            if (-not [string]::IsNullOrWhiteSpace($picked)) {
                $c.TxtManualPath.Text = $picked
                $null = $c.UpdateManualDetectionPreview()
                try {
                    if (-not (Test-Path $c.StateDir)) { New-Item -ItemType Directory -Path $c.StateDir -Force | Out-Null }
                    Set-Content -Path (Join-Path $c.StateDir "sxs_path.txt") -Value $picked -Force -Encoding UTF8
                } catch { $null = $_ }
            }
            return
        }
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Select folder containing SxS files (sources\sxs)"
        try {
            if ($dlg.ShowDialog($c.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $c.TxtManualPath.Text = $dlg.SelectedPath
                $null = $c.UpdateManualDetectionPreview()
                try {
                    if (-not (Test-Path $c.StateDir)) { New-Item -ItemType Directory -Path $c.StateDir -Force | Out-Null }
                    Set-Content -Path (Join-Path $c.StateDir "sxs_path.txt") -Value $dlg.SelectedPath -Force -Encoding UTF8
                } catch { $null = $_ }
            }
        } finally {
            $dlg.Dispose()
        }
    })

    $btnCopyManual.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $rawSrc = $c.TxtManualPath.Text.Trim().Trim('"')
        $src = $c.ResolvePath($rawSrc)
        $directSrc = ($src -and (Test-Path -LiteralPath $src -ErrorAction SilentlyContinue))
        $iUser = $c.GetInteractiveUser()
        if (-not $directSrc -and [string]::IsNullOrWhiteSpace($iUser)) {
            $c.ShowMessage("Please specify an existing folder containing SxS files!", "Folder Not Found", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            return
        }
        $manInfo = $c.UpdateManualDetectionPreview()
        $osFolder = if ($manInfo -and $manInfo.Valid -and $manInfo.OsCode) {
            [string]$manInfo.OsCode
        } elseif ($rawSrc -match '(?i)win11|windows[_\-\s]*11|22000|22621|22631|22635') {
            "WIN11"
        } elseif ($rawSrc -match '2025|26100') {
            "WS2025"
        } elseif ($rawSrc -match '2022|20348') {
            "WS2022"
        } elseif ($rawSrc -match '2016|14393') {
            "WS2016"
        } elseif ($rawSrc -match '2019|17763') {
            "WS2019"
        } elseif ($rawSrc -match '(?i)win8|windows[_\-\s]*8') {
            "WIN81"
        } elseif ($rawSrc -match '2012|9600') {
            "WS2012R2"
        } elseif ($rawSrc -match '7601|(?i)win7|windows[_\-\s]*7') {
            "WIN7SP1"
        } elseif ($rawSrc -match '10240|15063|16299|17134|18362|18363|1904|(?i)win10|windows[_\-\s]*10') {
            "WIN10"
        } else {
            $c.DetectedOsCode
        }
        $effSrc = if ($manInfo -and $manInfo.EffectivePath) { $manInfo.EffectivePath } else { $src }
        $subFolderName = if ($manInfo -and $manInfo.Valid -and $manInfo.SubfolderName) {
            [string]$manInfo.SubfolderName
        } else {
            $c.FormatSxsSubfolderName($osFolder, "", @(), $false)
        }
        $winFolder = $c.ResolveWindowsDlFolder($osFolder)
        $destSxs = Join-Path ($c.GetWriteDlDir()) "$winFolder\$subFolderName"
        if (-not (Test-Path $destSxs)) { New-Item -ItemType Directory -Path $destSxs -Force | Out-Null }
        $tempManual = Join-Path $env:PUBLIC ("sp_sxs_man_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
        try {
            if ($directSrc) {
                Copy-Item -Path (Join-Path $effSrc "*") -Destination $destSxs -Force -Recurse
            } else {
                New-Item -ItemType Directory -Path $tempManual -Force | Out-Null
                $safeSrc = $rawSrc.Replace("'", "''")
                $safeOut = $tempManual.Replace("'", "''")
                $iScript = @"
if (-not (Test-Path -LiteralPath '$safeSrc')) {
    'MISSING_SRC' | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
    exit 2
}
`$srcToCopy = '$safeSrc'
if (Test-Path -LiteralPath (Join-Path '$safeSrc' 'sources\sxs')) {
    `$srcToCopy = Join-Path '$safeSrc' 'sources\sxs'
}
Copy-Item -Path (Join-Path `$srcToCopy '*') -Destination '$safeOut' -Force -Recurse -ErrorAction SilentlyContinue
'OK' | Out-File -FilePath `$DoneFile -Encoding UTF8 -Force
"@
                $res = $c.InvokeAsInteractiveUser($iScript, 240)
                if ($res -eq "MISSING_SRC") {
                    $c.ShowMessage("Please specify an existing folder containing SxS files!", "Folder Not Found", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                    return
                }
                Get-ChildItem -Path $tempManual -Force -ErrorAction SilentlyContinue | ForEach-Object {
                    $targetItem = Join-Path $destSxs $_.Name
                    if (Test-Path $targetItem) { Remove-Item -Path $targetItem -Recurse -Force -ErrorAction SilentlyContinue }
                    Move-Item -Path $_.FullName -Destination $destSxs -Force -ErrorAction SilentlyContinue
                }
            }
            $c.InvalidateDiskCache()
            $pkgDet = $c.InspectSxsFolder($destSxs)
            $finalDet = $c.GetSxsDetails($osFolder, $true)
            if ($osFolder -eq $c.DetectedOsCode) {
                if (-not (Test-Path $c.StateDir)) { New-Item -ItemType Directory -Path $c.StateDir -Force | Out-Null }
                Set-Content -Path (Join-Path $c.StateDir "sxs_path.txt") -Value $destSxs -Force -Encoding UTF8
            }
            $infoSuffix = "`n`nSubfolder: $subFolderName`nOS: $osFolder | Build: $($pkgDet.ShortBuild) | Lang: $($pkgDet.Languages -join ', ')"
            $c.ShowMessage(([string]::Format($c.CurrentStrings.MsgIsoSuccess, $destSxs) + $infoSuffix), $c.CurrentStrings.MsgIsoSuccessTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        } catch {
            $c.ShowMessage("Copy error: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        } finally {
            if (Test-Path $tempManual) { Remove-Item -Path $tempManual -Recurse -Force -ErrorAction SilentlyContinue }
            $c.InvalidateDiskCache()
            $c.Refresh7zStatus()
            $c.PopulateDownloadGrid()
            $c.RefreshExtractGrid()
        }
    })

    $btnGoToDownload.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.FlushPendingLanguageSync($true)
            $c.TabControl.SelectedTab = $c.TabInstall
        }
    })

    # Tab 3: Category Checkboxes (checking/unchecking ONLY changes column 0 selection for that category!)
    $controller | Add-Member -MemberType ScriptMethod -Name "HandleOsFilterCheckboxChanged" -Value {
        param([string]$OsGroup)
        if ($this.IsUpdatingFilters) { return }
        $anyOsNow = [bool](
            ($this.ChkFilter2012 -and $this.ChkFilter2012.Checked) -or
            ($this.ChkFilter2016 -and $this.ChkFilter2016.Checked) -or
            ($this.ChkFilter2019 -and $this.ChkFilter2019.Checked) -or
            ($this.ChkFilter2022 -and $this.ChkFilter2022.Checked) -or
            ($this.ChkFilter2025 -and $this.ChkFilter2025.Checked) -or
            ($this.ChkFilterWin7 -and $this.ChkFilterWin7.Checked) -or
            ($this.ChkFilterWin81 -and $this.ChkFilterWin81.Checked) -or
            ($this.ChkFilterWin10 -and $this.ChkFilterWin10.Checked) -or
            ($this.ChkFilterWin11 -and $this.ChkFilterWin11.Checked)
        )
        $this.IsUpdatingFilters = $true
        try {
            if ($this.ChkFilterAll -and $this.ChkFilterAll.Checked) {
                $this.ChkFilterAll.Checked = $false
            }
            if ($this.ChkFilterPrereq) {
                $this.ChkFilterPrereq.Checked = $anyOsNow
            }
        } finally {
            $this.IsUpdatingFilters = $false
        }
        $this.UpdateDlOsPickerButtonLabel()
        $this.RefreshOsCompatibilityStatus()
        $this.RefreshModeAndBadges()
        if ($this.TabControl -and $this.TabSxs -and ($this.TabControl.SelectedTab -eq $this.TabSxs)) {
            $this.Refresh7zStatus()
        }
        $this.ApplyCategorySelection($OsGroup)
        $this.RefreshExtractGrid()
        $this.ResetInstallTabSettingsToDefault($true)
    }
    $chkFilter2012.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WS2012R2") }
    })
    $chkFilter2016.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WS2016") }
    })
    $chkFilter2019.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WS2019") }
    })
    $chkFilter2022.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WS2022") }
    })
    $chkFilter2025.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WS2025") }
    })
    $chkFilterWin7.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WIN7SP1") }
    })
    $chkFilterWin81.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WIN81") }
    })
    $chkFilterWin10.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WIN10") }
    })
    $chkFilterWin11.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) { $c.HandleOsFilterCheckboxChanged("WIN11") }
    })
    $chkFilterPrereq.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) {
            if (-not $c.ChkFilterPrereq.Checked -and $c.ChkFilterAll.Checked) {
                $c.IsUpdatingFilters = $true
                $c.ChkFilterAll.Checked = $false
                $c.IsUpdatingFilters = $false
            }
            $c.ApplyCategorySelection("Prereq")
            $c.RefreshExtractGrid()
        }
    })
    $chkFilterCore.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) {
            if (-not $c.ChkFilterCore.Checked -and $c.ChkFilterAll.Checked) {
                $c.IsUpdatingFilters = $true
                $c.ChkFilterAll.Checked = $false
                $c.IsUpdatingFilters = $false
            }
            $c.ApplyCategorySelection("Core")
            $c.RefreshExtractGrid()
        }
    })
    $chkFilterLp.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) {
            if (-not $c.ChkFilterLp.Checked -and $c.ChkFilterAll.Checked) {
                $c.IsUpdatingFilters = $true
                $c.ChkFilterAll.Checked = $false
                $c.IsUpdatingFilters = $false
            }
            $c.ApplyCategorySelection("LP")
            $c.RefreshExtractGrid()
        }
    })
    $chkFilterSql.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) {
            if (-not $c.ChkFilterSql.Checked -and $c.ChkFilterAll.Checked) {
                $c.IsUpdatingFilters = $true
                $c.ChkFilterAll.Checked = $false
                $c.IsUpdatingFilters = $false
            }
            $c.ApplyCategorySelection("SQL")
            $c.RefreshExtractGrid()
        }
    })
    $chkFilterAll.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingFilters) {
            $c.IsUpdatingFilters = $true
            try {
                if ($c.ChkFilterAll.Checked) {
                    $c.ChkFilter2012.Checked = $true
                    $c.ChkFilter2016.Checked = $true
                    $c.ChkFilter2019.Checked = $true
                    if ($c.ChkFilter2022)  { $c.ChkFilter2022.Checked = $true }
                    if ($c.ChkFilter2025)  { $c.ChkFilter2025.Checked = $true }
                    if ($c.ChkFilterWin7)  { $c.ChkFilterWin7.Checked = $true }
                    if ($c.ChkFilterWin81) { $c.ChkFilterWin81.Checked = $true }
                    if ($c.ChkFilterWin10) { $c.ChkFilterWin10.Checked = $true }
                    if ($c.ChkFilterWin11) { $c.ChkFilterWin11.Checked = $true }
                    $c.ChkFilterPrereq.Checked = $true
                    $c.ChkFilterCore.Checked = $true
                    $c.ChkFilterLp.Checked = $true
                    $c.ChkFilterSql.Checked = $true
                    foreach ($r in $c.GridFiles.Rows) {
                        $r.Cells["Select"].Value = $true
                    }
                    $c.SortDownloadGridBySelection()
                } else {
                    $c.ChkFilter2012.Checked = ($c.DetectedOsCode -eq "WS2012R2")
                    $c.ChkFilter2016.Checked = ($c.DetectedOsCode -eq "WS2016")
                    $c.ChkFilter2019.Checked = ($c.DetectedOsCode -eq "WS2019")
                    if ($c.ChkFilter2022)  { $c.ChkFilter2022.Checked = ($c.DetectedOsCode -eq "WS2022") }
                    if ($c.ChkFilter2025)  { $c.ChkFilter2025.Checked = ($c.DetectedOsCode -eq "WS2025") }
                    if ($c.ChkFilterWin7)  { $c.ChkFilterWin7.Checked = ($c.DetectedOsCode -eq "WIN7SP1") }
                    if ($c.ChkFilterWin81) { $c.ChkFilterWin81.Checked = ($c.DetectedOsCode -eq "WIN81") }
                    if ($c.ChkFilterWin10) { $c.ChkFilterWin10.Checked = ($c.DetectedOsCode -eq "WIN10") }
                    if ($c.ChkFilterWin11) { $c.ChkFilterWin11.Checked = ($c.DetectedOsCode -eq "WIN11") }
                    $c.ChkFilterPrereq.Checked = $true
                    $c.ChkFilterCore.Checked = $true
                    $c.ChkFilterLp.Checked = $true
                    $c.ChkFilterSql.Checked = $true
                }
                $c.UpdateDlOsPickerButtonLabel()
                $c.GridFiles.InvalidateColumn(0)
            } finally {
                $c.IsUpdatingFilters = $false
            }
            if (-not $c.ChkFilterAll.Checked) {
                $c.ApplyCategorySelection("ALL")
            } else {
                $c.UpdateDownloadStats()
            }
            $c.RefreshExtractGrid()
            $c.ResetInstallTabSettingsToDefault($true)
        }
    })

    $btnDlOsPicker.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.CtxDlOsPicker -and $c.BtnDlOsPicker) {
            $c.UpdateDlOsPickerButtonLabel()
            $c.CtxDlOsPicker.Show($c.BtnDlOsPicker, (New-Object System.Drawing.Point(0, $c.BtnDlOsPicker.Height)))
        }
    })
    $ctxDlOsPicker.Add_Closing({
        param($srcObj, $e)
        if ($e.CloseReason -eq [System.Windows.Forms.ToolStripDropDownCloseReason]::ItemClicked) {
            $e.Cancel = $true
        }
    })
    foreach ($miOs in $ctxDlOsPicker.Items) {
        if ($miOs -is [System.Windows.Forms.ToolStripMenuItem]) {
            $miOs.Add_Click({
                param($srcObj, $e)
                $c = $script:ActiveGUIController
                if (-not $c) { return }
                $tagOs = [string]$srcObj.Tag
                $autoOs = if ($c.PSObject.Properties["AutoDetectedOsCode"] -and $c.AutoDetectedOsCode) { [string]$c.AutoDetectedOsCode } else { [string]$c.DetectedOsCode }
                $c.IsUpdatingFilters = $true
                try {
                    if ($tagOs -in @("__DETECTED_ONLY__", "__DETECTED__")) {
                        $c.ChkFilter2012.Checked = ($autoOs -eq "WS2012R2")
                        $c.ChkFilter2016.Checked = ($autoOs -eq "WS2016")
                        $c.ChkFilter2019.Checked = ($autoOs -eq "WS2019")
                        if ($c.ChkFilter2022)  { $c.ChkFilter2022.Checked = ($autoOs -eq "WS2022") }
                        if ($c.ChkFilter2025)  { $c.ChkFilter2025.Checked = ($autoOs -eq "WS2025") }
                        if ($c.ChkFilterWin7)  { $c.ChkFilterWin7.Checked = ($autoOs -eq "WIN7SP1") }
                        if ($c.ChkFilterWin81) { $c.ChkFilterWin81.Checked = ($autoOs -eq "WIN81") }
                        if ($c.ChkFilterWin10) { $c.ChkFilterWin10.Checked = ($autoOs -eq "WIN10") }
                        if ($c.ChkFilterWin11) { $c.ChkFilterWin11.Checked = ($autoOs -eq "WIN11") }
                        if ($c.ChkFilterAll) { $c.ChkFilterAll.Checked = $false }
                    } elseif ($tagOs -eq "__ALL_OS__") {
                        $c.ChkFilter2012.Checked = $true
                        $c.ChkFilter2016.Checked = $true
                        $c.ChkFilter2019.Checked = $true
                        if ($c.ChkFilter2022)  { $c.ChkFilter2022.Checked = $true }
                        if ($c.ChkFilter2025)  { $c.ChkFilter2025.Checked = $true }
                        if ($c.ChkFilterWin7)  { $c.ChkFilterWin7.Checked = $true }
                        if ($c.ChkFilterWin81) { $c.ChkFilterWin81.Checked = $true }
                        if ($c.ChkFilterWin10) { $c.ChkFilterWin10.Checked = $true }
                        if ($c.ChkFilterWin11) { $c.ChkFilterWin11.Checked = $true }
                    } elseif ($tagOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")) {
                        $isNowChk = [bool]$srcObj.Checked
                        if (-not $isNowChk -and $c.ChkFilterAll.Checked) {
                            $c.ChkFilterAll.Checked = $false
                        }
                        switch ($tagOs) {
                            "WS2012R2" { $c.ChkFilter2012.Checked = $isNowChk }
                            "WS2016"   { $c.ChkFilter2016.Checked = $isNowChk }
                            "WS2019"   { $c.ChkFilter2019.Checked = $isNowChk }
                            "WS2022"   { if ($c.ChkFilter2022)  { $c.ChkFilter2022.Checked = $isNowChk } }
                            "WS2025"   { if ($c.ChkFilter2025)  { $c.ChkFilter2025.Checked = $isNowChk } }
                            "WIN7SP1"  { if ($c.ChkFilterWin7)  { $c.ChkFilterWin7.Checked = $isNowChk } }
                            "WIN81"    { if ($c.ChkFilterWin81) { $c.ChkFilterWin81.Checked = $isNowChk } }
                            "WIN10"    { if ($c.ChkFilterWin10) { $c.ChkFilterWin10.Checked = $isNowChk } }
                            "WIN11"    { if ($c.ChkFilterWin11) { $c.ChkFilterWin11.Checked = $isNowChk } }
                        }
                    }
                    $anyOsNow = [bool](
                        ($c.ChkFilter2012 -and $c.ChkFilter2012.Checked) -or
                        ($c.ChkFilter2016 -and $c.ChkFilter2016.Checked) -or
                        ($c.ChkFilter2019 -and $c.ChkFilter2019.Checked) -or
                        ($c.ChkFilter2022 -and $c.ChkFilter2022.Checked) -or
                        ($c.ChkFilter2025 -and $c.ChkFilter2025.Checked) -or
                        ($c.ChkFilterWin7 -and $c.ChkFilterWin7.Checked) -or
                        ($c.ChkFilterWin81 -and $c.ChkFilterWin81.Checked) -or
                        ($c.ChkFilterWin10 -and $c.ChkFilterWin10.Checked) -or
                        ($c.ChkFilterWin11 -and $c.ChkFilterWin11.Checked)
                    )
                    if ($c.ChkFilterPrereq) {
                        $c.ChkFilterPrereq.Checked = $anyOsNow
                    }
                } finally {
                    $c.IsUpdatingFilters = $false
                }
                $c.UpdateDlOsPickerButtonLabel()
                $c.RefreshOsCompatibilityStatus()
                $c.RefreshModeAndBadges()
                if ($c.TabControl -and $c.TabSxs -and ($c.TabControl.SelectedTab -eq $c.TabSxs)) {
                    $c.Refresh7zStatus()
                }
                $c.RelayoutDownloadFilterBar()
                if ($tagOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")) {
                    $c.ApplyCategorySelection($tagOs)
                } else {
                    $c.ApplyCategorySelection("ALL")
                }
                $c.RefreshExtractGrid()
                $c.ResetInstallTabSettingsToDefault($true)
                if ($tagOs -in @("__DETECTED_ONLY__", "__DETECTED__", "__ALL_OS__") -and $c.CtxDlOsPicker) {
                    $c.CtxDlOsPicker.Close([System.Windows.Forms.ToolStripDropDownCloseReason]::AppClicked)
                }
            })
        }
    }

    $btnDlAllFor.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.CtxDlAllEditions -and $c.BtnDlAllFor) {
            $c.UpdateDlAllButtonLabel()
            $c.CtxDlAllEditions.Show($c.BtnDlAllFor, (New-Object System.Drawing.Point(0, $c.BtnDlAllFor.Height)))
        }
    })
    $ctxDlAllEditions.Add_Closing({
        param($srcObj, $e)
        if ($e.CloseReason -eq [System.Windows.Forms.ToolStripDropDownCloseReason]::ItemClicked) {
            $e.Cancel = $true
        }
    })
    foreach ($miItemDl in $ctxDlAllEditions.Items) {
        if ($miItemDl -is [System.Windows.Forms.ToolStripMenuItem]) {
            $miItemDl.Add_Click({
                param($srcObj, $e)
                $c = $script:ActiveGUIController
                if (-not $c) { return }
                if (-not $c.DownloadAllEditions) { $c.DownloadAllEditions = @{} }
                $tagStr = [string]$srcObj.Tag
                if ($tagStr -in @("__HDR_MAIN__", "__HDR_NON_EN__")) {
                    return
                } elseif ($tagStr -eq "__ALL__") {
                    foreach ($edObj in @(Get-SPEditionCatalog)) {
                        $c.DownloadAllEditions[$edObj.Code.ToUpper()] = $true
                    }
                    $c.ApplyDownloadAllEditions()
                    if ($c.CtxDlAllEditions) { $c.CtxDlAllEditions.Close([System.Windows.Forms.ToolStripDropDownCloseReason]::AppClicked) }
                } elseif ($tagStr -eq "__ALL_NON_EN__") {
                    foreach ($edObj in @(Get-SPEditionCatalog)) {
                        $c.DownloadAllEditions["$($edObj.Code.ToUpper()):NON_EN"] = $true
                    }
                    $c.ApplyDownloadAllEditions()
                    if ($c.CtxDlAllEditions) { $c.CtxDlAllEditions.Close([System.Windows.Forms.ToolStripDropDownCloseReason]::AppClicked) }
                } elseif ($tagStr -eq "__ALL_EVERYTHING__") {
                    foreach ($edObj in @(Get-SPEditionCatalog)) {
                        $edUp = $edObj.Code.ToUpper()
                        $c.DownloadAllEditions[$edUp] = $true
                        $c.DownloadAllEditions["${edUp}:NON_EN"] = $true
                    }
                    $c.ApplyDownloadAllEditions()
                    if ($c.CtxDlAllEditions) { $c.CtxDlAllEditions.Close([System.Windows.Forms.ToolStripDropDownCloseReason]::AppClicked) }
                } elseif ($tagStr -eq "__NONE__") {
                    $c.DownloadAllEditions.Clear()
                    $c.ApplyDownloadAllEditions()
                    if ($c.CtxDlAllEditions) { $c.CtxDlAllEditions.Close([System.Windows.Forms.ToolStripDropDownCloseReason]::AppClicked) }
                } elseif ($tagStr) {
                    $codeUp = $tagStr.ToUpper()
                    if ($srcObj.Checked) {
                        $c.DownloadAllEditions[$codeUp] = $true
                    } else {
                        $null = $c.DownloadAllEditions.Remove($codeUp)
                    }
                    $c.ApplyDownloadAllEditions()
                }
            })
        }
    }

    # Commit checkbox clicks in GridFiles immediately so download stats and installation readiness stay synced in real time
    $gridFiles.Add_CurrentCellDirtyStateChanged({
        param($srcObj, $e)
        if ($srcObj.IsCurrentCellDirty) {
            $null = $srcObj.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $gridFiles.Add_CellValueChanged({
        param($srcObj, $e)
        if ($e.RowIndex -ge 0 -and $e.ColumnIndex -eq 0) {
            $c = $script:ActiveGUIController
            if ($c -and -not $c.IsUpdatingFilters) {
                $c.InvalidateSelectionCache()
                $c.IsUpdatingFilters = $true
                try {
                    if (-not [bool]$srcObj.Rows[$e.RowIndex].Cells[0].Value -and $c.ChkFilterAll.Checked) {
                        $c.ChkFilterAll.Checked = $false
                    }
                    $c.SortDownloadGridBySelection()
                    $srcObj.InvalidateColumn(0)
                } finally {
                    $c.IsUpdatingFilters = $false
                }
                $c.UpdateDownloadStats()
                $c.RefreshExtractGrid()
            }
        }
    })

    $btnDlSelectAll.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            if (-not $c.DownloadAllEditions) { $c.DownloadAllEditions = @{} }
            $curEd = if ($c.SpEdition) { $c.SpEdition.ToUpper() } else { "SPF2013" }
            $c.DownloadAllEditions[$curEd] = $true
            $c.ApplyDownloadAllEditions()
        }
    })

    $btnDlDeselectDone.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.GridFiles) {
            $readyStr = $c.CurrentStrings.StatusDlReady
            $c.InvalidateSelectionCache()
            $c.IsUpdatingFilters = $true
            $c.GridFiles.SuspendLayout()
            try {
                if ($c.ChkFilterAll) { $c.ChkFilterAll.Checked = $false }
                foreach ($r in $c.GridFiles.Rows) {
                    if ($r.Cells["Status"].Value -eq $readyStr -or $r.Cells["Status"].Value -like "*Ready*" -or $r.Cells["Status"].Value -like "*Gotowy*") {
                        $r.Cells[0].Value = $false
                    }
                }
                $c.SortDownloadGridBySelection()
                $c.GridFiles.InvalidateColumn(0)
            } finally {
                $c.GridFiles.ResumeLayout($false)
                $c.IsUpdatingFilters = $false
            }
            $c.UpdateDownloadStats()
            $c.RefreshExtractGrid()
        }
    })

    $btnRefreshNetShare.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.RefreshNetworkShareStatus($true)
        }
    })

    $btnOpenDl.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $openTarget = if (Test-Path $c.DlDir) { $c.DlDir } else { $c.GetWriteDlDir() }
            if (Test-Path $openTarget) { Start-Process explorer.exe -ArgumentList "`"$openTarget`"" }
        }
    })

    $btnGoToExtract.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.FlushPendingLanguageSync($false)
            $c.Refresh7zStatus()
            $c.TabControl.SelectedTab = $c.TabSxs
        }
    })

    $tabControl.Add_SelectedIndexChanged({
        $c = $script:ActiveGUIController
        if ($c) {
            $isInstallNow = ($c.TabControl.SelectedTab -eq $c.TabInstall)
            $c.FlushPendingLanguageSync($isInstallNow)
            if ($c.TabControl.SelectedTab -eq $c.TabMode) {
                $c.RefreshOsCompatibilityStatus()
                $c.RelayoutSpLanguageTiles()
            } elseif ($c.TabControl.SelectedTab -eq $c.TabDownload) {
                $c.UpdateDlOsPickerButtonLabel()
                $c.UpdateDownloadStats()
            } elseif ($c.TabControl.SelectedTab -eq $c.TabSxs) {
                $c.RelayoutSpLanguageTiles()
                $c.Refresh7zStatus()
            } elseif ($isInstallNow) {
                if ($c.IsStepsGridDirty -or (-not $c.GridSteps) -or $c.GridSteps.Rows.Count -eq 0) {
                    $c.RefreshStepsGrid()
                } else {
                    $c.RefreshInstallReadiness()
                }
            }
        }
    })

    $btnStopDl.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c -or -not $c.IsDownloading) { return }
        $c.CancelDownloadRequested = $true
        $c.BtnStopDl.Enabled = $false
        $c.BtnStopDl.Text = if ($c.CurrentStrings -and $c.CurrentStrings.PSObject.Properties["BtnStopping"] -and $c.CurrentStrings.BtnStopping) { $c.CurrentStrings.BtnStopping } elseif ($c.CurrentLanguage -like "pl*") { "Zatrzymywanie..." } else { "Stopping..." }
        if ($c.ActiveDownloadRequest) {
            try { $c.ActiveDownloadRequest.Abort() } catch { $null = $_ }
        }
    })

    $btnStartDl.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        if ($c.IsDownloading) {
            $c.CancelDownloadRequested = $true
            if ($c.BtnStopDl) {
                $c.BtnStopDl.Enabled = $false
                $c.BtnStopDl.Text = if ($c.CurrentStrings -and $c.CurrentStrings.PSObject.Properties["BtnStopping"] -and $c.CurrentStrings.BtnStopping) { $c.CurrentStrings.BtnStopping } elseif ($c.CurrentLanguage -like "pl*") { "Zatrzymywanie..." } else { "Stopping..." }
            }
            if ($c.ActiveDownloadRequest) {
                try { $c.ActiveDownloadRequest.Abort() } catch { $null = $_ }
            }
            return
        }
        $t = $c.CurrentStrings
        if ($c.ChkAcceptEula -and -not $c.ChkAcceptEula.Checked) {
            $isPl = ($c.CurrentLanguage -like "pl*")
            $eulaWarnTitle = if ($t -and $t.PSObject.Properties["WarnAcceptEulaTitle"] -and $t.WarnAcceptEulaTitle) {
                $t.WarnAcceptEulaTitle
            } elseif ($isPl) {
                "Wymagana akceptacja warunk$([char]0x00F3)w licencji (EULA)"
            } else {
                "License Terms (EULA) Acceptance Required"
            }
            $eulaWarnMsg = if ($t -and $t.PSObject.Properties["WarnAcceptEulaMsg"] -and $t.WarnAcceptEulaMsg) {
                $t.WarnAcceptEulaMsg
            } elseif ($isPl) {
                "Przed rozpocz$([char]0x0119)ciem pobierania zaznacz pole 'Akceptuj$([char]0x0119) warunki licencyjne oprogramowania Microsoft (MSLT) oraz 7-Zip (GNU LGPL)' w zak$([char]0x0142)adce 1 ('Tryb instalacji i konfiguracja')."
            } else {
                "Before starting downloads, please check 'I accept the Microsoft Software License Terms (MSLT) and 7-Zip (GNU LGPL) license terms' in Tab 1 ('Installation Mode & Configuration')."
            }
            $c.ShowMessage(
                $eulaWarnMsg,
                $eulaWarnTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            $c.TabControl.SelectedTab = $c.TabMode
            return
        }
        $numCult = try {
            if ($c.CurrentLanguage) {
                [System.Globalization.CultureInfo]::GetCultureInfo([string]$c.CurrentLanguage)
            } else {
                [System.Globalization.CultureInfo]::CurrentCulture
            }
        } catch {
            [System.Globalization.CultureInfo]::InvariantCulture
        }

        $rowsToDl = @($c.GridFiles.Rows | Where-Object { [bool]$_.Cells["Select"].Value -and $_.Tag -and -not [string]::IsNullOrWhiteSpace($_.Tag.downloadUrl) })
        if ($rowsToDl.Count -eq 0) {
            $c.ShowMessage($t.MsgDlNone, "Info", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
            return
        }
        $c.IsDownloading = $true
        $c.CancelDownloadRequested = $false
        $c.ActiveDownloadRequest = $null
        $c.BtnStartDl.Enabled = $false
        $c.BtnStartDl.Text = $t.BtnDownloading
        if ($c.BtnStopDl) {
            $c.BtnStopDl.Enabled = $true
            $c.BtnStopDl.BackColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
            $c.BtnStopDl.ForeColor = [System.Drawing.Color]::White
            $c.BtnStopDl.Text = if ($t.PSObject.Properties["BtnStopDownload"] -and $t.BtnStopDownload) { $t.BtnStopDownload } elseif ($c.CurrentLanguage -like "pl*") { "Zatrzymaj pobieranie" } else { "Stop Download" }
        }
        $c.PbDlOverall.Maximum = 10000
        $c.PbDlOverall.Value = 0

        # Calculate total bytes across all selected downloadable items so overall percentage is byte-accurate
        $totalBytesAll = 0.0
        foreach ($r in $rowsToDl) {
            $it = $r.Tag
            $sz = if ($it.downloadFileSizeBytes -gt 0) { [double]$it.downloadFileSizeBytes } else { 1048576.0 }
            $totalBytesAll += $sz
        }

        $completedBytesSoFar = 0.0
        $doneCount = 0
        $errCount = 0
        $lastSpeedBps = 0.0
        $wasCancelled = $false

        try {
            if (([System.Management.Automation.PSTypeName]'SPPowerStateHelper').Type) {
                [SPPowerStateHelper]::PreventSleep()
            }
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            foreach ($r in $rowsToDl) {
                if ($c.CancelDownloadRequested) {
                    $wasCancelled = $true
                    break
                }
                $it = $r.Tag
                $existingPath = $c.ResolveItemDestinationPath($it, $false)
                $expectedItemBytes = if ($it.downloadFileSizeBytes -gt 0) { [double]$it.downloadFileSizeBytes } else { 1048576.0 }

                $existingReady = $false
                if (Test-Path -LiteralPath $existingPath) {
                    $existLen = (Get-Item -LiteralPath $existingPath).Length
                    $sizeMatches = ($existLen -gt 0) -and (($it.downloadFileSizeBytes -le 0) -or ($existLen -eq [long]$it.downloadFileSizeBytes))
                    if ($sizeMatches) {
                        if ($c.ChkFastVerify.Checked -or [string]::IsNullOrWhiteSpace($it.sha256)) {
                            $existingReady = $true
                        } else {
                            $r.Cells["Status"].Value = $t.StatusDlVerifying
                            $c.DoEvents()
                            $existingHash = try { (Get-FileHash -LiteralPath $existingPath -Algorithm SHA256).Hash } catch { "" }
                            if ($existingHash -ieq $it.sha256) {
                                $existingReady = $true
                            }
                        }
                    }
                }
                if ($existingReady) {
                    $null = $c.GetItemPreparationInfo($it, $true)
                    $r.Cells["Status"].Value = $t.StatusDlReady
                    $r.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    $doneCount++
                    $completedBytesSoFar += $expectedItemBytes
                    $overallPctSkip = if ($totalBytesAll -gt 0) { [math]::Min(100.0, ($completedBytesSoFar * 100.0) / $totalBytesAll) } else { 100.0 }
                    $c.UpdateDownloadProgressBar(100.0, $overallPctSkip, $lastSpeedBps, $it.displayName)
                    $c.UpdateDownloadStats()
                    $c.DoEvents()
                    continue
                }
                $destPath = $c.ResolveItemDestinationPath($it, $true)
                $initialOverallPct = if ($totalBytesAll -gt 0) { [math]::Min(100.0, ($completedBytesSoFar * 100.0) / $totalBytesAll) } else { 0.0 }
                $c.UpdateDownloadProgressBar(0.0, $initialOverallPct, 0.0, $it.displayName)

                $r.Cells["Status"].Value = "$($t.StatusDlInProgress) $((0.0).ToString('00.00', $numCult))%"
                if ($r.Index -ge 0) { $c.GridFiles.FirstDisplayedScrollingRowIndex = $r.Index }
                $c.DoEvents()

                $tempPath = "$destPath.part"
                $verifyHash = (-not [string]::IsNullOrWhiteSpace($it.sha256))
                $sha256 = $null
                $streamHashHex = ""
                $itemBytesRead = 0L
                $contentLen = -1L
                try {
                    $destFolder = Split-Path -Parent $destPath
                    if (-not (Test-Path -LiteralPath $destFolder)) {
                        try {
                            New-Item -ItemType Directory -Path $destFolder -Force -ErrorAction Stop | Out-Null
                        } catch [System.UnauthorizedAccessException] {
                            $relDest = ([string]$it.relativeDestination).TrimStart('\', '/').Replace('/', '\')
                            $fallbackLocalDl = if ($c.LocalDlDir) { [string]$c.LocalDlDir } else { Join-Path $c.ParentDir "DL" }
                            if (-not [string]::IsNullOrWhiteSpace($fallbackLocalDl) -and -not [string]::IsNullOrWhiteSpace($relDest) -and $destPath -notlike "$fallbackLocalDl*") {
                                $destPath = Join-Path $fallbackLocalDl $relDest
                                $tempPath = "$destPath.part"
                                $destFolder = Split-Path -Parent $destPath
                                if (-not (Test-Path -LiteralPath $destFolder)) {
                                    New-Item -ItemType Directory -Path $destFolder -Force -ErrorAction Stop | Out-Null
                                }
                            } else {
                                throw
                            }
                        }
                    }
                    if (Test-Path -LiteralPath $tempPath) {
                        Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
                    }

                    $req = [System.Net.HttpWebRequest]::Create($it.downloadUrl)
                    $c.ActiveDownloadRequest = $req
                    $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SP2013Installer/2.0"
                    $req.Timeout = 30000
                    $req.ReadWriteTimeout = 30000
                    $req.AllowAutoRedirect = $true
                    $req.KeepAlive = $false

                    $respTask = $req.GetResponseAsync()
                    $swConn = [System.Diagnostics.Stopwatch]::StartNew()
                    while (-not $respTask.Wait(50)) {
                        $c.DoEvents()
                        if ($c.CancelDownloadRequested) {
                            try { $req.Abort() } catch { $null = $_ }
                            throw "__USER_CANCELLED__"
                        }
                        if ($swConn.ElapsedMilliseconds -gt 35000) {
                            try { $req.Abort() } catch { $null = $_ }
                            throw "Connection timed out after 35 seconds."
                        }
                    }
                    $resp = $respTask.GetAwaiter().GetResult()
                    try {
                        if ($resp.ContentType -and $resp.ContentType -match 'text/html') {
                            throw "Server returned HTML webpage instead of binary file"
                        }
                        $contentLen = $resp.ContentLength
                        $itemTotalBytes = if ($contentLen -gt 0) { [double]$contentLen } else { $expectedItemBytes }
                        if ($contentLen -gt 0 -and $contentLen -ne $expectedItemBytes) {
                            $totalBytesAll = [math]::Max(1.0, $totalBytesAll + ([double]$contentLen - $expectedItemBytes))
                            $expectedItemBytes = [double]$contentLen
                        }

                        if ($verifyHash) {
                            $sha256 = [System.Security.Cryptography.SHA256]::Create()
                        }

                        $respStream = $resp.GetResponseStream()
                        $fileStream = New-Object System.IO.FileStream($tempPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 65536)
                        try {
                            $buffer = New-Object byte[] 65536
                            $itemBytesRead = 0L
                            $swTotal = [System.Diagnostics.Stopwatch]::StartNew()
                            $swSample = [System.Diagnostics.Stopwatch]::StartNew()
                            $sampleBytes = 0L
                            $smoothedSpeedBps = 0.0
                            $lastUiUpdateMs = -1000L

                            while ($true) {
                                if ($c.CancelDownloadRequested) {
                                    try { $req.Abort() } catch { $null = $_ }
                                    throw "__USER_CANCELLED__"
                                }
                                $toRead = $buffer.Length
                                if ($contentLen -gt 0) {
                                    $remBytes = $contentLen - $itemBytesRead
                                    if ($remBytes -le 0) { break }
                                    if ($remBytes -lt $toRead) { $toRead = [int]$remBytes }
                                }

                                $readTask = $respStream.ReadAsync($buffer, 0, $toRead)
                                $swRead = [System.Diagnostics.Stopwatch]::StartNew()
                                while (-not $readTask.Wait(50)) {
                                    $c.DoEvents()
                                    if ($c.CancelDownloadRequested) {
                                        try { $req.Abort() } catch { $null = $_ }
                                        throw "__USER_CANCELLED__"
                                    }
                                    if ($swRead.ElapsedMilliseconds -gt 45000) {
                                        try { $req.Abort() } catch { $null = $_ }
                                        throw "Download stream stalled (timeout 45s)."
                                    }
                                }
                                $read = $readTask.GetAwaiter().GetResult()
                                if ($read -le 0) { break }

                                $fileStream.Write($buffer, 0, $read)
                                if ($sha256) {
                                    $null = $sha256.TransformBlock($buffer, 0, $read, $buffer, 0)
                                }
                                $itemBytesRead += $read
                                $sampleBytes += $read

                                $elapsedSampleMs = $swSample.ElapsedMilliseconds
                                if ($elapsedSampleMs -ge 200) {
                                    $instSpeed = ($sampleBytes * 1000.0) / [double]$elapsedSampleMs
                                    if ($smoothedSpeedBps -le 0.0) {
                                        $smoothedSpeedBps = $instSpeed
                                    } else {
                                        $smoothedSpeedBps = ($smoothedSpeedBps * 0.6) + ($instSpeed * 0.4)
                                    }
                                    $sampleBytes = 0L
                                    $swSample.Restart()
                                }

                                $nowMs = $swTotal.ElapsedMilliseconds
                                if (($nowMs - $lastUiUpdateMs) -ge 80) {
                                    $lastUiUpdateMs = $nowMs
                                    $displaySpeed = if ($smoothedSpeedBps -gt 0.0) {
                                        $smoothedSpeedBps
                                    } elseif ($nowMs -gt 0) {
                                        ($itemBytesRead * 1000.0) / [double]$nowMs
                                    } else {
                                        0.0
                                    }
                                    $lastSpeedBps = $displaySpeed

                                    $itemPct = if ($itemTotalBytes -gt 0) { [math]::Min(100.0, ($itemBytesRead * 100.0) / $itemTotalBytes) } else { 0.0 }
                                    $overallBytesNow = $completedBytesSoFar + $itemBytesRead
                                    $overallPct = if ($totalBytesAll -gt 0) { [math]::Min(100.0, ($overallBytesNow * 100.0) / $totalBytesAll) } else { $itemPct }

                                    $c.UpdateDownloadProgressBar($itemPct, $overallPct, $displaySpeed, $it.displayName)
                                    $r.Cells["Status"].Value = "$($t.StatusDlInProgress) $($itemPct.ToString('00.00', $numCult))%"
                                    $c.DoEvents()
                                }
                            }

                            if ($sha256) {
                                $null = $sha256.TransformFinalBlock($buffer, 0, 0)
                                $streamHashHex = [System.BitConverter]::ToString($sha256.Hash).Replace("-", "")
                            }

                            $swTotal.Stop()
                            if ($smoothedSpeedBps -le 0.0 -and $swTotal.Elapsed.TotalSeconds -gt 0.0) {
                                $smoothedSpeedBps = $itemBytesRead / $swTotal.Elapsed.TotalSeconds
                            }
                            $lastSpeedBps = $smoothedSpeedBps
                        } finally {
                            if ($sha256) { $sha256.Dispose() }
                            $fileStream.Close()
                            $fileStream.Dispose()
                            $respStream.Close()
                            $respStream.Dispose()
                        }
                    } finally {
                        $resp.Close()
                    }

                    if ($itemBytesRead -le 0) {
                        throw "Downloaded file is empty (0 bytes)."
                    }
                    if ($contentLen -gt 0 -and $itemBytesRead -ne $contentLen) {
                        throw "Incomplete download ($itemBytesRead of $contentLen bytes received)."
                    }
                    if ($verifyHash) {
                        $r.Cells["Status"].Value = $t.StatusDlVerifying
                        $c.DoEvents()
                        $calcHash = if ($streamHashHex) { $streamHashHex } else { (Get-FileHash -LiteralPath $tempPath -Algorithm SHA256).Hash }
                        if ($calcHash -ine $it.sha256) {
                            throw "SHA256 mismatch (expected $($it.sha256), got $calcHash)"
                        }
                    }

                    if (Test-Path -LiteralPath $destPath) {
                        Remove-Item -LiteralPath $destPath -Force -ErrorAction SilentlyContinue
                    }
                    Move-Item -LiteralPath $tempPath -Destination $destPath -Force

                    $null = $c.GetItemPreparationInfo($it, $true)
                    $doneCount++
                    $completedBytesSoFar += $expectedItemBytes
                    $finalOverallPct = if ($totalBytesAll -gt 0) { [math]::Min(100.0, ($completedBytesSoFar * 100.0) / $totalBytesAll) } else { 100.0 }
                    $c.UpdateDownloadProgressBar(100.0, $finalOverallPct, $lastSpeedBps, $it.displayName)

                    $r.Cells["Status"].Value = $t.StatusDlReady
                    $r.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                } catch {
                    if (Test-Path -LiteralPath $tempPath) {
                        Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
                    }
                    if ($c.CancelDownloadRequested -or $_.Exception.Message -match "__USER_CANCELLED__") {
                        $wasCancelled = $true
                        $r.Cells["Status"].Value = $t.StatusDlTodo
                        $r.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
                        break
                    }
                    $errCount++
                    $r.Cells["Status"].Value = "Error: $($_.Exception.Message)"
                    $r.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
                } finally {
                    $c.ActiveDownloadRequest = $null
                }

                $c.UpdateDownloadStats()
                $c.DoEvents()
            }

            if (-not $wasCancelled -and $errCount -eq 0) {
                if (-not (Test-Path $c.StateDir)) { New-Item -ItemType Directory -Path $c.StateDir -Force | Out-Null }
                Set-Content -Path (Join-Path $c.StateDir "download_prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
            }
        } finally {
            if (([System.Management.Automation.PSTypeName]'SPPowerStateHelper').Type) {
                [SPPowerStateHelper]::AllowSleep()
            }
            $c.IsDownloading = $false
            $c.CancelDownloadRequested = $false
            $c.ActiveDownloadRequest = $null
            $c.BtnStartDl.Enabled = $true
            $c.BtnStartDl.Text = $c.CurrentStrings.BtnStartDl
            if ($c.BtnStopDl) {
                $c.BtnStopDl.Enabled = $false
                $c.BtnStopDl.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
                $c.BtnStopDl.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
                $c.BtnStopDl.Text = if ($c.CurrentStrings -and $c.CurrentStrings.PSObject.Properties["BtnStopDownload"] -and $c.CurrentStrings.BtnStopDownload) { $c.CurrentStrings.BtnStopDownload } elseif ($c.CurrentLanguage -like "pl*") { "Zatrzymaj pobieranie" } else { "Stop Download" }
            }
            $c.InvalidateDiskCache()
            $c.UpdateDownloadStats()
            $c.RefreshExtractGrid()
            $c.DoEvents()
            if ($c.PSObject.Properties['PendingCloseAfterAbort'] -and $c.PendingCloseAfterAbort) {
                $c.PendingCloseAfterAbort = $false
                $c.AllowProgrammaticClose = $true
                if ($c.Form -and (-not $c.Form.IsDisposed)) {
                    $c.Form.BeginInvoke([Action]{ try { if (-not $c.Form.IsDisposed) { $c.Form.Close() } } catch { $null = $_ } }) | Out-Null
                }
            }
        }

        if ($wasCancelled) {
            $stopLbl = if ($c.CurrentStrings -and $c.CurrentStrings.PSObject.Properties["StatusDownloadStoppedByUser"] -and $c.CurrentStrings.StatusDownloadStoppedByUser) { $c.CurrentStrings.StatusDownloadStoppedByUser } elseif ($c.CurrentLanguage -like "pl*") { "Pobieranie zatrzymane przez u$([char]0x017C)ytkownika." } else { "Download stopped by user." }
            $c.UpdateDownloadProgressBar(0.0, 0.0, 0.0, $stopLbl)
        } elseif ($errCount -eq 0) {
            $c.ShowMessage([string]::Format($t.MsgDlDone, $doneCount), $t.MsgDlDoneTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        } else {
            $c.ShowMessage([string]::Format($t.MsgDlErrors, $errCount, $doneCount), $t.MsgDlErrorsTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        }
    })

}
