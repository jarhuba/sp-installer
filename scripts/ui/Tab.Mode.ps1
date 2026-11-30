<#
.SYNOPSIS
    Tab 1 (Installation Mode, Edition, OS, Languages, Product Keys, SQL Target & Folders) controls, methods, and events.
.NOTES
    Module:   Tab.Mode.ps1 (dot-sourced inside New-SPInstallerWindow)
    Encoding: UTF-8 with BOM
#>

function Initialize-SPGuiTabModeControls {
    # ==============================================================================
    # TAB 1: INSTALLATION MODE & CONFIGURATION (UNNUMBERED)
    # ==============================================================================
    $tabMode = New-Object System.Windows.Forms.TabPage
    $tabMode.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabMode.AutoScroll = $true
    $tabControl.TabPages.Add($tabMode)

    $grpSys = New-Object System.Windows.Forms.GroupBox
    $grpSys.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpSys.Location = New-Object System.Drawing.Point(16, 6)
    $grpSys.Size = New-Object System.Drawing.Size(1170, 56)
    $tabMode.Controls.Add($grpSys)

    $lblOsPick = New-Object System.Windows.Forms.Label
    $lblOsPick.Location = New-Object System.Drawing.Point(16, 22)
    $lblOsPick.AutoSize = $true
    $lblOsPick.Visible = $false

    $rbOs2012 = New-Object System.Windows.Forms.CheckBox
    $rbOs2012.Text = "WS 2012 R2"
    $rbOs2012.Location = New-Object System.Drawing.Point(168, 20)
    $rbOs2012.AutoSize = $true
    $rbOs2012.Checked = ($detectedOsCode -eq "WS2012R2")
    $rbOs2012.Visible = $false

    $rbOs2016 = New-Object System.Windows.Forms.CheckBox
    $rbOs2016.Text = "WS 2016"
    $rbOs2016.Location = New-Object System.Drawing.Point(276, 20)
    $rbOs2016.AutoSize = $true
    $rbOs2016.Checked = ($detectedOsCode -eq "WS2016")
    $rbOs2016.Visible = $false

    $rbOs2019 = New-Object System.Windows.Forms.CheckBox
    $rbOs2019.Text = "WS 2019"
    $rbOs2019.Location = New-Object System.Drawing.Point(362, 20)
    $rbOs2019.AutoSize = $true
    $rbOs2019.Checked = ($detectedOsCode -eq "WS2019")
    $rbOs2019.Visible = $false

    $rbOs2022 = New-Object System.Windows.Forms.CheckBox
    $rbOs2022.Text = "WS 2022"
    $rbOs2022.Location = New-Object System.Drawing.Point(448, 20)
    $rbOs2022.AutoSize = $true
    $rbOs2022.Checked = ($detectedOsCode -eq "WS2022")
    $rbOs2022.Visible = $false

    $rbOs2025 = New-Object System.Windows.Forms.CheckBox
    $rbOs2025.Text = "WS 2025"
    $rbOs2025.Location = New-Object System.Drawing.Point(534, 20)
    $rbOs2025.AutoSize = $true
    $rbOs2025.Checked = ($detectedOsCode -eq "WS2025")
    $rbOs2025.Visible = $false

    $rbOsWin7 = New-Object System.Windows.Forms.CheckBox
    $rbOsWin7.Text = "Windows 7 SP1"
    $rbOsWin7.Location = New-Object System.Drawing.Point(620, 20)
    $rbOsWin7.AutoSize = $true
    $rbOsWin7.Checked = ($detectedOsCode -eq "WIN7SP1")
    $rbOsWin7.Visible = $false

    $rbOsWin81 = New-Object System.Windows.Forms.CheckBox
    $rbOsWin81.Text = "Windows 8.1"
    $rbOsWin81.Location = New-Object System.Drawing.Point(620, 20)
    $rbOsWin81.AutoSize = $true
    $rbOsWin81.Checked = ($detectedOsCode -eq "WIN81")
    $rbOsWin81.Visible = $false

    $rbOsWin10 = New-Object System.Windows.Forms.CheckBox
    $rbOsWin10.Text = "Windows 10"
    $rbOsWin10.Location = New-Object System.Drawing.Point(620, 20)
    $rbOsWin10.AutoSize = $true
    $rbOsWin10.Checked = ($detectedOsCode -eq "WIN10")
    $rbOsWin10.Visible = $false

    $rbOsWin11 = New-Object System.Windows.Forms.CheckBox
    $rbOsWin11.Text = "Windows 11"
    $rbOsWin11.Location = New-Object System.Drawing.Point(620, 20)
    $rbOsWin11.AutoSize = $true
    $rbOsWin11.Checked = ($detectedOsCode -eq "WIN11")
    $rbOsWin11.Visible = $false

    $lblOsCompatBanner = New-Object System.Windows.Forms.Label
    $lblOsCompatBanner.Location = New-Object System.Drawing.Point(16, 15)
    $lblOsCompatBanner.Size = New-Object System.Drawing.Size(760, 36)
    $lblOsCompatBanner.AutoEllipsis = $true
    $lblOsCompatBanner.UseMnemonic = $false
    $lblOsCompatBanner.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblOsCompatBanner.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
    $grpSys.Controls.Add($lblOsCompatBanner)

    $btnUnlockVariantSys = New-Object System.Windows.Forms.Button
    $btnUnlockVariantSys.Location = New-Object System.Drawing.Point(560, 17)
    $btnUnlockVariantSys.Size = New-Object System.Drawing.Size(210, 28)
    $btnUnlockVariantSys.BackColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnUnlockVariantSys.ForeColor = [System.Drawing.Color]::White
    $btnUnlockVariantSys.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnUnlockVariantSys.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnUnlockVariantSys.FlatAppearance.BorderSize = 0
    $btnUnlockVariantSys.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnUnlockVariantSys.Visible = $false
    $grpSys.Controls.Add($btnUnlockVariantSys)

    $lblLangPick = New-Object System.Windows.Forms.Label
    $lblLangPick.Location = New-Object System.Drawing.Point(790, 22)
    $lblLangPick.AutoSize = $true
    $grpSys.Controls.Add($lblLangPick)

    # Single dropdown selector with all 49 SharePoint languages from downloads, defaulting to detected Windows UI language
    $cmbLang = New-Object System.Windows.Forms.ComboBox
    $cmbLang.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbLang.MaxDropDownItems = 18
    $cmbLang.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $cmbLang.Location = New-Object System.Drawing.Point(880, 18)
    $cmbLang.Size = New-Object System.Drawing.Size(272, 26)
    $grpSys.Controls.Add($cmbLang)

    $selectedLangIdx = 0
    for ($i = 0; $i -lt $sortedLanguages.Count; $i++) {
        $lo = $sortedLanguages[$i]
        $displayItem = "$($lo.nativeName) - $($lo.nameEn) [$($lo.culture)]"
        $null = $cmbLang.Items.Add($displayItem)
        if ($lo.culture -ieq $resolvedInitialCulture) {
            $selectedLangIdx = $i
        }

        $menuItem = New-Object System.Windows.Forms.ToolStripMenuItem($displayItem)
        $menuItem.Tag = $lo.culture
        $menuItem.Add_Click({
            param($srcObj, $e)
            if ($script:ActiveGUIController -and $srcObj.Tag) {
                $script:ActiveGUIController.SetLanguage([string]$srcObj.Tag)
            }
        })
        $null = $ctxHeaderLang.Items.Add($menuItem)
    }
    if ($cmbLang.Items.Count -gt 0) {
        $cmbLang.SelectedIndex = $selectedLangIdx
    }

    # 1.1b SharePoint Languages to Download & Install (responsive flow grid of 50 3:2 country-flag rectangles)
    $grpSpLangs = New-Object System.Windows.Forms.GroupBox
    $grpSpLangs.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpSpLangs.Location = New-Object System.Drawing.Point(16, 66)
    $grpSpLangs.Size = New-Object System.Drawing.Size(1170, 158)
    $tabMode.Controls.Add($grpSpLangs)

    $langToolTip = if (Get-Command New-SPFieldToolTip -ErrorAction SilentlyContinue) {
        New-SPFieldToolTip
    } else {
        $ttMain = New-Object System.Windows.Forms.ToolTip
        $ttMain.AutoPopDelay = 30000
        $ttMain.InitialDelay = 350
        $ttMain.ReshowDelay = 120
        $ttMain.ShowAlways = $true
        $ttMain
    }

    $gridOrderedLangs = @()
    foreach ($pc in @("en-US", "pl-PL")) {
        if ($languageMap.ContainsKey($pc.ToLower())) {
            $gridOrderedLangs += $languageMap[$pc.ToLower()]
        }
    }
    foreach ($lo in ($availableLanguages | Sort-Object culture)) {
        if ($gridOrderedLangs.culture -notcontains $lo.culture) {
            $gridOrderedLangs += $lo
        }
    }

    $ctxBaseSpLang = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxBaseSpLang.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)
    foreach ($lo in $sortedLanguages) {
        $baseMenuText = "$($lo.nativeName) - $($lo.nameEn) [$($lo.culture)]"
        $miBase = New-Object System.Windows.Forms.ToolStripMenuItem($baseMenuText)
        $miBase.Tag = $lo.culture
        $miBase.Add_Click({
            param($srcObj, $e)
            if ($script:ActiveGUIController -and $srcObj.Tag) {
                $script:ActiveGUIController.SetBaseSpLanguage([string]$srcObj.Tag)
            }
        })
        $null = $ctxBaseSpLang.Items.Add($miBase)
    }

    $langTileControls = @{}
    $langTileBitmaps = @{}
    $tileTooltipCache = @{}
    $tileW = 58
    $tileH = 39
    $gapX = 5
    $gapY = 5
    $startX = 14
    $startY = 20
    $tileCols = [math]::Max(1, [math]::Floor(((1170 - ($startX * 2)) + $gapX) / ($tileW + $gapX)))

    for ($idx = 0; $idx -lt $gridOrderedLangs.Count; $idx++) {
        $lo = $gridOrderedLangs[$idx]
        $cult = [string]$lo.culture
        $cultKey = $cult.ToLower()
        $colIdx = $idx % $tileCols
        $rowIdx = [math]::Floor($idx / $tileCols)
        $tx = $startX + ($colIdx * ($tileW + $gapX))
        $ty = $startY + ($rowIdx * ($tileH + $gapY))

        $bmpBase = New-LanguageFlagBitmap -Culture $cult -FlagCode $lo.flag -Selected $true -IsBaseSelector $true -Width $tileW -Height $tileH
        $bmpSel = New-LanguageFlagBitmap -Culture $cult -FlagCode $lo.flag -Selected $true -IsBaseSelector $false -Width $tileW -Height $tileH
        $bmpUnsel = New-LanguageFlagBitmap -Culture $cult -FlagCode $lo.flag -Selected $false -IsBaseSelector $false -Width $tileW -Height $tileH
        $langTileBitmaps[$cultKey] = @{
            Base       = $bmpBase
            Selected   = $bmpSel
            Unselected = $bmpUnsel
            Culture    = $cult
        }

        $lblTile = New-Object System.Windows.Forms.Label
        $lblTile.AutoSize = $false
        $lblTile.Size = New-Object System.Drawing.Size($tileW, $tileH)
        $lblTile.Location = New-Object System.Drawing.Point($tx, $ty)
        $lblTile.Cursor = [System.Windows.Forms.Cursors]::Hand
        $lblTile.Tag = $cult
        $lblTile.Image = $bmpUnsel
        $initTipName = if ($lo.nameEn) { $lo.nameEn.ToLower() } elseif ($lo.namePl) { $lo.namePl.ToLower() } else { $cult }
        $initTipTxt = "$cult ($initTipName)"
        $langToolTip.SetToolTip($lblTile, $initTipTxt)
        $tileTooltipCache[$cultKey] = $initTipTxt
        $lblTile.Add_Click({
            param($srcObj, $e)
            $c = $script:ActiveGUIController
            if ($c -and $srcObj.Tag) {
                if ([string]$srcObj.Tag -ieq $c.BaseSpLanguage) {
                    $c.OpenBaseSpLanguageMenu($srcObj)
                } else {
                    $c.ToggleSpLanguage([string]$srcObj.Tag)
                }
            }
        })
        $grpSpLangs.Controls.Add($lblTile)
        $langTileControls[$cultKey] = $lblTile
    }

    # 1.2 Architecture Mode Group
    $grpArch = New-Object System.Windows.Forms.GroupBox
    $grpArch.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpArch.Location = New-Object System.Drawing.Point(16, 214)
    $grpArch.Size = New-Object System.Drawing.Size(1170, 148)
    $tabMode.Controls.Add($grpArch)

    $pbMode1 = New-Object System.Windows.Forms.PictureBox
    $pbMode1.Location = New-Object System.Drawing.Point(16, 22)
    $pbMode1.Size = New-Object System.Drawing.Size(38, 28)
    $pbMode1.Enabled = $isDomainJoined
    $pbMode1.Cursor = if ($isDomainJoined) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::No }
    if (Get-Command New-SPModePictogramBitmap -ErrorAction SilentlyContinue) {
        $pbMode1.Image = New-SPModePictogramBitmap -ModeNumber "1"
    }
    $grpArch.Controls.Add($pbMode1)

    $rbComplete = New-Object System.Windows.Forms.RadioButton
    $rbComplete.Font = New-Object System.Drawing.Font("Segoe UI Bold", 9.5, [System.Drawing.FontStyle]::Bold)
    $rbComplete.Location = New-Object System.Drawing.Point(62, 20)
    $rbComplete.AutoSize = $true
    $rbComplete.Enabled = $isDomainJoined
    $rbComplete.Checked = $isDomainJoined
    $grpArch.Controls.Add($rbComplete)
    $pbMode1.Add_Click({ if ($script:ActiveGUIController -and $script:ActiveGUIController.RbComplete -and $script:ActiveGUIController.RbComplete.Enabled) { $script:ActiveGUIController.RbComplete.Checked = $true } })

    $lblCompleteDesc = New-Object System.Windows.Forms.Label
    $lblCompleteDesc.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblCompleteDesc.ForeColor = if ($isDomainJoined) { [System.Drawing.Color]::FromArgb(71, 85, 105) } else { [System.Drawing.Color]::FromArgb(185, 28, 28) }
    $lblCompleteDesc.Location = New-Object System.Drawing.Point(82, 41)
    $lblCompleteDesc.Size = New-Object System.Drawing.Size(1040, 18)
    $grpArch.Controls.Add($lblCompleteDesc)

    $pbMode2 = New-Object System.Windows.Forms.PictureBox
    $pbMode2.Location = New-Object System.Drawing.Point(16, 65)
    $pbMode2.Size = New-Object System.Drawing.Size(38, 28)
    $pbMode2.Cursor = [System.Windows.Forms.Cursors]::Hand
    if (Get-Command New-SPModePictogramBitmap -ErrorAction SilentlyContinue) {
        $pbMode2.Image = New-SPModePictogramBitmap -ModeNumber "2"
    }
    $grpArch.Controls.Add($pbMode2)

    $rbStandalone = New-Object System.Windows.Forms.RadioButton
    $rbStandalone.Font = New-Object System.Drawing.Font("Segoe UI Bold", 9.5, [System.Drawing.FontStyle]::Bold)
    $rbStandalone.Location = New-Object System.Drawing.Point(62, 63)
    $rbStandalone.AutoSize = $true
    $rbStandalone.Checked = $false
    $grpArch.Controls.Add($rbStandalone)
    $pbMode2.Add_Click({ if ($script:ActiveGUIController -and $script:ActiveGUIController.RbStandalone -and $script:ActiveGUIController.RbStandalone.Enabled) { $script:ActiveGUIController.RbStandalone.Checked = $true } })

    $lblStandaloneDesc = New-Object System.Windows.Forms.Label
    $lblStandaloneDesc.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblStandaloneDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblStandaloneDesc.Location = New-Object System.Drawing.Point(82, 84)
    $lblStandaloneDesc.Size = New-Object System.Drawing.Size(1040, 18)
    $grpArch.Controls.Add($lblStandaloneDesc)

    $pbMode3 = New-Object System.Windows.Forms.PictureBox
    $pbMode3.Location = New-Object System.Drawing.Point(16, 108)
    $pbMode3.Size = New-Object System.Drawing.Size(38, 28)
    $pbMode3.Cursor = [System.Windows.Forms.Cursors]::Hand
    if (Get-Command New-SPModePictogramBitmap -ErrorAction SilentlyContinue) {
        $pbMode3.Image = New-SPModePictogramBitmap -ModeNumber "3"
    }
    $grpArch.Controls.Add($pbMode3)

    $rbSingleServer = New-Object System.Windows.Forms.RadioButton
    $rbSingleServer.Font = New-Object System.Drawing.Font("Segoe UI Bold", 9.5, [System.Drawing.FontStyle]::Bold)
    $rbSingleServer.Location = New-Object System.Drawing.Point(62, 106)
    $rbSingleServer.AutoSize = $true
    $rbSingleServer.Checked = (-not $isDomainJoined)
    $grpArch.Controls.Add($rbSingleServer)
    $pbMode3.Add_Click({ if ($script:ActiveGUIController -and $script:ActiveGUIController.RbSingleServer -and $script:ActiveGUIController.RbSingleServer.Enabled) { $script:ActiveGUIController.RbSingleServer.Checked = $true } })

    $lblSingleDesc = New-Object System.Windows.Forms.Label
    $lblSingleDesc.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSingleDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblSingleDesc.Location = New-Object System.Drawing.Point(82, 127)
    $lblSingleDesc.Size = New-Object System.Drawing.Size(1040, 18)
    $grpArch.Controls.Add($lblSingleDesc)

    # 1.3 Farm & SQL Parameters Group (with SharePoint Install & Search Data Locations at top)
    $grpFarm = New-Object System.Windows.Forms.GroupBox
    $grpFarm.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpFarm.Location = New-Object System.Drawing.Point(16, 366)
    $grpFarm.Size = New-Object System.Drawing.Size(1170, 248)
    $grpFarm.Enabled = $true
    $tabMode.Controls.Add($grpFarm)

    $lblInstallLoc = New-Object System.Windows.Forms.Label
    $lblInstallLoc.Text = "SharePoint Installation Location:"
    $lblInstallLoc.Location = New-Object System.Drawing.Point(20, 22)
    $lblInstallLoc.Size = New-Object System.Drawing.Size(210, 20)
    $grpFarm.Controls.Add($lblInstallLoc)

    $txtInstallLoc = New-Object System.Windows.Forms.TextBox
    $txtInstallLoc.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtInstallLoc.Location = New-Object System.Drawing.Point(235, 19)
    $txtInstallLoc.Size = New-Object System.Drawing.Size(585, 23)
    $grpFarm.Controls.Add($txtInstallLoc)

    $btnBrowseInstallLoc = New-Object System.Windows.Forms.Button
    $btnBrowseInstallLoc.Text = "Browse..."
    $btnBrowseInstallLoc.Location = New-Object System.Drawing.Point(828, 18)
    $btnBrowseInstallLoc.Size = New-Object System.Drawing.Size(112, 25)
    $btnBrowseInstallLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnBrowseInstallLoc.BackColor = [System.Drawing.Color]::White
    $btnBrowseInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnBrowseInstallLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnBrowseInstallLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnBrowseInstallLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnBrowseInstallLoc)

    $btnOpenInstallLoc = New-Object System.Windows.Forms.Button
    $btnOpenInstallLoc.Text = "Explorer"
    $btnOpenInstallLoc.Location = New-Object System.Drawing.Point(946, 18)
    $btnOpenInstallLoc.Size = New-Object System.Drawing.Size(96, 25)
    $btnOpenInstallLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnOpenInstallLoc.BackColor = [System.Drawing.Color]::FromArgb(240, 249, 255)
    $btnOpenInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnOpenInstallLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenInstallLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $btnOpenInstallLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnOpenInstallLoc)

    $btnResetInstallLoc = New-Object System.Windows.Forms.Button
    $btnResetInstallLoc.Text = "Default"
    $btnResetInstallLoc.Location = New-Object System.Drawing.Point(1048, 18)
    $btnResetInstallLoc.Size = New-Object System.Drawing.Size(104, 25)
    $btnResetInstallLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnResetInstallLoc.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $btnResetInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnResetInstallLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnResetInstallLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnResetInstallLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnResetInstallLoc)

    $lblDataLoc = New-Object System.Windows.Forms.Label
    $lblDataLoc.Text = "Search Data / Index Location:"
    $lblDataLoc.Location = New-Object System.Drawing.Point(20, 50)
    $lblDataLoc.Size = New-Object System.Drawing.Size(210, 20)
    $grpFarm.Controls.Add($lblDataLoc)

    $txtDataLoc = New-Object System.Windows.Forms.TextBox
    $txtDataLoc.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtDataLoc.Location = New-Object System.Drawing.Point(235, 47)
    $txtDataLoc.Size = New-Object System.Drawing.Size(585, 23)
    $grpFarm.Controls.Add($txtDataLoc)

    $btnBrowseDataLoc = New-Object System.Windows.Forms.Button
    $btnBrowseDataLoc.Text = "Browse..."
    $btnBrowseDataLoc.Location = New-Object System.Drawing.Point(828, 46)
    $btnBrowseDataLoc.Size = New-Object System.Drawing.Size(112, 25)
    $btnBrowseDataLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnBrowseDataLoc.BackColor = [System.Drawing.Color]::White
    $btnBrowseDataLoc.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnBrowseDataLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnBrowseDataLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnBrowseDataLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnBrowseDataLoc)

    $btnOpenDataLoc = New-Object System.Windows.Forms.Button
    $btnOpenDataLoc.Text = "Explorer"
    $btnOpenDataLoc.Location = New-Object System.Drawing.Point(946, 46)
    $btnOpenDataLoc.Size = New-Object System.Drawing.Size(96, 25)
    $btnOpenDataLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnOpenDataLoc.BackColor = [System.Drawing.Color]::FromArgb(240, 249, 255)
    $btnOpenDataLoc.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnOpenDataLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenDataLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $btnOpenDataLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnOpenDataLoc)

    $btnResetDataLoc = New-Object System.Windows.Forms.Button
    $btnResetDataLoc.Text = "Default"
    $btnResetDataLoc.Location = New-Object System.Drawing.Point(1048, 46)
    $btnResetDataLoc.Size = New-Object System.Drawing.Size(104, 25)
    $btnResetDataLoc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnResetDataLoc.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $btnResetDataLoc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnResetDataLoc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnResetDataLoc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnResetDataLoc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnResetDataLoc)

    $pnlLocationsSep = New-Object System.Windows.Forms.Panel
    $pnlLocationsSep.Location = New-Object System.Drawing.Point(20, 76)
    $pnlLocationsSep.Size = New-Object System.Drawing.Size(1132, 1)
    $pnlLocationsSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $grpFarm.Controls.Add($pnlLocationsSep)

    $lblSrv = New-Object System.Windows.Forms.Label
    $lblSrv.Location = New-Object System.Drawing.Point(20, 84)
    $lblSrv.Size = New-Object System.Drawing.Size(210, 20)
    $grpFarm.Controls.Add($lblSrv)

    $txtSrv = New-Object System.Windows.Forms.TextBox
    $txtSrv.Text = "localhost\SHAREPOINT"
    $txtSrv.Location = New-Object System.Drawing.Point(235, 81)
    $txtSrv.Size = New-Object System.Drawing.Size(320, 23)
    $grpFarm.Controls.Add($txtSrv)

    $btnAccountsKerberos = New-Object System.Windows.Forms.Button
    $btnAccountsKerberos.Text = "SharePoint/SQL Accounts"
    $btnAccountsKerberos.Location = New-Object System.Drawing.Point(20, 110)
    $btnAccountsKerberos.Size = New-Object System.Drawing.Size(215, 27)
    $btnAccountsKerberos.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnAccountsKerberos.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnAccountsKerberos.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnAccountsKerberos.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAccountsKerberos.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnAccountsKerberos.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnAccountsKerberos)

    $btnCliconfg = New-Object System.Windows.Forms.Button
    $btnCliconfg.Text = "SQL Aliases (cliconfg)..."
    $btnCliconfg.Location = New-Object System.Drawing.Point(575, 79)
    $btnCliconfg.Size = New-Object System.Drawing.Size(200, 27)
    $btnCliconfg.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnCliconfg.BackColor = [System.Drawing.Color]::White
    $btnCliconfg.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnCliconfg.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCliconfg.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCliconfg.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnCliconfg)

    $btnTestSql = New-Object System.Windows.Forms.Button
    $btnTestSql.Text = "Test database communication"
    $btnTestSql.Location = New-Object System.Drawing.Point(785, 79)
    $btnTestSql.Size = New-Object System.Drawing.Size(255, 27)
    $btnTestSql.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnTestSql.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnTestSql.ForeColor = [System.Drawing.Color]::White
    $btnTestSql.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnTestSql.FlatAppearance.BorderSize = 0
    $btnTestSql.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpFarm.Controls.Add($btnTestSql)

    $lblSqlTestStatus = New-Object System.Windows.Forms.Label
    $lblSqlTestStatus.Location = New-Object System.Drawing.Point(245, 114)
    $lblSqlTestStatus.Size = New-Object System.Drawing.Size(905, 24)
    $lblSqlTestStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblSqlTestStatus.Text = ""
    $grpFarm.Controls.Add($lblSqlTestStatus)

    $lblModeNotice = New-Object System.Windows.Forms.Label
    $lblModeNotice.Location = New-Object System.Drawing.Point(20, 143)
    $lblModeNotice.Size = New-Object System.Drawing.Size(1132, 42)
    $lblModeNotice.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblModeNotice.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $grpFarm.Controls.Add($lblModeNotice)

    $chkUseTrialKey = New-Object System.Windows.Forms.CheckBox
    $chkUseTrialKey.Text = "Podaj oficjalny klucz Trial przy konfiguracji:"
    $chkUseTrialKey.Location = New-Object System.Drawing.Point(20, 192)
    $chkUseTrialKey.AutoSize = $true
    $chkUseTrialKey.Checked = $true
    $chkUseTrialKey.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $chkUseTrialKey.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpFarm.Controls.Add($chkUseTrialKey)

    $cmbTrialKey = New-Object System.Windows.Forms.ComboBox
    $cmbTrialKey.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
    $cmbTrialKey.Font = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)
    $cmbTrialKey.Location = New-Object System.Drawing.Point(338, 189)
    $cmbTrialKey.Size = New-Object System.Drawing.Size(435, 24)
    $grpFarm.Controls.Add($cmbTrialKey)

    $lblTrialKeyHint = New-Object System.Windows.Forms.Label
    $lblTrialKeyHint.Location = New-Object System.Drawing.Point(782, 193)
    $lblTrialKeyHint.AutoSize = $true
    $lblTrialKeyHint.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblTrialKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblTrialKeyHint.Text = ""
    $grpFarm.Controls.Add($lblTrialKeyHint)

    $chkUseSqlKey = New-Object System.Windows.Forms.CheckBox
    $chkUseSqlKey.Text = "Podaj oficjalny klucz SQL Server (Full / Developer):"
    $chkUseSqlKey.Location = New-Object System.Drawing.Point(20, 220)
    $chkUseSqlKey.AutoSize = $true
    $chkUseSqlKey.Checked = $true
    $chkUseSqlKey.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $chkUseSqlKey.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpFarm.Controls.Add($chkUseSqlKey)

    $cmbSqlKey = New-Object System.Windows.Forms.ComboBox
    $cmbSqlKey.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
    $cmbSqlKey.Font = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)
    $cmbSqlKey.Location = New-Object System.Drawing.Point(338, 217)
    $cmbSqlKey.Size = New-Object System.Drawing.Size(435, 24)
    $grpFarm.Controls.Add($cmbSqlKey)

    $lblSqlKeyHint = New-Object System.Windows.Forms.Label
    $lblSqlKeyHint.Location = New-Object System.Drawing.Point(782, 221)
    $lblSqlKeyHint.AutoSize = $true
    $lblSqlKeyHint.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblSqlKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblSqlKeyHint.Text = ""
    $grpFarm.Controls.Add($lblSqlKeyHint)

    # Check if desktop account is in local Administrators
    $adminGroupName = try {
        ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1]
    } catch { "Administrators" }

    $isCurrentAccountAdmin = $true
    if (-not [string]::IsNullOrWhiteSpace($CurrentAccount) -and $CurrentAccount -notmatch '(?i)(?:^|\\)Administrator$' -and $CurrentAccount -notmatch 'NetworkService') {
        try {
            $shortUser = ($CurrentAccount -split '\\')[-1]
            $escapedShort = [regex]::Escape($shortUser)
            $groupObj = [ADSI]"WinNT://$env:COMPUTERNAME/$adminGroupName,group"
            $members = @($groupObj.psbase.Invoke("Members"))
            $foundAdmin = $false
            foreach ($m in $members) {
                $de = New-Object System.DirectoryServices.DirectoryEntry($m)
                $mName = [string]$de.Name
                $mPath = [string]$de.Path
                if ($mName -ieq $shortUser -or $mPath -match "(?i)/$escapedShort$") {
                    $foundAdmin = $true
                    break
                }
            }
            $isCurrentAccountAdmin = $foundAdmin
        } catch {
            try {
                $shortUser = ($CurrentAccount -split '\\')[-1]
                $foundNet = $false
                $netOut = & net.exe localgroup "$adminGroupName" 2>$null
                foreach ($ln in @($netOut)) {
                    if ($ln.Trim() -ieq $CurrentAccount -or $ln.Trim() -ieq $shortUser) {
                        $foundNet = $true
                        break
                    }
                }
                $isCurrentAccountAdmin = $foundNet
            } catch {
                $isCurrentAccountAdmin = $true
            }
        }
    }

    $chkAcceptEula = New-Object System.Windows.Forms.CheckBox
    $chkAcceptEula.Text = "Akceptuj$([char]0x0119) warunki licencyjne oprogramowania Microsoft (MSLT) oraz 7-Zip (GNU LGPL)"
    $chkAcceptEula.Location = New-Object System.Drawing.Point(18, 647)
    $chkAcceptEula.AutoSize = $true
    $chkAcceptEula.Checked = $false
    $chkAcceptEula.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $chkAcceptEula.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $chkAcceptEula.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabMode.Controls.Add($chkAcceptEula)

    $btnViewEula = New-Object System.Windows.Forms.Button
    $btnViewEula.Text = "Warunki licencji (EULA)..."
    $btnViewEula.Location = New-Object System.Drawing.Point(565, 643)
    $btnViewEula.Size = New-Object System.Drawing.Size(220, 27)
    $btnViewEula.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnViewEula.BackColor = [System.Drawing.Color]::White
    $btnViewEula.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnViewEula.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnViewEula.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnViewEula.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabMode.Controls.Add($btnViewEula)

    $lblEulaStatus = New-Object System.Windows.Forms.Label
    $lblEulaStatus.Location = New-Object System.Drawing.Point(795, 648)
    $lblEulaStatus.AutoSize = $true
    $lblEulaStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblEulaStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
    $lblEulaStatus.Text = ""
    $tabMode.Controls.Add($lblEulaStatus)

    $btnSaveModeAndNext = New-Object System.Windows.Forms.Button
    $btnSaveModeAndNext.Size = New-Object System.Drawing.Size(340, 34)
    $btnSaveModeAndNext.Location = New-Object System.Drawing.Point(16, 676)
    $btnSaveModeAndNext.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
    $btnSaveModeAndNext.ForeColor = [System.Drawing.Color]::White
    $btnSaveModeAndNext.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.5, [System.Drawing.FontStyle]::Bold)
    $btnSaveModeAndNext.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSaveModeAndNext.FlatAppearance.BorderSize = 0
    $btnSaveModeAndNext.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabMode.Controls.Add($btnSaveModeAndNext)

    $btnGrantLocalAdmin = New-Object System.Windows.Forms.Button
    $btnGrantLocalAdmin.Size = New-Object System.Drawing.Size(410, 34)
    $btnGrantLocalAdmin.Location = New-Object System.Drawing.Point(370, 676)
    $btnGrantLocalAdmin.BackColor = [System.Drawing.Color]::FromArgb(234, 88, 12)
    $btnGrantLocalAdmin.ForeColor = [System.Drawing.Color]::White
    $btnGrantLocalAdmin.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnGrantLocalAdmin.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnGrantLocalAdmin.FlatAppearance.BorderSize = 0
    $btnGrantLocalAdmin.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnGrantLocalAdmin.Visible = (-not $isCurrentAccountAdmin)
    $tabMode.Controls.Add($btnGrantLocalAdmin)

    $btnUnlockVariantMode = New-Object System.Windows.Forms.Button
    $btnUnlockVariantMode.Size = New-Object System.Drawing.Size(268, 34)
    $btnUnlockVariantMode.Location = New-Object System.Drawing.Point(370, 676)
    $btnUnlockVariantMode.BackColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnUnlockVariantMode.ForeColor = [System.Drawing.Color]::White
    $btnUnlockVariantMode.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnUnlockVariantMode.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnUnlockVariantMode.FlatAppearance.BorderSize = 0
    $btnUnlockVariantMode.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnUnlockVariantMode.Visible = $false
    $tabMode.Controls.Add($btnUnlockVariantMode)

    $lblTab1Warn = New-Object System.Windows.Forms.Label
    $lblTab1Warn.Location = New-Object System.Drawing.Point(795, 684)
    $lblTab1Warn.AutoSize = $true
    $lblTab1Warn.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
    $tabMode.Controls.Add($lblTab1Warn)

}

function Initialize-SPGuiTabModeMethods {
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshDomainStatus" -Value {
        try {
            $newJoined = $false
            $newDc     = $false
            $newFqdn   = ""
            $newNb     = ""
            if (Get-Command Get-SPDomainDetectionInfo -ErrorAction SilentlyContinue) {
                $dInf = Get-SPDomainDetectionInfo
                $newJoined = [bool]$dInf.IsDomainJoined
                $newDc     = [bool]$dInf.IsDomainController
                $newFqdn   = [string]$dInf.DomainFqdn
                $newNb     = [string]$dInf.DomainNetBios
            } else {
                $csLive = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
                if ($csLive) {
                    $newJoined = [bool]$csLive.PartOfDomain
                    $newDc     = ([int]$csLive.DomainRole -ge 4)
                    if ($newJoined -and $csLive.Domain) {
                        $newFqdn = [string]$csLive.Domain
                        $candDom = [string]$env:USERDOMAIN
                        $newNb = if ($candDom -and ($candDom -ine $env:COMPUTERNAME) -and ($candDom -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
                            $candDom
                        } else {
                            ($newFqdn.Split('.')[0]).ToUpperInvariant()
                        }
                    }
                }
            }
            $this.IsDomainJoined        = $newJoined
            $this.IsDomainController    = $newDc
            $this.DetectedDomainFqdn    = $newFqdn
            $this.DetectedDomainNetBios = $newNb

            if ($newDc -and $newNb -and $this.CurrentAccount) {
                if ($this.CurrentAccount -match '^([^\\]+)\\(.+)$') {
                    $oldDom = $matches[1]
                    $shortU = $matches[2]
                    if ($oldDom -ine "NT AUTHORITY" -and $oldDom -ine "BUILTIN" -and $oldDom -ine $newNb) {
                        $oldKey = $this.CurrentAccount.Trim().ToLower()
                        $this.CurrentAccount = "$newNb\$shortU"
                        $newKey = $this.CurrentAccount.ToLower()
                        if ($this.EulaAcceptedUsers -and $this.EulaAcceptedUsers.ContainsKey($oldKey) -and (-not $this.EulaAcceptedUsers.ContainsKey($newKey))) {
                            $this.EulaAcceptedUsers[$newKey] = $this.EulaAcceptedUsers[$oldKey]
                        }
                    }
                }
            }
        } catch { $null = $_ }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetPlannedAdDomainInfo" -Value {
        $accFilePlan = Join-Path $this.StateDir "sp_accounts_config.json"
        $accObjPlan = $null
        if (Test-Path -LiteralPath $accFilePlan) {
            try {
                $fInfoPlan = [System.IO.FileInfo]::new($accFilePlan)
                if ($null -ne $this.CachedAccountsFileObj -and $fInfoPlan.LastWriteTimeUtc -eq $this.CachedAccountsFileTimeUtc) {
                    $accObjPlan = $this.CachedAccountsFileObj
                } else {
                    $accObjPlan = [System.IO.File]::ReadAllText($accFilePlan, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
                    $this.CachedAccountsFileObj = $accObjPlan
                    $this.CachedAccountsFileTimeUtc = $fInfoPlan.LastWriteTimeUtc
                }
            } catch { $null = $_ }
        } else {
            $this.CachedAccountsFileObj = $null
            $this.CachedAccountsFileTimeUtc = [datetime]::MinValue
        }
        $unwrapPlan = {
            param($v)
            if ($null -eq $v) { return "" }
            if ($v -isnot [string] -and $v.PSObject -and $v.PSObject.Properties['value'] -and $v.PSObject.Properties['PSPath']) { return [string]$v.value }
            $sv = [string]$v
            if ($sv -match '(?is)^@\{value=(.*?);\s*PSPath=') { return $matches[1] }
            return $sv
        }
        $compPlan = if ($env:COMPUTERNAME) { [string]$env:COMPUTERNAME } else { "SPSERVER" }
        $fqdnPlan = if ($this.IsDomainJoined -and -not [string]::IsNullOrWhiteSpace($this.DetectedDomainFqdn)) {
            [string]$this.DetectedDomainFqdn
        } elseif ($accObjPlan -and -not [string]::IsNullOrWhiteSpace((& $unwrapPlan $accObjPlan.DomainFqdn))) {
            (& $unwrapPlan $accObjPlan.DomainFqdn).Trim()
        } else {
            "spfarm.local"
        }
        $nbPlan = if ($this.IsDomainJoined -and -not [string]::IsNullOrWhiteSpace($this.DetectedDomainNetBios)) {
            [string]$this.DetectedDomainNetBios
        } elseif ($accObjPlan -and -not [string]::IsNullOrWhiteSpace((& $unwrapPlan $accObjPlan.DomainNetBios))) {
            (& $unwrapPlan $accObjPlan.DomainNetBios).Trim().ToUpperInvariant()
        } else {
            ($fqdnPlan.Split('.')[0]).ToUpperInvariant()
        }
        if ((-not $this.IsDomainJoined) -and $nbPlan -ieq $compPlan) {
            $cShortPlan = ($compPlan -replace '[^A-Za-z0-9]', '').ToUpperInvariant()
            if ($cShortPlan.Length -gt 11) { $cShortPlan = $cShortPlan.Substring($cShortPlan.Length - 11) }
            $nbPlan = "${cShortPlan}DOM"
            $fqdnPlan = "$($nbPlan.ToLowerInvariant()).local"
        }
        $farmPlanRaw = if ($accObjPlan) { (& $unwrapPlan $accObjPlan.FarmAccount).Trim() } else { "" }
        $farmShortPlan = if ($farmPlanRaw -match '^[^\\]+\\(.+)$') {
            $matches[1].Trim()
        } elseif (-not [string]::IsNullOrWhiteSpace($farmPlanRaw) -and $farmPlanRaw -notmatch '(?i)Network\s*Service') {
            $farmPlanRaw
        } else {
            "sp-farm"
        }
        $pwdPlan = if ($accObjPlan -and -not [string]::IsNullOrWhiteSpace((& $unwrapPlan $accObjPlan.AccountPassword))) {
            & $unwrapPlan $accObjPlan.AccountPassword
        } else {
            "q1!"
        }
        $phrPlan = if ($accObjPlan -and -not [string]::IsNullOrWhiteSpace((& $unwrapPlan $accObjPlan.FarmPassphrase))) {
            & $unwrapPlan $accObjPlan.FarmPassphrase
        } else {
            'Pa$$w0rd'
        }
        return [PSCustomObject]@{
            DomainFqdn         = $fqdnPlan
            DomainNetBios      = $nbPlan
            DefaultFarmAccount = "$nbPlan\$farmShortPlan"
            DefaultPassword    = $pwdPlan
            DefaultPassphrase  = $phrPlan
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenAccountsKerberosDialog" -Value {
        $curModeNum = if ($this.RbStandalone -and $this.RbStandalone.Checked) { "2" }
                      elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) { "3" }
                      else { "1" }
        $accScript = Join-Path $this.ParentDir "scripts\Show-SPAccountsKerberosGUI.ps1"
        if (-not (Get-Command Show-SPAccountsKerberosDialog -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $accScript)) {
            try { . $accScript -ReturnResultOnly } catch { $null = $_ }
        }
        if (Get-Command Show-SPAccountsKerberosDialog -ErrorAction SilentlyContinue) {
            $owner = if ($this.Form -and -not $this.Form.IsDisposed -and $this.Form.Visible) { $this.Form } else { $null }
            $res = Show-SPAccountsKerberosDialog -InstallMode $curModeNum -ProjectRoot $this.ParentDir -UiLanguage $this.CurrentLanguage -EditionCode $this.SpEdition -OwnerForm $owner
            if ($res) {
                if ($res.SqlServerInstance -and $this.TxtSrv -and $this.TxtSrv.Enabled) {
                    $this.TxtSrv.Text = [string]$res.SqlServerInstance
                    $null = $this.SyncSqlAliasAndFormatField()
                }
                $this.SaveModeStateQuiet()
                $this.RefreshModeAndBadges()
            }
            return $res
        }
        return $null
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetWriteDlDir" -Value {
        if ($this.IsShareWritable) { return $this.DlDir }
        return $this.LocalDlDir
    }
    $controller | Add-Member -MemberType ScriptMethod -Name "GetWriteUnpackedDir" -Value {
        if ($this.LocalUnpackedDir) { return $this.LocalUnpackedDir }
        return $this.UnpackedDir
    }
    $controller | Add-Member -MemberType ScriptMethod -Name "GetWriteSpDir" -Value {
        if ($this.LocalSpDir) { return $this.LocalSpDir }
        return $this.SpDir
    }
    $controller | Add-Member -MemberType ScriptMethod -Name "GetDlFileIndex" -Value {
        if ($null -ne $this.DlFileIndex) {
            return $this.DlFileIndex
        }
        $idx = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $dlRoots = @()
        if ($this.DlDir) { $dlRoots += $this.DlDir }
        if ($this.LocalDlDir -and $this.LocalDlDir -ne $this.DlDir) { $dlRoots += $this.LocalDlDir }

        foreach ($dlRoot in ($dlRoots | Select-Object -Unique)) {
            if (-not $dlRoot -or -not (Test-Path -LiteralPath $dlRoot -ErrorAction SilentlyContinue)) { continue }
            try {
                foreach ($f0 in @(Get-ChildItem -LiteralPath $dlRoot -File -ErrorAction SilentlyContinue)) {
                    $k0 = "DL\$($f0.Name)"
                    if (-not $idx.ContainsKey($k0)) { $idx[$k0] = $f0.FullName }
                    $kLeaf0 = "leaf:$($f0.Name)"
                    if (-not $idx.ContainsKey($kLeaf0)) { $idx[$kLeaf0] = $f0.FullName }
                }
                foreach ($d1 in @(Get-ChildItem -LiteralPath $dlRoot -Directory -ErrorAction SilentlyContinue)) {
                    if ($d1.Name -match '^(?i)sxs') { continue }
                    foreach ($f1 in @(Get-ChildItem -LiteralPath $d1.FullName -File -ErrorAction SilentlyContinue)) {
                        $k1 = "DL\$($d1.Name)\$($f1.Name)"
                        if (-not $idx.ContainsKey($k1)) { $idx[$k1] = $f1.FullName }
                        $kLeaf1 = "leaf:$($f1.Name)"
                        if (-not $idx.ContainsKey($kLeaf1)) { $idx[$kLeaf1] = $f1.FullName }
                        if ($d1.Name -ieq "updates") {
                            $kUpd1 = "upd:$($f1.Name)"
                            if (-not $idx.ContainsKey($kUpd1)) { $idx[$kUpd1] = $f1.FullName }
                        }
                    }
                    foreach ($d2 in @(Get-ChildItem -LiteralPath $d1.FullName -Directory -ErrorAction SilentlyContinue)) {
                        if ($d2.Name -match '^(?i)sxs') { continue }
                        foreach ($f2 in @(Get-ChildItem -LiteralPath $d2.FullName -File -ErrorAction SilentlyContinue)) {
                            $k2 = "DL\$($d1.Name)\$($d2.Name)\$($f2.Name)"
                            if (-not $idx.ContainsKey($k2)) { $idx[$k2] = $f2.FullName }
                            $kLeaf2 = "leaf:$($f2.Name)"
                            if (-not $idx.ContainsKey($kLeaf2)) { $idx[$kLeaf2] = $f2.FullName }
                            if ($d2.Name -ieq "updates") {
                                $kUpd2 = "upd:$($f2.Name)"
                                if (-not $idx.ContainsKey($kUpd2)) { $idx[$kUpd2] = $f2.FullName }
                            }
                        }
                    }
                }
            } catch { $null = $_ }
        }
        $this.DlFileIndex = $idx
        return $this.DlFileIndex
    }
    $controller | Add-Member -MemberType ScriptMethod -Name "FindExistingPath" -Value {
        param([string]$RelativePath)
        if ([string]::IsNullOrWhiteSpace($RelativePath)) { return "" }
        if ($this.PathCheckCache -and $this.PathCheckCache.ContainsKey($RelativePath)) {
            return $this.PathCheckCache[$RelativePath]
        }
        $normRel = ($RelativePath -replace '/', '\').TrimStart('\')
        $foundPath = ""

        if ($normRel -match '^(?i)DL\\(.+)$') {
            $dlIdx = $this.GetDlFileIndex()
            if ($dlIdx -and $dlIdx.ContainsKey($normRel)) {
                $foundPath = $dlIdx[$normRel]
            }
            if (-not $foundPath -and $normRel -match '^(?i)DL\\updates\\([^\\]+)$') {
                $updKey = "upd:$($matches[1])"
                if ($dlIdx -and $dlIdx.ContainsKey($updKey)) {
                    $foundPath = $dlIdx[$updKey]
                }
            }
            if (-not $foundPath -and $normRel -match '^(?i)DL\\([^\\]+)$') {
                $leafKey = "leaf:$($matches[1])"
                if ($dlIdx -and $dlIdx.ContainsKey($leafKey)) {
                    $foundPath = $dlIdx[$leafKey]
                }
            }
            if (-not $foundPath -and ($normRel -split '\\').Count -gt 3) {
                $dlSubPath = $matches[1]
                foreach ($dlCandRoot in @($this.DlDir, $this.LocalDlDir) | Select-Object -Unique) {
                    if (-not $dlCandRoot) { continue }
                    $pDeep = Join-Path $dlCandRoot $dlSubPath
                    if (Test-Path -LiteralPath $pDeep -ErrorAction SilentlyContinue) {
                        $foundPath = $pDeep
                        break
                    }
                }
            }
        }
        else {
            foreach ($baseRoot in @($this.LocalWorkRoot, $this.ParentDir, $this.NetworkSourceRoot) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique) {
                $pCand = Join-Path $baseRoot $normRel
                if (Test-Path -LiteralPath $pCand -ErrorAction SilentlyContinue) {
                    $foundPath = $pCand
                    break
                }
            }
        }

        if ($this.PathCheckCache) {
            $this.PathCheckCache[$RelativePath] = $foundPath
            if ($normRel -ne $RelativePath) {
                $this.PathCheckCache[$normRel] = $foundPath
            }
        }
        return $foundPath
    }

    # Invalidate in-memory file/preparation cache when disk state changes (downloads, extraction, SxS copy, manual refresh)
    $controller | Add-Member -MemberType ScriptMethod -Name "InvalidateDiskCache" -Value {
        if ($this.SxsPresentCache) { $this.SxsPresentCache.Clear() }
        if ($this.SxsDetailsCache) { $this.SxsDetailsCache.Clear() }
        if ($this.ItemPrepCache) { $this.ItemPrepCache.Clear() }
        if ($this.PathCheckCache) { $this.PathCheckCache.Clear() }
        if ($this.PrepStepStateCache) { $this.PrepStepStateCache.Clear() }
        if ($this.StepPreparedCache) { $this.StepPreparedCache.Clear() }
        if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache.Clear() }
        $this.DlFileIndex = $null
        $this.CachedDriveSpace = $null
    }

    # Invalidate selection-dependent caches (required proofing set, prep step states, step preparedness) without discarding disk path cache
    $controller | Add-Member -MemberType ScriptMethod -Name "InvalidateSelectionCache" -Value {
        if ($this.PrepStepStateCache) { $this.PrepStepStateCache.Clear() }
        if ($this.StepPreparedCache) { $this.StepPreparedCache.Clear() }
        $this.CachedReqProofSet = $null
        $this.CachedReqProofKey = ""
    }

    # Return a cached case-insensitive Hashtable of required proofing cultures for O(1) lookups (Hashtable avoids PowerShell IEnumerable return unrolling!)
    $controller | Add-Member -MemberType ScriptMethod -Name "GetRequiredProofingCultureSet" -Value {
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.Trim().ToLower() } else { "en-us" }
        $edKey   = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
        $selKeys = if ($this.SelectedSpLanguages -and $this.SelectedSpLanguages.Count -gt 0) {
            $tmpL = New-Object System.Collections.Generic.List[string]
            foreach ($sk in $this.SelectedSpLanguages.Keys) {
                if ($sk) { $tmpL.Add(([string]$sk).ToLower()) }
            }
            if ($tmpL.Count -gt 1) { $tmpL.Sort([System.StringComparer]::Ordinal) }
            [string]::Join(",", $tmpL)
        } else { "" }
        $ck = "$edKey|$baseKey|$selKeys"
        if ($null -ne $this.CachedReqProofSet -and $this.CachedReqProofKey -eq $ck) {
            return $this.CachedReqProofSet
        }
        $arr = if (Get-Command Get-SPRequiredProofingCultures -ErrorAction SilentlyContinue) {
            @(Get-SPRequiredProofingCultures -BaseLanguage $baseKey -SelectedLanguages @($this.SelectedSpLanguages.Keys) -EditionCode $edKey)
        } else {
            @($baseKey, "ar-sa", "de-de", "en-us", "es-es", "fr-fr", "ru-ru") + @($this.SelectedSpLanguages.Keys)
        }
        $ht = @{}
        foreach ($p in $arr) {
            if ($p) { $ht[([string]$p).ToLower()] = $true }
        }
        $this.CachedReqProofSet = $ht
        $this.CachedReqProofKey = $ck
        return $ht
    }

    # Build a fast O(1) dictionary index over AllCatalogItems for TestStepIsPrepared & ResolveProofingCabPath
    $controller | Add-Member -MemberType ScriptMethod -Name "GetCatalogItemIndex" -Value {
        if ($null -ne $this.CatalogItemIndex) {
            return $this.CatalogItemIndex
        }
        $byId          = @{}
        $byKb          = @{}
        $lpBaseByCult  = @{}
        $lpMark2ByCult = @{}
        $prfByCult     = @{}
        $proofingItems = New-Object System.Collections.Generic.List[object]
        $spCoreItems   = New-Object System.Collections.Generic.List[object]
        $cuItems       = New-Object System.Collections.Generic.List[object]
        $cuAnd2010Items= New-Object System.Collections.Generic.List[object]
        $netfx48Items  = New-Object System.Collections.Generic.List[object]

        if ($this.AllCatalogItems) {
            foreach ($it in $this.AllCatalogItems) {
                if (-not $it) { continue }
                $idStr = if ($it.id) { [string]$it.id } else { "" }
                if ($idStr -and -not $byId.ContainsKey($idStr)) { $byId[$idStr] = $it }

                $fnStr = if ($it.downloadFileName) { [string]$it.downloadFileName } else { "" }
                if ($fnStr -ieq "NDP48-x86-x64-AllOS-ENU.exe" -or $fnStr -ieq "Windows8.1-KB4486105-x64.msu") {
                    $netfx48Items.Add($it)
                }

                $kbStr = if ($it.kb) { ([string]$it.kb).Trim().ToLower() } else { "" }
                if ($kbStr) {
                    if (-not $byKb.ContainsKey($kbStr)) {
                        $byKb[$kbStr] = New-Object System.Collections.Generic.List[object]
                    }
                    $byKb[$kbStr].Add($it)
                }

                $catStr = [string]$it.category
                if ($catStr -eq "sharepoint_core") {
                    $spCoreItems.Add($it)
                } elseif ($catStr -in @("sharepoint_cu", "sharepoint_cumulative_updates")) {
                    $cuItems.Add($it)
                    $cuAnd2010Items.Add($it)
                } elseif ($idStr -match "^sps?2010-kb4504709-mui-") {
                    $cuAnd2010Items.Add($it)
                }

                if ($catStr -eq "proofing_tools") {
                    $proofingItems.Add($it)
                    if ($it.cultureCodes) {
                        foreach ($cc in $it.cultureCodes) {
                            $cLow = ([string]$cc).ToLower()
                            if (-not $prfByCult.ContainsKey($cLow)) { $prfByCult[$cLow] = $it }
                        }
                    }
                } elseif ($catStr -eq "sharepoint_language_packs" -and $it.cultureCodes) {
                    foreach ($cc in $it.cultureCodes) {
                        $cLow = ([string]$cc).ToLower()
                        if ($kbStr) {
                            if (-not $lpMark2ByCult.ContainsKey($cLow)) {
                                $lpMark2ByCult[$cLow] = New-Object System.Collections.Generic.List[object]
                            }
                            $lpMark2ByCult[$cLow].Add($it)
                        }
                        if (-not $kbStr -or $idStr -like "spf2010-lp-*" -or $idStr -like "sps2010-lp-*") {
                            if (-not $lpBaseByCult.ContainsKey($cLow)) {
                                $lpBaseByCult[$cLow] = New-Object System.Collections.Generic.List[object]
                            }
                            $lpBaseByCult[$cLow].Add($it)
                        }
                    }
                }
            }
        }

        $this.CatalogItemIndex = @{
            ById           = $byId
            ByKb           = $byKb
            LpBaseByCult   = $lpBaseByCult
            LpMark2ByCult  = $lpMark2ByCult
            PrfByCult      = $prfByCult
            ProofingItems  = $proofingItems
            SpCoreItems    = $spCoreItems
            CuItems        = $cuItems
            CuAnd2010Items = $cuAnd2010Items
            Netfx48Items   = $netfx48Items
        }
        return $this.CatalogItemIndex
    }

    # Resolve local, UNC, or mapped network drive paths across UAC elevation sessions
    $controller | Add-Member -MemberType ScriptMethod -Name "ResolvePath" -Value {
        param([string]$InputPath)
        if ([string]::IsNullOrWhiteSpace($InputPath)) { return "" }
        $clean = $InputPath.Trim().Trim('"')
        if (Test-Path -LiteralPath $clean -ErrorAction SilentlyContinue) {
            return $clean
        }
        if ($clean -match '^([A-Za-z]):\\(.*)$') {
            $drv = $matches[1].ToUpper()
            $rest = $matches[2]
            $netKeys = @(Get-ChildItem "Registry::HKEY_USERS\*\Network\$drv" -ErrorAction SilentlyContinue)
            foreach ($nk in $netKeys) {
                $rem = (Get-ItemProperty -Path $nk.PSPath -ErrorAction SilentlyContinue).RemotePath
                if ($rem) {
                    $unc = Join-Path $rem $rest
                    if (Test-Path -LiteralPath $unc -ErrorAction SilentlyContinue) {
                        return $unc
                    }
                }
            }
        }
        return $clean
    }

    # Detect the interactive desktop user when the GUI is elevated under a different Administrator account
    $controller | Add-Member -MemberType ScriptMethod -Name "GetInteractiveUser" -Value {
        $curr = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
        $cons = try { (Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue).UserName } catch { "" }
        if (-not [string]::IsNullOrWhiteSpace($cons) -and ($cons -notlike $curr)) {
            return $cons
        }
        if (-not [string]::IsNullOrWhiteSpace($this.CurrentAccount) -and ($this.CurrentAccount -notlike $curr)) {
            return $this.CurrentAccount
        }
        return ""
    }

    # Execute a helper script in the interactive desktop user's session (where network drives like Y: are mounted)
    $controller | Add-Member -MemberType ScriptMethod -Name "InvokeAsInteractiveUser" -Value {
        param([string]$ScriptBody, [int]$TimeoutSeconds = 180)
        $iUser = $this.GetInteractiveUser()
        if ([string]::IsNullOrWhiteSpace($iUser)) { return "" }
        $pubDir = Join-Path $env:PUBLIC ("sp_iuser_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
        New-Item -ItemType Directory -Path $pubDir -Force | Out-Null
        $ps1File = Join-Path $pubDir "task.ps1"
        $doneFile = Join-Path $pubDir "done.txt"
        $safeDone = $doneFile.Replace("'", "''")
        $fullScript = "`$DoneFile = '$safeDone'`r`n" + $ScriptBody
        Set-Content -Path $ps1File -Value $fullScript -Encoding UTF8 -Force
        $taskName = "SP_InteractiveUser_" + [Guid]::NewGuid().ToString("N").Substring(0, 8)
        try {
            if (Get-Command Register-ScheduledTask -ErrorAction SilentlyContinue) {
                $act = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$ps1File`""
                $prin = New-ScheduledTaskPrincipal -UserId $iUser -LogonType Interactive
                Register-ScheduledTask -TaskName $taskName -Action $act -Principal $prin -Force | Out-Null
                Start-ScheduledTask -TaskName $taskName
            } else {
                $tsSvc = New-Object -ComObject "Schedule.Service"
                $tsSvc.Connect()
                $tsDef = $tsSvc.NewTask(0)
                $tsDef.Principal.UserId = $iUser
                $tsDef.Principal.LogonType = 3
                $tsAct = $tsDef.Actions.Create(0)
                $tsAct.Path = "powershell.exe"
                $tsAct.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$ps1File`""
                $regTask = $tsSvc.GetFolder("\").RegisterTaskDefinition($taskName, $tsDef, 6, $iUser, $null, 3)
                $null = $regTask.Run($null)
            }
            $maxLoops = $TimeoutSeconds * 4
            for ($i = 0; $i -lt $maxLoops; $i++) {
                if (Test-Path -LiteralPath $doneFile) { break }
                $this.DoEvents()
                Start-Sleep -Milliseconds 250
            }
            if (Test-Path -LiteralPath $doneFile) {
                return (Get-Content -LiteralPath $doneFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim()
            }
            return ""
        } catch {
            return ""
        } finally {
            if (Get-Command Unregister-ScheduledTask -ErrorAction SilentlyContinue) {
                Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
            } else {
                $null = & schtasks.exe /Delete /TN $taskName /F 2>$null
            }
            Remove-Item -Path $pubDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    # Show a MessageBox safely (in interactive mode shows WinForms dialog bound to owner Form; in non-interactive mode logs to LastMessage)
    $controller | Add-Member -MemberType NoteProperty -Name "LastMessage" -Value ""
    $controller | Add-Member -MemberType ScriptMethod -Name "ShowMessage" -Value {
        param(
            [string]$Text,
            [string]$Caption = "Information",
            $Buttons = [System.Windows.Forms.MessageBoxButtons]::OK,
            $Icon = [System.Windows.Forms.MessageBoxIcon]::Information
        )
        $this.LastMessage = "[$Caption] $Text"
        if ([System.Environment]::UserInteractive) {
            $this.DoEvents()
            if ($this.Form -and -not $this.Form.IsDisposed -and $this.Form.IsHandleCreated) {
                try {
                    if ($this.Form.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized) {
                        $this.Form.WindowState = [System.Windows.Forms.FormWindowState]::Normal
                    }
                    $this.Form.Activate()
                } catch { $null = $_ }
                return [System.Windows.Forms.MessageBox]::Show($this.Form, $Text, $Caption, $Buttons, $Icon)
            }
            return [System.Windows.Forms.MessageBox]::Show($Text, $Caption, $Buttons, $Icon)
        }
        return [System.Windows.Forms.DialogResult]::OK
    }

    # Register automatic resumption of installer across logon / logoff sessions
    $controller | Add-Member -MemberType ScriptMethod -Name "RegisterAutoResume" -Value {
        param(
            [string]$AccountName = "",
            [switch]$IsAdminRelog
        )
        $targetUser = if (-not [string]::IsNullOrWhiteSpace($AccountName)) {
            $AccountName.Trim()
        } elseif (-not [string]::IsNullOrWhiteSpace($this.CurrentAccount)) {
            $this.CurrentAccount.Trim()
        } else {
            try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
        }

        # 1. Persist user and relog/resume flag to config/state
        try {
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            $targetUser | Out-File -FilePath (Join-Path $this.StateDir "original_user.txt") -Encoding UTF8 -Force
            if ($IsAdminRelog) {
                "1" | Out-File -FilePath (Join-Path $this.StateDir "admin_relog.txt") -Encoding UTF8 -Force
            } else {
                Remove-Item -LiteralPath (Join-Path $this.StateDir "admin_relog.txt") -Force -ErrorAction SilentlyContinue
                (Get-Date -Format "yyyy-MM-dd HH:mm:ss") | Out-File -FilePath (Join-Path $this.StateDir "resume_pipeline.flag") -Encoding UTF8 -Force
            }
            $targetUser | Out-File -FilePath (Join-Path $env:TEMP "sp_original_user.txt") -Encoding UTF8 -Force -ErrorAction SilentlyContinue
        } catch { $null = $_ }

        # 2. Call Register-RunOnceResume if available in scope
        if (Get-Command Register-RunOnceResume -ErrorAction SilentlyContinue) {
            try {
                Register-RunOnceResume -TargetUser $targetUser -KeepAdminRelog:$IsAdminRelog
                return $true
            } catch { $null = $_ }
        }

        # 3. Direct registration via hardened SPInstaller.Core helper (Admin-only runtime dir, single Scheduled Task + RunOnce fallback, no C:\Users\Public scripts)
        $localMainCand = if ($this.LocalWorkRoot) { Join-Path $this.LocalWorkRoot "install-sp.ps1" } else { "C:\ProgramData\sp-install\install-sp.ps1" }
        $mainScript = if (Test-Path -LiteralPath $localMainCand -ErrorAction SilentlyContinue) {
            $localMainCand
        } else {
            Join-Path $this.ParentDir "install-sp.ps1"
        }
        if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
            $mainScript = Resolve-SPCanonicalNetworkPath -PathToResolve $mainScript
        }
        if (Get-Command Register-SPAutoResume -ErrorAction SilentlyContinue) {
            $installRootArg = if ($this.LocalWorkRoot) { $this.LocalWorkRoot } else { Split-Path -Parent $mainScript }
            $null = Register-SPAutoResume -TargetScriptPath $mainScript -TaskUser $targetUser -StateDir $this.StateDir -InstallRoot $installRootArg -Language $this.CurrentLanguage -ClearWinlogonOnResume
            return $true
        }
        return $false
    }

    # Perform Windows session logoff
    $controller | Add-Member -MemberType ScriptMethod -Name "InvokeLogoff" -Value {
        $loggedOffViaUserTask = $false
        $targetAcc = if (-not [string]::IsNullOrWhiteSpace($this.CurrentAccount)) { $this.CurrentAccount.Trim() } else { "" }
        $curProcUser = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }

        # When elevated via over-the-shoulder UAC (process token differs from the interactive user),
        # invoke shutdown.exe /l inside the interactive user's token first so Winlogon honors ForceAutoLogon=1 cleanly.
        if ($targetAcc -and ($targetAcc -ine $curProcUser)) {
            try {
                $tsSvc = New-Object -ComObject "Schedule.Service"
                $tsSvc.Connect()
                $tsDef = $tsSvc.NewTask(0)
                $tsDef.Principal.UserId = $targetAcc
                $tsDef.Principal.LogonType = 3
                $tsDef.Principal.RunLevel = 0
                $tsAct = $tsDef.Actions.Create(0)
                $tsAct.Path = "$env:windir\System32\shutdown.exe"
                $tsAct.Arguments = "/l"
                $tsDef.Settings.DisallowStartIfOnBatteries = $false
                $tsDef.Settings.StopIfGoingOnBatteries = $false
                $regTask = $tsSvc.GetFolder("\").RegisterTaskDefinition("SP_InteractiveLogoffOnce", $tsDef, 6, $targetAcc, $null, 3)
                $null = $regTask.Run($null)
                Start-Sleep -Milliseconds 400
                try { $tsSvc.GetFolder("\").DeleteTask("SP_InteractiveLogoffOnce", 0) } catch { $null = $_ }
                $loggedOffViaUserTask = $true
            } catch { $null = $_ }
        }

        if (-not $loggedOffViaUserTask) {
            try {
                Start-Process -FilePath "shutdown.exe" -ArgumentList "/l" -WindowStyle Hidden -ErrorAction SilentlyContinue
            } catch { $null = $_ }
            try {
                $sessId = (Get-Process -Id $PID -ErrorAction SilentlyContinue).SessionId
                if ($null -ne $sessId -and $sessId -ge 0) {
                    Start-Process -FilePath "logoff.exe" -ArgumentList "$sessId" -WindowStyle Hidden -ErrorAction SilentlyContinue
                } else {
                    Start-Process -FilePath "logoff.exe" -WindowStyle Hidden -ErrorAction SilentlyContinue
                }
            } catch { $null = $_ }
        }
    }

    # Quietly persist Tab 1 selections and inputs without advancing tabs
    $controller | Add-Member -MemberType ScriptMethod -Name "SaveModeStateQuiet" -Value {
        try {
            $this.SyncSqlAliasAndFormatField() | Out-Null
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            $hasSettingsStore = [bool](Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue)
            if (-not $hasSettingsStore) {
                if ($this.CurrentLanguage) {
                    $this.CurrentLanguage | Out-File -FilePath $this.LangStateFile -Encoding UTF8 -Force
                }
                $this.SaveSpLanguagesState()
            }
            $isComplete = ($this.RbComplete -and $this.RbComplete.Checked)
            $isStandalone = ($this.RbStandalone -and $this.RbStandalone.Checked)
            $isSingle = ($this.RbSingleServer -and $this.RbSingleServer.Checked)
            if ($isComplete -or $isStandalone -or $isSingle) {
                $selModeNum = if ($isComplete) { "1" } elseif ($isStandalone) { "2" } else { "3" }
                $srvVal = if ($this.TxtSrv) { $this.TxtSrv.Text.Trim() } else { "" }
                if ($isStandalone) {
                    $userVal   = "NT AUTHORITY\NetworkService"
                    $passVal   = ""
                    $phraseVal = ""
                } else {
                    $planSave  = $this.GetPlannedAdDomainInfo()
                    $userVal   = [string]$planSave.DefaultFarmAccount
                    $passVal   = [string]$planSave.DefaultPassword
                    $phraseVal = [string]$planSave.DefaultPassphrase
                }
                if ($passVal -match '^[A-Za-z]:[\\/]|^\\\\[^\\]+\\[^\\]+') { $passVal = "" }
                if ($phraseVal -match '^[A-Za-z]:[\\/]|^\\\\[^\\]+\\[^\\]+') { $phraseVal = 'Pa$$w0rd' }
                if (-not $hasSettingsStore) {
                    @($selModeNum, $srvVal, $userVal, $passVal, $phraseVal) | Out-File -FilePath $this.ModeStateFile -Encoding UTF8 -Force
                }

                # Only synchronize InstallMode into sp_accounts_config.json when InstallMode actually changed (avoid slow DPAPI/JSON disk write on EULA/key checkbox clicks!)
                if (($isComplete -or $isSingle) -and ($this.LastSavedAccountsMode -ne $selModeNum)) {
                    try {
                        $accSyncPath = Join-Path $this.StateDir "sp_accounts_config.json"
                        $accHelperSync = Join-Path $this.ParentDir "scripts\Show-SPAccountsKerberosGUI.ps1"
                        if (-not (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $accHelperSync)) {
                            try { . $accHelperSync -ReturnResultOnly } catch { $null = $_ }
                        }
                        if ((Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) -and (Get-Command Save-SPAccountsConfiguration -ErrorAction SilentlyContinue)) {
                            $accSyncObj = Get-SPAccountsConfiguration -RootPath $this.ParentDir -Mode $selModeNum
                            if ($accSyncObj) {
                                $accSyncObj.InstallMode = $selModeNum
                                $null = Save-SPAccountsConfiguration -RootPath $this.ParentDir -ConfigObject $accSyncObj
                            }
                        } elseif (Test-Path -LiteralPath $accSyncPath) {
                            $accSyncObj = Get-Content -LiteralPath $accSyncPath -Raw -Encoding UTF8 | ConvertFrom-Json
                            if ($accSyncObj) {
                                $accSyncObj.InstallMode = $selModeNum
                                [System.IO.File]::WriteAllText($accSyncPath, ($accSyncObj | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($true)))
                            }
                        }
                        $this.LastSavedAccountsMode = $selModeNum
                        $this.CachedAccountsFileTimeUtc = [datetime]::MinValue
                    } catch { $null = $_ }
                }

                $eulaAccepted = [bool]($this.ChkAcceptEula -and $this.ChkAcceptEula.Checked)
                $useTrial = [bool]($this.ChkUseTrialKey -and $this.ChkUseTrialKey.Checked)
                $selPidKey = $this.GetSelectedTrialKeyString()
                $edUp = if ($this.SpEdition) { $this.SpEdition.ToUpper() } else { "SPF2013" }
                if (-not $this.EditionTrialKeys) { $this.EditionTrialKeys = @{} }
                if ($selPidKey) {
                    $this.EditionTrialKeys[$edUp] = $selPidKey
                }
                $useSqlKey = [bool]($this.ChkUseSqlKey -and $this.ChkUseSqlKey.Checked)
                $selSqlPidKey = $this.GetSelectedSqlKeyString()
                if (-not $this.EditionSqlKeys) { $this.EditionSqlKeys = @{} }
                if ($selSqlPidKey) {
                    $this.EditionSqlKeys[$edUp] = $selSqlPidKey
                }
                $locVals = $this.CaptureCurrentLocationInputs()

                if ($hasSettingsStore) {
                    if (-not $this.EulaAcceptedUsers) { $this.EulaAcceptedUsers = @{} }
                    $accKey = ([string]$this.CurrentAccount).Trim().ToLower()
                    $accShort = ($accKey -split '\\')[-1]
                    $nowEulaStr = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                    if ($eulaAccepted -and -not [string]::IsNullOrWhiteSpace($accKey)) {
                        $this.EulaAcceptedUsers[$accKey] = $nowEulaStr
                    } elseif (-not $eulaAccepted -and -not [string]::IsNullOrWhiteSpace($accKey)) {
                        foreach ($rmKey in @($this.EulaAcceptedUsers.Keys)) {
                            $rmNorm = ([string]$rmKey).Trim().ToLower()
                            if ($rmNorm -eq $accKey -or ($rmNorm -notlike "*\*" -and $rmNorm -eq $accShort)) {
                                $null = $this.EulaAcceptedUsers.Remove($rmKey)
                            }
                        }
                    }
                    $baseSpSave = if ($this.BaseSpLanguage) { [string]$this.BaseSpLanguage } else { "en-US" }
                    $selSpArr = @($this.SelectedSpLanguages.Keys | Where-Object { $_ -ine $baseSpSave } | Sort-Object)
                    $upd = @{
                        SpEdition               = $edUp
                        UiLanguage              = $this.CurrentLanguage
                        BaseSpLanguage          = $baseSpSave
                        SelectedSpLanguages     = $selSpArr
                        InstallMode             = $selModeNum
                        SqlServer               = $srvVal
                        FarmUser                = $userVal
                        FarmPassword            = $passVal
                        FarmPassphrase          = $phraseVal
                        EulaAccepted            = $eulaAccepted
                        EulaAcceptedUsers       = $this.EulaAcceptedUsers
                        UseTrialKey             = $useTrial
                        ProductKey              = $selPidKey
                        EditionTrialKeys        = $this.EditionTrialKeys
                        UseSqlProductKey        = $useSqlKey
                        SqlProductKey           = $(if ($selSqlPidKey) { $selSqlPidKey } else { "22222-00000-00000-00000-00000" })
                        EditionSqlKeys          = $this.EditionSqlKeys
                        InstallLocation         = $locVals.InstallLocation
                        DataLocation            = $locVals.DataLocation
                        EditionInstallLocations = $this.EditionInstallLocations
                        EditionDataLocations    = $this.EditionDataLocations
                    }
                    if ($eulaAccepted) {
                        $upd["EulaAcceptedBy"] = [string]$this.CurrentAccount
                        $upd["EulaAcceptedAt"] = $nowEulaStr
                    } else {
                        $upd["EulaAcceptedBy"] = ""
                        $upd["EulaAcceptedAt"] = ""
                    }
                    $null = Save-SPInstallerSettings -StateDir $this.StateDir -Updates $upd
                }
            }
        } catch { $null = $_ }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "CaptureCurrentLocationInputs" -Value {
        $edUp = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
        $edInfo = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edUp } else { $null }
        $canCustInst = if ($edInfo -and $edInfo.PSObject.Properties["CanCustomizeInstallLocation"]) {
            [bool]$edInfo.CanCustomizeInstallLocation
        } else {
            ($edUp -notin @("SPF2010", "SPF2013"))
        }
        $defInst = if (Get-Command Get-SPDefaultInstallLocation -ErrorAction SilentlyContinue) {
            Get-SPDefaultInstallLocation -EditionCode $edUp
        } elseif ($edUp -eq "SPF2010") {
            "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\14"
        } elseif ($edUp -eq "SPF2013") {
            "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15"
        } else {
            "C:\Program Files\Microsoft Office Servers"
        }
        $defData = if (Get-Command Get-SPDefaultDataLocation -ErrorAction SilentlyContinue) {
            Get-SPDefaultDataLocation -EditionCode $edUp
        } elseif ($edUp -eq "SPF2010") {
            "C:\Program Files\Windows SharePoint Services\14.0\Data"
        } elseif ($edUp -eq "SPS2010") {
            "C:\Program Files\Microsoft Office Servers\14.0\Data"
        } elseif ($edUp -eq "SPF2013") {
            "C:\Program Files\Windows SharePoint Services\15.0\Data"
        } elseif ($edUp -eq "SPS2013") {
            "C:\Program Files\Microsoft Office Servers\15.0\Data"
        } else {
            "C:\Program Files\Microsoft Office Servers\16.0\Data"
        }

        if (-not $this.EditionInstallLocations) { $this.EditionInstallLocations = @{} }
        if (-not $this.EditionDataLocations)    { $this.EditionDataLocations = @{} }

        $effInst = $defInst
        if ($canCustInst -and $this.TxtInstallLoc) {
            $rawInst = [string]$this.TxtInstallLoc.Text
            $normInst = if (Get-Command Format-SPLocalFolderPathString -ErrorAction SilentlyContinue) {
                Format-SPLocalFolderPathString -InputPath $rawInst
            } else {
                $rawInst.Trim().Trim('"').TrimEnd('\')
            }
            if ([string]::IsNullOrWhiteSpace($normInst)) {
                $normInst = $defInst
                if (-not $this.IsUpdatingLocations) {
                    $this.IsUpdatingLocations = $true
                    try { $this.TxtInstallLoc.Text = $defInst } finally { $this.IsUpdatingLocations = $false }
                }
            }
            $effInst = $normInst
            if ($effInst -ieq $defInst) {
                if ($this.EditionInstallLocations.ContainsKey($edUp)) {
                    $null = $this.EditionInstallLocations.Remove($edUp)
                }
            } else {
                $this.EditionInstallLocations[$edUp] = $effInst
            }
        }

        $effData = $defData
        if ($this.TxtDataLoc) {
            $rawData = [string]$this.TxtDataLoc.Text
            $normData = if (Get-Command Format-SPLocalFolderPathString -ErrorAction SilentlyContinue) {
                Format-SPLocalFolderPathString -InputPath $rawData
            } else {
                $rawData.Trim().Trim('"').TrimEnd('\')
            }
            if ([string]::IsNullOrWhiteSpace($normData)) {
                $normData = $defData
                if (-not $this.IsUpdatingLocations) {
                    $this.IsUpdatingLocations = $true
                    try { $this.TxtDataLoc.Text = $defData } finally { $this.IsUpdatingLocations = $false }
                }
            }
            $effData = $normData
            if ($effData -ieq $defData) {
                if ($this.EditionDataLocations.ContainsKey($edUp)) {
                    $null = $this.EditionDataLocations.Remove($edUp)
                }
            } else {
                $this.EditionDataLocations[$edUp] = $effData
            }
        }

        return @{
            InstallLocation = $effInst
            DataLocation    = $effData
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshLocationControls" -Value {
        if (-not $this.TxtInstallLoc -or -not $this.TxtDataLoc) { return }
        if ($this.IsUpdatingLocations) { return }
        $this.IsUpdatingLocations = $true
        try {
            $t = $this.CurrentStrings
            $isPl = ($this.CurrentLanguage -like "pl*")
            $edUp = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
            $edInfo = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edUp } else { $null }
            $canCustInst = if ($edInfo -and $edInfo.PSObject.Properties["CanCustomizeInstallLocation"]) {
                [bool]$edInfo.CanCustomizeInstallLocation
            } else {
                ($edUp -notin @("SPF2010", "SPF2013"))
            }

            $defInst = if (Get-Command Get-SPDefaultInstallLocation -ErrorAction SilentlyContinue) {
                Get-SPDefaultInstallLocation -EditionCode $edUp
            } elseif ($edUp -eq "SPF2010") {
                "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\14"
            } elseif ($edUp -eq "SPF2013") {
                "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15"
            } else {
                "C:\Program Files\Microsoft Office Servers"
            }
            $defData = if (Get-Command Get-SPDefaultDataLocation -ErrorAction SilentlyContinue) {
                Get-SPDefaultDataLocation -EditionCode $edUp
            } elseif ($edUp -eq "SPF2010") {
                "C:\Program Files\Windows SharePoint Services\14.0\Data"
            } elseif ($edUp -eq "SPS2010") {
                "C:\Program Files\Microsoft Office Servers\14.0\Data"
            } elseif ($edUp -eq "SPF2013") {
                "C:\Program Files\Windows SharePoint Services\15.0\Data"
            } elseif ($edUp -eq "SPS2013") {
                "C:\Program Files\Microsoft Office Servers\15.0\Data"
            } else {
                "C:\Program Files\Microsoft Office Servers\16.0\Data"
            }

            if ($this.LblInstallLoc) {
                $this.LblInstallLoc.Text = if ($t -and $t.PSObject.Properties["LblInstallLoc"] -and $t.LblInstallLoc) {
                    $t.LblInstallLoc
                } elseif ($isPl) {
                    "Lokalizacja instalacji SharePoint:"
                } else {
                    "SharePoint Installation Location:"
                }
            }
            if ($this.LblDataLoc) {
                $this.LblDataLoc.Text = if ($t -and $t.PSObject.Properties["LblDataLoc"] -and $t.LblDataLoc) {
                    $t.LblDataLoc
                } elseif ($isPl) {
                    "Folder Data dla Search (indeks):"
                } else {
                    "Search Data / Index Location:"
                }
            }

            $pickTxt = if ($t -and $t.PSObject.Properties["BtnPickFolder"] -and $t.BtnPickFolder) {
                $t.BtnPickFolder
            } elseif ($isPl) { "Wska$([char]0x017C) folder..." } else { "Browse..." }
            $openTxt = if ($t -and $t.PSObject.Properties["BtnOpenExplorer"] -and $t.BtnOpenExplorer) {
                $t.BtnOpenExplorer
            } elseif ($isPl) { "Eksplorator" } else { "Explorer" }
            $defTxt  = if ($t -and $t.PSObject.Properties["BtnRestoreDefault"] -and $t.BtnRestoreDefault) {
                $t.BtnRestoreDefault
            } elseif ($isPl) { "Domy$([char]0x015B)lna" } else { "Default" }

            if ($this.BtnBrowseInstallLoc) { $this.BtnBrowseInstallLoc.Text = $pickTxt }
            if ($this.BtnOpenInstallLoc)   { $this.BtnOpenInstallLoc.Text   = $openTxt }
            if ($this.BtnResetInstallLoc)  { $this.BtnResetInstallLoc.Text  = $defTxt }
            if ($this.BtnBrowseDataLoc)    { $this.BtnBrowseDataLoc.Text    = $pickTxt }
            if ($this.BtnOpenDataLoc)      { $this.BtnOpenDataLoc.Text      = $openTxt }
            if ($this.BtnResetDataLoc)     { $this.BtnResetDataLoc.Text     = $defTxt }

            if (-not $canCustInst) {
                $this.TxtInstallLoc.Text = $defInst
                $this.TxtInstallLoc.Enabled = $false
                if ($this.BtnBrowseInstallLoc) {
                    $this.BtnBrowseInstallLoc.Enabled = $false
                    $this.BtnBrowseInstallLoc.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
                    $this.BtnBrowseInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
                }
                if ($this.BtnResetInstallLoc) {
                    $this.BtnResetInstallLoc.Enabled = $false
                    $this.BtnResetInstallLoc.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
                    $this.BtnResetInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
                }
            } else {
                $savedInst = if ($this.EditionInstallLocations -and $this.EditionInstallLocations.ContainsKey($edUp) -and -not [string]::IsNullOrWhiteSpace([string]$this.EditionInstallLocations[$edUp])) {
                    [string]$this.EditionInstallLocations[$edUp]
                } else {
                    $defInst
                }
                $this.TxtInstallLoc.Text = $savedInst
                $this.TxtInstallLoc.Enabled = $true
                if ($this.BtnBrowseInstallLoc) {
                    $this.BtnBrowseInstallLoc.Enabled = $true
                    $this.BtnBrowseInstallLoc.BackColor = [System.Drawing.Color]::White
                    $this.BtnBrowseInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
                }
                if ($this.BtnResetInstallLoc) {
                    $this.BtnResetInstallLoc.Enabled = $true
                    $this.BtnResetInstallLoc.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
                    $this.BtnResetInstallLoc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
                }
            }
            if ($this.BtnOpenInstallLoc) {
                $this.BtnOpenInstallLoc.Enabled = $true
            }

            $savedData = if ($this.EditionDataLocations -and $this.EditionDataLocations.ContainsKey($edUp) -and -not [string]::IsNullOrWhiteSpace([string]$this.EditionDataLocations[$edUp])) {
                [string]$this.EditionDataLocations[$edUp]
            } else {
                $defData
            }
            $this.TxtDataLoc.Text = $savedData
            $this.TxtDataLoc.Enabled = $true
            if ($this.BtnBrowseDataLoc) { $this.BtnBrowseDataLoc.Enabled = $true }
            if ($this.BtnOpenDataLoc)   { $this.BtnOpenDataLoc.Enabled   = $true }
            if ($this.BtnResetDataLoc)  { $this.BtnResetDataLoc.Enabled  = $true }

            if ($this.LangToolTip) {
                $tipInst = if (Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue) {
                    Get-SPFieldTooltipText -Key $(if (-not $canCustInst) { "InstallLocationFoundation" } else { "InstallLocationServer" }) -Language $this.CurrentLanguage
                } elseif (-not $canCustInst) {
                    if ($t -and $t.PSObject.Properties["TipInstallLocFoundation"] -and $t.TipInstallLocFoundation) { $t.TipInstallLocFoundation }
                    elseif ($isPl) { "W edycji SharePoint Foundation lokalizacja instalacji jest sta$([char]0x0142)a (Hive 14/15) i nie mo$([char]0x017C)e by$([char]0x0107) zmieniona." }
                    else { "In SharePoint Foundation, the installation location is fixed (14/15 Hive) and cannot be changed." }
                } else {
                    if ($t -and $t.PSObject.Properties["TipInstallLocServer"] -and $t.TipInstallLocServer) { $t.TipInstallLocServer }
                    elseif ($isPl) { "Docelowy folder instalacji plik$([char]0x00F3)w binarnych SharePoint Server (INSTALLLOCATION)." }
                    else { "Target installation folder for SharePoint Server binaries (INSTALLLOCATION)." }
                }
                $tipData = if (Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue) {
                               Get-SPFieldTooltipText -Key "DataLocation" -Language $this.CurrentLanguage
                           } elseif ($t -and $t.PSObject.Properties["TipDataLoc"] -and $t.TipDataLoc) { $t.TipDataLoc }
                           elseif ($isPl) { "Docelowy folder danych oraz indeksu wyszukiwania SharePoint Search (DATAPATH / DATADIR, maks. 109 znak$([char]0x00F3)w)." }
                           else { "Target folder for SharePoint Search index and data files (DATAPATH / DATADIR, fewer than 110 characters)." }
                $tipExp  = if ($t -and $t.PSObject.Properties["TipOpenExplorer"] -and $t.TipOpenExplorer) { $t.TipOpenExplorer }
                           elseif ($isPl) { "Otw$([char]0x00F3)rz wskazan$([char]0x0105) lokalizacj$([char]0x0119) w Eksploratorze plik$([char]0x00F3)w Windows." }
                           else { "Open this folder (or its nearest existing parent folder) in Windows File Explorer." }
                $tipDef  = if ($t -and $t.PSObject.Properties["TipRestoreDefault"] -and $t.TipRestoreDefault) { $t.TipRestoreDefault }
                           elseif ($isPl) { "Przywr$([char]0x00F3)$([char]0x0107) domy$([char]0x015B)ln$([char]0x0105) $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) dla wybranej edycji SharePoint." }
                           else { "Restore the default path for the selected SharePoint edition." }

                $this.LangToolTip.SetToolTip($this.LblInstallLoc, $tipInst)
                $this.LangToolTip.SetToolTip($this.TxtInstallLoc, $tipInst)
                $this.LangToolTip.SetToolTip($this.LblDataLoc, $tipData)
                $this.LangToolTip.SetToolTip($this.TxtDataLoc, $tipData)
                if ($this.BtnOpenInstallLoc)  { $this.LangToolTip.SetToolTip($this.BtnOpenInstallLoc, $tipExp) }
                if ($this.BtnOpenDataLoc)     { $this.LangToolTip.SetToolTip($this.BtnOpenDataLoc, $tipExp) }
                if ($this.BtnResetInstallLoc) { $this.LangToolTip.SetToolTip($this.BtnResetInstallLoc, $tipDef) }
                if ($this.BtnResetDataLoc)    { $this.LangToolTip.SetToolTip($this.BtnResetDataLoc, $tipDef) }
                if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) {
                    foreach ($locTipCtl in @($this.LblInstallLoc, $this.TxtInstallLoc, $this.LblDataLoc, $this.TxtDataLoc, $this.BtnOpenInstallLoc, $this.BtnOpenDataLoc, $this.BtnResetInstallLoc, $this.BtnResetDataLoc)) {
                        if ($locTipCtl) { Register-SPToolTipReArm -ToolTip $this.LangToolTip -Control $locTipCtl }
                    }
                }
            }
        } finally {
            $this.IsUpdatingLocations = $false
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ValidateLocationFields" -Value {
        $locVals = $this.CaptureCurrentLocationInputs()
        $edUp = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
        $canCustInst = ($edUp -notin @("SPF2010", "SPF2013"))
        $isPl = ($this.CurrentLanguage -like "pl*")
        $badCharsRegex = '[<>"|?*]'

        if ($canCustInst) {
            $instP = [string]$locVals.InstallLocation
            if ($instP -notmatch '^[A-Za-z]:\\.+' -or $instP -match $badCharsRegex -or $instP.Length -ge 160) {
                $ttl = if ($isPl) { "Nieprawid$([char]0x0142)owa lokalizacja instalacji SharePoint" } else { "Invalid SharePoint Installation Location" }
                $msg = if ($isPl) {
                    "Podaj prawid$([char]0x0142)ow$([char]0x0105) $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) podfolderu na lokalnym dysku NTFS (np. C:\Program Files\Microsoft Office Servers). $([char]0x015A)cie$([char]0x017C)ki sieciowe UNC oraz sam katalog g$([char]0x0142)$([char]0x00F3)wny dysku (np. C:\) nie s$([char]0x0105) obs$([char]0x0142)ugiwane przez instalator SharePoint."
                } else {
                    "Please enter a valid subdirectory path on a local NTFS drive (e.g., C:\Program Files\Microsoft Office Servers). UNC network paths and bare drive roots (e.g., C:\) are not supported by SharePoint setup."
                }
                $this.ShowMessage($msg, $ttl, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                if ($this.TabControl -and $this.TabMode) { $this.TabControl.SelectedTab = $this.TabMode }
                if ($this.TxtInstallLoc) { $this.TxtInstallLoc.Focus() }
                return $false
            }
        }

        $dataP = [string]$locVals.DataLocation
        if ($dataP -notmatch '^[A-Za-z]:\\.+' -or $dataP -match $badCharsRegex) {
            $ttl = if ($isPl) { "Nieprawid$([char]0x0142)owa $([char]0x015B)cie$([char]0x017C)ka folderu Data dla Search" } else { "Invalid Search Data Location" }
            $msg = if ($isPl) {
                "Folder Data dla Search musi wskazywa$([char]0x0107) podkatalog na lokalnym dysku twardym NTFS (np. D:\SharePoint\Data). $([char]0x015A)cie$([char]0x017C)ki sieciowe UNC oraz sam katalog g$([char]0x0142)$([char]0x00F3)wny dysku (np. C:\) s$([char]0x0105) odrzucane przez instalator SharePoint."
            } else {
                "The Search Data folder must be a subdirectory on a local NTFS hard disk drive (e.g., D:\SharePoint\Data). UNC network paths and bare drive roots (e.g., C:\) are rejected by SharePoint setup."
            }
            $this.ShowMessage($msg, $ttl, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            if ($this.TabControl -and $this.TabMode) { $this.TabControl.SelectedTab = $this.TabMode }
            if ($this.TxtDataLoc) { $this.TxtDataLoc.Focus() }
            return $false
        }
        if ($dataP.Length -ge 110) {
            $ttl = if ($isPl) { "$([char]0x015A)cie$([char]0x017C)ka folderu Data jest za d$([char]0x0142)uga" } else { "Search Data Path Too Long" }
            $msg = if ($isPl) {
                "Instalator SharePoint wymaga, aby $([char]0x015B)cie$([char]0x017C)ka folderu Data dla Search mia$([char]0x0142)a mniej ni$([char]0x017C) 110 znak$([char]0x00F3)w (obecnie: $($dataP.Length)). Wska$([char]0x017C) kr$([char]0x00F3)tsz$([char]0x0105) $([char]0x015B)cie$([char]0x017C)k$([char]0x0119)."
            } else {
                "SharePoint Setup requires the Search Data path to have fewer than 110 characters (current length: $($dataP.Length)). Please choose a shorter path."
            }
            $this.ShowMessage($msg, $ttl, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            if ($this.TabControl -and $this.TabMode) { $this.TabControl.SelectedTab = $this.TabMode }
            if ($this.TxtDataLoc) { $this.TxtDataLoc.Focus() }
            return $false
        }

        return $true
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ResolveNearestExistingFolder" -Value {
        param([string]$InputPath)
        $cand = if (Get-Command Format-SPLocalFolderPathString -ErrorAction SilentlyContinue) {
            Format-SPLocalFolderPathString -InputPath $InputPath
        } else {
            ([string]$InputPath).Trim().Trim('"')
        }
        while (-not [string]::IsNullOrWhiteSpace($cand)) {
            if (Test-Path -LiteralPath $cand -PathType Container -ErrorAction SilentlyContinue) {
                return $cand
            }
            $parent = Split-Path -Parent $cand
            if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $cand) {
                break
            }
            $cand = $parent
        }
        if ($env:ProgramW6432 -and (Test-Path -LiteralPath $env:ProgramW6432 -PathType Container -ErrorAction SilentlyContinue)) {
            return $env:ProgramW6432
        }
        return "C:\"
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SelectFolderViaExplorer" -Value {
        param([string]$CurrentPath = "", [string]$DialogTitle = "")
        $startDir = $this.ResolveNearestExistingFolder($CurrentPath)
        if (-not ([System.Management.Automation.PSTypeName]'SPFolderPickerDialog').Type) {
            $pickerSrc = @"
using System;
using System.Runtime.InteropServices;

public static class SPFolderPickerDialog {
    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
    private class FileOpenDialogRCW { }

    [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IFileOpenDialog {
        [PreserveSig] int Show([In] IntPtr parent);
        void SetFileTypes();
        void SetFileTypeIndex([In] uint iFileType);
        void GetFileTypeIndex(out uint piFileType);
        void Advise();
        void Unadvise();
        void SetOptions([In] uint fos);
        void GetOptions(out uint pfos);
        void SetDefaultFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
        void SetFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
        void GetFolder([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void GetCurrentSelection([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void SetFileName([In, MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
        void SetTitle([In, MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
        void SetOkButtonLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszText);
        void SetFileNameLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
        void GetResult([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
    }

    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem {
        void BindToHandler();
        void GetParent([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
        void GetDisplayName([In] uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
        void GetAttributes();
        void Compare();
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    private static extern int SHCreateItemFromParsingName(
        [In, MarshalAs(UnmanagedType.LPWStr)] string pszPath,
        [In] IntPtr pbc,
        [In, MarshalAs(UnmanagedType.LPStruct)] Guid riid,
        [Out, MarshalAs(UnmanagedType.Interface, IidParameterIndex = 2)] out IShellItem ppv);

    public static int PickFolder(IntPtr ownerHwnd, string initialFolder, string title, out string selectedPath) {
        selectedPath = null;
        IFileOpenDialog dlg = (IFileOpenDialog)(new FileOpenDialogRCW());
        try {
            uint opts;
            dlg.GetOptions(out opts);
            dlg.SetOptions(opts | 0x20u | 0x40u | 0x8u);
            if (!string.IsNullOrEmpty(title)) {
                dlg.SetTitle(title);
            }
            if (!string.IsNullOrEmpty(initialFolder)) {
                IShellItem startItem;
                Guid shellItemGuid = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
                if (SHCreateItemFromParsingName(initialFolder, IntPtr.Zero, shellItemGuid, out startItem) == 0 && startItem != null) {
                    dlg.SetFolder(startItem);
                    Marshal.ReleaseComObject(startItem);
                }
            }
            int hr = dlg.Show(ownerHwnd);
            if (hr != 0) {
                return hr;
            }
            IShellItem resultItem;
            dlg.GetResult(out resultItem);
            if (resultItem != null) {
                try {
                    string path;
                    resultItem.GetDisplayName(0x80058000u, out path);
                    selectedPath = path;
                    return 0;
                } finally {
                    Marshal.ReleaseComObject(resultItem);
                }
            }
            return -1;
        } finally {
            Marshal.ReleaseComObject(dlg);
        }
    }
}
"@
            try { Add-Type -TypeDefinition $pickerSrc -ErrorAction SilentlyContinue } catch { $null = $_ }
        }

        if (([System.Management.Automation.PSTypeName]'SPFolderPickerDialog').Type) {
            try {
                $ownerHandle = if ($this.Form -and $this.Form.IsHandleCreated) { $this.Form.Handle } else { [IntPtr]::Zero }
                [string]$pickedOut = $null
                $hr = [SPFolderPickerDialog]::PickFolder($ownerHandle, $startDir, $DialogTitle, [ref]$pickedOut)
                if ($hr -eq 0 -and -not [string]::IsNullOrWhiteSpace($pickedOut)) {
                    return (Format-SPLocalFolderPathString -InputPath $pickedOut)
                }
                if ($hr -eq -2147023673) {
                    return ""
                }
            } catch { $null = $_ }
        }

        $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $fbd.ShowNewFolderButton = $true
            if (-not [string]::IsNullOrWhiteSpace($DialogTitle)) { $fbd.Description = $DialogTitle }
            if (-not [string]::IsNullOrWhiteSpace($startDir)) { $fbd.SelectedPath = $startDir }
            $res = if ($this.Form) { $fbd.ShowDialog($this.Form) } else { $fbd.ShowDialog() }
            if ($res -eq [System.Windows.Forms.DialogResult]::OK -and -not [string]::IsNullOrWhiteSpace($fbd.SelectedPath)) {
                return (Format-SPLocalFolderPathString -InputPath $fbd.SelectedPath)
            }
        } finally {
            $fbd.Dispose()
        }
        return ""
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenFolderInExplorer" -Value {
        param([string]$TargetPath = "")
        $folderToOpen = $this.ResolveNearestExistingFolder($TargetPath)
        if ([string]::IsNullOrWhiteSpace($folderToOpen)) { return }

        $targetAcc = if (-not [string]::IsNullOrWhiteSpace($this.CurrentAccount)) { $this.CurrentAccount.Trim() } else { "" }
        $curProcUser = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }

        # When elevated via Secondary Logon / Over-the-Shoulder UAC (process token user != desktop shell user),
        # explorer.exe launched directly from Administrator fails DCOM activation into the standard user's shell.
        # Launch explorer.exe inside the interactive desktop user's token via Task Scheduler first.
        if ($targetAcc -and $curProcUser -and ($targetAcc -ine $curProcUser)) {
            try {
                $tsSvc = New-Object -ComObject "Schedule.Service"
                $tsSvc.Connect()
                $tsDef = $tsSvc.NewTask(0)
                $tsDef.Principal.UserId = $targetAcc
                $tsDef.Principal.LogonType = 3
                $tsDef.Principal.RunLevel = 0
                $tsAct = $tsDef.Actions.Create(0)
                $tsAct.Path = "$env:windir\explorer.exe"
                $tsAct.Arguments = "`"$folderToOpen`""
                $tsDef.Settings.DisallowStartIfOnBatteries = $false
                $tsDef.Settings.StopIfGoingOnBatteries = $false
                $regTask = $tsSvc.GetFolder("\").RegisterTaskDefinition("SP_OpenExplorerOnce", $tsDef, 6, $targetAcc, $null, 3)
                $null = $regTask.Run($null)
                Start-Sleep -Milliseconds 250
                try { $tsSvc.GetFolder("\").DeleteTask("SP_OpenExplorerOnce", 0) } catch { $null = $_ }
                return
            } catch { $null = $_ }
        }

        try {
            Start-Process -FilePath "$env:windir\explorer.exe" -ArgumentList "`"$folderToOpen`"" -ErrorAction SilentlyContinue | Out-Null
        } catch { $null = $_ }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RestoreDefaultInstallLocation" -Value {
        $edUp = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
        if ($this.EditionInstallLocations -and $this.EditionInstallLocations.ContainsKey($edUp)) {
            $null = $this.EditionInstallLocations.Remove($edUp)
        }
        $defInst = if (Get-Command Get-SPDefaultInstallLocation -ErrorAction SilentlyContinue) {
            Get-SPDefaultInstallLocation -EditionCode $edUp
        } else {
            "C:\Program Files\Microsoft Office Servers"
        }
        if ($this.TxtInstallLoc) {
            $this.IsUpdatingLocations = $true
            try { $this.TxtInstallLoc.Text = $defInst } finally { $this.IsUpdatingLocations = $false }
        }
        $this.SaveModeStateQuiet()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RestoreDefaultDataLocation" -Value {
        $edUp = if ($this.SpEdition) { $this.SpEdition.Trim().ToUpper() } else { "SPF2013" }
        if ($this.EditionDataLocations -and $this.EditionDataLocations.ContainsKey($edUp)) {
            $null = $this.EditionDataLocations.Remove($edUp)
        }
        $defData = if (Get-Command Get-SPDefaultDataLocation -ErrorAction SilentlyContinue) {
            Get-SPDefaultDataLocation -EditionCode $edUp
        } else {
            "C:\Program Files\Windows SharePoint Services\15.0\Data"
        }
        if ($this.TxtDataLoc) {
            $this.IsUpdatingLocations = $true
            try { $this.TxtDataLoc.Text = $defData } finally { $this.IsUpdatingLocations = $false }
        }
        $this.SaveModeStateQuiet()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetSelectedTrialKeyString" -Value {
        if (-not $this.CmbTrialKey) { return "" }
        $rawTxt = [string]$this.CmbTrialKey.Text
        if (Get-Command Format-SPProductKeyString -ErrorAction SilentlyContinue) {
            return (Format-SPProductKeyString -InputText $rawTxt)
        }
        if ($rawTxt -match '([A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5})') {
            return $matches[1].ToUpper()
        }
        return ""
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshTrialKeyControls" -Value {
        if (-not $this.ChkUseTrialKey -or -not $this.CmbTrialKey) { return }
        if ($this.IsUpdatingTrialKey) { return }
        $this.IsUpdatingTrialKey = $true
        try {
            $t = $this.CurrentStrings
            $isPl = ($this.CurrentLanguage -like "pl*")
            $this.ChkUseTrialKey.Text = if ($t -and $t.PSObject.Properties["ChkUseTrialKey"] -and $t.ChkUseTrialKey) {
                $t.ChkUseTrialKey
            } elseif ($isPl) {
                "Podaj oficjalny klucz Trial przy konfiguracji:"
            } else {
                "Use official Trial key during configuration:"
            }

            $chkW = [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkUseTrialKey.Text, $this.ChkUseTrialKey.Font).Width + 26
            $cmbX = [math]::Max(338, 20 + $chkW + 6)
            $trialCmbY = $this.ChkUseTrialKey.Top - 3
            $this.CmbTrialKey.Location = New-Object System.Drawing.Point($cmbX, $trialCmbY)
            if ($this.LblTrialKeyHint) {
                $this.LblTrialKeyHint.Location = New-Object System.Drawing.Point(($cmbX + $this.CmbTrialKey.Width + 10), ($trialCmbY + 4))
            }

            $edInfo = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
                Get-SPEditionInfo -EditionCode $this.SpEdition
            } else { $null }

            $reqKey = [bool]($edInfo -and $edInfo.PSObject.Properties["RequiresProductKey"] -and $edInfo.RequiresProductKey)
            $this.CmbTrialKey.SelectedIndex = -1
            $this.CmbTrialKey.Items.Clear()
            $this.CmbTrialKey.Text = ""

            if (-not $reqKey) {
                $this.ChkUseTrialKey.Enabled = $false
                $noKeyMsg = if ($t -and $t.PSObject.Properties["CmbTrialKeyNotRequired"] -and $t.CmbTrialKeyNotRequired) {
                    $t.CmbTrialKeyNotRequired
                } elseif ($isPl) {
                    "--- SharePoint Foundation (nie wymaga klucza) ---"
                } else {
                    "--- SharePoint Foundation (no product key required) ---"
                }
                $null = $this.CmbTrialKey.Items.Add($noKeyMsg)
                $this.CmbTrialKey.SelectedIndex = 0
                $this.CmbTrialKey.Text = [string]$noKeyMsg
                $this.CmbTrialKey.Enabled = $false
                if ($this.LblTrialKeyHint) {
                    $this.LblTrialKeyHint.Text = if ($t -and $t.PSObject.Properties["LblTrialKeyNoReq"] -and $t.LblTrialKeyNoReq) {
                        $t.LblTrialKeyNoReq
                    } elseif ($isPl) {
                        "Edycja bezp$([char]0x0142)atna (obj$([char]0x0119)ta licencj$([char]0x0105) Windows Server)"
                    } else {
                        "Free edition (covered by Windows Server license)"
                    }
                    $this.LblTrialKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
                }
            } else {
                $this.ChkUseTrialKey.Enabled = $true
                $this.CmbTrialKey.Enabled = [bool]$this.ChkUseTrialKey.Checked
                $trialList = @(if ($edInfo.PSObject.Properties["TrialKeys"] -and $edInfo.TrialKeys) { $edInfo.TrialKeys })
                $edUp = $edInfo.Code.ToUpper()
                $savedKey = if ($this.EditionTrialKeys -and $this.EditionTrialKeys.ContainsKey($edUp)) {
                    [string]$this.EditionTrialKeys[$edUp]
                } else { "" }

                $selIdx = 0
                for ($i = 0; $i -lt $trialList.Count; $i++) {
                    $tk = $trialList[$i]
                    $lbl = if ($isPl -and $tk.PSObject.Properties["LabelPl"] -and $tk.LabelPl) { $tk.LabelPl } else { $tk.LabelEn }
                    $null = $this.CmbTrialKey.Items.Add($lbl)
                    if ($savedKey -and $tk.Key -ieq $savedKey) {
                        $selIdx = $i
                    }
                }
                if ($this.CmbTrialKey.Items.Count -gt 0) {
                    $this.CmbTrialKey.SelectedIndex = $selIdx
                    $this.CmbTrialKey.Text = [string]$this.CmbTrialKey.Items[$selIdx]
                }
                if ($savedKey -and ($trialList | Where-Object { $_.Key -ieq $savedKey }).Count -eq 0) {
                    $this.CmbTrialKey.Text = $savedKey
                }

                if ($this.LblTrialKeyHint) {
                    if ($this.ChkUseTrialKey.Checked) {
                        $cnt = $trialList.Count
                        if ($cnt -gt 1) {
                            $this.LblTrialKeyHint.Text = if ($isPl) {
                                "[OK] Dost$([char]0x0119)pne $cnt oficjalne klucze Trial (Enterprise / Standard)"
                            } else {
                                "[OK] $cnt official Trial keys available (Enterprise / Standard)"
                            }
                        } else {
                            $this.LblTrialKeyHint.Text = if ($isPl) {
                                "[OK] Oficjalny 180-dniowy klucz Enterprise Trial"
                            } else {
                                "[OK] Official 180-day Enterprise Trial key"
                            }
                        }
                        $this.LblTrialKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    } else {
                        $this.LblTrialKeyHint.Text = if ($isPl) {
                            "[!] Bez klucza Trial (instalacja SharePoint Server wymaga PIDKEY!)"
                        } else {
                            "[!] Trial key disabled (SharePoint Server setup requires PIDKEY!)"
                        }
                        $this.LblTrialKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
                    }
                }
            }
        } finally {
            $this.IsUpdatingTrialKey = $false
        }
        $this.RefreshSqlKeyControls()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetActiveSqlTargetProfile" -Value {
        $curModeNum = if ($this.RbComplete -and $this.RbComplete.Checked) { "1" }
                      elseif ($this.RbStandalone -and $this.RbStandalone.Checked) { "2" }
                      elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) { "3" }
                      elseif ($this.CurrentModeNumber -in @("1", "2", "3")) { $this.CurrentModeNumber }
                      else { "2" }
        $effOs = if (Get-Command Resolve-SPOsCode -ErrorAction SilentlyContinue) {
            Resolve-SPOsCode -OsCode $this.DetectedOsCode
        } elseif ($this.DetectedOsCode) {
            $this.DetectedOsCode
        } else {
            "WS2012R2"
        }
        $edCode = if ($this.SpEdition) { $this.SpEdition } else { "SPF2013" }
        if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
            $mat = Get-SPPipelineExceptionMatrix -EditionCode $edCode -OsCode $effOs -ModeInput $curModeNum -ConfigDir $this.ConfigDir
            if ($mat -and $mat.SqlProfile) { return $mat.SqlProfile }
        }
        return $null
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetSelectedSqlKeyString" -Value {
        if (-not $this.CmbSqlKey) { return "" }
        $rawTxt = [string]$this.CmbSqlKey.Text
        if (Get-Command Format-SPProductKeyString -ErrorAction SilentlyContinue) {
            return (Format-SPProductKeyString -InputText $rawTxt)
        }
        if ($rawTxt -match '([A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5})') {
            return $matches[1].ToUpper()
        }
        return ""
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshSqlKeyControls" -Value {
        if (-not $this.ChkUseSqlKey -or -not $this.CmbSqlKey) { return }
        if ($this.IsUpdatingSqlKey) { return }
        $this.IsUpdatingSqlKey = $true
        try {
            $t = $this.CurrentStrings
            $isPl = ($this.CurrentLanguage -like "pl*")
            $sqlProf = $this.GetActiveSqlTargetProfile()
            $sqlYearTxt = if ($sqlProf -and $sqlProf.SqlYear) { "SQL $($sqlProf.SqlYear)" } else { "SQL Server" }

            $this.ChkUseSqlKey.Text = if ($t -and $t.PSObject.Properties["ChkUseSqlKey"] -and $t.ChkUseSqlKey) {
                $t.ChkUseSqlKey
            } elseif ($isPl) {
                "Podaj oficjalny klucz $sqlYearTxt (Developer / Full):"
            } else {
                "Use official $sqlYearTxt key (Developer / Full):"
            }

            $chkTrialW = if ($this.ChkUseTrialKey) { [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkUseTrialKey.Text, $this.ChkUseTrialKey.Font).Width + 26 } else { 310 }
            $chkSqlW   = [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkUseSqlKey.Text, $this.ChkUseSqlKey.Font).Width + 26
            $cmbX = [math]::Max(338, (20 + [math]::Max($chkTrialW, $chkSqlW) + 6))
            $trialCmbY = if ($this.ChkUseTrialKey) { $this.ChkUseTrialKey.Top - 3 } else { 189 }
            $sqlCmbY   = $this.ChkUseSqlKey.Top - 3
            if ($this.CmbTrialKey) {
                $this.CmbTrialKey.Location = New-Object System.Drawing.Point($cmbX, $trialCmbY)
            }
            if ($this.LblTrialKeyHint -and $this.CmbTrialKey) {
                $this.LblTrialKeyHint.Location = New-Object System.Drawing.Point(($cmbX + $this.CmbTrialKey.Width + 10), ($trialCmbY + 4))
            }
            $this.CmbSqlKey.Location = New-Object System.Drawing.Point($cmbX, $sqlCmbY)
            if ($this.LblSqlKeyHint) {
                $this.LblSqlKeyHint.Location = New-Object System.Drawing.Point(($cmbX + $this.CmbSqlKey.Width + 10), ($sqlCmbY + 4))
            }

            $isCompleteMode = [bool]($this.RbComplete -and $this.RbComplete.Checked)
            $edUp = if ($this.SpEdition) { $this.SpEdition.ToUpper() } else { "SPF2013" }
            $isFoundation = ($edUp -in @("SPF2010", "SPF2013"))

            $this.CmbSqlKey.Items.Clear()

            if ($isCompleteMode) {
                $this.ChkUseSqlKey.Enabled = $false
                $compMsg = if ($isPl) {
                    "--- Tryb Complete (zewn$([char]0x0119)trzny SQL Server - brak instalacji lokalnej) ---"
                } else {
                    "--- Complete Mode (external SQL Server - no local SQL install) ---"
                }
                $null = $this.CmbSqlKey.Items.Add($compMsg)
                $this.CmbSqlKey.SelectedIndex = 0
                $this.CmbSqlKey.Enabled = $false
                if ($this.LblSqlKeyHint) {
                    $this.LblSqlKeyHint.Text = if ($isPl) {
                        "Weryfikacja parametr$([char]0x00F3)w wykrytego SQL pod przyciskiem 'Test komunikacji z baz$([char]0x0105)'"
                    } else {
                        "Verify detected SQL settings via 'Test database communication'"
                    }
                    $this.LblSqlKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
                }
            } elseif ($isFoundation) {
                $this.ChkUseSqlKey.Enabled = $false
                $exprYear = if ($sqlProf -and $sqlProf.SqlYear) { $sqlProf.SqlYear } else { "2017/2022/2025" }
                $exprMsg = if ($isPl) {
                    "11111-00000-00000-00000-00000 (SQL $exprYear Express Adv - darmowy dla Foundation)"
                } else {
                    "11111-00000-00000-00000-00000 (SQL $exprYear Express Adv - free for Foundation)"
                }
                $null = $this.CmbSqlKey.Items.Add($exprMsg)
                $this.CmbSqlKey.SelectedIndex = 0
                $this.CmbSqlKey.Enabled = $false
                if ($this.LblSqlKeyHint) {
                    $cfgLeaf = if ($sqlProf -and $sqlProf.SetupConfigPath) { Split-Path -Leaf $sqlProf.SetupConfigPath } else { "sql-express.ini" }
                    $this.LblSqlKeyHint.Text = if ($isPl) {
                        "[OK] SQL $exprYear Express z Full-Text ($cfgLeaf)"
                    } else {
                        "[OK] SQL $exprYear Express with Full-Text ($cfgLeaf)"
                    }
                    $this.LblSqlKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                }
            } else {
                $this.ChkUseSqlKey.Enabled = $true
                $sqlKeyList = @(if (Get-Command Get-SPSqlProductKeyCatalog -ErrorAction SilentlyContinue) {
                    Get-SPSqlProductKeyCatalog -IncludeExpress:$false
                } else {
                    @(
                        [PSCustomObject]@{ Key = "22222-00000-00000-00000-00000"; Edition = "Developer"; LabelPl = "22222-00000-00000-00000-00000 (SQL Server Enterprise Developer / Developer - Domy$([char]0x015B)lny)"; LabelEn = "22222-00000-00000-00000-00000 (SQL Server Enterprise Developer / Developer - Default)" },
                        [PSCustomObject]@{ Key = "33333-00000-00000-00000-00000"; Edition = "StandardDeveloper"; LabelPl = "33333-00000-00000-00000-00000 (SQL Server 2025 Standard Developer Edition)"; LabelEn = "33333-00000-00000-00000-00000 (SQL Server 2025 Standard Developer Edition)" },
                        [PSCustomObject]@{ Key = "00000-00000-00000-00000-00000"; Edition = "Evaluation"; LabelPl = "00000-00000-00000-00000-00000 (SQL Server Evaluation - 180-dniowy Trial)"; LabelEn = "00000-00000-00000-00000-00000 (SQL Server Evaluation - 180-day Trial)" }
                    )
                })

                $savedSqlKey = if ($this.EditionSqlKeys -and $this.EditionSqlKeys.ContainsKey($edUp)) {
                    [string]$this.EditionSqlKeys[$edUp]
                } else {
                    "22222-00000-00000-00000-00000"
                }

                $selIdx = 0
                for ($i = 0; $i -lt $sqlKeyList.Count; $i++) {
                    $sk = $sqlKeyList[$i]
                    $lbl = if ($isPl -and $sk.PSObject.Properties["LabelPl"] -and $sk.LabelPl) { $sk.LabelPl } else { $sk.LabelEn }
                    $null = $this.CmbSqlKey.Items.Add($lbl)
                    if ($savedSqlKey -and $sk.Key -ieq $savedSqlKey) {
                        $selIdx = $i
                    }
                }
                if ($this.CmbSqlKey.Items.Count -gt 0) {
                    $this.CmbSqlKey.SelectedIndex = $selIdx
                }
                if ($savedSqlKey -and ($sqlKeyList | Where-Object { $_.Key -ieq $savedSqlKey }).Count -eq 0) {
                    $this.CmbSqlKey.Text = $savedSqlKey
                }
                $this.CmbSqlKey.Enabled = [bool]$this.ChkUseSqlKey.Checked

                if ($this.LblSqlKeyHint) {
                    $cfgLeaf = if ($sqlProf -and $sqlProf.SetupConfigPath) { Split-Path -Leaf $sqlProf.SetupConfigPath } else { "sql-full.ini" }
                    $curPid = $this.GetSelectedSqlKeyString()
                    $edBadge = if ($curPid -eq "22222-00000-00000-00000-00000") { "Developer" }
                               elseif ($curPid -eq "33333-00000-00000-00000-00000") { "Standard Developer" }
                               elseif ($curPid -eq "00000-00000-00000-00000-00000") { "Evaluation (180d)" }
                               elseif ($curPid) { "Standard/Enterprise VL" }
                               else { "Developer" }
                    if ($this.ChkUseSqlKey.Checked) {
                        $this.LblSqlKeyHint.Text = if ($isPl) {
                            "[OK] $sqlYearTxt Full ($edBadge) - $cfgLeaf"
                        } else {
                            "[OK] $sqlYearTxt Full ($edBadge) - $cfgLeaf"
                        }
                        $this.LblSqlKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    } else {
                        $this.LblSqlKeyHint.Text = if ($isPl) {
                            "[OK] Domy$([char]0x015B)lnie u$([char]0x017C)yje klucza Developer (22222-00000-00000-00000-00000)"
                        } else {
                            "[OK] Defaults to Developer key (22222-00000-00000-00000-00000)"
                        }
                        $this.LblSqlKeyHint.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
                    }
                }
            }
        } finally {
            $this.IsUpdatingSqlKey = $false
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshEulaControls" -Value {
        if (-not $this.ChkAcceptEula) { return }
        $t = $this.CurrentStrings
        $isPl = ($this.CurrentLanguage -like "pl*")
        $this.ChkAcceptEula.Text = if ($t -and $t.PSObject.Properties["ChkAcceptEula"] -and $t.ChkAcceptEula) {
            $t.ChkAcceptEula
        } elseif ($isPl) {
            "Akceptuj$([char]0x0119) warunki licencyjne oprogramowania Microsoft (MSLT) oraz 7-Zip (GNU LGPL)"
        } else {
            "I accept the Microsoft Software License Terms (MSLT) and 7-Zip (GNU LGPL) license terms"
        }
        if ($this.BtnViewEula) {
            $this.BtnViewEula.Text = if ($t -and $t.PSObject.Properties["BtnViewEula"] -and $t.BtnViewEula) {
                $t.BtnViewEula
            } elseif ($isPl) {
                "Warunki licencji (EULA)..."
            } else {
                "License Terms (EULA)..."
            }
        }
        if ($this.LblEulaStatus) {
            if ($this.ChkAcceptEula.Checked) {
                $this.LblEulaStatus.Text = if ($t -and $t.PSObject.Properties["LblEulaAcceptedOk"] -and $t.LblEulaAcceptedOk) {
                    $t.LblEulaAcceptedOk
                } elseif ($isPl) {
                    "[OK] Zaakceptowano warunki licencji"
                } else {
                    "[OK] License terms accepted"
                }
                $this.LblEulaStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } else {
                $this.LblEulaStatus.Text = if ($t -and $t.PSObject.Properties["LblEulaRequiredWarn"] -and $t.LblEulaRequiredWarn) {
                    $t.LblEulaRequiredWarn
                } elseif ($isPl) {
                    "[!] Wymagana akceptacja przed instalacj$([char]0x0105)"
                } else {
                    "[!] Acceptance required before installation"
                }
                $this.LblEulaStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
            }
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenEulaDialog" -Value {
        if (-not [System.Environment]::UserInteractive) { return }
        $t = $this.CurrentStrings
        $isPl = ($this.CurrentLanguage -like "pl*")

        $dlgTitle = if ($t -and $t.PSObject.Properties["EulaDialogTitle"] -and $t.EulaDialogTitle) {
            $t.EulaDialogTitle
        } elseif ($isPl) {
            "Warunki licencyjne oprogramowania (Microsoft MSLT & 7-Zip GNU LGPL)"
        } else {
            "Software License Terms (Microsoft MSLT & 7-Zip GNU LGPL)"
        }

        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = $dlgTitle
        $dlg.ClientSize = New-Object System.Drawing.Size(960, 660)
        $dlg.MinimumSize = New-Object System.Drawing.Size(820, 520)
        $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
        $dlg.MaximizeBox = $true
        $dlg.MinimizeBox = $false
        $dlg.ShowInTaskbar = $false
        $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
        $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 9)

        $pnlTop = New-Object System.Windows.Forms.Panel
        $pnlTop.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlTop.Height = 56
        $pnlTop.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
        $dlg.Controls.Add($pnlTop)

        $lblHdr = New-Object System.Windows.Forms.Label
        $lblHdr.Location = New-Object System.Drawing.Point(16, 8)
        $lblHdr.AutoSize = $true
        $lblHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 11.5, [System.Drawing.FontStyle]::Bold)
        $lblHdr.ForeColor = [System.Drawing.Color]::White
        $lblHdr.Text = $dlgTitle
        $pnlTop.Controls.Add($lblHdr)

        $lblSubHdr = New-Object System.Windows.Forms.Label
        $lblSubHdr.Location = New-Object System.Drawing.Point(18, 32)
        $lblSubHdr.AutoSize = $true
        $lblSubHdr.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
        $lblSubHdr.ForeColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
        $lblSubHdr.Text = if ($isPl) {
            "Przegl$([char]0x0105)d postanowie$([char]0x0144) licencyjnych, wykazu instalowanych pakiet$([char]0x00F3)w oraz lokalnie rozpakowanych plik$([char]0x00F3)w EULA"
        } else {
            "Review license terms, catalog of installed packages, and locally unpacked EULA files"
        }
        $pnlTop.Controls.Add($lblSubHdr)

        $pnlBottom = New-Object System.Windows.Forms.Panel
        $pnlBottom.Dock = [System.Windows.Forms.DockStyle]::Bottom
        $pnlBottom.Height = 54
        $pnlBottom.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
        $dlg.Controls.Add($pnlBottom)

        $btnMsWeb = New-Object System.Windows.Forms.Button
        $btnMsWeb.Text = "Microsoft UseTerms (WWW)"
        $btnMsWeb.Location = New-Object System.Drawing.Point(14, 11)
        $btnMsWeb.Size = New-Object System.Drawing.Size(185, 32)
        $btnMsWeb.BackColor = [System.Drawing.Color]::White
        $btnMsWeb.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnMsWeb.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
        $btnMsWeb.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnMsWeb.Add_Click({
            try { Start-Process "https://www.microsoft.com/en-us/Useterms" } catch { $null = $_ }
        })
        $pnlBottom.Controls.Add($btnMsWeb)

        $btn7zWeb = New-Object System.Windows.Forms.Button
        $btn7zWeb.Text = "7-Zip License (WWW)"
        $btn7zWeb.Location = New-Object System.Drawing.Point(208, 11)
        $btn7zWeb.Size = New-Object System.Drawing.Size(155, 32)
        $btn7zWeb.BackColor = [System.Drawing.Color]::White
        $btn7zWeb.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btn7zWeb.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
        $btn7zWeb.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btn7zWeb.Add_Click({
            try { Start-Process "https://www.7-zip.org/license.txt" } catch { $null = $_ }
        })
        $pnlBottom.Controls.Add($btn7zWeb)

        $licFolder = Join-Path $this.ConfigDir "licenses"
        $btnOpenLicDir = New-Object System.Windows.Forms.Button
        $btnOpenLicDir.Text = if ($isPl) { "Folder licencji..." } else { "Licenses folder..." }
        $btnOpenLicDir.Location = New-Object System.Drawing.Point(372, 11)
        $btnOpenLicDir.Size = New-Object System.Drawing.Size(135, 32)
        $btnOpenLicDir.BackColor = [System.Drawing.Color]::White
        $btnOpenLicDir.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnOpenLicDir.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
        $btnOpenLicDir.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnOpenLicDir.Tag = $licFolder
        $btnOpenLicDir.Add_Click({
            param($s, $e)
            if ($s.Tag -and (Test-Path -LiteralPath $s.Tag)) {
                try { Start-Process explorer.exe -ArgumentList "`"$($s.Tag)`"" } catch { $null = $_ }
            }
        })
        $pnlBottom.Controls.Add($btnOpenLicDir)

        $btnAcceptAll = New-Object System.Windows.Forms.Button
        $btnAcceptAll.Text = if ($t -and $t.PSObject.Properties["BtnEulaAcceptAll"] -and $t.BtnEulaAcceptAll) {
            $t.BtnEulaAcceptAll
        } elseif ($isPl) {
            "Akceptuj$([char]0x0119) wszystkie warunki licencji"
        } else {
            "Accept all license terms"
        }
        $btnAcceptAll.Location = New-Object System.Drawing.Point(545, 9)
        $btnAcceptAll.Size = New-Object System.Drawing.Size(275, 36)
        $btnAcceptAll.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
        $btnAcceptAll.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.5, [System.Drawing.FontStyle]::Bold)
        $btnAcceptAll.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
        $btnAcceptAll.ForeColor = [System.Drawing.Color]::White
        $btnAcceptAll.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnAcceptAll.FlatAppearance.BorderSize = 0
        $btnAcceptAll.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnAcceptAll.DialogResult = [System.Windows.Forms.DialogResult]::Yes
        $pnlBottom.Controls.Add($btnAcceptAll)

        $btnCloseDlg = New-Object System.Windows.Forms.Button
        $btnCloseDlg.Text = if ($t -and $t.BtnClose) { $t.BtnClose } elseif ($isPl) { "Zamknij" } else { "Close" }
        $btnCloseDlg.Location = New-Object System.Drawing.Point(830, 9)
        $btnCloseDlg.Size = New-Object System.Drawing.Size(115, 36)
        $btnCloseDlg.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
        $btnCloseDlg.BackColor = [System.Drawing.Color]::White
        $btnCloseDlg.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnCloseDlg.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
        $btnCloseDlg.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnCloseDlg.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $pnlBottom.Controls.Add($btnCloseDlg)

        $split = New-Object System.Windows.Forms.SplitContainer
        $split.Dock = [System.Windows.Forms.DockStyle]::Fill
        $split.SplitterDistance = 310
        $split.FixedPanel = [System.Windows.Forms.FixedPanel]::Panel1
        $dlg.Controls.Add($split)
        $split.BringToFront()

        $lstDocs = New-Object System.Windows.Forms.ListBox
        $lstDocs.Dock = [System.Windows.Forms.DockStyle]::Fill
        $lstDocs.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
        $lstDocs.BackColor = [System.Drawing.Color]::White
        $lstDocs.IntegralHeight = $false
        $split.Panel1.Controls.Add($lstDocs)

        $rtb = New-Object System.Windows.Forms.RichTextBox
        $rtb.Dock = [System.Windows.Forms.DockStyle]::Fill
        $rtb.ReadOnly = $true
        $rtb.BackColor = [System.Drawing.Color]::White
        $rtb.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
        $rtb.Font = New-Object System.Drawing.Font("Consolas", 9.5)
        $rtb.DetectUrls = $true
        $rtb.WordWrap = $true
        $rtb.Add_LinkClicked({
            param($s, $e)
            if ($e.LinkText -and ($e.LinkText -match '^https?://')) {
                try { Start-Process -FilePath $e.LinkText } catch { $null = $_ }
            }
        })
        $split.Panel2.Controls.Add($rtb)

        # Build document entries
        $msSummaryFile = Join-Path $licFolder "Microsoft-License-Summary.txt"
        $msSummaryText = if (Test-Path -LiteralPath $msSummaryFile) {
            [System.IO.File]::ReadAllText($msSummaryFile, [System.Text.Encoding]::UTF8)
        } else {
            "Microsoft Software License Terms (MSLT) - https://www.microsoft.com/en-us/Useterms"
        }

        $7zLicFile = Join-Path $licFolder "7zip-License.txt"
        $7zLicText = if (Test-Path -LiteralPath $7zLicFile) {
            [System.IO.File]::ReadAllText($7zLicFile, [System.Text.Encoding]::UTF8)
        } else {
            "7-Zip GNU LGPL v2.1+ - https://www.7-zip.org/license.txt"
        }

        # Build dynamic catalog summary of all packages in active SharePoint edition
        $sbCat = New-Object System.Text.StringBuilder
        $null = $sbCat.AppendLine("================================================================================")
        if ($isPl) {
            $null = $sbCat.AppendLine("WYKAZ PAKIETOW I KOMPONENTOW W KATALOGU INSTALATORA ($($this.SpEditionTitle))")
        } else {
            $null = $sbCat.AppendLine("INSTALLER PACKAGE AND COMPONENT CATALOG ($($this.SpEditionTitle))")
        }
        $null = $sbCat.AppendLine("================================================================================")
        $null = $sbCat.AppendLine("")
        if ($this.AllCatalogItems) {
            foreach ($ci in $this.AllCatalogItems) {
                if (-not $ci) { continue }
                $cName = [string]$ci.displayName
                $cCat = [string]$ci.category
                $cFile = [string]$ci.downloadFileName
                $cUrl = [string]$ci.downloadUrl
                $licName = if ($ci.id -like "7zip*") {
                    "GNU LGPL v2.1+ / BSD 3-Clause (Igor Pavlov)"
                } elseif ($cCat -eq "sql_server") {
                    "Microsoft Software License Terms - SQL Server (/IACCEPTSQLSERVERLICENSETERMS)"
                } else {
                    "Microsoft Software License Terms (MSLT / EULA)"
                }
                $null = $sbCat.AppendLine("* $cName")
                if ($isPl) {
                    $null = $sbCat.AppendLine("  Plik     : $cFile  [$cCat]")
                    $null = $sbCat.AppendLine("  Licencja : $licName")
                    if ($cUrl) { $null = $sbCat.AppendLine("  Zrodlo   : $cUrl") }
                } else {
                    $null = $sbCat.AppendLine("  File     : $cFile  [$cCat]")
                    $null = $sbCat.AppendLine("  License  : $licName")
                    if ($cUrl) { $null = $sbCat.AppendLine("  Source   : $cUrl") }
                }
                $null = $sbCat.AppendLine("")
            }
        }

        # Build official Trial Keys summary
        $sbTrial = New-Object System.Text.StringBuilder
        $null = $sbTrial.AppendLine("================================================================================")
        if ($isPl) {
            $null = $sbTrial.AppendLine("OFICJALNE KLUCZE TRIAL (180 DNI) DLA MICROSOFT SHAREPOINT SERVER")
        } else {
            $null = $sbTrial.AppendLine("OFFICIAL 180-DAY TRIAL KEYS FOR MICROSOFT SHAREPOINT SERVER")
        }
        $null = $sbTrial.AppendLine("================================================================================")
        $null = $sbTrial.AppendLine("")
        if ($isPl) {
            $null = $sbTrial.AppendLine("Ponizsze klucze ewaluacyjne sa oficjalnie publikowane przez Microsoft Corporation")
            $null = $sbTrial.AppendLine("do 180-dniowych wdrozen testowych, ewaluacyjnych oraz laboratoryjnych:")
        } else {
            $null = $sbTrial.AppendLine("The evaluation keys below are officially published by Microsoft Corporation")
            $null = $sbTrial.AppendLine("for 180-day test, evaluation, and laboratory deployments:")
        }
        $null = $sbTrial.AppendLine("")
        if (Get-Command Get-SPEditionCatalog -ErrorAction SilentlyContinue) {
            foreach ($edObj in @(Get-SPEditionCatalog)) {
                $null = $sbTrial.AppendLine("--------------------------------------------------------------------------------")
                $null = $sbTrial.AppendLine("$($edObj.Title) [$($edObj.Code)]")
                $null = $sbTrial.AppendLine("--------------------------------------------------------------------------------")
                if ($edObj.RequiresProductKey -and $edObj.TrialKeys) {
                    foreach ($tk in $edObj.TrialKeys) {
                        $tkLbl = if ($isPl -and $tk.LabelPl) { $tk.LabelPl } elseif ($tk.LabelEn) { $tk.LabelEn } else { $tk.LabelPl }
                        $null = $sbTrial.AppendLine("  - $tkLbl")
                    }
                } else {
                    if ($isPl) {
                        $null = $sbTrial.AppendLine("  - Wersja SharePoint Foundation (bezplatna w ramach licencji Windows Server)")
                    } else {
                        $null = $sbTrial.AppendLine("  - SharePoint Foundation edition (included under Windows Server license)")
                    }
                }
                $null = $sbTrial.AppendLine("")
            }
        }

        $docEntries = New-Object System.Collections.Generic.List[object]
        $docEntries.Add([PSCustomObject]@{
            Title = if ($isPl) { "[1] Zbiorcze warunki licencji Microsoft (MSLT)" } else { "[1] Consolidated Microsoft License Terms (MSLT)" }
            Kind  = "Text"
            Data  = $msSummaryText
        })
        $docEntries.Add([PSCustomObject]@{
            Title = if ($isPl) { "[2] Licencja 7-Zip (GNU LGPL v2.1+ / BSD)" } else { "[2] 7-Zip License (GNU LGPL v2.1+ / BSD)" }
            Kind  = "Text"
            Data  = $7zLicText
        })
        $docEntries.Add([PSCustomObject]@{
            Title = if ($isPl) { "[3] Wykaz pakiet$([char]0x00F3)w i komponent$([char]0x00F3)w ($($this.SpEdition))" } else { "[3] Package & Component Catalog ($($this.SpEdition))" }
            Kind  = "Text"
            Data  = $sbCat.ToString()
        })
        $docEntries.Add([PSCustomObject]@{
            Title = if ($isPl) { "[4] Oficjalne klucze Trial SharePoint (180 dni)" } else { "[4] Official SharePoint Trial Keys (180-day)" }
            Kind  = "Text"
            Data  = $sbTrial.ToString()
        })

        # Discover any local extracted .rtf / *license*.txt / *eula*.txt files in unpacked directories
        $searchRoots = @($this.SpDir, $this.LocalSpDir, $this.UnpackedDir, $this.LocalUnpackedDir) | Where-Object { $_ -and (Test-Path -LiteralPath $_ -ErrorAction SilentlyContinue) } | Select-Object -Unique
        $seenFiles = @{}
        foreach ($sr in $searchRoots) {
            try {
                $foundLicFiles = @(Get-ChildItem -LiteralPath $sr -Include "*license*.rtf", "*eula*.rtf", "*license*.txt", "*eula*.txt", "License.txt" -Recurse -File -ErrorAction SilentlyContinue | Select-Object -First 15)
                foreach ($fl in $foundLicFiles) {
                    $keyFl = $fl.FullName.ToLower()
                    if (-not $seenFiles.ContainsKey($keyFl)) {
                        $seenFiles[$keyFl] = $true
                        $kindFl = if ($fl.Extension -ieq ".rtf") { "RtfFile" } else { "TextFile" }
                        $docEntries.Add([PSCustomObject]@{
                            Title = "[EULA] $($fl.Directory.Name)\$($fl.Name)"
                            Kind  = $kindFl
                            Data  = $fl.FullName
                        })
                    }
                }
            } catch { $null = $_ }
        }

        foreach ($de in $docEntries) {
            $null = $lstDocs.Items.Add($de.Title)
        }

        $lstDocs.Tag = @{ Entries = $docEntries; Rtb = $rtb }
        $lstDocs.Add_SelectedIndexChanged({
            param($s, $e)
            $meta = $s.Tag
            if (-not $meta) { return }
            $idx = $s.SelectedIndex
            $entries = $meta.Entries
            $box = $meta.Rtb
            if ($idx -ge 0 -and $idx -lt $entries.Count) {
                $item = $entries[$idx]
                try {
                    if ($item.Kind -eq "RtfFile" -and (Test-Path -LiteralPath $item.Data)) {
                        $box.LoadFile($item.Data, [System.Windows.Forms.RichTextBoxStreamType]::RichText)
                    } elseif ($item.Kind -eq "TextFile" -and (Test-Path -LiteralPath $item.Data)) {
                        $box.Clear()
                        $box.Text = [System.IO.File]::ReadAllText($item.Data, [System.Text.Encoding]::UTF8)
                    } else {
                        $box.Clear()
                        $box.Text = [string]$item.Data
                    }
                    $box.SelectionStart = 0
                    $box.ScrollToCaret()
                } catch {
                    $box.Clear()
                    $box.Text = [string]$item.Data
                }
            }
        })

        if ($lstDocs.Items.Count -gt 0) {
            $lstDocs.SelectedIndex = 0
        }

        $res = [System.Windows.Forms.DialogResult]::Cancel
        try {
            $res = if ($this.Form -and $this.Form.Visible) {
                $dlg.ShowDialog($this.Form)
            } else {
                $dlg.ShowDialog()
            }
        } finally {
            $dlg.Dispose()
        }

        if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
            if ($this.ChkAcceptEula) {
                $this.ChkAcceptEula.Checked = $true
            }
            $this.RefreshEulaControls()
            $this.SaveModeStateQuiet()
            $this.RefreshInstallReadiness()
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "EnsureLicenseOverrideAuthorized" -Value {
        $selModeNum = if ($this.RbComplete -and $this.RbComplete.Checked) {
            "1"
        } elseif ($this.RbStandalone -and $this.RbStandalone.Checked) {
            "2"
        } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
            "3"
        } else {
            ""
        }
        $authChk = Test-SPLicenseOverrideAuthorized `
            -OsCode $this.DetectedOsCode `
            -EditionCode $this.SpEdition `
            -ModeInput $selModeNum `
            -UiCulture $this.CurrentLanguage `
            -StateDir $this.StateDir `
            -RootPath $this.ParentDir
        if ($authChk.IsAuthorized) {
            return $true
        }
        $unlocked = Show-SPLicenseOverrideUnlockDialog `
            -Assessment $authChk.Assessment `
            -StateDir $this.StateDir `
            -RootPath $this.ParentDir `
            -CurrentAccount $this.CurrentAccount `
            -UiLanguage $this.CurrentLanguage `
            -LogFilePath $this.LogFilePath `
            -OwnerForm $this.Form
        if (-not $unlocked) {
            $isPl = ($this.CurrentLanguage -like "pl*")
            if ($this.LblTab1Warn) {
                $this.LblTab1Warn.Text = if ($isPl) {
                    "[!] Wybrany wariant ($($this.SpEdition) na $($this.DetectedOsCode)) pozostaje zablokowany (wymagane odkomentowanie linii w config\license-override.ini oraz has$([char]0x0142)o)."
                } else {
                    "[!] Selected variant ($($this.SpEdition) on $($this.DetectedOsCode)) remains locked (requires uncommenting config\license-override.ini and password)."
                }
                $this.LblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            }
            $this.RefreshOsCompatibilityStatus()
            $this.RelayoutSpLanguageTiles()
            $this.RefreshInstallReadiness()
            return $false
        }
        $isPlOk = ($this.CurrentLanguage -like "pl*")
        if ($this.LblTab1Warn) {
            $this.LblTab1Warn.Text = if ($isPlOk) {
                "[OK] Odblokowano wariant ($($this.SpEdition) na $($this.DetectedOsCode)) na w$([char]0x0142)asn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107)."
            } else {
                "[OK] Variant ($($this.SpEdition) on $($this.DetectedOsCode)) unlocked at operator's responsibility."
            }
            $this.LblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        }
        $this.RefreshOsCompatibilityStatus()
        $this.RelayoutSpLanguageTiles()
        $this.RefreshInstallReadiness()
        return $true
    }

    # Show modal dialog informing user about adding account to local Administrators and offering OK / Wyloguj
    $controller | Add-Member -MemberType ScriptMethod -Name "ShowAdminLogoffDialog" -Value {
        param(
            [string]$AccountName,
            [string]$AdminGroup,
            [bool]$AlreadyMember = $false
        )
        $t = $this.CurrentStrings

        $title = if ($t -and $t.DlgAdminLogoffTitle) { $t.DlgAdminLogoffTitle } else { "Administrator Privileges - Logoff Required" }

        $msgTemplate = if ($AlreadyMember) {
            if ($t -and $t.DlgAdminAlreadyMemberMsg) { $t.DlgAdminAlreadyMemberMsg } else { "Account '{0}' is already a member of local group '{1}'." }
        } else {
            if ($t -and $t.DlgAdminLogoffMsg) { $t.DlgAdminLogoffMsg } else { "Account '{0}' has been added to local Administrators group ('{1}')." }
        }
        $fullMsg = [string]::Format($msgTemplate, $AccountName, $AdminGroup)
        if ($this.SpShortTitle) {
            $fullMsg = ($fullMsg -replace 'SharePoint Foundation 2013', $this.SpShortTitle -replace 'SharePoint 2013', $this.SpShortTitle)
        }

        $btnOkText = "OK"
        $btnLogoffText = if ($t -and $t.BtnLogoff) { $t.BtnLogoff } else { "Log out" }

        if (-not [System.Environment]::UserInteractive) {
            $this.LastMessage = "[$title] $fullMsg"
            return "OK"
        }

        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = $title
        $dlg.ClientSize = New-Object System.Drawing.Size(620, 270)
        $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
        $dlg.MaximizeBox = $false
        $dlg.MinimizeBox = $false
        $dlg.ShowInTaskbar = $false
        $dlg.TopMost = $true
        $dlg.BackColor = [System.Drawing.Color]::White

        $iconBox = New-Object System.Windows.Forms.PictureBox
        $iconBox.Location = New-Object System.Drawing.Point(22, 24)
        $iconBox.Size = New-Object System.Drawing.Size(48, 48)
        try {
            $iconBox.Image = [System.Drawing.SystemIcons]::Information.ToBitmap()
        } catch { $null = $_ }
        $dlg.Controls.Add($iconBox)

        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Location = New-Object System.Drawing.Point(82, 20)
        $lbl.Size = New-Object System.Drawing.Size(515, 175)
        $lbl.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)
        $lbl.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
        $lbl.Text = $fullMsg
        $dlg.Controls.Add($lbl)

        $bottomPanel = New-Object System.Windows.Forms.Panel
        $bottomPanel.Dock = [System.Windows.Forms.DockStyle]::Bottom
        $bottomPanel.Height = 56
        $bottomPanel.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
        $dlg.Controls.Add($bottomPanel)

        $pBorder = New-Object System.Windows.Forms.Panel
        $pBorder.Dock = [System.Windows.Forms.DockStyle]::Top
        $pBorder.Height = 1
        $pBorder.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
        $bottomPanel.Controls.Add($pBorder)

        $btnOk = New-Object System.Windows.Forms.Button
        $btnOk.Text = $btnOkText
        $btnOk.Location = New-Object System.Drawing.Point(340, 10)
        $btnOk.Size = New-Object System.Drawing.Size(120, 36)
        $btnOk.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)
        $btnOk.BackColor = [System.Drawing.Color]::White
        $btnOk.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
        $btnOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnOk.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
        $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $btnOk.Cursor = [System.Windows.Forms.Cursors]::Hand
        $bottomPanel.Controls.Add($btnOk)

        $btnLogoff = New-Object System.Windows.Forms.Button
        $btnLogoff.Text = $btnLogoffText
        $btnLogoff.Location = New-Object System.Drawing.Point(475, 10)
        $btnLogoff.Size = New-Object System.Drawing.Size(125, 36)
        $btnLogoff.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.5, [System.Drawing.FontStyle]::Bold)
        $btnLogoff.BackColor = [System.Drawing.Color]::FromArgb(234, 88, 12)
        $btnLogoff.ForeColor = [System.Drawing.Color]::White
        $btnLogoff.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnLogoff.FlatAppearance.BorderSize = 0
        $btnLogoff.DialogResult = [System.Windows.Forms.DialogResult]::Yes
        $btnLogoff.Cursor = [System.Windows.Forms.Cursors]::Hand
        $bottomPanel.Controls.Add($btnLogoff)

        $dlg.AcceptButton = $btnLogoff
        $dlg.CancelButton = $btnOk

        $res = [System.Windows.Forms.DialogResult]::Cancel
        try {
            $res = if ($this.Form -and $this.Form.Visible) {
                $dlg.ShowDialog($this.Form)
            } else {
                $dlg.ShowDialog()
            }
        } finally {
            $dlg.Dispose()
        }

        if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
            return "Logoff"
        } else {
            return "OK"
        }
    }

    # Inspect an ISO/IMG file (UDF + WIM XML header) to detect OS version, Build (with SPBUILD/UBR), Language(s), and whether sources\sxs is direct or inside install.swm/install.wim

    $controller | Add-Member -MemberType ScriptMethod -Name "SyncSqlAliasAndFormatField" -Value {
        $rawSrv = if ($this.TxtSrv) { $this.TxtSrv.Text.Trim() } else { "localhost\SHAREPOINT" }
        if ([string]::IsNullOrWhiteSpace($rawSrv)) { $rawSrv = "localhost\SHAREPOINT" }

        $modeAlias = if ($this.RbComplete -and $this.RbComplete.Checked) {
            "sql-complete"
        } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
            "sql-single-server-farm"
        } else {
            ""
        }

        $aliasName = $modeAlias
        $targetSrv = $rawSrv

        if ($rawSrv -match '^(.*?)\s*\((.*?)\)$') {
            $parsedAlias = $matches[1].Trim()
            $targetSrv = $matches[2].Trim()
            if (-not $aliasName) { $aliasName = $parsedAlias }
        } else {
            # Check if the user entered the alias name itself (e.g. "sql-complete")
            $regVal = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name $rawSrv -ErrorAction SilentlyContinue).$rawSrv
            if (-not $regVal) {
                $regVal = (Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo" -Name $rawSrv -ErrorAction SilentlyContinue).$rawSrv
            }
            if ($regVal -and $regVal -match '^[^,]+,(.*)$') {
                if (-not $aliasName) { $aliasName = $rawSrv }
                $targetSrv = $matches[1].Trim()
            } elseif ($rawSrv -in @("sql-complete", "sql-single-server-farm")) {
                $targetSrv = "localhost\SHAREPOINT"
            }
        }

        if ($aliasName -and $targetSrv) {
            $aliasSyncKey = "$aliasName|$targetSrv"
            if ($this.LastSyncedSqlAliasKey -ne $aliasSyncKey) {
                $netLibPaths = @(
                    "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\SuperSocketNetLib",
                    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\SuperSocketNetLib"
                )
                foreach ($np in $netLibPaths) {
                    if (-not (Test-Path $np)) { New-Item -Path $np -Force -ErrorAction SilentlyContinue | Out-Null }
                    $currOrder = @((Get-ItemProperty -Path $np -Name "ProtocolOrder" -ErrorAction SilentlyContinue).ProtocolOrder | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                    if ($currOrder.Count -eq 0 -or ($currOrder -notcontains "tcp")) {
                        $newOrder = @($currOrder + @("tcp") | Select-Object -Unique)
                        Set-ItemProperty -Path $np -Name "ProtocolOrder" -Value $newOrder -Type MultiString -ErrorAction SilentlyContinue
                    }
                }

                $aliasPaths = @(
                    "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo",
                    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo"
                )
                foreach ($ap in $aliasPaths) {
                    if (-not (Test-Path $ap)) { New-Item -Path $ap -Force -ErrorAction SilentlyContinue | Out-Null }
                    Set-ItemProperty -Path $ap -Name $aliasName -Value "DBMSSOCN,$targetSrv" -Type String -ErrorAction SilentlyContinue
                }
                $this.LastSyncedSqlAliasKey = $aliasSyncKey
            }

            $formatted = "$aliasName ($targetSrv)"
            if ($this.TxtSrv -and $this.TxtSrv.Text -ne $formatted) {
                $this.TxtSrv.Text = $formatted
            }
        }

        return @{
            AliasName    = $aliasName
            TargetServer = $targetSrv
            Display      = if ($aliasName) { "$aliasName ($targetSrv)" } else { $targetSrv }
        }
    }

    # Update header badges & mode notice based on current language and mode
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshModeAndBadges" -Value {
        $t = $this.CurrentStrings
        if (-not $t) { return }

        $clientOsSet = @("WIN7SP1", "WIN81", "WIN10", "WIN11")
        $isClientWg = ((-not $this.IsDomainJoined) -and ($this.AutoDetectedOsCode -in $clientOsSet) -and ($this.DetectedOsCode -in $clientOsSet))
        $edSupportsStandalone = ($this.SpEdition -notin @("SPS2016", "SPS2019", "SPSSE"))
        $isDcHost = [bool]$this.IsDomainController
        $supportsStandaloneMode = ($edSupportsStandalone -and (-not $isDcHost))
        $supportsSingleServerMode = (-not $isClientWg)
        if ($this.PSObject.Methods["RefreshEulaControls"]) {
            $this.RefreshEulaControls()
        }

        if ($this.RbComplete)     { $this.RbComplete.Enabled     = [bool]$this.IsDomainJoined }
        if ($this.PbMode1)        { $this.PbMode1.Enabled        = [bool]$this.IsDomainJoined }
        if ($this.RbStandalone)   { $this.RbStandalone.Enabled   = [bool]$supportsStandaloneMode }
        if ($this.PbMode2)        { $this.PbMode2.Enabled        = [bool]$supportsStandaloneMode }
        if ($this.RbSingleServer) { $this.RbSingleServer.Enabled = [bool]$supportsSingleServerMode }
        if ($this.PbMode3)        { $this.PbMode3.Enabled        = [bool]$supportsSingleServerMode }

        if ($this.LblCompleteDesc) {
            if ($this.IsDomainJoined) {
                $this.LblCompleteDesc.Text = $t.LblCompleteDesc
                $this.LblCompleteDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            } else {
                $this.LblCompleteDesc.Text = if ($t.PSObject.Properties["LblCompleteNoDomain"] -and $t.LblCompleteNoDomain) { $t.LblCompleteNoDomain } else { "[Blocked: Machine is in WORKGROUP. Mode 1 (Complete) requires an Active Directory domain.]" }
                $this.LblCompleteDesc.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            }
        }
        if ($this.LblStandaloneDesc) {
            if (-not $edSupportsStandalone) {
                $edDisp = if ($this.SpShortTitle) { $this.SpShortTitle } else { $this.SpEdition }
                $fmtEd = if ($t.PSObject.Properties["LblStandaloneBlockedEditionFmt"] -and $t.LblStandaloneBlockedEditionFmt) { $t.LblStandaloneBlockedEditionFmt } else { "[Blocked: {0} does not support Stand-alone mode (MinRole architecture). Use Single-Server Farm or Complete.]" }
                $this.LblStandaloneDesc.Text = [string]::Format($fmtEd, $edDisp)
                $this.LblStandaloneDesc.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            } elseif ($isDcHost) {
                $this.LblStandaloneDesc.Text = if ($t.PSObject.Properties["LblStandaloneBlockedDc"] -and $t.LblStandaloneBlockedDc) { $t.LblStandaloneBlockedDc } else { "[Blocked: Server is an Active Directory Domain Controller (DC). Mode 2 (Stand-alone / LocalService) is not supported on a DC — use Mode 3 (Single-Server Farm) or Mode 1 (Complete).]" }
                $this.LblStandaloneDesc.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            } else {
                $this.LblStandaloneDesc.Text = $t.LblStandaloneDesc
                $this.LblStandaloneDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            }
        }
        if ($this.LblSingleDesc) {
            if (-not $supportsSingleServerMode) {
                $this.LblSingleDesc.Text = if ($t.PSObject.Properties["LblSingleBlockedClientWg"] -and $t.LblSingleBlockedClientWg) { $t.LblSingleBlockedClientWg } else { "[Blocked: Windows Client OS in WORKGROUP cannot be promoted to an AD Domain Controller. Use Mode 2 (Stand-alone) or join an AD domain.]" }
                $this.LblSingleDesc.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            } else {
                $this.LblSingleDesc.Text = $t.LblSingleDesc
                $this.LblSingleDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            }
        }

        if (-not $this.IsDomainJoined -and $this.RbComplete -and $this.RbComplete.Checked) {
            $this.RbComplete.Checked = $false
            if ($supportsSingleServerMode -and $this.RbSingleServer) { $this.RbSingleServer.Checked = $true }
            elseif ($supportsStandaloneMode -and $this.RbStandalone) { $this.RbStandalone.Checked = $true }
        }
        if ((-not $supportsStandaloneMode) -and $this.RbStandalone -and $this.RbStandalone.Checked) {
            $this.RbStandalone.Checked = $false
            if ($supportsSingleServerMode -and $this.RbSingleServer) { $this.RbSingleServer.Checked = $true }
            elseif ($this.IsDomainJoined -and $this.RbComplete) { $this.RbComplete.Checked = $true }
        }
        if ((-not $supportsSingleServerMode) -and $this.RbSingleServer -and $this.RbSingleServer.Checked) {
            $this.RbSingleServer.Checked = $false
            if ($supportsStandaloneMode -and $this.RbStandalone) { $this.RbStandalone.Checked = $true }
        }
        if ($this.PSObject.Methods["RefreshOsCompatibilityStatus"]) {
            $this.RefreshOsCompatibilityStatus()
        }

        $planAdUi = $this.GetPlannedAdDomainInfo()

        $langLabel = if ($this.CurrentLangObj) { "$($this.CurrentLangObj.nativeName) ($($this.CurrentLanguage))" } else { $this.CurrentLanguage }
        $modeLabel = $t.ModeNoneSelected

        $this.GrpFarm.Enabled = ($this.RbComplete.Checked -or $this.RbStandalone.Checked -or $this.RbSingleServer.Checked)
        $isPlNotice = ($this.CurrentLanguage -like "pl*")
        if ($this.RbComplete.Checked) {
            $this.TxtSrv.Enabled = $true
            if ($this.TxtSrv.Text -in @("localhost\SHAREPOINT", "sql-single-server-farm (localhost\SHAREPOINT)")) {
                $savedComp = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name "sql-complete" -ErrorAction SilentlyContinue)."sql-complete"
                $compTarget = if ($savedComp -and $savedComp -match '^[^,]+,(.*)$') { $matches[1].Trim() } else { "localhost\SHAREPOINT" }
                $this.TxtSrv.Text = "sql-complete ($compTarget)"
            }
            $null = $this.SyncSqlAliasAndFormatField()
            if ($this.BtnAccountsKerberos) {
                $this.BtnAccountsKerberos.Enabled = $true
                $this.BtnAccountsKerberos.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
                $this.BtnAccountsKerberos.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
            }
            $this.LblModeNotice.Text = if ($isPlNotice) {
                "Tryb 1: Pe$([char]0x0142)na farma (Complete) — domena AD: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), konto farmy: $($planAdUi.DefaultFarmAccount).`nKonfiguracj$([char]0x0119) kont us$([char]0x0142)ugowych SharePoint/SQL, hase$([char]0x0142), OU oraz uwierzytelniania NTLM / Kerberos zmienisz pod przyciskiem 'Konta SharePoint/SQL'."
            } else {
                "Mode 1: Complete Farm — AD domain: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), farm account: $($planAdUi.DefaultFarmAccount).`nConfigure SharePoint/SQL service accounts, passwords, AD OUs, and NTLM / Kerberos via 'SharePoint/SQL Accounts'."
            }
            $modeLabel = if ($t.ModeBadge1) { $t.ModeBadge1 } else { "[M1: FARM] Complete" }
        }
        elseif ($this.RbStandalone.Checked) {
            $this.TxtSrv.Text = "localhost\SHAREPOINT"
            $this.TxtSrv.Enabled = $false
            if ($this.BtnAccountsKerberos) {
                $this.BtnAccountsKerberos.Enabled = $true
                $this.BtnAccountsKerberos.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
                $this.BtnAccountsKerberos.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            }
            $this.LblModeNotice.Text = $t.ModeNoticeStandalone
            $modeLabel = if ($t.ModeBadge2) { $t.ModeBadge2 } else { "[M2: AUTO] Stand-alone" }
        }
        elseif ($this.RbSingleServer.Checked) {
            $curSrvTxt = if ($this.TxtSrv) { $this.TxtSrv.Text.Trim() } else { "" }
            if ([string]::IsNullOrWhiteSpace($curSrvTxt) -or $curSrvTxt -ieq "localhost\SHAREPOINT" -or $curSrvTxt -like "sql-complete*") {
                $this.TxtSrv.Text = "sql-single-server-farm (localhost\SHAREPOINT)"
            }
            $null = $this.SyncSqlAliasAndFormatField()
            $this.TxtSrv.Enabled = $true
            if ($this.BtnAccountsKerberos) {
                $this.BtnAccountsKerberos.Enabled = $true
                $this.BtnAccountsKerberos.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
                $this.BtnAccountsKerberos.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
            }
            if (-not $this.IsDomainJoined) {
                $this.LblModeNotice.Text = if ($isPlNotice) {
                    "Tryb 3: Farma pojedynczego serwera (Single-Server Farm) — planowana domena AD: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), konto farmy: $($planAdUi.DefaultFarmAccount).`nNazw$([char]0x0119) domeny, OU, wszystkie konta (sp-farm, sp-search, sp-crawl, SQL), has$([char]0x0142)a i Kerberos skonfigurujesz w 'Konta SharePoint/SQL'."
                } else {
                    "Mode 3: Single-Server Farm — planned AD domain: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), farm account: $($planAdUi.DefaultFarmAccount).`nConfigure AD domain, OUs, all service accounts (sp-farm, sp-search, sp-crawl, SQL), passwords & Kerberos in 'SharePoint/SQL Accounts'."
                }
            } else {
                $this.LblModeNotice.Text = if ($isPlNotice) {
                    "Tryb 3: Farma pojedynczego serwera (Single-Server Farm) — domena AD: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), konto farmy: $($planAdUi.DefaultFarmAccount).`nKonta us$([char]0x0142)ugowe SharePoint/SQL, has$([char]0x0142)a, OU oraz uwierzytelnianie NTLM / Kerberos skonfigurujesz w 'Konta SharePoint/SQL'."
                } else {
                    "Mode 3: Single-Server Farm — AD domain: $($planAdUi.DomainFqdn) ($($planAdUi.DomainNetBios)), farm account: $($planAdUi.DefaultFarmAccount).`nConfigure SharePoint/SQL service accounts, passwords, OUs & NTLM / Kerberos in 'SharePoint/SQL Accounts'."
                }
            }
            $modeLabel = if ($t.ModeBadge3) { $t.ModeBadge3 } else { "[M3: 1-SRV] Single-Server Farm" }
        }
        else {
            $this.LblModeNotice.Text = $t.ModeNoticeIdle
        }

        $curModeNum = if ($this.RbStandalone -and $this.RbStandalone.Checked) { "2" }
                      elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) { "3" }
                      else { "1" }
        $this.CurrentModeNumber = $curModeNum
        $this.CurrentMode = switch ($curModeNum) {
            "1" { "complete" }
            "2" { "stand-alone" }
            default { "single-server-farm" }
        }

        $dcRoleTag = if ($this.IsDomainController) { " [DC]" } else { "" }
        $domBadge = if ($this.IsDomainJoined -and $this.DetectedDomainFqdn) {
            "AD: $($this.DetectedDomainFqdn) ($($this.DetectedDomainNetBios))$dcRoleTag"
        } else {
            "AD: WORKGROUP"
        }
        $this.BadgesLabel.Text = ([string]::Format($t.HeaderBadges, $this.OsCaption, $langLabel, $modeLabel)) + "   |   " + $domBadge
        $this.RefreshSqlKeyControls()
        if ($this.GrpFarm) { $this.GrpFarm.Refresh() }
        if ($this.BadgesLabel) { $this.BadgesLabel.Refresh() }
    }

    # Ensure SQL alias is registered in 64-bit and 32-bit ConnectTo registry keys and launch cliconfg.exe
    $controller | Add-Member -MemberType ScriptMethod -Name "OpenCliconfg" -Value {
        $t = $this.CurrentStrings
        $this.LastSyncedSqlAliasKey = ""
        $syncInfo = $this.SyncSqlAliasAndFormatField()
        $aliasName = $syncInfo.AliasName

        $cliExe = Join-Path $env:windir "System32\cliconfg.exe"
        if (-not (Test-Path $cliExe)) { $cliExe = "cliconfg.exe" }
        try {
            $proc = Start-Process -FilePath $cliExe -PassThru -ErrorAction Stop
            while ($proc -and -not $proc.HasExited) {
                $this.DoEvents()
                Start-Sleep -Milliseconds 150
            }
            if ($aliasName) {
                $updatedVal = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name $aliasName -ErrorAction SilentlyContinue).$aliasName
                if (-not $updatedVal) {
                    $updatedVal = (Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo" -Name $aliasName -ErrorAction SilentlyContinue).$aliasName
                }
                if ($updatedVal -and $updatedVal -match '^[^,]+,(.*)$') {
                    $newTarget = $matches[1].Trim()
                    $this.TxtSrv.Text = "$aliasName ($newTarget)"
                    $this.LastSyncedSqlAliasKey = ""
                    $null = $this.SyncSqlAliasAndFormatField()
                    if ($this.LblSqlTestStatus) {
                        $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
                        $this.LblSqlTestStatus.Text = [string]::Format($t.CliconfgUpdatedAliasFmt, $aliasName, $newTarget)
                    }
                }
            }
        } catch {
            $this.ShowMessage(
                [string]::Format($t.CliconfgLaunchErrorFmt, $_.Exception.Message),
                "cliconfg.exe",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    }

    # Test communication & permissions with the configured SQL Server database instance (opens dedicated graphical window from scripts/Test-SPDatabaseConnection.ps1)
    $controller | Add-Member -MemberType ScriptMethod -Name "TestDatabaseCommunication" -Value {
        $t = $this.CurrentStrings
        $syncInfo = $this.SyncSqlAliasAndFormatField()
        $aliasName = $syncInfo.AliasName
        $targetSrv = $syncInfo.TargetServer

        if ($this.LblSqlTestStatus) {
            $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
            $this.LblSqlTestStatus.Text = [string]::Format($t.TestingDbCommFmt, $syncInfo.Display)
        }
        $this.DoEvents()

        $modeNum = if ($this.RbComplete -and $this.RbComplete.Checked) {
            "1"
        } elseif ($this.RbStandalone -and $this.RbStandalone.Checked) {
            "2"
        } else {
            "3"
        }

        $setupAcc = if (-not [string]::IsNullOrWhiteSpace($this.CurrentAccount)) {
            $this.CurrentAccount
        } else {
            try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" }
        }
        $planProbe = if ($modeNum -ne "2") { $this.GetPlannedAdDomainInfo() } else { $null }
        $farmUser = if ($planProbe) { [string]$planProbe.DefaultFarmAccount } else { "" }
        $farmPass = if ($planProbe) { [string]$planProbe.DefaultPassword } else { "" }

        $sqlTestScript = Join-Path $this.ParentDir "scripts\Test-SPDatabaseConnection.ps1"
        if (-not (Test-Path -LiteralPath $sqlTestScript) -and $PSScriptRoot) {
            $sqlTestScript = Join-Path (Split-Path -Parent $PSScriptRoot) "Test-SPDatabaseConnection.ps1"
        }

        if (Test-Path -LiteralPath $sqlTestScript) {
            . $sqlTestScript
            $probeRes = Show-SPDatabaseTestDialog `
                -TargetServer $targetSrv `
                -AliasName $aliasName `
                -ModeNumber $modeNum `
                -EditionCode $this.SpEdition `
                -SetupAccount $setupAcc `
                -FarmAccount $farmUser `
                -FarmPassword $farmPass `
                -Language $this.CurrentLanguage `
                -OwnerForm $this.Form

            if ($probeRes) {
                if ($probeRes.PSObject.Properties['SelectedLanguage'] -and $probeRes.SelectedLanguage -and $probeRes.SelectedLanguage -ine $this.CurrentLanguage) {
                    $this.SetLanguage($probeRes.SelectedLanguage)
                }
                $statusMsg = if ($probeRes.PSObject.Properties['SummaryText'] -and $probeRes.SummaryText) {
                    $probeRes.SummaryText
                } else {
                    $probeRes.SummaryTextEn
                }
                $this.LastMessage = $statusMsg
                if ($this.LblSqlTestStatus) {
                    $this.LblSqlTestStatus.Text = $statusMsg
                    if ($probeRes.OverallStatus -eq "OK") {
                        $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    } elseif ($probeRes.OverallStatus -eq "WARN_LOCAL_NOT_INSTALLED_YET") {
                        $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
                    } elseif ($probeRes.OverallStatus -like "WARN*") {
                        $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
                    } else {
                        $this.LblSqlTestStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                    }
                }
            }
            return $probeRes
        }
    }

    # Refresh 7-Zip and SxS status in Tab 2

    $controller | Add-Member -MemberType ScriptMethod -Name "SaveSpLanguagesState" -Value {
        try {
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
            $null = $this.SelectedSpLanguages.Remove($baseKey)
            $sortedKeys = @($this.SelectedSpLanguages.Keys | Sort-Object)
            if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                $null = Save-SPInstallerSettings -StateDir $this.StateDir -Updates @{
                    BaseSpLanguage      = $this.BaseSpLanguage
                    SelectedSpLanguages = $sortedKeys
                }
            } else {
                if ($this.BaseSpLangStateFile -and $this.BaseSpLanguage) {
                    $this.BaseSpLanguage | Out-File -FilePath $this.BaseSpLangStateFile -Encoding UTF8 -Force
                }
                $sortedKeys | Out-File -FilePath $this.SpLangsStateFile -Encoding UTF8 -Force
            }
        } catch { $null = $_ }
    }

    # Return supported cultures and base cultures for the currently active SharePoint edition
    $controller | Add-Member -MemberType ScriptMethod -Name "GetActiveEditionLanguageSupport" -Value {
        $edCode = if ($this.SpEdition) { [string]$this.SpEdition } else { "SPF2013" }
        if (Get-Command Get-SPEditionSupportedCultures -ErrorAction SilentlyContinue) {
            return (Get-SPEditionSupportedCultures -EditionCode $edCode)
        }
        $supMap = @{}
        foreach ($lo in $this.GridOrderedLangs) { $supMap[([string]$lo.culture).ToLower()] = $true }
        return [PSCustomObject]@{
            EditionCode             = $edCode
            SupportedCultures       = @($this.GridOrderedLangs | ForEach-Object { [string]$_.culture })
            SupportedCultureMap     = $supMap
            SupportedBaseCultures   = @($this.GridOrderedLangs | ForEach-Object { [string]$_.culture })
            SupportedBaseCultureMap = $supMap
        }
    }

    # Prune any selected or base languages that are not supported by the active SharePoint edition
    $controller | Add-Member -MemberType ScriptMethod -Name "PruneUnsupportedSpLanguages" -Value {
        $langSup = $this.GetActiveEditionLanguageSupport()
        $supMap = $langSup.SupportedCultureMap
        $supBaseMap = $langSup.SupportedBaseCultureMap
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        $changed = $false
        if (-not $supBaseMap.ContainsKey($baseKey)) {
            $this.BaseSpLanguage = "en-US"
            $baseKey = "en-us"
            $null = $this.SelectedSpLanguages.Remove("en-us")
            $changed = $true
        }
        foreach ($k in @($this.SelectedSpLanguages.Keys)) {
            if (-not $supMap.ContainsKey($k.ToLower())) {
                $null = $this.SelectedSpLanguages.Remove($k)
                $changed = $true
            }
        }
        if ($changed) {
            $this.SaveSpLanguagesState()
        }
    }

    # Refresh all SharePoint language flag tiles (Base selector at Slot 0, Selected vs Unselected for Language Packs)
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshSpLanguageTiles" -Value {
        if (-not $this.LangTileControls -or -not $this.LangTileBitmaps) { return }
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        foreach ($k in $this.LangTileControls.Keys) {
            $pb = $this.LangTileControls[$k]
            $bmps = $this.LangTileBitmaps[$k]
            if ($pb -and $bmps) {
                $targetBmp = if ($k -eq $baseKey -and $bmps.Base) {
                    $bmps.Base
                } elseif ($this.SelectedSpLanguages.ContainsKey($k)) {
                    $bmps.Selected
                } else {
                    $bmps.Unselected
                }
                if (-not [object]::ReferenceEquals($pb.Image, $targetBmp)) {
                    $pb.Image = $targetBmp
                }
            }
        }
    }

    # Refresh only a single flag tile bitmap immediately (used on flag click for < 1 ms visual response)
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshSingleSpLanguageTile" -Value {
        param([string]$CultureKey)
        if ([string]::IsNullOrWhiteSpace($CultureKey) -or -not $this.LangTileControls -or -not $this.LangTileBitmaps) { return }
        $k = $CultureKey.ToLower()
        $pb = $this.LangTileControls[$k]
        $bmps = $this.LangTileBitmaps[$k]
        if ($pb -and $bmps) {
            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
            $targetBmp = if ($k -eq $baseKey -and $bmps.Base) {
                $bmps.Base
            } elseif ($this.SelectedSpLanguages.ContainsKey($k)) {
                $bmps.Selected
            } else {
                $bmps.Unselected
            }
            if (-not [object]::ReferenceEquals($pb.Image, $targetBmp)) {
                $pb.Image = $targetBmp
                $pb.Update()
            }
        }
    }

    # Update tooltips on all flag tiles (Slot 0 explains Base SharePoint installer dropdown; remaining slots show Language Pack)
    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateSpLanguageTooltips" -Value {
        if (-not $this.LangToolTip -or -not $this.GridOrderedLangs -or -not $this.LangTileControls) { return }
        $isPl = ($this.CurrentLanguage -like "pl*")
        $isEn = ($this.CurrentLanguage -like "en*")
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        foreach ($lo in $this.GridOrderedLangs) {
            $cult = [string]$lo.culture
            $cultKey = $cult.ToLower()
            if ($this.LangTileControls.ContainsKey($cultKey)) {
                $ctl = $this.LangTileControls[$cultKey]
                $langName = if ($isPl -and $lo.namePl) {
                    $lo.namePl.ToLower()
                } elseif ($isEn -and $lo.nameEn) {
                    $lo.nameEn.ToLower()
                } elseif ($lo.nativeName) {
                    $lo.nativeName.ToLower()
                } elseif ($lo.nameEn) {
                    $lo.nameEn.ToLower()
                } else {
                    $cult
                }
                $tipTxt = if ($cultKey -eq $baseKey) {
                    $baseExtra = if (Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue) { Get-SPFieldTooltipText -Key "SpLangBaseTile" -Language $this.CurrentLanguage } else { "" }
                    if ($baseExtra) { "$cult ($langName)`r`n`r`n$baseExtra" } else { "Base SharePoint Installer: $cult ($langName) [Click to select base language]" }
                } else {
                    $lpExtra = if (Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue) { Get-SPFieldTooltipText -Key "SpLangExtraTile" -Language $this.CurrentLanguage } else { "" }
                    if ($lpExtra) { "$cult ($langName)`r`n`r`n$lpExtra" } else { "$cult ($langName)" }
                }
                $prevTip = if ($this.TileTooltipCache -and $this.TileTooltipCache.ContainsKey($cultKey)) { [string]$this.TileTooltipCache[$cultKey] } else { "" }
                if ($prevTip -cne $tipTxt) {
                    $this.LangToolTip.SetToolTip($ctl, $tipTxt)
                    if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) {
                        Register-SPToolTipReArm -ToolTip $this.LangToolTip -Control $ctl
                    }
                    if ($this.TileTooltipCache) { $this.TileTooltipCache[$cultKey] = $tipTxt }
                }
            }
        }
    }

    # Dynamically reflow supported 3:2 flag tiles for the active SharePoint edition across the full width of GrpSpLangs
    $controller | Add-Member -MemberType ScriptMethod -Name "RelayoutSpLanguageTiles" -Value {
        if (-not $this.GrpSpLangs -or -not $this.GridOrderedLangs -or -not $this.LangTileControls) { return }
        $tileW = 58
        $tileH = 39
        $minGapX = 5
        $gapY = 5
        $startX = 14
        $startY = 20

        $baseTabClientW = if ($this.TabControl -and $this.TabControl.DisplayRectangle.Width -gt 400) {
            $this.TabControl.DisplayRectangle.Width
        } elseif ($this.TabMode -and $this.TabMode.ClientSize.Width -gt 400) {
            $this.TabMode.ClientSize.Width
        } elseif ($this.Form -and $this.Form.ClientSize.Width -gt 400) {
            $this.Form.ClientSize.Width - 28
        } else {
            1202
        }
        $modeClientW = $baseTabClientW
        if ($this.TabMode -and $this.TabMode.Visible -and $this.TabMode.ClientSize.Width -gt 400 -and $this.TabMode.ClientSize.Width -lt $modeClientW) {
            $modeClientW = $this.TabMode.ClientSize.Width
        }
        $grpW = [math]::Max(640, $modeClientW - 32)

        $langSup = $this.GetActiveEditionLanguageSupport()
        $supMap = $langSup.SupportedCultureMap
        $supBaseMap = $langSup.SupportedBaseCultureMap

        $this.TabMode.SuspendLayout()
        $this.GrpSpLangs.SuspendLayout()
        try {
            if ($this.GrpSys) {
                $this.GrpSys.Width = $grpW
                $lblLangX = $grpW - 310
                if ($this.CmbLang) {
                    $cmbX = [math]::Max(520, $grpW - $this.CmbLang.Width - 16)
                    $this.CmbLang.Location = New-Object System.Drawing.Point($cmbX, 18)
                    if ($this.LblLangPick) {
                        $lblLangW = [System.Windows.Forms.TextRenderer]::MeasureText($this.LblLangPick.Text, $this.LblLangPick.Font).Width + 8
                        $lblLangX = [math]::Max(380, $cmbX - $lblLangW - 6)
                        $this.LblLangPick.Location = New-Object System.Drawing.Point($lblLangX, 22)
                    } else {
                        $lblLangX = $cmbX - 10
                    }
                }
                if ($this.LblOsCompatBanner) {
                    $this.LblOsCompatBanner.Location = New-Object System.Drawing.Point(16, 15)
                    $this.LblOsCompatBanner.Height = 36
                    if ($this.BtnUnlockVariantSys -and $this.BtnUnlockVariantSys.Visible) {
                        $unlW = $this.BtnUnlockVariantSys.Width
                        $unlX = [math]::Max(310, $lblLangX - $unlW - 12)
                        $this.BtnUnlockVariantSys.Location = New-Object System.Drawing.Point($unlX, 17)
                        $this.LblOsCompatBanner.Width = [math]::Max(280, $unlX - 24)
                    } else {
                        $this.LblOsCompatBanner.Width = [math]::Max(340, $lblLangX - 24)
                    }
                }
            }
            $this.GrpSpLangs.Width = $grpW
            if ($this.GrpSys) {
                $this.GrpSpLangs.Location = New-Object System.Drawing.Point(16, ($this.GrpSys.Bottom + 6))
            }
            if ($this.GrpArch) {
                $this.GrpArch.Width = $grpW
                $descW = [math]::Max(400, $grpW - 60)
                if ($this.LblCompleteDesc) { $this.LblCompleteDesc.Width = $descW }
                if ($this.LblStandaloneDesc) { $this.LblStandaloneDesc.Width = $descW }
                if ($this.LblSingleDesc) { $this.LblSingleDesc.Width = $descW }
            }
            if ($this.GrpFarm) {
                $this.GrpFarm.Width = $grpW
                $btnResetX  = [math]::Max(760, $grpW - 122)
                $btnOpenX   = $btnResetX - 102
                $btnBrowseX = $btnOpenX - 118
                $locTxtW    = [math]::Max(280, $btnBrowseX - 243)
                if ($this.TxtInstallLoc)       { $this.TxtInstallLoc.Width = $locTxtW }
                if ($this.BtnBrowseInstallLoc) { $this.BtnBrowseInstallLoc.Location = New-Object System.Drawing.Point($btnBrowseX, 18) }
                if ($this.BtnOpenInstallLoc)   { $this.BtnOpenInstallLoc.Location   = New-Object System.Drawing.Point($btnOpenX, 18) }
                if ($this.BtnResetInstallLoc)  { $this.BtnResetInstallLoc.Location  = New-Object System.Drawing.Point($btnResetX, 18) }
                if ($this.TxtDataLoc)          { $this.TxtDataLoc.Width = $locTxtW }
                if ($this.BtnBrowseDataLoc)    { $this.BtnBrowseDataLoc.Location = New-Object System.Drawing.Point($btnBrowseX, 46) }
                if ($this.BtnOpenDataLoc)      { $this.BtnOpenDataLoc.Location   = New-Object System.Drawing.Point($btnOpenX, 46) }
                if ($this.BtnResetDataLoc)     { $this.BtnResetDataLoc.Location  = New-Object System.Drawing.Point($btnResetX, 46) }
                if ($this.PnlLocationsSep)     { $this.PnlLocationsSep.Width = [math]::Max(400, $grpW - 38) }
                $rightW = [math]::Max(300, $grpW - 595)
                if ($this.LblSqlTestStatus) {
                    $this.LblSqlTestStatus.Width = [math]::Max(300, $grpW - 265)
                }
                if ($this.LblModeNotice) {
                    $this.LblModeNotice.Width = [math]::Max(400, $grpW - 38)
                }
            }

            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
            if (-not $supBaseMap.ContainsKey($baseKey)) {
                $this.BaseSpLanguage = "en-US"
                $baseKey = "en-us"
            }

            $displayOrderedLangs = @()
            foreach ($lo in $this.GridOrderedLangs) {
                $ck = ([string]$lo.culture).ToLower()
                if ($ck -eq $baseKey -and $supMap.ContainsKey($ck)) {
                    $displayOrderedLangs += $lo
                    break
                }
            }
            foreach ($lo in $this.GridOrderedLangs) {
                $ck = ([string]$lo.culture).ToLower()
                if ($ck -ne $baseKey) {
                    if ($supMap.ContainsKey($ck)) {
                        $displayOrderedLangs += $lo
                    } elseif ($this.LangTileControls.ContainsKey($ck)) {
                        $this.LangTileControls[$ck].Visible = $false
                    }
                }
            }

            $innerW = [math]::Max(150, $grpW - ($startX * 2))
            $count = $displayOrderedLangs.Count
            $cols = [math]::Max(1, [int][math]::Floor(($innerW + $minGapX) / ($tileW + $minGapX)))
            if ($cols -gt $count) { $cols = $count }

            $stepX = if ($cols -gt 1) {
                ($innerW - $tileW) / [double]($cols - 1)
            } else {
                [double]($tileW + $minGapX)
            }

            for ($idx = 0; $idx -lt $count; $idx++) {
                $lo = $displayOrderedLangs[$idx]
                $cultKey = ([string]$lo.culture).ToLower()
                if ($this.LangTileControls.ContainsKey($cultKey)) {
                    $ctl = $this.LangTileControls[$cultKey]
                    $ctl.Visible = $true
                    $colIdx = $idx % $cols
                    $rowIdx = [int][math]::Floor($idx / $cols)
                    $tx = $startX + [int][math]::Round($colIdx * $stepX)
                    $ty = $startY + ($rowIdx * ($tileH + $gapY))
                    $ctl.Location = New-Object System.Drawing.Point($tx, $ty)
                }
            }

            if ($this.CurrentStrings) {
                $baseGrpTitle = if ($this.CurrentStrings.PSObject.Properties["GrpSpLangs"] -and $this.CurrentStrings.GrpSpLangs) {
                    $this.CurrentStrings.GrpSpLangs
                } else {
                    "SharePoint Languages to Download and Install (click flag to toggle)"
                }
                $this.GrpSpLangs.Text = "$baseGrpTitle [$count]"
            }

            $rows = [math]::Max(1, [int][math]::Ceiling($count / [double]$cols))
            $newGrpH = $startY + ($rows * ($tileH + $gapY)) + 6
            $this.GrpSpLangs.Height = $newGrpH

            if ($this.GrpArch) {
                $this.GrpArch.Location = New-Object System.Drawing.Point(16, ($this.GrpSpLangs.Bottom + 6))
            }
            if ($this.GrpFarm -and $this.GrpArch) {
                $this.GrpFarm.Location = New-Object System.Drawing.Point(16, ($this.GrpArch.Bottom + 6))
            }
            if ($this.GrpFarm) {
                $eulaY = $this.GrpFarm.Bottom + 5
                if ($this.ChkAcceptEula) {
                    $this.ChkAcceptEula.Location = New-Object System.Drawing.Point(18, ($eulaY + 3))
                }
                $chkEulaRight = if ($this.ChkAcceptEula) {
                    18 + [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkAcceptEula.Text, $this.ChkAcceptEula.Font).Width + 26
                } else {
                    565
                }
                $btnEulaX = [math]::Max(520, $chkEulaRight)
                if ($this.BtnViewEula) {
                    $this.BtnViewEula.Location = New-Object System.Drawing.Point($btnEulaX, $eulaY)
                }
                if ($this.LblEulaStatus) {
                    $this.LblEulaStatus.Location = New-Object System.Drawing.Point(($btnEulaX + 228), ($eulaY + 5))
                }

                $btnY = $eulaY + 31
                if ($this.BtnSaveModeAndNext) {
                    $this.BtnSaveModeAndNext.Location = New-Object System.Drawing.Point(16, $btnY)
                }
                $nextBtnX = 370
                if ($this.BtnGrantLocalAdmin) {
                    $this.BtnGrantLocalAdmin.Location = New-Object System.Drawing.Point($nextBtnX, $btnY)
                    if ($this.BtnGrantLocalAdmin.Visible) {
                        $nextBtnX += ($this.BtnGrantLocalAdmin.Width + 14)
                    }
                }
                if ($this.BtnUnlockVariantMode) {
                    $this.BtnUnlockVariantMode.Location = New-Object System.Drawing.Point($nextBtnX, $btnY)
                    if ($this.BtnUnlockVariantMode.Visible) {
                        $nextBtnX += ($this.BtnUnlockVariantMode.Width + 14)
                    }
                }
                if ($this.LblTab1Warn) {
                    $this.LblTab1Warn.Location = New-Object System.Drawing.Point($nextBtnX, ($btnY + 8))
                }
            }
        } finally {
            $this.GrpSpLangs.ResumeLayout($false)
            $this.TabMode.ResumeLayout($true)
        }

        if ($this.TabSxs) {
            $sxsClientW = $baseTabClientW
            if ($this.TabSxs.Visible -and $this.TabSxs.ClientSize.Width -gt 400 -and $this.TabSxs.ClientSize.Width -lt $sxsClientW) {
                $sxsClientW = $this.TabSxs.ClientSize.Width
            }
            $sxsGrpW = [math]::Max(640, $sxsClientW - 32)
            $this.TabSxs.SuspendLayout()
            try {
                if ($this.PnlSxsNotice) {
                    $this.PnlSxsNotice.Width = $sxsGrpW
                    if ($this.LblSxsNotice1) { $this.LblSxsNotice1.Width = [math]::Max(400, $sxsGrpW - 28) }
                    if ($this.LblSxsNotice2) { $this.LblSxsNotice2.Width = [math]::Max(400, $sxsGrpW - 28) }
                }
                if ($this.Grp7z) {
                    $this.Grp7z.Width = $sxsGrpW
                    $btn7zX = [math]::Max(680, $sxsGrpW - 256)
                    if ($this.BtnPrepare7z) { $this.BtnPrepare7z.Location = New-Object System.Drawing.Point($btn7zX, 26) }
                    if ($this.Lbl7zStatus) { $this.Lbl7zStatus.Width = [math]::Max(400, $btn7zX - 28) }
                }
                $txtW = [math]::Max(420, $sxsGrpW - 316)
                $browseX = 180 + $txtW + 10
                $detW = [math]::Max(400, $sxsGrpW - 470)
                if ($this.GrpIso) {
                    $this.GrpIso.Width = $sxsGrpW
                    if ($this.LblIsoNotice) { $this.LblIsoNotice.Width = [math]::Max(500, $sxsGrpW - 32) }
                    if ($this.TxtIsoPath) { $this.TxtIsoPath.Width = $txtW }
                    if ($this.BtnBrowseIso) { $this.BtnBrowseIso.Location = New-Object System.Drawing.Point($browseX, 47) }
                    if ($this.LblIsoDetectedInfo) { $this.LblIsoDetectedInfo.Width = $detW }
                }
                if ($this.GrpManual) {
                    $this.GrpManual.Width = $sxsGrpW
                    if ($this.TxtManualPath) { $this.TxtManualPath.Width = $txtW }
                    if ($this.BtnBrowseManual) { $this.BtnBrowseManual.Location = New-Object System.Drawing.Point($browseX, 24) }
                    if ($this.LblManualDetectedInfo) { $this.LblManualDetectedInfo.Width = $detW }
                }
                if ($this.GrpSxsStatus) {
                    $this.GrpSxsStatus.Width = $sxsGrpW
                    $colSxsW = [math]::Max(280, [int][math]::Floor(($sxsGrpW - 60) / 3.0))
                    if ($this.LblStatus2012) {
                        $this.LblStatus2012.Location = New-Object System.Drawing.Point(20, 20)
                        $this.LblStatus2012.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatus2016) {
                        $this.LblStatus2016.Location = New-Object System.Drawing.Point((20 + $colSxsW + 10), 20)
                        $this.LblStatus2016.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatus2019) {
                        $this.LblStatus2019.Location = New-Object System.Drawing.Point((20 + ($colSxsW + 10) * 2), 20)
                        $this.LblStatus2019.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatus2022) {
                        $this.LblStatus2022.Location = New-Object System.Drawing.Point(20, 62)
                        $this.LblStatus2022.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatus2025) {
                        $this.LblStatus2025.Location = New-Object System.Drawing.Point((20 + $colSxsW + 10), 62)
                        $this.LblStatus2025.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatusWin7) {
                        $this.LblStatusWin7.Location = New-Object System.Drawing.Point((20 + ($colSxsW + 10) * 2), 62)
                        $this.LblStatusWin7.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatusWin81) {
                        $this.LblStatusWin81.Location = New-Object System.Drawing.Point(20, 104)
                        $this.LblStatusWin81.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatusWin10) {
                        $this.LblStatusWin10.Location = New-Object System.Drawing.Point((20 + $colSxsW + 10), 104)
                        $this.LblStatusWin10.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                    if ($this.LblStatusWin11) {
                        $this.LblStatusWin11.Location = New-Object System.Drawing.Point((20 + ($colSxsW + 10) * 2), 104)
                        $this.LblStatusWin11.Size = New-Object System.Drawing.Size($colSxsW, 38)
                    }
                }
            } finally {
                $this.TabSxs.ResumeLayout($true)
            }
        }
        if ($this.PnlDlFilter) {
            $this.RefreshNetworkShareStatus($false)
        }
    }

    # Refresh OS & SharePoint edition compatibility banner in TabMode (GrpSys) and license-override unlock buttons
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshOsCompatibilityStatus" -Value {
        if (-not $this.LblOsCompatBanner) { return }
        if (-not (Get-Command Test-SPOsEditionCompatibility -ErrorAction SilentlyContinue)) { return }

        $edCode = if ($this.SpEdition) { [string]$this.SpEdition } else { "SPF2013" }
        $hostOs = if ($this.DetectedOsCode) { [string]$this.DetectedOsCode } else { "WS2016" }
        $uiCult = if ($this.CurrentLanguage) { [string]$this.CurrentLanguage } else { "en-US" }
        $isPl = ($uiCult -like "pl*")
        $selModeNum = if ($this.RbComplete -and $this.RbComplete.Checked) {
            "1"
        } elseif ($this.RbStandalone -and $this.RbStandalone.Checked) {
            "2"
        } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
            "3"
        } else {
            ""
        }

        $hostCompat = Test-SPOsEditionCompatibility -OsCode $hostOs -EditionCode $edCode -UiCulture $uiCult
        $reasonTxt = if ($hostCompat.PSObject.Properties["Reason"] -and -not [string]::IsNullOrWhiteSpace($hostCompat.Reason)) {
            [string]$hostCompat.Reason
        } elseif ($hostCompat.PSObject.Properties["StatusText"] -and -not [string]::IsNullOrWhiteSpace($hostCompat.StatusText)) {
            [string]$hostCompat.StatusText
        } else {
            ""
        }

        $licAuth = if ($hostCompat.IsSupported -and (Get-Command Test-SPLicenseOverrideAuthorized -ErrorAction SilentlyContinue)) {
            Test-SPLicenseOverrideAuthorized -OsCode $hostOs -EditionCode $edCode -ModeInput $selModeNum -UiCulture $uiCult -StateDir $this.StateDir -RootPath $this.ParentDir
        } else {
            $null
        }

        $edDisp = if ($this.SpShortTitle) { [string]$this.SpShortTitle } else { $edCode }
        $osDisp = $this.ResolveOsTitle($hostOs)
        $showUnlockButtons = $false

        if (-not $hostCompat.IsSupported) {
            $this.LblOsCompatBanner.Text = $reasonTxt
            $this.LblOsCompatBanner.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $this.LblOsCompatBanner.Cursor = [System.Windows.Forms.Cursors]::Default
            $this.LblOsCompatBanner.Tag = ""
        } elseif ($licAuth -and $licAuth.RequiresOverride -and (-not $licAuth.IsAuthorized)) {
            $showUnlockButtons = $true
            $modeNotePl = if ($selModeNum -eq "2") { " [Tryb 2: Stand-alone]" } else { "" }
            $modeNoteEn = if ($selModeNum -eq "2") { " [Mode 2: Stand-alone]" } else { "" }
            $this.LblOsCompatBanner.Text = if ($isPl) {
                "[ZASTRZE$([char]0x017B)ENIE LICENCYJNE — ZABLOKOWANE] Wariant $edDisp na $osDisp$modeNotePl wymaga odkomentowania config\license-override.ini oraz has$([char]0x0142)a. Kliknij przycisk 'Odblokuj wariant (has$([char]0x0142)o)...'."
            } else {
                "[LICENSING RESTRICTION — LOCKED] $edDisp on $osDisp$modeNoteEn requires uncommenting config\license-override.ini and entering the unlock password. Click 'Unlock Variant (Password)...'."
            }
            $this.LblOsCompatBanner.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $this.LblOsCompatBanner.Cursor = [System.Windows.Forms.Cursors]::Hand
            $this.LblOsCompatBanner.Tag = "UnlockRequired"
        } elseif ($licAuth -and $licAuth.RequiresOverride -and $licAuth.IsAuthorized) {
            $this.LblOsCompatBanner.Text = if ($isPl) {
                "[ODBLOKOWANO NA W$([char]0x0141)ASN$([char]0x0104) ODPOWIEDZIALNO$([char]0x015A)$([char]0x0106)] Wariant $edDisp na $osDisp zosta$([char]0x0142) autoryzowany przez operatora (config\license-override.ini + has$([char]0x0142)o)."
            } else {
                "[UNLOCKED AT OPERATOR'S RESPONSIBILITY] $edDisp on $osDisp is authorized for deployment (config\license-override.ini + password verified)."
            }
            $this.LblOsCompatBanner.ForeColor = [System.Drawing.Color]::FromArgb(21, 128, 61)
            $this.LblOsCompatBanner.Cursor = [System.Windows.Forms.Cursors]::Default
            $this.LblOsCompatBanner.Tag = ""
        } else {
            $this.LblOsCompatBanner.Text = $reasonTxt
            $this.LblOsCompatBanner.ForeColor = [System.Drawing.Color]::FromArgb(21, 128, 61)
            $this.LblOsCompatBanner.Cursor = [System.Windows.Forms.Cursors]::Default
            $this.LblOsCompatBanner.Tag = ""
        }

        $visChanged = $false
        if ($this.BtnUnlockVariantSys) {
            $this.BtnUnlockVariantSys.Text = if ($isPl) { "Odblokuj wariant (has$([char]0x0142)o)..." } else { "Unlock Variant (Password)..." }
            if ($this.BtnUnlockVariantSys.Visible -ne $showUnlockButtons) {
                $this.BtnUnlockVariantSys.Visible = $showUnlockButtons
                $visChanged = $true
            }
        }
        if ($this.BtnUnlockVariantMode) {
            $this.BtnUnlockVariantMode.Text = if ($isPl) { "Odblokuj wariant (has$([char]0x0142)o)..." } else { "Unlock Variant (Password)..." }
            if ($this.BtnUnlockVariantMode.Visible -ne $showUnlockButtons) {
                $this.BtnUnlockVariantMode.Visible = $showUnlockButtons
                $visChanged = $true
            }
        }
        if ($visChanged -and $this.IsInitialized -and (-not $this.IsUpdatingLanguage)) {
            $this.RelayoutSpLanguageTiles()
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ResolveOsTitle" -Value {
        param([string]$Code)
        $isPl = ($this.CurrentLanguage -like "pl*")
        $info = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) {
            Get-SPOsInfo -OsCode $Code
        } else {
            $null
        }
        if ($info -and $info.PSObject.Properties["TitlePl"] -and -not [string]::IsNullOrWhiteSpace($info.TitlePl)) {
            if ($isPl) { return [string]$info.TitlePl } else { return [string]$info.TitleEn }
        } elseif ($info -and $info.PSObject.Properties["Title"] -and -not [string]::IsNullOrWhiteSpace($info.Title)) {
            return [string]$info.Title
        } else {
            switch ($Code) {
                "WS2012R2"  { return "Windows Server 2012 R2" }
                "WS2016"    { return "Windows Server 2016" }
                "WS2019"    { return "Windows Server 2019" }
                "WS2022"    { return "Windows Server 2022" }
                "WS2025"    { return "Windows Server 2025" }
                "WIN7SP1"   { return "Windows 7 SP1 x64" }
                "WIN81"     { return "Windows 8.1 x64" }
                "WIN10"     { return "Windows 10 x64" }
                "WIN11"     { return "Windows 11 x64" }
                default     { return $Code }
            }
        }
    }

    # Update clickable auto-detected Windows OS button and its dropdown items in TabDownload

    $controller | Add-Member -MemberType ScriptMethod -Name "FlushPendingLanguageSync" -Value {
        param([bool]$IncludeInstallGrids = $false)
        if ($this.LangSyncTimer) {
            try { $this.LangSyncTimer.Stop() } catch { $null = $_ }
        }
        if ($this.PendingLanguageSync) {
            $this.PendingLanguageSync = $false
            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
            $null = $this.SelectedSpLanguages.Remove($baseKey)
            $this.InvalidateSelectionCache()
            $this.SaveSpLanguagesState()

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
                if ($this.ChkFilterPrereq) { $this.ChkFilterPrereq.Checked = $true }
                if ($this.ChkFilterCore)   { $this.ChkFilterCore.Checked   = $true }
                if ($this.ChkFilterLp)     { $this.ChkFilterLp.Checked     = $true }
                if ($this.ChkFilterSql)    { $this.ChkFilterSql.Checked    = $true }
            }
            finally {
                $this.IsUpdatingFilters = $false
            }

            $this.RefreshModeAndBadges()
            if (-not $this.GridFiles -or $this.GridFiles.Rows.Count -eq 0) {
                $this.PopulateDownloadGrid()
            } else {
                $this.ApplyCategorySelection("LP")
            }
            $this.UpdateDownloadProgressBar(0.0, 0.0, 0.0, "")
            $this.ResetInstallTabSettingsToDefault($false, $false)
            $this.IsExtractGridDirty = $true
            $this.IsStepsGridDirty   = $true
        }

        $onInstallTab = ($this.TabControl -and $this.TabInstall -and [object]::ReferenceEquals($this.TabControl.SelectedTab, $this.TabInstall))
        if ($IncludeInstallGrids -or $onInstallTab) {
            if ($this.IsExtractGridDirty) {
                $this.RefreshExtractGrid($true)
            }
            if ($this.IsStepsGridDirty) {
                $this.RefreshStepsGrid()
            }
        }
    }

    # Reset settings in subsequent tabs when language changes in Tab 1
    $controller | Add-Member -MemberType ScriptMethod -Name "ResetSubsequentTabs" -Value {
        if ($this.LangSyncTimer) {
            try { $this.LangSyncTimer.Stop() } catch { $null = $_ }
        }
        $this.PendingLanguageSync = $false
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        $null = $this.SelectedSpLanguages.Remove($baseKey)
        $this.InvalidateSelectionCache()
        $this.RefreshSpLanguageTiles()
        $this.UpdateSpLanguageTooltips()
        $this.SaveSpLanguagesState()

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
        $this.RefreshModeAndBadges()
        if (-not $this.GridFiles -or $this.GridFiles.Rows.Count -eq 0) {
            $this.PopulateDownloadGrid()
        }
        $this.ApplyCategorySelection("ALL")
        $this.UpdateDownloadProgressBar(0.0, 0.0, 0.0, "")
        $this.ResetInstallTabSettingsToDefault($false, $false)
        if ($this.TabControl -and $this.TabInstall -and ($this.TabControl.SelectedTab -eq $this.TabInstall)) {
            $this.RefreshExtractGrid($true)
            $this.RefreshStepsGrid()
        } else {
            $this.IsExtractGridDirty = $true
            $this.IsStepsGridDirty   = $true
        }
    }

    # Open dropdown menu on the first flag tile (Slot 0) to pick the Base SharePoint Installer language
    $controller | Add-Member -MemberType ScriptMethod -Name "OpenBaseSpLanguageMenu" -Value {
        param($AnchorControl)
        if (-not $this.CtxBaseSpLang -or -not $AnchorControl) { return }
        $langSup = $this.GetActiveEditionLanguageSupport()
        $supBaseMap = $langSup.SupportedBaseCultureMap
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        foreach ($mi in $this.CtxBaseSpLang.Items) {
            $miCult = [string]$mi.Tag
            $miKey = $miCult.ToLower()
            $isSupportedBase = $supBaseMap.ContainsKey($miKey)
            $mi.Visible = $isSupportedBase
            if ($isSupportedBase) {
                $mi.Checked = ($miKey -eq $baseKey)
                $lo = $this.LanguageMap[$miKey]
                if ($lo) {
                    $dlCult = if (Get-Command Format-SPDlCultureFolderName -ErrorAction SilentlyContinue) { Format-SPDlCultureFolderName -Culture $lo.culture } else { $lo.culture -replace '-', '_' }
                    $edSubNow = if ($this.SpDlSubfolder) { $this.SpDlSubfolder } else { "sharePointFundation-2013" }
                    $baseFn = switch ($this.SpEdition) {
                        "SPF2010" { "DL\$edSubNow\$dlCult\SharePoint_SP2_$miKey.exe" }
                        "SPS2010" { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\SharePointServer.exe" } else { "DL\$edSubNow\$dlCult\SharePointServer_$miKey.exe" } }
                        "SPS2013" { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\officeserver.img" } else { "DL\$edSubNow\$dlCult\officeserver_$miKey.img" } }
                        "SPS2016" { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\officeserver2016.img" } else { "DL\$edSubNow\$dlCult\officeserver2016_$miKey.img" } }
                        "SPS2019" { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\officeserver2019.img" } else { "DL\$edSubNow\$dlCult\officeserver2019_$miKey.img" } }
                        "SPSSE"   { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\officeserverSE.iso" } else { "DL\$edSubNow\$dlCult\officeserverSE_$miKey.iso" } }
                        default   { if ($miKey -eq "en-us") { "DL\$edSubNow\$dlCult\sharepoint.exe" } else { "DL\$edSubNow\$dlCult\sharepoint_sp1_$miKey.exe" } }
                    }
                    $hasBase = [bool]($this.FindExistingPath($baseFn))
                    $suffix = if ($hasBase) { "  [DL]" } else { "" }
                    $mi.Text = "$($lo.nativeName) - $($lo.nameEn) [$($lo.culture)]$suffix"
                }
            }
        }
        $this.CtxBaseSpLang.Show($AnchorControl, 0, $AnchorControl.Height)
    }

    # Set the Base SharePoint Installer language (Slot 0 flag) and update Downloads/Extraction/Steps accordingly
    $controller | Add-Member -MemberType ScriptMethod -Name "SetBaseSpLanguage" -Value {
        param([string]$NewBaseCulture)
        if ([string]::IsNullOrWhiteSpace($NewBaseCulture)) { return }
        $c = $NewBaseCulture.Trim()
        $langSup = $this.GetActiveEditionLanguageSupport()
        $supBaseMap = $langSup.SupportedBaseCultureMap
        $normBase = if ($this.LanguageMap.ContainsKey($c.ToLower()) -and $supBaseMap.ContainsKey($c.ToLower())) {
            $this.LanguageMap[$c.ToLower()].culture
        } else {
            "en-US"
        }
        $oldBaseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        $newBaseKey = $normBase.ToLower()
        $this.BaseSpLanguage = $normBase
        $null = $this.SelectedSpLanguages.Remove($oldBaseKey)
        $null = $this.SelectedSpLanguages.Remove($newBaseKey)
        if ($this.CurrentLanguage -and $this.CurrentLanguage.ToLower() -ne $newBaseKey -and $langSup.SupportedCultureMap.ContainsKey($this.CurrentLanguage.ToLower())) {
            $this.SelectedSpLanguages[$this.CurrentLanguage.ToLower()] = $true
        }
        $this.ResetSubsequentTabs()
        $this.RelayoutSpLanguageTiles()
    }

    # Reset SharePoint languages selection to specified installer culture (excluding BaseSpLanguage)
    $controller | Add-Member -MemberType ScriptMethod -Name "ResetSpLanguages" -Value {
        param([string]$InstallerCulture)
        $this.SelectedSpLanguages.Clear()
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        if (-not [string]::IsNullOrWhiteSpace($InstallerCulture) -and $InstallerCulture.ToLower() -ne $baseKey) {
            $this.SelectedSpLanguages[$InstallerCulture.ToLower()] = $true
        }
        $this.ResetSubsequentTabs()
        $this.RelayoutSpLanguageTiles()
    }

    # Toggle a SharePoint Language Pack tile on Tab 1 (Slots 1..48)
    $controller | Add-Member -MemberType ScriptMethod -Name "ToggleSpLanguage" -Value {
        param([string]$Culture)
        if ([string]::IsNullOrWhiteSpace($Culture)) { return }
        $k = $Culture.ToLower()
        $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        if ($k -eq $baseKey) {
            $this.RefreshSingleSpLanguageTile($k)
            return
        }
        if ($this.SelectedSpLanguages.ContainsKey($k)) {
            $null = $this.SelectedSpLanguages.Remove($k)
        } else {
            $this.SelectedSpLanguages[$k] = $true
        }
        $this.InvalidateSelectionCache()
        $this.RefreshSingleSpLanguageTile($k)
        $this.PendingLanguageSync = $true
        $this.IsExtractGridDirty  = $true
        $this.IsStepsGridDirty    = $true
        if ($this.LangSyncTimer) {
            try {
                $this.LangSyncTimer.Stop()
                $this.LangSyncTimer.Start()
            } catch {
                $this.FlushPendingLanguageSync($false)
            }
        } else {
            $this.FlushPendingLanguageSync($false)
        }
    }

    # Evaluate whether an item from modular config/links-*.json should be checked based on current category checkboxes, BaseSpLanguage & selected SP languages
}

function Initialize-SPGuiTabModeEvents {
    $OnWindowOrTabResize = {
        $c = $script:ActiveGUIController
        if ($c) {
            if ($c.Form -and $c.Form.WindowState -eq [System.Windows.Forms.FormWindowState]::Minimized) { return }
            $c.RelayoutSpLanguageTiles()
        }
    }
    $tabMode.Add_Resize($OnWindowOrTabResize)
    $tabSxs.Add_Resize($OnWindowOrTabResize)
    $tabDownload.Add_Resize($OnWindowOrTabResize)
    $tabInstall.Add_Resize($OnWindowOrTabResize)
    $form.Add_Resize($OnWindowOrTabResize)
    $form.Add_Shown($OnWindowOrTabResize)

    # Header language dropdown button opens the 49-language ContextMenuStrip
    $btnHeaderLang.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.CtxHeaderLang -and $c.BtnHeaderLang) {
            $c.CtxHeaderLang.Show($c.BtnHeaderLang, (New-Object System.Drawing.Point(0, $c.BtnHeaderLang.Height)))
        }
    })

    # Tab 1 Language ComboBox selection changed
    $cmbLang.Add_SelectedIndexChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingLanguage) { return }
        $idx = $c.CmbLang.SelectedIndex
        if ($idx -ge 0 -and $idx -lt $c.SortedLanguages.Count) {
            $chosenCulture = $c.SortedLanguages[$idx].culture
            $c.SetLanguage($chosenCulture)
        }
    })

    # Tab 1 Target OS CheckBoxes (multi-select) reset subsequent tabs & sync with Tab 2 and Tab 3 OS selection
    $OnOsRadioChanged = {
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingFilters) { return }
        $c.ResetSubsequentTabs()
    }
    $rbOs2012.Add_CheckedChanged($OnOsRadioChanged)
    $rbOs2016.Add_CheckedChanged($OnOsRadioChanged)
    $rbOs2019.Add_CheckedChanged($OnOsRadioChanged)
    $rbOs2022.Add_CheckedChanged($OnOsRadioChanged)
    $rbOs2025.Add_CheckedChanged($OnOsRadioChanged)
    $rbOsWin7.Add_CheckedChanged($OnOsRadioChanged)
    $rbOsWin81.Add_CheckedChanged($OnOsRadioChanged)
    $rbOsWin10.Add_CheckedChanged($OnOsRadioChanged)
    $rbOsWin11.Add_CheckedChanged($OnOsRadioChanged)

    # Tab 1 Mode RadioButtons (switching mode updates download category selections in Downloads & Installation tabs and saves mode state)
    $OnModeRadioChanged = {
        param($srcObj, $e)
        $c = $script:ActiveGUIController
        if ($c -and (-not $c.IsUpdatingEdition) -and (-not $srcObj -or $srcObj.Checked)) {
            $c.ResetInstallTabSettingsToDefault($false)
            $c.RefreshModeAndBadges()
            $c.SyncModeDownloadCategories($true)
            $c.SaveModeStateQuiet()
        }
    }
    $rbComplete.Add_CheckedChanged($OnModeRadioChanged)
    $rbStandalone.Add_CheckedChanged($OnModeRadioChanged)
    $rbSingleServer.Add_CheckedChanged($OnModeRadioChanged)

    $btnAccountsKerberos.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $null = $c.OpenAccountsKerberosDialog()
        }
    })

    $btnCliconfg.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.OpenCliconfg()
        }
    })

    $btnTestSql.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.TestDatabaseCommunication()
        }
    })

    $txtSrv.Add_Leave({
        $c = $script:ActiveGUIController
        if ($c -and $c.TxtSrv -and $c.TxtSrv.Enabled) {
            $c.SyncSqlAliasAndFormatField() | Out-Null
            $c.SaveModeStateQuiet()
        }
    })

    $txtInstallLoc.Add_Leave({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingLocations) { return }
        $c.SaveModeStateQuiet()
    })

    $txtDataLoc.Add_Leave({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingLocations) { return }
        $c.SaveModeStateQuiet()
    })

    $btnBrowseInstallLoc.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c -or -not $c.TxtInstallLoc -or -not $c.TxtInstallLoc.Enabled) { return }
        $dlgTitle = if ($c.LblInstallLoc) { $c.LblInstallLoc.Text.TrimEnd(':') } else { "SharePoint Installation Location" }
        $picked = $c.SelectFolderViaExplorer($c.TxtInstallLoc.Text, $dlgTitle)
        if (-not [string]::IsNullOrWhiteSpace($picked)) {
            $c.IsUpdatingLocations = $true
            try { $c.TxtInstallLoc.Text = $picked } finally { $c.IsUpdatingLocations = $false }
            $c.SaveModeStateQuiet()
        }
    })

    $btnOpenInstallLoc.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.TxtInstallLoc) {
            $c.OpenFolderInExplorer($c.TxtInstallLoc.Text)
        }
    })

    $btnResetInstallLoc.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.BtnResetInstallLoc -and $c.BtnResetInstallLoc.Enabled) {
            $c.RestoreDefaultInstallLocation()
        }
    })

    $btnBrowseDataLoc.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c -or -not $c.TxtDataLoc -or -not $c.TxtDataLoc.Enabled) { return }
        $dlgTitle = if ($c.LblDataLoc) { $c.LblDataLoc.Text.TrimEnd(':') } else { "Search Data / Index Location" }
        $picked = $c.SelectFolderViaExplorer($c.TxtDataLoc.Text, $dlgTitle)
        if (-not [string]::IsNullOrWhiteSpace($picked)) {
            $c.IsUpdatingLocations = $true
            try { $c.TxtDataLoc.Text = $picked } finally { $c.IsUpdatingLocations = $false }
            $c.SaveModeStateQuiet()
        }
    })

    $btnOpenDataLoc.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.TxtDataLoc) {
            $c.OpenFolderInExplorer($c.TxtDataLoc.Text)
        }
    })

    $btnResetDataLoc.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.BtnResetDataLoc -and $c.BtnResetDataLoc.Enabled) {
            $c.RestoreDefaultDataLocation()
        }
    })

    $chkUseTrialKey.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingTrialKey) { return }
        $c.RefreshTrialKeyControls()
        $c.SaveModeStateQuiet()
    })

    $cmbTrialKey.Add_SelectedIndexChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingTrialKey) { return }
        $c.SaveModeStateQuiet()
    })

    $cmbTrialKey.Add_Leave({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingTrialKey) { return }
        $c.SaveModeStateQuiet()
    })

    $chkUseSqlKey.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingSqlKey) { return }
        $c.RefreshSqlKeyControls()
        $c.SaveModeStateQuiet()
    })

    $cmbSqlKey.Add_SelectedIndexChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingSqlKey) { return }
        $c.SaveModeStateQuiet()
    })

    $cmbSqlKey.Add_Leave({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingSqlKey) { return }
        $c.SaveModeStateQuiet()
    })

    $chkAcceptEula.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingEula) { return }
        $c.RefreshEulaControls()
        $c.SaveModeStateQuiet()
        if ($c.TabControl -and $c.TabInstall -and ($c.TabControl.SelectedTab -eq $c.TabInstall)) {
            $c.RefreshInstallReadiness()
        } else {
            $c.IsStepsGridDirty = $true
        }
        if ($c.ChkAcceptEula.Checked -and $c.LogFilePath) {
            try {
                $logDirPath = Split-Path -Parent $c.LogFilePath
                if (-not (Test-Path -LiteralPath $logDirPath)) {
                    New-Item -ItemType Directory -Path $logDirPath -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                Add-Content -LiteralPath $c.LogFilePath -Value "[$ts] [LICENSE] Account '$($c.CurrentAccount)' accepted Microsoft Software License Terms (MSLT) and 7-Zip (GNU LGPL) license terms." -Encoding UTF8 -ErrorAction SilentlyContinue
            } catch { $null = $_ }
        }
    })

    $btnViewEula.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.OpenEulaDialog()
        }
    })

    # Tab 1 Grant Local Admin Button (always operates on the interactive setup account, never on the planned AD Farm Service Account)
    $btnGrantLocalAdmin.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $targetAcc = if (-not [string]::IsNullOrWhiteSpace($c.CurrentAccount)) { $c.CurrentAccount.Trim() } else { try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" } }

        # If button was already transformed into "Log off now" shortcut after user previously selected OK
        if ($c.BtnGrantLocalAdmin.Tag -eq "LogoffNow") {
            $choice = $c.ShowAdminLogoffDialog($targetAcc, $c.AdminGroupName, $true)
            if ($choice -eq "Logoff") {
                $c.SaveModeStateQuiet()
                $c.SaveStepChecksState()
                $c.SyncAutoLogonRegistry()
                $c.RegisterAutoResume($targetAcc, $true) | Out-Null
                $armedLogoff = $c.ArmOneShotWinlogonAutoLogon($true)
                if ($armedLogoff) { $c.KeepArmedAutoLogonOnClose = $true }
                if ($script:InstallMutex) {
                    try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
                    try { $script:InstallMutex.Dispose() } catch { $null = $_ }
                    $script:InstallMutex = $null
                }
                $c.AllowProgrammaticClose = $true
                $c.InvokeLogoff()
                if ($c.Form) { $c.Form.Close() }
            }
            return
        }

        $alreadyMember = $false
        $addSuccess = $false
        $errorDetail = ""

        try {
            $adsiPath = "WinNT://" + ($targetAcc -replace '\\', '/')
            $groupObj = [ADSI]"WinNT://$env:COMPUTERNAME/$($c.AdminGroupName),group"
            $groupObj.psbase.Invoke("Add", @($adsiPath))
            $addSuccess = $true
        } catch {
            if ($_.Exception.Message -match "1378" -or ($_.Exception.InnerException -and $_.Exception.InnerException.Message -match "1378")) {
                $alreadyMember = $true
                $addSuccess = $true
            } else {
                # Fallback via net.exe localgroup
                try {
                    $netOut = & net.exe localgroup "$($c.AdminGroupName)" "$targetAcc" /add 2>&1
                    if ($LASTEXITCODE -eq 0) {
                        $addSuccess = $true
                    } elseif ($netOut -match "1378|already a member|istnieje|juz jest") {
                        $alreadyMember = $true
                        $addSuccess = $true
                    } else {
                        $errorDetail = ($netOut -join " ")
                    }
                } catch {
                    $errorDetail = $_.Exception.Message
                }
            }
        }

        if (-not $addSuccess) {
            $t = $c.CurrentStrings
            $errTitle = if ($t -and $t.DlgAdminErrorTitle) { $t.DlgAdminErrorTitle } else { "Permission Error" }
            $errFmt = if ($t -and $t.DlgAdminErrorMsgFmt) { $t.DlgAdminErrorMsgFmt } else { "Failed to add '{0}' to '{1}':`n{2}" }
            $errMsg = [string]::Format($errFmt, $targetAcc, $c.AdminGroupName, $errorDetail)
            $c.ShowMessage($errMsg, $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }

        # Display information dialog about adding to group with options: [OK] and [Wyloguj]
        $choice = $c.ShowAdminLogoffDialog($targetAcc, $c.AdminGroupName, $alreadyMember)

        if ($choice -eq "Logoff") {
            # User chose "Wyloguj" - quietly persist Tab 1 state, register auto-resume, arm JIT one-shot AutoLogon, release mutex, initiate Windows logoff, and close GUI
            $c.SaveModeStateQuiet()
            $c.SaveStepChecksState()
            $c.SyncAutoLogonRegistry()
            $c.RegisterAutoResume($targetAcc, $true) | Out-Null
            $armedLogoff2 = $c.ArmOneShotWinlogonAutoLogon($true)
            if ($armedLogoff2) { $c.KeepArmedAutoLogonOnClose = $true }
            if ($script:InstallMutex) {
                try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
                try { $script:InstallMutex.Dispose() } catch { $null = $_ }
                $script:InstallMutex = $null
            }
            $c.AllowProgrammaticClose = $true
            $c.InvokeLogoff()
            if ($c.Form) { $c.Form.Close() }
        } else {
            # User chose "OK" - stay in installer; change button to "Wyloguj z systemu Windows..." so they can log off when ready
            $t = $c.CurrentStrings
            $btnLogoffNowText = if ($t -and $t.BtnLogoffNow) { $t.BtnLogoffNow } else { "Log out of Windows..." }
            $c.BtnGrantLocalAdmin.Text = $btnLogoffNowText
            $c.BtnGrantLocalAdmin.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6) # amber warning accent
            $c.BtnGrantLocalAdmin.Tag = "LogoffNow"

            $relogWarn = if ($t -and $t.MsgAdminAddedRelogReq) {
                [string]::Format($t.MsgAdminAddedRelogReq, $targetAcc)
            } else {
                "[!] Account '$targetAcc' added to Administrators. Windows relogon required!"
            }
            $c.LblTab1Warn.Text = $relogWarn
            $c.LblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
            $relogSuffix = if ($t -and $t.FooterRelogonRequired) { $t.FooterRelogonRequired } else { "Relogon required" }
            $c.LblFooterUser.Text = "$targetAcc (Administrator - $relogSuffix)"
            $c.RefreshInstallReadiness()
        }
    })

    # Tab 1 Save Mode & Go to Tab 2
    $btnSaveModeAndNext.Add_Click({
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $t = $c.CurrentStrings

        $isComplete = $c.RbComplete.Checked
        $isStandalone = $c.RbStandalone.Checked
        $isSingle = $c.RbSingleServer.Checked

        if (-not ($isComplete -or $isStandalone -or $isSingle)) {
            $c.LblTab1Warn.Text = $t.WarnSelectMode
            $c.ShowMessage(
                $t.WarnSelectModeMsg,
                $t.WarnSelectModeTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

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
                "Przed przej$([char]0x015B)ciem dalej zaznacz pole 'Akceptuj$([char]0x0119) warunki licencyjne oprogramowania Microsoft (MSLT) oraz 7-Zip (GNU LGPL)' lub zapoznaj si$([char]0x0119) z tre$([char]0x015B)ci$([char]0x0105) licencji pod przyciskiem 'Warunki licencji (EULA)...'."
            } else {
                "Before continuing, please check 'I accept the Microsoft Software License Terms (MSLT) and 7-Zip (GNU LGPL) license terms' or review the terms via 'License Terms (EULA)...'."
            }
            $c.LblTab1Warn.Text = if ($isPl) { "[!] Zaakceptuj warunki licencyjne (EULA) powy$([char]0x017C)ej!" } else { "[!] Please accept the license terms (EULA) above!" }
            $c.LblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $c.ShowMessage(
                $eulaWarnMsg,
                $eulaWarnTitle,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        if (-not $c.ValidateLocationFields()) {
            return
        }

        if (-not $c.EnsureLicenseOverrideAuthorized()) {
            return
        }

        $selModeNum = if ($isComplete) { "1" } elseif ($isStandalone) { "2" } else { "3" }
        $selModeCode = if ($isComplete) { "complete" } elseif ($isStandalone) { "stand-alone" } else { "single-server-farm" }
        $selLang = $c.CurrentLanguage

        $c.FlushPendingLanguageSync($false)
        $c.SaveModeStateQuiet()

        $c.CurrentMode = $selModeCode
        $c.CurrentModeNumber = $selModeNum
        $c.LblTab1Warn.Text = [string]::Format($t.SavedModeStatus, $selModeCode, $selLang)
        $c.LblTab1Warn.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        $c.TabControl.SelectedTab = $c.TabDownload
    })

    $onUnlockVariantClick = {
        $c = $script:ActiveGUIController
        if (-not $c) { return }
        $null = $c.EnsureLicenseOverrideAuthorized()
    }
    if ($btnUnlockVariantSys) {
        $btnUnlockVariantSys.Add_Click($onUnlockVariantClick)
    }
    if ($btnUnlockVariantMode) {
        $btnUnlockVariantMode.Add_Click($onUnlockVariantClick)
    }
    if ($lblOsCompatBanner) {
        $lblOsCompatBanner.Add_Click({
            $c = $script:ActiveGUIController
            if ($c -and $c.LblOsCompatBanner -and $c.LblOsCompatBanner.Tag -eq "UnlockRequired") {
                $null = $c.EnsureLicenseOverrideAuthorized()
            }
        })
    }

}
