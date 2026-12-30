<#
.SYNOPSIS
    Logging, Progress, Language/Edition Switching, Runspace Background Work, and Form Lifecycle (with GDI Disposal).
.NOTES
    Module:   Tab.Logs.ps1 (dot-sourced inside New-SPInstallerWindow)
    Encoding: UTF-8 with BOM
#>

function Initialize-SPGuiTabLogsMethods {
    # Dynamically apply selected language to ALL GUI controls across all 4 tabs
    $controller | Add-Member -MemberType ScriptMethod -Name "SetLanguage" -Value {
        param([string]$LangCode)
        if ($this.IsUpdatingLanguage) { return }
        $this.IsUpdatingLanguage = $true
        try {
            $normCulture = if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) {
                Resolve-SPLanguageCulture -Culture $LangCode -LanguagesDir $this.LanguagesDir -DefaultCulture "en-US"
            } elseif ($LangCode -ieq "PL") {
                "pl-PL"
            } elseif ($LangCode -ieq "EN") {
                "en-US"
            } elseif ($LangCode -and $this.LanguageMap.ContainsKey($LangCode.ToLower())) {
                $this.LanguageMap[$LangCode.ToLower()].culture
            } else {
                "en-US"
            }

            $langObj = if (Get-Command Get-SPLanguageObject -ErrorAction SilentlyContinue) {
                Get-SPLanguageObject -Culture $normCulture -LanguagesDir $this.LanguagesDir
            } elseif ($this.LanguageMap.ContainsKey($normCulture.ToLower()) -and $this.LanguageMap[$normCulture.ToLower()].PSObject.Properties["strings"]) {
                $this.LanguageMap[$normCulture.ToLower()]
            } else {
                $null
            }
            if (-not $langObj -or -not $langObj.PSObject.Properties["strings"] -or -not $langObj.strings) {
                $rawFallback = Join-Path $this.LanguagesDir "$normCulture.json"
                if (-not (Test-Path -LiteralPath $rawFallback)) {
                    $rawFallback = Join-Path $this.LanguagesDir "en-US.json"
                }
                $langObj = Get-Content -LiteralPath $rawFallback -Raw -Encoding UTF8 | ConvertFrom-Json
            }

            $this.CurrentLanguage = $langObj.culture
            $this.CurrentLangObj = $langObj
            $t = $langObj.strings
            $this.CurrentStrings = $t
            $script:CurrentSelectedLanguage = $this.CurrentLanguage
            $script:CachedLangStrings = $t
            if (Get-Command Set-SPConsoleLanguage -ErrorAction SilentlyContinue) {
                Set-SPConsoleLanguage -Language $this.CurrentLanguage -LanguagesDir $this.LanguagesDir | Out-Null
            }

            # Keep selected SharePoint Language Packs intact when switching UI display language
            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
            $null = $this.SelectedSpLanguages.Remove($baseKey)
            $this.RefreshSpLanguageTiles()
            $this.RelayoutSpLanguageTiles()
            $this.SaveSpLanguagesState()
            $this.UpdateSpLanguageTooltips()

            # Sync ComboBox selection in Tab 1
            for ($i = 0; $i -lt $this.SortedLanguages.Count; $i++) {
                if ($this.SortedLanguages[$i].culture -ieq $this.CurrentLanguage) {
                    if ($this.CmbLang.SelectedIndex -ne $i) {
                        $this.CmbLang.SelectedIndex = $i
                    }
                    break
                }
            }

            # Sync Header dropdown button & menu checkmarks
            $this.BtnHeaderLang.Text = [string]::Format($t.HeaderLangBtn, $langObj.nativeName, $langObj.culture)
            foreach ($mi in $this.CtxHeaderLang.Items) {
                $mi.Checked = ($mi.Tag -ieq $this.CurrentLanguage)
            }

            # Persist selected UI language to settings.json and config/state/install_language.txt
            try {
                if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                    $null = Save-SPInstallerSettings -StateDir $this.StateDir -Updates @{ UiLanguage = $this.CurrentLanguage }
                } else {
                    if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
                    $this.CurrentLanguage | Out-File -FilePath $this.LangStateFile -Encoding UTF8 -Force
                }
            } catch { $null = $_ }

            # Window, Header & Footer
            $verSuffix = if ($this.InstallerVersion) { " [v$($this.InstallerVersion)]" } else { "" }
            $winTitleText = [string]$t.WindowTitle
            if ($this.SpEditionTitle) { $winTitleText = $winTitleText -replace 'Microsoft SharePoint Foundation 2013', $this.SpEditionTitle }
            if ($this.SpShortTitle) { $winTitleText = $winTitleText -replace 'SharePoint Foundation 2013', $this.SpShortTitle }
            $this.Form.Text = "$winTitleText$verSuffix"
            $this.LblTitle.Text = if ($this.SpEditionTitle) { "$($this.SpEditionTitle) $([char]0x25BE)" } else { "$($t.HeaderTitle) $([char]0x25BE)" }
            $this.LblSubTitle.Text = "$($t.HeaderSub)$verSuffix"
            $dcFooterTag = if ($this.IsDomainController) { " [DC]" } else { "" }
            $domFooterSuffix = if ($this.IsDomainJoined -and $this.DetectedDomainFqdn) {
                "  |  AD: $($this.DetectedDomainFqdn) ($($this.DetectedDomainNetBios))$dcFooterTag"
            } else {
                "  |  AD: WORKGROUP"
            }
            $netFooterSuffix = if (-not [string]::IsNullOrWhiteSpace($this.NetworkSourceRoot)) {
                "  |  DL: $($this.NetworkSourceRoot)"
            } else {
                ""
            }
            $this.LblFooterUser.Text = $(if ($this.IsCurrentUserAdmin) {
                [string]::Format($t.FooterUserAdmin, $this.CurrentAccount)
            } else {
                [string]::Format($t.FooterUserStandard, $this.CurrentAccount)
            }) + $domFooterSuffix + $netFooterSuffix
            if ($this.BtnSupport) {
                $this.BtnSupport.Text = if ($t.PSObject.Properties["BtnSupportProject"] -and $t.BtnSupportProject) {
                    $t.BtnSupportProject
                } elseif ($this.CurrentLanguage -like "pl*") {
                    "Postaw kaw$([char]0x0119)"
                } else {
                    "Buy me a coffee"
                }
            }
            $this.CloseButton.Text = $t.BtnClose
            $this.RelayoutFooterControls()

            # Tab Titles (Unnumbered!)
            $this.TabMode.Text = $t.TabMode
            $this.TabSxs.Text = $t.TabSxs
            $this.TabDownload.Text = $t.TabDownload
            $this.TabInstall.Text = $t.TabInstall

            # Tab 1 Controls
            $this.GrpSys.Text = $t.GrpSys
            $this.LblOsPick.Text = $t.LblOsPick
            $this.LblLangPick.Text = $t.LblLangPick
            $baseGrpTitle = if ($t.PSObject.Properties["GrpSpLangs"] -and $t.GrpSpLangs) { $t.GrpSpLangs } else { "SharePoint Languages to Download and Install (click flag to toggle)" }
            $langSupCnt = ($this.GetActiveEditionLanguageSupport()).SupportedCultures.Count
            $this.GrpSpLangs.Text = "$baseGrpTitle [$langSupCnt]"
            $this.GrpArch.Text = $t.GrpArch
            $this.RbComplete.Text = $t.RbComplete
            if ($this.IsDomainJoined) {
                $this.LblCompleteDesc.Text = $t.LblCompleteDesc
                $this.LblCompleteDesc.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            } else {
                $this.LblCompleteDesc.Text = if ($t.PSObject.Properties["LblCompleteNoDomain"] -and $t.LblCompleteNoDomain) { $t.LblCompleteNoDomain } else { "[Blocked: Machine is in WORKGROUP. Mode 1 (Complete) requires an Active Directory domain.]" }
                $this.LblCompleteDesc.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            }
            $this.RbStandalone.Text = $t.RbStandalone
            $this.LblStandaloneDesc.Text = $t.LblStandaloneDesc
            $this.RbSingleServer.Text = $t.RbSingleServer
            $this.LblSingleDesc.Text = $t.LblSingleDesc
            $this.GrpFarm.Text = $t.GrpFarm
            if ($this.PSObject.Methods["RefreshPreConfigStatusUi"]) {
                $this.RefreshPreConfigStatusUi()
            }
            if ($this.BtnGrantLocalAdmin.Tag -eq "LogoffNow") {
                $this.BtnGrantLocalAdmin.Text = if ($t.BtnLogoffNow) { $t.BtnLogoffNow } else { "Log out of Windows..." }
            } else {
                $this.BtnGrantLocalAdmin.Text = [string]::Format($t.BtnGrantLocalAdmin, $this.CurrentAccount)
            }
            $this.BtnSaveModeAndNext.Text = $t.BtnSaveModeAndNext
            $this.RefreshLocationControls()
            $this.RefreshTrialKeyControls()
            $this.RefreshEulaControls()
            $this.RelayoutSpLanguageTiles()
            $this.RefreshModeAndBadges()

            # Tab 2 Controls
            $this.LblSxsNotice1.Text = $t.SxsNotice1
            $this.LblSxsNotice2.Text = $t.SxsNotice2
            $this.Grp7z.Text = $t.Grp7z
            $this.GrpIso.Text = $t.GrpIso
            $this.LblIsoFile.Text = $t.LblIsoFile
            $this.BtnBrowseIso.Text = $t.BtnBrowse
            $this.BtnExtractIso.Text = $t.BtnExtractIso
            $this.GrpManual.Text = $t.GrpManual
            $this.LblManualPath.Text = $t.LblManualPath
            $this.BtnBrowseManual.Text = $t.BtnBrowse
            $this.BtnCopyManual.Text = $t.BtnCopyManual
            $this.GrpSxsStatus.Text = $t.GrpSxsStatus
            $this.BtnGoToDownload.Text = $t.BtnGoToDownload
            $this.Refresh7zStatus()

            # Tab 3 Controls
            $this.LblFilterTitle.Text = $t.LblFilterTitle
            $this.ChkFilter2012.Text = if ($t.ChkFilter2012) { $t.ChkFilter2012 } else { "Windows 2012R2" }
            $this.ChkFilter2016.Text = if ($t.ChkFilter2016) { $t.ChkFilter2016 } else { "Windows 2016" }
            $this.ChkFilter2019.Text = if ($t.ChkFilter2019) { $t.ChkFilter2019 } else { "Windows 2019" }
            if ($this.ChkFilter2022) {
                $this.ChkFilter2022.Text = if ($t.PSObject.Properties["ChkFilter2022"] -and $t.ChkFilter2022) { $t.ChkFilter2022 } else { "Windows 2022" }
            }
            if ($this.ChkFilter2025) {
                $this.ChkFilter2025.Text = if ($t.PSObject.Properties["ChkFilter2025"] -and $t.ChkFilter2025) { $t.ChkFilter2025 } else { "Windows 2025" }
            }
            if ($this.ChkFilterWin7)  { $this.ChkFilterWin7.Text  = "Windows 7 SP1 x64" }
            if ($this.ChkFilterWin81) { $this.ChkFilterWin81.Text = "Windows 8.1 x64" }
            if ($this.ChkFilterWin10) { $this.ChkFilterWin10.Text = "Windows 10 x64" }
            if ($this.ChkFilterWin11) { $this.ChkFilterWin11.Text = "Windows 11 x64" }
            if ($this.RbOsWin7)       { $this.RbOsWin7.Text       = "Windows 7 SP1" }
            if ($this.RbOsWin81)      { $this.RbOsWin81.Text      = "Windows 8.1" }
            if ($this.RbOsWin10)      { $this.RbOsWin10.Text      = "Windows 10" }
            if ($this.RbOsWin11)      { $this.RbOsWin11.Text      = "Windows 11" }
            $this.ChkFilterPrereq.Text = if ($t.ChkFilterPrereq) { $t.ChkFilterPrereq } else { "Prerequisites" }
            $this.ChkFilterCore.Text = if ($this.SpShortTitle) { $this.SpShortTitle } elseif ($t.ChkFilterCore) { $t.ChkFilterCore } else { "SharePoint Foundation 2013" }
            $this.ChkFilterLp.Text = if ($t.ChkFilterLp) { $t.ChkFilterLp } else { "Language Packs" }
            $this.ChkFilterSql.Text = if ($t.ChkFilterSql) { $t.ChkFilterSql } else { "SQL" }
            if ($this.ChkFilterAll) {
                $this.ChkFilterAll.Text = if ($t.ChkFilterAll) { $t.ChkFilterAll } else { "Download all" }
            }
            $this.UpdateDlOsPickerButtonLabel()
            $this.RefreshOsCompatibilityStatus()
            $this.RefreshModeAndBadges()
            $this.UpdateDlAllButtonLabel()
            $this.RelayoutDownloadFilterBar()
            $this.BtnDlSelectAll.Text = $t.BtnDlSelectAll
            $this.BtnDlDeselectDone.Text = $t.BtnDlDeselectDone
            if (-not $this.IsDownloading) {
                $this.BtnStartDl.Text = $t.BtnStartDl
            }
            if ($this.BtnStopDl) {
                $this.BtnStopDl.Text = if ($t.PSObject.Properties["BtnStopDownload"] -and $t.BtnStopDownload) { $t.BtnStopDownload } elseif ($this.CurrentLanguage -like "pl*") { "Zatrzymaj pobieranie" } else { "Stop Download" }
            }
            $this.ChkFastVerify.Text = $t.ChkFastVerify
            $this.BtnOpenDl.Text = $t.BtnOpenDl
            $this.BtnGoToExtract.Text = $t.BtnGoToExtract
            $verColHdr = if ($t.ColDlVersion) { $t.ColDlVersion } else { "Version / Build" }
            $this.GridFiles.Columns["Name"].HeaderText = $t.ColDlName
            $this.GridFiles.Columns["Version"].HeaderText = $verColHdr
            $this.GridFiles.Columns["FileName"].HeaderText = $t.ColDlFile
            $this.GridFiles.Columns["Category"].HeaderText = $t.ColDlCategory
            $this.GridFiles.Columns["Size"].HeaderText = $t.ColDlSize
            $this.GridFiles.Columns["Status"].HeaderText = $t.ColDlStatus
            $this.PopulateDownloadGrid()
            $this.ApplyCategorySelection("LP")
            $this.UpdateDownloadProgressBar(0.0, 0.0, 0.0, "")

            if ($this.IsInitialized) {
                $this.RefreshExtractGrid($true)
            }

            # Tab 4 Controls (Installation Progress)
            if (-not $this.IsRunning) {
                $this.TaskTitleLabel.Text = $t.LblTaskIdleName
                $this.TaskDetailLabel.Text = $t.LblTaskIdleDetail
                $this.StartButton.Text = $t.BtnStartResume
            } else {
                $this.StartButton.Text = if ($t.PSObject.Properties["InstallerBtnResume"] -and $t.InstallerBtnResume) { $t.InstallerBtnResume } else { "Resuming..." }
            }
            $grpStepsText = [string]$t.GrpSteps
            if ($this.SpShortTitle) {
                $grpStepsText = ($grpStepsText -replace 'SharePoint Foundation 2013', $this.SpShortTitle -replace 'SharePoint 2013', $this.SpShortTitle)
            }
            $this.StepsGroupBox.Text = $grpStepsText
            if ($this.GridSteps -and $this.GridSteps.Columns.Count -ge 6) {
                $this.GridSteps.Columns["Select"].HeaderText = "[v]"
                $this.GridSteps.Columns["StepNum"].HeaderText = $t.ColStepNum
                $this.GridSteps.Columns["Name"].HeaderText = $t.ColStepName
                $this.GridSteps.Columns["Category"].HeaderText = $t.ColDlCategory
                $this.GridSteps.Columns["Version"].HeaderText = $verColHdr
                $this.GridSteps.Columns["Status"].HeaderText = $t.ColStepStatus
                if ($this.GridSteps.Columns.Contains("Restart")) {
                    $this.GridSteps.Columns["Restart"].HeaderText = if ($t.PSObject.Properties["ColStepRestart"] -and $t.ColStepRestart) { $t.ColStepRestart } else { "Restart" }
                }
            }
            if ($this.IsInitialized) {
                $this.RefreshStepsGrid()
            }

            if ($this.GrpLog) { $this.GrpLog.Text = $t.GrpLog }
            $this.RetryButton.Text = $t.BtnRetry
            $this.SkipButton.Text = $t.BtnSkip
            $this.RebootButton.Text = $t.BtnRebootNow
            if ($this.CancelRebootButton -and -not $this.CancelRebootButton.Visible) {
                $cancelFmt = if ($t.BtnCancelAutoRebootFmt) { $t.BtnCancelAutoRebootFmt } else { "Cancel Automatic Reboot ({0}s)" }
                $this.CancelRebootButton.Text = [string]::Format($cancelFmt, 15)
            }
            $this.OpenLogButton.Text = $t.BtnOpenLog
            $this.OpenFolderButton.Text = $t.BtnOpenFolder

            if ($this.ChkAutoLogon) {
                $chkFmt = if ($t.ChkAutoLogonFmt) { $t.ChkAutoLogonFmt } else { "Automatic restart & sign-in to current account ({0})" }
                $this.ChkAutoLogon.Text = [string]::Format($chkFmt, $this.CurrentAccount)
            }
            if ($this.LblAutoLogonPass) {
                $chkRight = if ($this.ChkAutoLogon) { $this.ChkAutoLogon.Left + [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkAutoLogon.Text, $this.ChkAutoLogon.Font).Width + 28 } else { 430 }
                $lblX = [math]::Max(410, $chkRight)
                $this.LblAutoLogonPass.Location = New-Object System.Drawing.Point($lblX, 8)
                $this.LblAutoLogonPass.Text = if ($t.LblAutoLogonPass) { $t.LblAutoLogonPass } else { "Account password:" }
                $lblW = [System.Windows.Forms.TextRenderer]::MeasureText($this.LblAutoLogonPass.Text, $this.LblAutoLogonPass.Font).Width + 6
                if ($this.TxtAutoLogonPass) {
                    $this.TxtAutoLogonPass.Location = New-Object System.Drawing.Point(($lblX + $lblW), 5)
                }
                if ($this.ChkShowAutoPass) {
                    $showPassX = if ($this.TxtAutoLogonPass) { $this.TxtAutoLogonPass.Right + 6 } else { $lblX + $lblW + 156 }
                    $this.ChkShowAutoPass.Location = New-Object System.Drawing.Point($showPassX, 7)
                    $this.ChkShowAutoPass.Text = if ($t.ChkShowAutoPass) { $t.ChkShowAutoPass } else { "Show" }
                    $showW = [System.Windows.Forms.TextRenderer]::MeasureText($this.ChkShowAutoPass.Text, $this.ChkShowAutoPass.Font).Width + 26
                    if ($this.LblAutoLogonStatus) {
                        $this.LblAutoLogonStatus.Location = New-Object System.Drawing.Point(($showPassX + $showW), 8)
                    }
                }
            }
            $this.UpdateAutoLogonStatusLabel()
            if ($this.LangToolTip -and (Get-Command Set-SPFieldToolTip -ErrorAction SilentlyContinue)) {
                $tt = $this.LangToolTip
                $lg = $this.CurrentLanguage
                # Header & Footer
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.LblTitle)                              -Key "SpEdition"               -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.BtnHeaderLang, $this.CmbLang, $this.LblLangPick) -Key "UiLanguage"  -Language $lg
                if ($this.BtnSupport) {
                    Set-SPFieldToolTip -ToolTip $tt -Controls @($this.BtnSupport)                        -Key "SupportProject"          -Language $lg
                }
                # Tab 1: Architecture Mode & Farm Parameters
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.RbComplete, $this.PbMode1, $this.LblCompleteDesc)       -Key "InstallModeComplete"     -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.RbStandalone, $this.PbMode2, $this.LblStandaloneDesc)   -Key "InstallModeStandalone"   -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.RbSingleServer, $this.PbMode3, $this.LblSingleDesc)     -Key "InstallModeSingleServer" -Language $lg
                if ($this.BtnPreConfigWizard) {
                    $preTipTxt = if ($lg -like "pl*") {
                        "Uruchamia Kreator Konfiguracji Produkt$([char]0x00F3)w w trybie wst$([char]0x0119)pnym (zapis i walidacja adresu SQL, aliasu 'sql-server', kont AD/SQL, baz danych, us$([char]0x0142)ug i witryny przed instalacj$([char]0x0105)). Wymagane w Trybie 3."
                    } else {
                        "Opens the SharePoint Products Configuration Wizard in pre-configuration mode (validate and save SQL address, 'sql-server' alias, AD/SQL accounts, databases, services, and site before installing). Required in Mode 3."
                    }
                    $tt.SetToolTip($this.BtnPreConfigWizard, $preTipTxt)
                    if ($this.LblPreConfigStatus) { $tt.SetToolTip($this.LblPreConfigStatus, $preTipTxt) }
                    if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) {
                        Register-SPToolTipReArm -ToolTip $tt -Control $this.BtnPreConfigWizard
                    }
                }
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkUseTrialKey, $this.CmbTrialKey, $this.LblTrialKeyHint) -Key "SharePointProductKey" -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkUseSqlKey, $this.CmbSqlKey, $this.LblSqlKeyHint)       -Key "SqlProductKey"        -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkAcceptEula)                         -Key "AcceptEula"              -Language $lg
                # Tab 2: SxS Offline (.NET 3.5)
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.TxtIsoPath, $this.LblIsoFile)          -Key "SxsIsoPath"              -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.TxtManualPath, $this.LblManualPath)    -Key "SxsManualPath"           -Language $lg
                # Tab 3: Downloads
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.BtnDlOsPicker)                         -Key "DlOsFilter"              -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkFilterCore)                         -Key "DlFilterCore"            -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkFilterLp)                           -Key "DlFilterLp"              -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkFilterSql)                          -Key "DlFilterSql"             -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.BtnDlAllFor)                           -Key "DlAllForEditions"        -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkFastVerify)                         -Key "FastVerify"              -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.GridFiles)                             -Key "DlGridSelect"            -Language $lg
                # Tab 4: Installation Progress
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkAutoLogon)                          -Key "AutoLogon"               -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.TxtAutoLogonPass, $this.LblAutoLogonPass) -Key "AutoLogonPassword"    -Language $lg
                Set-SPFieldToolTip -ToolTip $tt -Controls @($this.ChkShowAutoPass)                       -Key "ShowPasswords"           -Language $lg
                if ($this.GridSteps) {
                    if (Get-Command Hide-SPDataGridViewCellToolTip -ErrorAction SilentlyContinue) {
                        Hide-SPDataGridViewCellToolTip -Grid $this.GridSteps
                    }
                    if ($this.GridSteps.Columns.Contains("Select")) {
                        $selColTipTxt = if (Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue) {
                            Get-SPFieldTooltipText -Key "InstallStepsSelect" -Language $lg
                        } else { "" }
                        $this.GridSteps.Columns["Select"].HeaderCell.ToolTipText = $selColTipTxt
                        if ($this.GridSteps.Rows.Count -gt 0 -and (-not $this.IsInitialized)) {
                            foreach ($srTmp in $this.GridSteps.Rows) {
                                $srTmp.Cells["Select"].ToolTipText = $selColTipTxt
                            }
                        }
                    }
                }
                try { $this.RefreshLocationControls() } catch { $null = $_ }
            }
        }
        finally {
            $this.IsUpdatingLanguage = $false
        }
        $this.DoEvents()
    }

    # Switch main SharePoint edition (SPF2013, SPS2013, SPS2016, SPS2019) from the header dropdown
    $controller | Add-Member -MemberType ScriptMethod -Name "SetSpEdition" -Value {
        param([string]$EditionCode)
        if ([string]::IsNullOrWhiteSpace($EditionCode)) { return }
        $edInfo = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
            Get-SPEditionInfo -EditionCode $EditionCode
        } else { return }

        $this.IsUpdatingEdition = $true
        try {
            if ($this.IsInitialized) {
                try { $null = $this.CaptureCurrentLocationInputs() } catch { $null = $_ }
            }

            $this.SpEdition = $edInfo.Code
            $this.SpEditionTitle = $edInfo.Title
            $this.SpShortTitle = $edInfo.ShortTitle
            $this.SpFolderName = $edInfo.FolderName
            $this.SpDlSubfolder = $edInfo.DlSubfolder
            $this.SpDir = Join-Path $this.LocalWorkRoot $edInfo.FolderName
            $this.LocalSpDir = $this.SpDir
            $this.LinksFile = Join-Path $this.ConfigDir $edInfo.LinksFileName

            try {
                $newLogDir = Join-Path ($this.GetWriteSpDir()) "logs"
                if (-not (Test-Path -LiteralPath $newLogDir)) {
                    New-Item -ItemType Directory -Path $newLogDir -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $this.LogFilePath = Join-Path $newLogDir "install.log"
            } catch { $null = $_ }

            if ($this.LblTitle) {
                $this.LblTitle.Text = "$($edInfo.Title) $([char]0x25BE)"
            }
            if ($this.Form -and $this.CurrentStrings -and $this.CurrentStrings.WindowTitle) {
                $verSuffix = if ($this.InstallerVersion) { " [v$($this.InstallerVersion)]" } else { "" }
                $winTitleText = [string]$this.CurrentStrings.WindowTitle
                if ($edInfo.Title) { $winTitleText = $winTitleText -replace 'Microsoft SharePoint Foundation 2013', $edInfo.Title }
                if ($edInfo.ShortTitle) { $winTitleText = $winTitleText -replace 'SharePoint Foundation 2013', $edInfo.ShortTitle }
                $this.Form.Text = "$winTitleText$verSuffix"
            }
            if ($this.StepsGroupBox -and $this.CurrentStrings -and $this.CurrentStrings.GrpSteps) {
                $grpStepsTextEd = [string]$this.CurrentStrings.GrpSteps
                if ($edInfo.ShortTitle) {
                    $grpStepsTextEd = ($grpStepsTextEd -replace 'SharePoint Foundation 2013', $edInfo.ShortTitle -replace 'SharePoint 2013', $edInfo.ShortTitle)
                }
                $this.StepsGroupBox.Text = $grpStepsTextEd
            }
            if ($this.PnlHeader -and $edInfo.PrimaryColor) {
                try {
                    $this.PnlHeader.BackColor = [System.Drawing.ColorTranslator]::FromHtml($edInfo.PrimaryColor)
                } catch { $null = $_ }
            }
            if ($this.CtxHeaderEdition) {
                foreach ($mi in $this.CtxHeaderEdition.Items) {
                    $mi.Checked = ($mi.Tag -ieq $edInfo.Code)
                }
            }
            if ($this.ChkFilterCore) {
                $this.ChkFilterCore.Text = $edInfo.ShortTitle
                $this.RelayoutDownloadFilterBar()
            }

            if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
                try {
                    $extraEdKeys = if ($this.DownloadAllEditions -and $this.DownloadAllEditions.Count -gt 0) {
                        if (Get-Command Resolve-SPDownloadAllEditionCodes -ErrorAction SilentlyContinue) {
                            @(Resolve-SPDownloadAllEditionCodes -SelectionKeys @($this.DownloadAllEditions.Keys))
                        } else {
                            @($this.DownloadAllEditions.Keys | ForEach-Object { ([string]$_).ToUpper() -replace ':NON_EN$', '' } | Select-Object -Unique)
                        }
                    } else { @() }
                    $edCodesToLoad = @(@($edInfo.Code) + $extraEdKeys | Select-Object -Unique)
                    $allRaw = @(Get-SPLinksManifestItems -ConfigDir $this.ConfigDir -EditionCodes $edCodesToLoad -PreferredOsCode $this.DetectedOsCode | Where-Object { $null -ne $_ -and $_.PSObject.Properties['category'] })
                    foreach ($ci in $allRaw) {
                        if (-not $ci.PSObject.Properties['cultureCodes'] -and $ci.PSObject.Properties['culture'] -and $ci.culture) {
                            $ci | Add-Member -MemberType NoteProperty -Name "cultureCodes" -Value @([string]$ci.culture) -Force
                        }
                    }
                    $this.AllCatalogItems = $allRaw
                    $this.CatalogItemIndex = $null
                    $this.InvalidateSelectionCache()
                } catch {
                    $null = $_
                }
            }

            # Clear ONLY edition-dependent preparation caches; preserve DlFileIndex, PathCheckCache, and SxS caches (avoids SMB re-scan!)
            if ($this.ItemPrepCache)        { $this.ItemPrepCache.Clear() }
            if ($this.PrepStepStateCache)   { $this.PrepStepStateCache.Clear() }
            if ($this.StepPreparedCache)    { $this.StepPreparedCache.Clear() }
            if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache.Clear() }
            $this.CachedReqProofSet = $null
            $this.CachedReqProofKey = ""

            try { $this.PruneUnsupportedSpLanguages() } catch { $null = $_ }
            try { $this.UpdateDlOsPickerButtonLabel() } catch { $null = $_ }
            try { $this.RefreshOsCompatibilityStatus() } catch { $null = $_ }
            try { $this.RefreshLocationControls() } catch { $null = $_ }
            try { $this.RefreshTrialKeyControls() } catch { $null = $_ }
            try { $this.RefreshEulaControls() } catch { $null = $_ }
            try { $this.RefreshSpLanguageTiles() } catch { $null = $_ }
            try { $this.RelayoutSpLanguageTiles() } catch { $null = $_ }
            try { $this.UpdateSpLanguageTooltips() } catch { $null = $_ }
            try { $this.RefreshModeAndBadges() } catch { $null = $_ }
            try { $this.PopulateDownloadGrid($true) } catch { $null = $_ }
            try { $this.ResetInstallTabSettingsToDefault($false, $true) } catch { $null = $_ }
            if ($this.TabControl -and $this.TabInstall -and ($this.TabControl.SelectedTab -eq $this.TabInstall)) {
                try { $this.RefreshStepsGrid() } catch { $null = $_ }
            } else {
                $this.IsStepsGridDirty = $true
            }
            try { $this.SaveModeStateQuiet() } catch { $null = $_ }
        } finally {
            $this.IsUpdatingEdition = $false
        }
        try { $this.DoEvents() } catch { $null = $_ }
    }


    $controller | Add-Member -MemberType ScriptMethod -Name "AppendLog" -Value {
        param([string]$Text, [string]$Type = "Info", [bool]$SkipConsole = $false)
        if (-not $SkipConsole) {
            $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            if ($this.LogFilePath) {
                Add-Content -Path $this.LogFilePath -Value "[$ts] [$Type] $Text" -Encoding UTF8 -ErrorAction SilentlyContinue
            }
            try {
                switch ($Type) {
                    "Success" { Write-Host "[$ts] $Text" -ForegroundColor Green }
                    "Warning" { Write-Host "[$ts] $Text" -ForegroundColor Yellow }
                    "Error"   { Write-Host "[$ts] $Text" -ForegroundColor Red }
                    "Cyan"    { Write-Host "[$ts] $Text" -ForegroundColor Cyan }
                    default   { Write-Host "[$ts] $Text" }
                }
            } catch { $null = $_ }
        }
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetCurrentTask" -Value {
        param([string]$Title, [string]$Detail = "")
        $this.TaskTitleLabel.Text = $Title
        if ($Detail) { $this.TaskDetailLabel.Text = $Detail }
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetStepProgressWeight" -Value {
        param($StepObj)
        if (-not $StepObj) { return 2.0 }
        if ($StepObj.IsDynamicRestart) { return 2.0 }
        $k = if ($StepObj.Key) { [string]$StepObj.Key } elseif ($StepObj.Id) { [string]$StepObj.Id } else { "" }
        switch -Wildcard ($k) {
            "sp-cu-update"                  { return 36.0 }
            "sp-install*"                   { return 24.0 }
            "sql-install"                   { return 20.0 }
            "psconfig"                      { return 16.0 }
            "sql-cu-update"                 { return 12.0 }
            "lp-install-*"                  { return 10.0 }
            "install-netfx48"               { return 12.0 }
            "enable-netfx35"                { return 8.0 }
            "install-adds-environment"      { return 10.0 }
            "sp-postconfig-verify-and-site" { return 9.0 }
            "ssms-install"                  { return 10.0 }
            "prep-sp-core"                  { return 8.0 }
            "prep-sql-installer"            { return 7.0 }
            "prep-sp-sp1-mark2"             { return 6.0 }
            "prep-lp-*"                     { return 4.0 }
            "prep-*"                        { return 2.5 }
            "kb*"                           { return 10.0 }
            "role-*"                        { return 5.0 }
            "prereq-*"                      { return 4.0 }
            "proofing-*"                    { return 2.5 }
            default                         { return 3.0 }
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshOverallProgress" -Value {
        param([bool]$DoUiEvents = $true)
        if (-not $this.OverallProgressBar) {
            if ($DoUiEvents) { $this.DoEvents() }
            return
        }
        $totWeight = 0.0
        $doneWeight = 0.0
        $totSteps = 0
        $doneSteps = 0
        if ($this.GridSteps -and $this.GridSteps.Rows.Count -gt 0) {
            foreach ($r in $this.GridSteps.Rows) {
                $sObj = $r.Tag
                if (-not $sObj) { continue }
                $sKey = if ($sObj.Key) { [string]$sObj.Key } else { [string]$sObj.Id }
                $stCode = if ($sKey -and $this.StepStatusMap.ContainsKey($sKey)) { [string]$this.StepStatusMap[$sKey].Status } else { "TODO" }
                $isDone = ($stCode -in @("ok", "applied_by_system", "skipped", "APPLIED", "APPLIED BY SYSTEM"))
                $isActive = (($this.ActiveStepKey -and $this.ActiveStepKey -eq $sKey) -or ($stCode -in @("running", "active", "IN PROGRESS")))
                $isChk = [bool]$r.Cells["Select"].Value
                if (-not ($isChk -or $isDone -or $isActive)) { continue }

                $w = [double]($this.GetStepProgressWeight($sObj))
                $totWeight += $w
                $totSteps++
                if ($isDone) {
                    $doneWeight += $w
                    $doneSteps++
                } elseif ($isActive) {
                    $subP = [math]::Max(0.0, [math]::Min(100.0, [double]$this.CurrentSubProgressPct))
                    $doneWeight += ($w * ($subP / 100.0))
                }
            }
        }
        $overallPct = if ($totWeight -gt 0.0) { [math]::Max(0.0, [math]::Min(100.0, ($doneWeight * 100.0) / $totWeight)) } else { 0.0 }
        $barVal = [int][math]::Max(0, [math]::Min(1000, [math]::Round($overallPct * 10.0)))
        if ($this.OverallProgressBar.Style -ne [System.Windows.Forms.ProgressBarStyle]::Continuous) {
            $this.OverallProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        }
        if ($this.OverallProgressBar.Value -ne $barVal) {
            $this.OverallProgressBar.Value = $barVal
        }
        if ($this.OverallStatusLabel) {
            $ovPrefix = if ($this.CurrentStrings -and $this.CurrentStrings.PSObject.Properties["LblOverallPrefix"] -and $this.CurrentStrings.LblOverallPrefix) { $this.CurrentStrings.LblOverallPrefix } elseif ($this.CurrentLanguage -like "pl*") { "Og$([char]0x00F3)$([char]0x0142)em" } else { "Overall" }
            $ovText = ("{0}: {1:0.0}% ({2}/{3})" -f $ovPrefix, $overallPct, $doneSteps, $totSteps)
            if ($this.OverallStatusLabel.Text -ne $ovText) {
                $this.OverallStatusLabel.Text = $ovText
            }
        }
        if ($DoUiEvents) { $this.DoEvents() }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetSubProgress" -Value {
        param([double]$Percent, [string]$StatusText = "", [string]$DetailText = "")
        if ($this.CurrentProgressBar.Maximum -ne 1000) {
            $this.CurrentProgressBar.Maximum = 1000
        }
        if ($this.CurrentProgressBar.Style -ne [System.Windows.Forms.ProgressBarStyle]::Continuous) {
            $this.CurrentProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        }
        $clampedPct = [math]::Max(0.0, [math]::Min(100.0, $Percent))
        $this.CurrentSubProgressPct = $clampedPct
        $val = [int][math]::Max(0, [math]::Min(1000, [math]::Round($clampedPct * 10.0)))
        if ($this.CurrentProgressBar.Value -ne $val) {
            $this.CurrentProgressBar.Value = $val
        }
        if ($DetailText -and $this.TaskDetailLabel.Text -ne $DetailText) {
            $this.TaskDetailLabel.Text = $DetailText
        }
        if ($StatusText) {
            $formattedSt = if ($StatusText -match '\d+(\.\d+)?%') {
                $StatusText
            } else {
                ("[{0:0.#}%] {1}" -f $clampedPct, $StatusText)
            }
            if ($this.CurrentStatusLabel.Text -ne $formattedSt) {
                $this.CurrentStatusLabel.Text = $formattedSt
            }
        }
        $this.RefreshOverallProgress($false)
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetSubProgressMarquee" -Value {
        param([string]$StatusText = "", [string]$DetailText = "")
        if ($this.CurrentProgressBar.Style -ne [System.Windows.Forms.ProgressBarStyle]::Marquee) {
            $this.CurrentProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
            $this.CurrentProgressBar.MarqueeAnimationSpeed = 30
        }
        if ($DetailText -and $this.TaskDetailLabel.Text -ne $DetailText) {
            $this.TaskDetailLabel.Text = $DetailText
        }
        if ($StatusText -and $this.CurrentStatusLabel.Text -ne $StatusText) {
            $this.CurrentStatusLabel.Text = $StatusText
        }
        $this.RefreshOverallProgress($false)
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "DoEvents" -Value {
        try { [ConsoleQuickEditHelper]::DisableQuickEdit() } catch { $null = $_ }
        [System.Windows.Forms.Application]::DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "WaitExtractWithProgress" -Value {
        param($Process, [string]$DestDir, [string]$SourceFile, [string]$Label = "Extracting", [double]$ExpansionRatio = 1.25, [double]$BasePct = 0.0, [double]$MaxPct = 99.0)
        if (-not $Process) { return }
        $srcBytes = 0L
        if ($SourceFile -and (Test-Path -LiteralPath $SourceFile -ErrorAction SilentlyContinue)) {
            try { $srcBytes = [long](Get-Item -LiteralPath $SourceFile -ErrorAction SilentlyContinue).Length } catch { $srcBytes = 0L }
        }
        $expectedOutBytes = if ($srcBytes -gt 0L) { [double]$srcBytes * [math]::Max(0.5, $ExpansionRatio) } else { 104857600.0 }
        $t0 = [datetime]::Now
        $swScan = [System.Diagnostics.Stopwatch]::StartNew()
        $span = [math]::Max(1.0, ($MaxPct - $BasePct))
        $this.SetSubProgress([math]::Max(1.0, $BasePct), "$Label...")
        while (-not $Process.HasExited) {
            if ($swScan.ElapsedMilliseconds -ge 350) {
                $swScan.Restart()
                $outBytes = 0L
                $fCount = 0
                if ($DestDir -and (Test-Path -LiteralPath $DestDir -ErrorAction SilentlyContinue)) {
                    try {
                        foreach ($fi in [System.IO.Directory]::EnumerateFiles($DestDir, "*", [System.IO.SearchOption]::AllDirectories)) {
                            $fCount++
                            try { $outBytes += ([System.IO.FileInfo]$fi).Length } catch { $null = $_ }
                        }
                    } catch { $null = $_ }
                }
                $rawFrac = if ($expectedOutBytes -gt 0) { [math]::Min(0.96, ($outBytes / $expectedOutBytes)) } else { 0.1 }
                $elSec = [int]([datetime]::Now - $t0).TotalSeconds
                if ($rawFrac -lt 0.05 -and $elSec -gt 1) {
                    $rawFrac = [math]::Min(0.25, $elSec * 0.015)
                }
                $curP = $BasePct + ($span * $rawFrac)
                $mbOut = [math]::Round($outBytes / 1MB, 1)
                $mins = [int][math]::Floor($elSec / 60)
                $secs = $elSec % 60
                $timeTag = if ($mins -gt 0) { "${mins}m ${secs}s" } else { "${secs}s" }
                $stTxt = if ($fCount -gt 0) { "$Label — $mbOut MB ($fCount files, $timeTag)" } else { "$Label ($timeTag)..." }
                $this.SetSubProgress($curP, $stTxt)
            }
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 30
        }
        [System.Windows.Forms.Application]::DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "Run7zWithProgress" -Value {
        param([string]$SevenZipExe, [string]$Mode, [string]$ArchivePath, [string]$DestDir, [string]$ExtraArgs = "", [string]$Label = "Extracting", [double]$BasePct = 0.0, [double]$MaxPct = 99.0)
        $progLog = Join-Path $env:TEMP ("sp_7zp_" + [guid]::NewGuid().ToString("N").Substring(0, 8) + ".log")
        $argStr = "$Mode `"$ArchivePath`" -o`"$DestDir`" -aoa -bso0 -bsp1 $ExtraArgs".Trim()
        $span = [math]::Max(1.0, ($MaxPct - $BasePct))
        $t0 = [datetime]::Now
        $swPoll = [System.Diagnostics.Stopwatch]::StartNew()
        $lastPct7z = 0
        $archMb = try { [math]::Round((Get-Item -LiteralPath $ArchivePath -ErrorAction SilentlyContinue).Length / 1MB, 1) } catch { 0 }
        $this.SetSubProgress([math]::Max(1.0, $BasePct), "$Label ($archMb MB)...")
        try {
            $p7 = Start-Process -FilePath $SevenZipExe -ArgumentList $argStr -RedirectStandardOutput $progLog -WindowStyle Hidden -PassThru
            while (-not $p7.HasExited) {
                if ($swPoll.ElapsedMilliseconds -ge 200) {
                    $swPoll.Restart()
                    if (Test-Path -LiteralPath $progLog -ErrorAction SilentlyContinue) {
                        try {
                            $fs = [System.IO.File]::Open($progLog, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
                            try {
                                if ($fs.Length -gt 0) {
                                    $readLen = [int][math]::Min(1024L, $fs.Length)
                                    $null = $fs.Seek(-$readLen, [System.IO.SeekOrigin]::End)
                                    $buf = New-Object byte[] $readLen
                                    $got = $fs.Read($buf, 0, $readLen)
                                    $tailTxt = [System.Text.Encoding]::UTF8.GetString($buf, 0, $got)
                                    $mAll = [regex]::Matches($tailTxt, '(\d{1,3})%(?:\s+\d+)?(?:\s+-\s+([^\r\n]+))?')
                                    if ($mAll.Count -gt 0) {
                                        $lastM = $mAll[$mAll.Count - 1]
                                        $pVal = [int]$lastM.Groups[1].Value
                                        if ($pVal -ge $lastPct7z -and $pVal -le 100) {
                                            $lastPct7z = $pVal
                                        }
                                        $curFile = if ($lastM.Groups[2].Success) { Split-Path -Leaf ($lastM.Groups[2].Value.Trim()) } else { "" }
                                        $mapped = $BasePct + ($span * ([math]::Min(99, $lastPct7z) / 100.0))
                                        $elSec = [int]([datetime]::Now - $t0).TotalSeconds
                                        $timeTag = if ($elSec -ge 60) { "$([int][math]::Floor($elSec / 60))m $($elSec % 60)s" } else { "${elSec}s" }
                                        $filePart = if ($curFile) { " -> $curFile" } else { "" }
                                        $this.SetSubProgress($mapped, "$Label$filePart ($timeTag)")
                                    }
                                }
                            } finally {
                                $fs.Dispose()
                            }
                        } catch { $null = $_ }
                    }
                }
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 25
            }
            $p7.WaitForExit()
            return $p7.ExitCode
        } finally {
            Remove-Item -LiteralPath $progLog -Force -ErrorAction SilentlyContinue
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "WaitProcessResponsive" -Value {
        param($Process)
        if (-not $Process) { return }
        while (-not $Process.HasExited) {
            [System.Windows.Forms.Application]::DoEvents()
            Start-Sleep -Milliseconds 20
        }
        [System.Windows.Forms.Application]::DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SelectTab" -Value {
        param([int]$Index)
        if ($this.TabControl.TabPages.Count -gt 0) {
            if ($Index -ge $this.TabControl.TabPages.Count) {
                $this.TabControl.SelectedIndex = ($this.TabControl.TabPages.Count - 1)
            } elseif ($Index -ge 0) {
                $this.TabControl.SelectedIndex = $Index
            }
        }
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetMode" -Value {
        param([string]$Mode)
        $clientOsSet = @("WIN7SP1", "WIN81", "WIN10", "WIN11")
        $isClientWg = ((-not $this.IsDomainJoined) -and ($this.AutoDetectedOsCode -in $clientOsSet) -and ($this.DetectedOsCode -in $clientOsSet))
        $edNoStandalone = ($this.SpEdition -in @("SPS2016", "SPS2019", "SPSSE"))

        if (-not $this.IsDomainJoined -and $Mode -match '^(1|complete)$') {
            $Mode = if ($isClientWg) { "2" } else { "3" }
        }
        if (($this.IsDomainController -or $edNoStandalone) -and $Mode -match '^(2|stand-alone|standalone)$') {
            $Mode = "3"
        }
        if ($isClientWg -and $Mode -match '^(3|single-server-farm|singleserver)$') {
            $Mode = "2"
        }
        $this.CurrentMode = $Mode
        switch -Regex ($Mode) {
            '^(1|complete)$' {
                if ($this.RbComplete) { $this.RbComplete.Checked = $true }
                $this.CurrentModeNumber = "1"
            }
            '^(2|stand-alone|standalone)$' {
                if ($this.RbStandalone) { $this.RbStandalone.Checked = $true }
                $this.CurrentModeNumber = "2"
            }
            '^(3|single-server-farm|singleserver)$' {
                if ($this.RbSingleServer) { $this.RbSingleServer.Checked = $true }
                $this.CurrentModeNumber = "3"
            }
        }
        $this.ResetInstallTabSettingsToDefault($false)
        $this.RefreshModeAndBadges()
        $this.SyncModeDownloadCategories($true)
        $this.DoEvents()
    }


    $controller | Add-Member -MemberType ScriptMethod -Name "StartBackgroundWork" -Value {
        param(
            [scriptblock]$WorkScript,
            [hashtable]$Parameters = @{},
            [scriptblock]$OnProgress = $null,
            [scriptblock]$OnCompleted = $null,
            [scriptblock]$OnError = $null,
            [scriptblock]$OnFinally = $null
        )
        return (Start-SPGuiBackgroundWork -WorkScript $WorkScript -Parameters $Parameters -OnProgress $OnProgress -OnCompleted $OnCompleted -OnError $OnError -OnFinally $OnFinally -WorkerList $this.BgWorkers)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RelayoutFooterControls" -Value {
        try {
            if (-not $this.PnlFooter -or -not $this.CloseButton) { return }
            $rightEdge = $this.CloseButton.Left
            if ($this.BtnSupport) {
                $measuredW = [System.Windows.Forms.TextRenderer]::MeasureText([string]$this.BtnSupport.Text, $this.BtnSupport.Font).Width
                $iconPad = if ($this.BtnSupport.Image) { 42 } else { 22 }
                $btnW = [math]::Max(136, [math]::Min(250, ($measuredW + $iconPad)))
                $this.BtnSupport.Width = $btnW
                $this.BtnSupport.Left = [math]::Max(200, ($this.CloseButton.Left - $btnW - 10))
                $rightEdge = $this.BtnSupport.Left
            }
            if ($this.LblFooterUser) {
                $maxUserW = [math]::Max(120, ($rightEdge - $this.LblFooterUser.Left - 14))
                $this.LblFooterUser.MaximumSize = New-Object System.Drawing.Size($maxUserW, 20)
            }
        } catch { $null = $_ }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenSupportDialog" -Value {
        if (-not [System.Environment]::UserInteractive) { return }
        $t = $this.CurrentStrings
        $isPl = ($this.CurrentLanguage -like "pl*")
        $supportUrl = if (Get-Command Get-SPSupportProjectUrl -ErrorAction SilentlyContinue) {
            Get-SPSupportProjectUrl
        } else {
            "https://buycoffee.to/jaroslaw-huba"
        }

        $strTitle = if ($t -and $t.PSObject.Properties["SupportDialogTitle"] -and $t.SupportDialogTitle) {
            [string]$t.SupportDialogTitle
        } elseif ($isPl) {
            "Wesprzyj projekt - buycoffee.to"
        } else {
            "Support the Project - buycoffee.to"
        }
        $strHeader = if ($t -and $t.PSObject.Properties["SupportDialogHeader"] -and $t.SupportDialogHeader) {
            [string]$t.SupportDialogHeader
        } elseif ($isPl) {
            "Wesprzyj rozw$([char]0x00F3)j sp-installer"
        } else {
            "Support sp-installer Development"
        }
        $strDesc = if ($t -and $t.PSObject.Properties["SupportDialogDesc"] -and $t.SupportDialogDesc) {
            [string]$t.SupportDialogDesc
        } elseif ($isPl) {
            "Ten instalator jest darmowym projektem open-source. Je$([char]0x015B)li zaoszcz$([char]0x0119)dzi$([char]0x0142) Ci czas przy wdra$([char]0x017C)aniu SharePoint, mo$([char]0x017C)esz postawi$([char]0x0107) autorowi kaw$([char]0x0119) - otwieraj$([char]0x0105)c link lub skanuj$([char]0x0105)c kod QR telefonem (dzia$([char]0x0142)a r$([char]0x00F3)wnie$([char]0x017C) na serwerach bez internetu)."
        } else {
            "This installer is a free, open-source project. If it saved you time deploying SharePoint, you can buy the author a coffee by opening the link or scanning the QR code with your phone (works even on offline servers)."
        }
        $strQrHint = if ($t -and $t.PSObject.Properties["SupportDialogQrHint"] -and $t.SupportDialogQrHint) {
            [string]$t.SupportDialogQrHint
        } elseif ($isPl) {
            "Zeskanuj ten kod QR aparatem w telefonie"
        } else {
            "Scan this QR code with your phone camera"
        }
        $strBtnOpen = if ($t -and $t.PSObject.Properties["SupportBtnOpenBrowser"] -and $t.SupportBtnOpenBrowser) {
            [string]$t.SupportBtnOpenBrowser
        } elseif ($isPl) {
            "Otw$([char]0x00F3)rz w przegl$([char]0x0105)darce"
        } else {
            "Open in Browser"
        }
        $strBtnCopy = if ($t -and $t.PSObject.Properties["SupportBtnCopyLink"] -and $t.SupportBtnCopyLink) {
            [string]$t.SupportBtnCopyLink
        } elseif ($isPl) {
            "Kopiuj link"
        } else {
            "Copy Link"
        }
        $strBtnClose = if ($t -and $t.PSObject.Properties["BtnClose"] -and $t.BtnClose) {
            [string]$t.BtnClose
        } elseif ($isPl) {
            "Zamknij"
        } else {
            "Close"
        }
        $strCopied = if ($t -and $t.PSObject.Properties["SupportLinkCopied"] -and $t.SupportLinkCopied) {
            [string]$t.SupportLinkCopied
        } elseif ($isPl) {
            "Skopiowano link do schowka: $supportUrl"
        } else {
            "Link copied to clipboard: $supportUrl"
        }
        $strOpenFail = if ($t -and $t.PSObject.Properties["SupportBrowserOpenFailed"] -and $t.SupportBrowserOpenFailed) {
            [string]$t.SupportBrowserOpenFailed
        } elseif ($isPl) {
            "Nie uda$([char]0x0142)o si$([char]0x0119) otworzy$([char]0x0107) przegl$([char]0x0105)darki na tym serwerze. Link zosta$([char]0x0142) skopiowany do schowka - zeskanuj kod QR lub wklej go na innym urz$([char]0x0105)dzeniu."
        } else {
            "Could not open browser on this server. The link was copied to the clipboard - scan the QR code or paste it on another device."
        }

        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = $strTitle
        $dlg.ClientSize = New-Object System.Drawing.Size(520, 540)
        $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
        $dlg.MaximizeBox = $false
        $dlg.MinimizeBox = $false
        $dlg.ShowInTaskbar = $false
        $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
        $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 9)
        $dlg.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Dpi

        $pnlTop = New-Object System.Windows.Forms.Panel
        $pnlTop.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlTop.Height = 64
        $pnlTop.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
        $dlg.Controls.Add($pnlTop)

        if (Get-Command New-SPBuyCoffeeIconBitmap -ErrorAction SilentlyContinue) {
            try {
                $pbIcon = New-Object System.Windows.Forms.PictureBox
                $pbIcon.Location = New-Object System.Drawing.Point(16, 16)
                $pbIcon.Size = New-Object System.Drawing.Size(32, 32)
                $pbIcon.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::CenterImage
                $pbIcon.BackColor = [System.Drawing.Color]::Transparent
                $pbIcon.Image = New-SPBuyCoffeeIconBitmap -Size 32 -ColorWhite
                $pnlTop.Controls.Add($pbIcon)
            } catch { $null = $_ }
        }

        $lblHdr = New-Object System.Windows.Forms.Label
        $lblHdr.Location = New-Object System.Drawing.Point(58, 10)
        $lblHdr.Size = New-Object System.Drawing.Size(446, 24)
        $lblHdr.AutoEllipsis = $true
        $lblHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 11.5, [System.Drawing.FontStyle]::Bold)
        $lblHdr.ForeColor = [System.Drawing.Color]::White
        $lblHdr.Text = $strHeader
        $pnlTop.Controls.Add($lblHdr)

        $lblSubHdr = New-Object System.Windows.Forms.Label
        $lblSubHdr.Location = New-Object System.Drawing.Point(59, 36)
        $lblSubHdr.Size = New-Object System.Drawing.Size(445, 18)
        $lblSubHdr.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
        $lblSubHdr.ForeColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
        $lblSubHdr.Text = "buycoffee.to/jaroslaw-huba"
        $pnlTop.Controls.Add($lblSubHdr)

        $pnlBottom = New-Object System.Windows.Forms.Panel
        $pnlBottom.Dock = [System.Windows.Forms.DockStyle]::Bottom
        $pnlBottom.Height = 56
        $pnlBottom.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
        $dlg.Controls.Add($pnlBottom)

        $pnlBottomSep = New-Object System.Windows.Forms.Panel
        $pnlBottomSep.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlBottomSep.Height = 1
        $pnlBottomSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
        $pnlBottom.Controls.Add($pnlBottomSep)

        $pnlBody = New-Object System.Windows.Forms.Panel
        $pnlBody.Dock = [System.Windows.Forms.DockStyle]::Fill
        $pnlBody.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
        $dlg.Controls.Add($pnlBody)
        $pnlBody.BringToFront()

        $lblDesc = New-Object System.Windows.Forms.Label
        $lblDesc.Location = New-Object System.Drawing.Point(20, 12)
        $lblDesc.Size = New-Object System.Drawing.Size(480, 68)
        $lblDesc.Font = New-Object System.Drawing.Font("Segoe UI", 9)
        $lblDesc.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        $lblDesc.Text = $strDesc
        $pnlBody.Controls.Add($lblDesc)

        $pnlQrCard = New-Object System.Windows.Forms.Panel
        $pnlQrCard.Location = New-Object System.Drawing.Point(141, 86)
        $pnlQrCard.Size = New-Object System.Drawing.Size(238, 238)
        $pnlQrCard.BackColor = [System.Drawing.Color]::White
        $pnlQrCard.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
        $pnlBody.Controls.Add($pnlQrCard)

        $pbQr = New-Object System.Windows.Forms.PictureBox
        $pbQr.Location = New-Object System.Drawing.Point(7, 7)
        $pbQr.Size = New-Object System.Drawing.Size(222, 222)
        $pbQr.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::CenterImage
        $pbQr.BackColor = [System.Drawing.Color]::White
        if (Get-Command New-SPSupportQrBitmap -ErrorAction SilentlyContinue) {
            try { $pbQr.Image = New-SPSupportQrBitmap -ModulePixels 6 -QuietZoneModules 4 } catch { $null = $_ }
        }
        $pnlQrCard.Controls.Add($pbQr)

        $lblQrHint = New-Object System.Windows.Forms.Label
        $lblQrHint.Location = New-Object System.Drawing.Point(20, 330)
        $lblQrHint.Size = New-Object System.Drawing.Size(480, 20)
        $lblQrHint.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $lblQrHint.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
        $lblQrHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
        $lblQrHint.Text = $strQrHint
        $pnlBody.Controls.Add($lblQrHint)

        $lblStatus = New-Object System.Windows.Forms.Label
        $lblStatus.Location = New-Object System.Drawing.Point(20, 380)
        $lblStatus.Size = New-Object System.Drawing.Size(480, 34)
        $lblStatus.TextAlign = [System.Drawing.ContentAlignment]::TopCenter
        $lblStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(5, 150, 105)
        $lblStatus.Text = ""
        $pnlBody.Controls.Add($lblStatus)

        $dialogCtx = [PSCustomObject]@{
            Url          = $supportUrl
            StatusLabel  = $lblStatus
            CopiedText   = $strCopied
            OpenFailText = $strOpenFail
        }

        $openUrlAction = {
            param($s, $e)
            $ctx = if ($s -and $s.Tag) { $s.Tag } else { $null }
            if (-not $ctx) { return }
            try {
                $psi = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName = $ctx.Url
                $psi.UseShellExecute = $true
                [void][System.Diagnostics.Process]::Start($psi)
            } catch {
                try { [System.Windows.Forms.Clipboard]::SetText($ctx.Url) } catch {
                    try { $ctx.Url | clip.exe } catch { $null = $_ }
                }
                if ($ctx.StatusLabel) {
                    $ctx.StatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
                    $ctx.StatusLabel.Text = $ctx.OpenFailText
                }
            }
        }

        $lnkUrl = New-Object System.Windows.Forms.LinkLabel
        $lnkUrl.Location = New-Object System.Drawing.Point(20, 352)
        $lnkUrl.Size = New-Object System.Drawing.Size(480, 24)
        $lnkUrl.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $lnkUrl.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10, [System.Drawing.FontStyle]::Bold)
        $lnkUrl.LinkColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
        $lnkUrl.ActiveLinkColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
        $lnkUrl.VisitedLinkColor = [System.Drawing.Color]::FromArgb(0, 114, 198)
        $lnkUrl.Text = $supportUrl
        $lnkUrl.Tag = $dialogCtx
        $lnkUrl.Add_LinkClicked($openUrlAction)
        $pnlBody.Controls.Add($lnkUrl)

        $btnOpenWeb = New-Object System.Windows.Forms.Button
        $btnOpenWeb.Text = $strBtnOpen
        $btnOpenWeb.UseMnemonic = $false
        $btnOpenWeb.Location = New-Object System.Drawing.Point(16, 11)
        $btnOpenWeb.Size = New-Object System.Drawing.Size(205, 34)
        $btnOpenWeb.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
        $btnOpenWeb.BackColor = [System.Drawing.Color]::FromArgb(255, 221, 0)
        $btnOpenWeb.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
        $btnOpenWeb.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnOpenWeb.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
        $btnOpenWeb.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(250, 204, 21)
        $btnOpenWeb.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnOpenWeb.Tag = $dialogCtx
        $btnOpenWeb.Add_Click($openUrlAction)
        $pnlBottom.Controls.Add($btnOpenWeb)

        $btnCopyUrl = New-Object System.Windows.Forms.Button
        $btnCopyUrl.Text = $strBtnCopy
        $btnCopyUrl.UseMnemonic = $false
        $btnCopyUrl.Location = New-Object System.Drawing.Point(231, 11)
        $btnCopyUrl.Size = New-Object System.Drawing.Size(155, 34)
        $btnCopyUrl.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
        $btnCopyUrl.BackColor = [System.Drawing.Color]::White
        $btnCopyUrl.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
        $btnCopyUrl.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnCopyUrl.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
        $btnCopyUrl.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnCopyUrl.Tag = $dialogCtx
        $btnCopyUrl.Add_Click({
            param($s, $e)
            $ctx = if ($s -and $s.Tag) { $s.Tag } else { $null }
            if (-not $ctx) { return }
            try { [System.Windows.Forms.Clipboard]::SetText($ctx.Url) } catch {
                try { $ctx.Url | clip.exe } catch { $null = $_ }
            }
            if ($ctx.StatusLabel) {
                $ctx.StatusLabel.ForeColor = [System.Drawing.Color]::FromArgb(5, 150, 105)
                $ctx.StatusLabel.Text = $ctx.CopiedText
            }
        })
        $pnlBottom.Controls.Add($btnCopyUrl)

        $btnCloseDlg = New-Object System.Windows.Forms.Button
        $btnCloseDlg.Text = $strBtnClose
        $btnCloseDlg.UseMnemonic = $false
        $btnCloseDlg.Location = New-Object System.Drawing.Point(396, 11)
        $btnCloseDlg.Size = New-Object System.Drawing.Size(108, 34)
        $btnCloseDlg.BackColor = [System.Drawing.Color]::White
        $btnCloseDlg.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        $btnCloseDlg.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnCloseDlg.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
        $btnCloseDlg.Cursor = [System.Windows.Forms.Cursors]::Hand
        $btnCloseDlg.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $pnlBottom.Controls.Add($btnCloseDlg)
        $dlg.CancelButton = $btnCloseDlg

        try {
            [void]$dlg.ShowDialog($this.Form)
        } finally {
            if (Get-Command Dispose-SPGuiResources -ErrorAction SilentlyContinue) {
                Dispose-SPGuiResources -Form $dlg
            }
            try { $dlg.Dispose() } catch { $null = $_ }
        }
    }
}

function Initialize-SPGuiTabLogsEvents {
    $form.Add_FormClosing({
        param($srcObj, $e)
        $c = $script:ActiveGUIController
        if ($c) {
            if ($c.AutoLogonDebounceTimer -and $c.AutoLogonDebounceTimer.Enabled) {
                $c.AutoLogonDebounceTimer.Stop()
                $c.SyncAutoLogonRegistry()
            }
            $c.FlushPendingLanguageSync($false)
        }
        if ($c -and ($c.IsRunning -or $c.IsDownloading) -and (-not $c.AllowProgrammaticClose) -and $e.CloseReason -eq [System.Windows.Forms.CloseReason]::UserClosing) {
            $t = $c.CurrentStrings
            $msg = if ($c.IsRunning) {
                if ($t -and $t.ConfirmAbortInstallMsg) {
                    $t.ConfirmAbortInstallMsg
                } elseif ($c.CurrentLanguage -like "pl*") {
                    "Trwa instalacja lub konfiguracja SharePoint.`n`nCzy na pewno chcesz przerwac dzialanie instalatora i zamknac okno?"
                } else {
                    "SharePoint installation or configuration is currently in progress.`n`nAre you sure you want to abort the installer and close the window?"
                }
            } else {
                if ($t -and $t.ConfirmAbortBusyMsg) {
                    $t.ConfirmAbortBusyMsg
                } elseif ($c.CurrentLanguage -like "pl*") {
                    "Trwa pobieranie lub wypakowywanie pakietow.`n`nCzy na pewno chcesz przerwac operacje i zamknac okno?"
                } else {
                    "Package download or extraction is currently in progress.`n`nAre you sure you want to abort the operation and close the window?"
                }
            }
            $ttl = if ($t -and $t.ConfirmAbortInstallTitle) {
                $t.ConfirmAbortInstallTitle
            } elseif ($c.CurrentLanguage -like "pl*") {
                "Potwierdzenie zamkniecia instalatora"
            } else {
                "Confirm Installer Exit"
            }
            $ans = [System.Windows.Forms.MessageBox]::Show(
                $c.Form,
                $msg,
                $ttl,
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning,
                [System.Windows.Forms.MessageBoxDefaultButton]::Button2
            )
            if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) {
                $e.Cancel = $true
                return
            }
            if ($c.IsDownloading) {
                $c.CancelDownloadRequested = $true
                if ($c.ActiveDownloadRequest) {
                    try { $c.ActiveDownloadRequest.Abort() } catch { $null = $_ }
                }
                # Defer Form.Close until the download loop unwinds cleanly (prevents ObjectDisposedException inside DoEvents)
                $c.PendingCloseAfterAbort = $true
                $e.Cancel = $true
                return
            }
            $c.AllowProgrammaticClose = $true
        }
    })

    $form.Add_FormClosed({
        $c = $script:ActiveGUIController
        if ($c -and $c.AutoLogonDebounceTimer) {
            try {
                $c.AutoLogonDebounceTimer.Stop()
                $c.AutoLogonDebounceTimer.Dispose()
                $c.AutoLogonDebounceTimer = $null
            } catch { $null = $_ }
        }
        if ($c -and $c.LangSyncTimer) {
            try {
                $c.LangSyncTimer.Stop()
                $c.LangSyncTimer.Dispose()
                $c.LangSyncTimer = $null
            } catch { $null = $_ }
        }
        if ($c -and $c.AutoLogonExpiryTimer) {
            try {
                $c.AutoLogonExpiryTimer.Stop()
                $c.AutoLogonExpiryTimer.Dispose()
                $c.AutoLogonExpiryTimer = $null
            } catch { $null = $_ }
        }
        # Cancel and dispose any running Runspace background workers
        if ($c -and $c.BgWorkers) {
            foreach ($bw in @($c.BgWorkers)) {
                try { Stop-SPGuiBackgroundWork -Handle $bw } catch { $null = $_ }
            }
            try { $c.BgWorkers.Clear() } catch { $null = $_ }
        }
        # Safety net: never leave Winlogon AutoAdminLogon armed when closing GUI without a confirmed reboot/logoff
        if ($c -and (-not $c.KeepArmedAutoLogonOnClose) -and (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue)) {
            $null = Disable-SPWinlogonAutoLogon -StateDir $c.StateDir -AccountName ([string]$c.CurrentAccount) -OnlyIfArmedByInstaller
        }
        # Centralized disposal of custom Fonts, Images, ToolTips, Timers, and ContextMenuStrips
        if ($c -and (Get-Command Dispose-SPGuiResources -ErrorAction SilentlyContinue)) {
            Dispose-SPGuiResources -Form $c.Form -Disposables $c.Disposables
        }
    })


    $btnOpenLog.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.LogFilePath -and (Test-Path $c.LogFilePath)) {
            Start-Process notepad.exe -ArgumentList "`"$($c.LogFilePath)`""
        }
    })

    $btnOpenFolder.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and (Test-Path $c.ParentDir)) {
            Start-Process explorer.exe -ArgumentList "`"$($c.ParentDir)`""
        }
    })

    if ($btnSupport) {
        $btnSupport.Add_Click({
            $c = $script:ActiveGUIController
            if ($c) { $c.OpenSupportDialog() }
        })
    }

    if ($pnlFooter) {
        $pnlFooter.Add_Resize({
            $c = $script:ActiveGUIController
            if ($c) { $c.RelayoutFooterControls() }
        })
    }

    $btnClose.Add_Click({
        $c = $script:ActiveGUIController
        if ($c -and $c.Form) { $c.Form.Close() }
    })

}
