<#
.SYNOPSIS
    Tab 4 (Installation Steps Grid, AutoLogon, Progress Cards & Pipeline Controls) controls, methods, and events.
.NOTES
    Module:   Tab.Install.ps1 (dot-sourced inside New-SPInstallerWindow)
    Encoding: UTF-8 with BOM
#>

function Initialize-SPGuiTabInstallControls {
    # ==============================================================================
    # TAB 5: INSTALLATION PROGRESS (UNNUMBERED)
    # ==============================================================================
    $tabInstall = New-Object System.Windows.Forms.TabPage
    $tabInstall.Size = New-Object System.Drawing.Size(1200, 660)
    $tabInstall.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabControl.TabPages.Add($tabInstall)

    $pnlCurrentTask = New-Object System.Windows.Forms.Panel
    $pnlCurrentTask.Size = New-Object System.Drawing.Size(1200, 134)
    $pnlCurrentTask.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlCurrentTask.Height = 134
    $pnlCurrentTask.BackColor = [System.Drawing.Color]::White
    $pnlCurrentTask.Padding = New-Object System.Windows.Forms.Padding(16, 6, 16, 6)

    $lblCurrentTaskName = New-Object System.Windows.Forms.Label
    $lblCurrentTaskName.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10, [System.Drawing.FontStyle]::Bold)
    $lblCurrentTaskName.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $lblCurrentTaskName.Location = New-Object System.Drawing.Point(16, 4)
    $lblCurrentTaskName.Size = New-Object System.Drawing.Size(920, 20)
    $lblCurrentTaskName.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblCurrentTaskName.UseMnemonic = $false
    $lblCurrentTaskName.AutoEllipsis = $true
    $pnlCurrentTask.Controls.Add($lblCurrentTaskName)

    $lblOverallStatus = New-Object System.Windows.Forms.Label
    $lblOverallStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblOverallStatus.ForeColor = [System.Drawing.Color]::FromArgb(15, 118, 110)
    $lblOverallStatus.Location = New-Object System.Drawing.Point(942, 6)
    $lblOverallStatus.Size = New-Object System.Drawing.Size(240, 18)
    $lblOverallStatus.TextAlign = [System.Drawing.ContentAlignment]::TopRight
    $lblOverallStatus.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblOverallStatus.UseMnemonic = $false
    $lblOverallStatus.AutoEllipsis = $true
    $pnlCurrentTask.Controls.Add($lblOverallStatus)

    $pbOverall = New-Object System.Windows.Forms.ProgressBar
    $pbOverall.Location = New-Object System.Drawing.Point(18, 25)
    $pbOverall.Size = New-Object System.Drawing.Size(1164, 8)
    $pbOverall.Minimum = 0
    $pbOverall.Maximum = 1000
    $pbOverall.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $pbOverall.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlCurrentTask.Controls.Add($pbOverall)

    $lblCurrentTaskDetail = New-Object System.Windows.Forms.Label
    $lblCurrentTaskDetail.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblCurrentTaskDetail.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblCurrentTaskDetail.Location = New-Object System.Drawing.Point(18, 36)
    $lblCurrentTaskDetail.Size = New-Object System.Drawing.Size(540, 18)
    $lblCurrentTaskDetail.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblCurrentTaskDetail.UseMnemonic = $false
    $lblCurrentTaskDetail.AutoEllipsis = $true
    $pnlCurrentTask.Controls.Add($lblCurrentTaskDetail)

    $pbCurrent = New-Object System.Windows.Forms.ProgressBar
    $pbCurrent.Location = New-Object System.Drawing.Point(18, 56)
    $pbCurrent.Size = New-Object System.Drawing.Size(1164, 14)
    $pbCurrent.Minimum = 0
    $pbCurrent.Maximum = 1000
    $pbCurrent.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $pbCurrent.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlCurrentTask.Controls.Add($pbCurrent)

    $lblSubProgress = New-Object System.Windows.Forms.Label
    $lblSubProgress.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8, [System.Drawing.FontStyle]::Bold)
    $lblSubProgress.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $lblSubProgress.Location = New-Object System.Drawing.Point(570, 36)
    $lblSubProgress.Size = New-Object System.Drawing.Size(612, 18)
    $lblSubProgress.TextAlign = [System.Drawing.ContentAlignment]::TopRight
    $lblSubProgress.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $lblSubProgress.UseMnemonic = $false
    $lblSubProgress.AutoEllipsis = $true
    $pnlCurrentTask.Controls.Add($lblSubProgress)

    $lblInstallMissingInfo = New-Object System.Windows.Forms.Label
    $lblInstallMissingInfo.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblInstallMissingInfo.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $lblInstallMissingInfo.Location = New-Object System.Drawing.Point(18, 74)
    $lblInstallMissingInfo.Size = New-Object System.Drawing.Size(1164, 20)
    $lblInstallMissingInfo.AutoEllipsis = $true
    $lblInstallMissingInfo.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlCurrentTask.Controls.Add($lblInstallMissingInfo)

    $lblInstallDiskSpace = New-Object System.Windows.Forms.Label
    $lblInstallDiskSpace.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblInstallDiskSpace.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $lblInstallDiskSpace.Location = New-Object System.Drawing.Point(18, 96)
    $lblInstallDiskSpace.Size = New-Object System.Drawing.Size(1164, 22)
    $lblInstallDiskSpace.AutoEllipsis = $true
    $lblInstallDiskSpace.Anchor = [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlCurrentTask.Controls.Add($lblInstallDiskSpace)

    $pnlStepsContainer = New-Object System.Windows.Forms.Panel
    $pnlStepsContainer.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlStepsContainer.Padding = New-Object System.Windows.Forms.Padding(12, 6, 12, 6)
    $pnlStepsContainer.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)

    $grpSteps = New-Object System.Windows.Forms.GroupBox
    $grpSteps.Dock = [System.Windows.Forms.DockStyle]::Fill
    $grpSteps.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $grpSteps.Padding = New-Object System.Windows.Forms.Padding(8)
    $pnlStepsContainer.Controls.Add($grpSteps)

    $lvSteps = New-Object System.Windows.Forms.DataGridView
    $lvSteps.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lvSteps.BackgroundColor = [System.Drawing.Color]::White
    $lvSteps.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $lvSteps.RowHeadersVisible = $false
    $lvSteps.AllowUserToAddRows = $false
    $lvSteps.AllowUserToDeleteRows = $false
    $lvSteps.AllowUserToResizeRows = $false
    $lvSteps.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $lvSteps.MultiSelect = $false
    $lvSteps.RowTemplate.Height = 25
    $lvSteps.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lvSteps.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lvSteps.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $lvSteps.EnableHeadersVisualStyles = $false
    Enable-ControlDoubleBuffering $lvSteps

    $colStepChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $colStepChk.Name = "Select"
    $colStepChk.HeaderText = "[v]"
    $colStepChk.Width = 36
    $colStepChk.ReadOnly = $false
    $colStepChk.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepChk)

    $colStepNum = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepNum.Name = "StepNum"
    $colStepNum.HeaderText = "#"
    $colStepNum.Width = 42
    $colStepNum.ReadOnly = $true
    $colStepNum.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepNum)

    $colStepName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepName.Name = "Name"
    $colStepName.HeaderText = "Stage Name"
    $colStepName.MinimumWidth = 260
    $colStepName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colStepName.ReadOnly = $true
    $colStepName.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepName)

    $colStepCat = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepCat.Name = "Category"
    $colStepCat.HeaderText = "Category"
    $colStepCat.Width = 132
    $colStepCat.ReadOnly = $true
    $colStepCat.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepCat)

    $colStepVer = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepVer.Name = "Version"
    $colStepVer.HeaderText = "Version / Build"
    $colStepVer.Width = 195
    $colStepVer.ReadOnly = $true
    $colStepVer.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepVer)

    $colStepStatus = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepStatus.Name = "Status"
    $colStepStatus.HeaderText = "Status"
    $colStepStatus.Width = 164
    $colStepStatus.ReadOnly = $true
    $colStepStatus.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepStatus)

    $colStepRestart = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStepRestart.Name = "Restart"
    $colStepRestart.HeaderText = "Restart"
    $colStepRestart.Width = 176
    $colStepRestart.ReadOnly = $true
    $colStepRestart.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
    $null = $lvSteps.Columns.Add($colStepRestart)

    $ctxStepRestart = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxStepRestart.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $ctxStepRestart.ShowCheckMargin = $true
    $ctxStepRestart.ShowImageMargin = $false

    $ctxStepRun = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxStepRun.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $ctxStepRun.ShowCheckMargin = $true
    $ctxStepRun.ShowImageMargin = $false

    if (Get-Command Enable-SPDataGridViewCellToolTips -ErrorAction SilentlyContinue) {
        $null = Enable-SPDataGridViewCellToolTips -Grid $lvSteps -ContextMenus @($ctxStepRestart, $ctxStepRun)
    }

    $script:SPGuiHasDrawBadgePillInst = [bool](Get-Command Draw-SPBadgePill -ErrorAction SilentlyContinue)
    $script:SPGuiHasRestartBadgeStyle = [bool](Get-Command Get-SPRestartBadgeStyle -ErrorAction SilentlyContinue)
    $script:SPGuiHasFieldTipCmd = [bool](Get-Command Get-SPFieldTooltipText -ErrorAction SilentlyContinue)
    $script:SPStepCatBadgeCache = @{}
    $script:SPStepStatusStyleCache = @{}
    $script:SPStepRestartStyleCache = @{}

    $lvSteps.Add_CellPainting({
        param($srcObj, $e)
        if ($e.RowIndex -lt 0) { return }
        $row = $srcObj.Rows[$e.RowIndex]
        $stepObj = $row.Tag
        $colNameNow = $srcObj.Columns[$e.ColumnIndex].Name

        if ($colNameNow -eq "Category" -and $stepObj -and $script:SPGuiHasDrawBadgePillInst) {
            $e.PaintBackground($e.ClipBounds, $true)
            $catVal = if ($stepObj.Category) { [string]$stepObj.Category } else { "other" }
            $cultVal = if ($stepObj.Culture) { [string]$stepObj.Culture } else { "" }
            $catCacheKey = "$catVal|$cultVal"
            $catBadge = $script:SPStepCatBadgeCache[$catCacheKey]
            if ($null -eq $catBadge) {
                $catBadge = Get-SPCatalogCategoryBadge -Category $catVal -Culture $cultVal -FullCategoryName ([string]$stepObj.Phase)
                $script:SPStepCatBadgeCache[$catCacheKey] = $catBadge
            }
            Draw-SPBadgePill -Graphics $e.Graphics -CellBounds $e.CellBounds -Text $catBadge.Code -IconType $catBadge.IconType -BackRgb $catBadge.BackRgb -BorderRgb $catBadge.BorderRgb -ForeRgb $catBadge.ForeRgb -Font $srcObj.Font
            $e.Handled = $true
        }
        elseif ($colNameNow -eq "Status" -and $script:SPGuiHasDrawBadgePillInst) {
            $e.PaintBackground($e.ClipBounds, $true)
            $stText = [string]$e.FormattedValue
            $stStyle = $script:SPStepStatusStyleCache[$stText]
            if ($null -eq $stStyle) {
                $stStyle = Get-SPStatusBadgeStyle -StatusText $stText
                $script:SPStepStatusStyleCache[$stText] = $stStyle
            }
            Draw-SPBadgePill -Graphics $e.Graphics -CellBounds $e.CellBounds -Text $stText -IconType $stStyle.IconType -BackRgb $stStyle.BackRgb -BorderRgb $stStyle.BorderRgb -ForeRgb $stStyle.ForeRgb -Font $srcObj.Font
            $e.Handled = $true
        }
        elseif ($colNameNow -eq "Restart" -and $script:SPGuiHasDrawBadgePillInst) {
            $e.PaintBackground($e.ClipBounds, $true)
            $rstText = [string]$e.FormattedValue
            $rstStyle = $script:SPStepRestartStyleCache[$rstText]
            if ($null -eq $rstStyle) {
                $rstStyle = if ($script:SPGuiHasRestartBadgeStyle) {
                    Get-SPRestartBadgeStyle -RestartText $rstText
                } else {
                    Get-SPStatusBadgeStyle -StatusText $rstText
                }
                $script:SPStepRestartStyleCache[$rstText] = $rstStyle
            }
            Draw-SPBadgePill -Graphics $e.Graphics -CellBounds $e.CellBounds -Text $rstText -IconType $rstStyle.IconType -BackRgb $rstStyle.BackRgb -BorderRgb $rstStyle.BorderRgb -ForeRgb $rstStyle.ForeRgb -Font $srcObj.Font
            $e.Handled = $true
        }
    })

    $lvSteps.Add_CellMouseClick({
        param($srcObj, $e)
        if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
        $c = $script:ActiveGUIController
        if (-not $c -or $c.IsUpdatingStepChecks) { return }
        $clickedRow = $srcObj.Rows[$e.RowIndex]
        $stepObj = $clickedRow.Tag
        if (-not $stepObj) { return }

        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
            if (-not $c.IsRunning) {
                try {
                    $srcObj.ClearSelection()
                    $clickedRow.Selected = $true
                } catch { $null = $_ }
            }
            $c.OpenStepRunContextMenu($clickedRow, $e.ColumnIndex, $e.RowIndex, $e.Location)
            return
        }

        if ($c.IsRunning) { return }
        $colNameClicked = $srcObj.Columns[$e.ColumnIndex].Name
        if ($colNameClicked -eq "Restart" -and -not $stepObj.IsDynamicRestart) {
            $c.OpenStepRestartMenu($clickedRow, $e.ColumnIndex, $e.RowIndex)
        }
    })

    $lvSteps.Add_CurrentCellDirtyStateChanged({
        param($srcObj, $e)
        if ($srcObj.IsCurrentCellDirty) {
            $null = $srcObj.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })

    $lvSteps.Add_CellValueChanged({
        param($srcObj, $e)
        if ($e.RowIndex -ge 0 -and $e.ColumnIndex -eq 0) {
            $c = $script:ActiveGUIController
            if ($c -and (-not $c.IsUpdatingStepChecks) -and (-not $c.IsRunning)) {
                $curRow = $srcObj.Rows[$e.RowIndex]
                $curStep = $curRow.Tag
                if ($curStep -and $curStep.IsDynamicRestart) {
                    $c.IsUpdatingStepChecks = $true
                    try { $curRow.Cells[0].Value = $true } finally { $c.IsUpdatingStepChecks = $false }
                    return
                }
                $isCheckedNow = [bool]$curRow.Cells[0].Value
                $c.PropagateStepCheckChange($curStep, $isCheckedNow)
            }
        }
    })

    $lvSteps.Add_ColumnHeaderMouseClick({
        param($srcObj, $e)
        if ($e.ColumnIndex -eq 0) {
            $c = $script:ActiveGUIController
            if (-not $c -or $c.IsRunning -or $srcObj.Rows.Count -eq 0) { return }
            $anyUnchecked = $false
            foreach ($r in $srcObj.Rows) {
                $sObj = $r.Tag
                if ($sObj -and $sObj.IsDynamicRestart) { continue }
                if (-not [bool]$r.Cells[0].Value) { $anyUnchecked = $true; break }
            }
            $newTarget = [bool]$anyUnchecked
            $c.IsUpdatingStepChecks = $true
            try {
                foreach ($r in $srcObj.Rows) {
                    $sObj = $r.Tag
                    if ($sObj -and $sObj.IsDynamicRestart) { continue }
                    $r.Cells[0].Value = $newTarget
                    if ($sObj -and $sObj.Key) {
                        $c.StepCheckOverrides[$sObj.Key] = $newTarget
                    }
                }
                $c.SaveStepChecksState()
            }
            finally {
                $c.IsUpdatingStepChecks = $false
            }
            $c.RefreshStepsGrid()
        }
    })

    $grpSteps.Controls.Add($lvSteps)

    $pnlAutoLogon = New-Object System.Windows.Forms.Panel
    $pnlAutoLogon.Size = New-Object System.Drawing.Size(1200, 32)
    $pnlAutoLogon.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlAutoLogon.Height = 32
    $pnlAutoLogon.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $pnlAutoLogon.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)

    $chkAutoLogon = New-Object System.Windows.Forms.CheckBox
    $chkAutoLogon.Location = New-Object System.Drawing.Point(10, 6)
    $chkAutoLogon.AutoSize = $true
    $chkAutoLogon.UseMnemonic = $false
    $chkAutoLogon.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $chkAutoLogon.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $pnlAutoLogon.Controls.Add($chkAutoLogon)

    $lblAutoLogonPass = New-Object System.Windows.Forms.Label
    $lblAutoLogonPass.Location = New-Object System.Drawing.Point(430, 8)
    $lblAutoLogonPass.AutoSize = $true
    $lblAutoLogonPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblAutoLogonPass.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $pnlAutoLogon.Controls.Add($lblAutoLogonPass)

    $txtAutoLogonPass = New-Object System.Windows.Forms.TextBox
    $txtAutoLogonPass.Location = New-Object System.Drawing.Point(522, 5)
    $txtAutoLogonPass.Size = New-Object System.Drawing.Size(150, 22)
    $txtAutoLogonPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $txtAutoLogonPass.UseSystemPasswordChar = $true
    $pnlAutoLogon.Controls.Add($txtAutoLogonPass)

    $chkShowAutoPass = New-Object System.Windows.Forms.CheckBox
    $chkShowAutoPass.Location = New-Object System.Drawing.Point(680, 7)
    $chkShowAutoPass.AutoSize = $true
    $chkShowAutoPass.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $chkShowAutoPass.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $pnlAutoLogon.Controls.Add($chkShowAutoPass)

    $lblAutoLogonStatus = New-Object System.Windows.Forms.Label
    $lblAutoLogonStatus.Location = New-Object System.Drawing.Point(750, 8)
    $lblAutoLogonStatus.AutoSize = $true
    $lblAutoLogonStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8, [System.Drawing.FontStyle]::Bold)
    $lblAutoLogonStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
    $pnlAutoLogon.Controls.Add($lblAutoLogonStatus)

    $pnlInstallButtons = New-Object System.Windows.Forms.Panel
    $pnlInstallButtons.Size = New-Object System.Drawing.Size(1200, 44)
    $pnlInstallButtons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlInstallButtons.Height = 44
    $pnlInstallButtons.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $pnlInstallButtons.Padding = New-Object System.Windows.Forms.Padding(8)
    $tabInstall.Controls.Add($pnlCurrentTask)
    $tabInstall.Controls.Add($pnlAutoLogon)
    $tabInstall.Controls.Add($pnlInstallButtons)
    $tabInstall.Controls.Add($pnlStepsContainer)
    $pnlAutoLogon.BringToFront()
    $pnlStepsContainer.BringToFront()

    $btnStartResume = New-Object System.Windows.Forms.Button
    $btnStartResume.Size = New-Object System.Drawing.Size(210, 30)
    $btnStartResume.Location = New-Object System.Drawing.Point(8, 7)
    $btnStartResume.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
    $btnStartResume.ForeColor = [System.Drawing.Color]::White
    $btnStartResume.Font = New-Object System.Drawing.Font("Segoe UI Bold", 9, [System.Drawing.FontStyle]::Bold)
    $btnStartResume.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnStartResume.FlatAppearance.BorderSize = 0
    $btnStartResume.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlInstallButtons.Controls.Add($btnStartResume)

    $btnUnlockInstallVariant = New-Object System.Windows.Forms.Button
    $btnUnlockInstallVariant.Size = New-Object System.Drawing.Size(248, 30)
    $btnUnlockInstallVariant.Location = New-Object System.Drawing.Point(226, 7)
    $btnUnlockInstallVariant.BackColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnUnlockInstallVariant.ForeColor = [System.Drawing.Color]::White
    $btnUnlockInstallVariant.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $btnUnlockInstallVariant.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnUnlockInstallVariant.FlatAppearance.BorderSize = 0
    $btnUnlockInstallVariant.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnUnlockInstallVariant.Visible = $false
    $pnlInstallButtons.Controls.Add($btnUnlockInstallVariant)
    $btnUnlockInstallVariant.BringToFront()

    $btnRetry = New-Object System.Windows.Forms.Button
    $btnRetry.Size = New-Object System.Drawing.Size(100, 30)
    $btnRetry.Location = New-Object System.Drawing.Point(225, 7)
    $btnRetry.BackColor = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $btnRetry.ForeColor = [System.Drawing.Color]::White
    $btnRetry.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRetry.FlatAppearance.BorderSize = 0
    $btnRetry.Visible = $false
    $pnlInstallButtons.Controls.Add($btnRetry)

    $btnSkip = New-Object System.Windows.Forms.Button
    $btnSkip.Size = New-Object System.Drawing.Size(95, 30)
    $btnSkip.Location = New-Object System.Drawing.Point(330, 7)
    $btnSkip.BackColor = [System.Drawing.Color]::White
    $btnSkip.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSkip.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnSkip.Visible = $false
    $pnlInstallButtons.Controls.Add($btnSkip)

    $btnRebootNow = New-Object System.Windows.Forms.Button
    $btnRebootNow.Size = New-Object System.Drawing.Size(180, 30)
    $btnRebootNow.Location = New-Object System.Drawing.Point(435, 7)
    $btnRebootNow.BackColor = [System.Drawing.Color]::FromArgb(239, 68, 68)
    $btnRebootNow.ForeColor = [System.Drawing.Color]::White
    $btnRebootNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRebootNow.FlatAppearance.BorderSize = 0
    $btnRebootNow.Visible = $false
    $pnlInstallButtons.Controls.Add($btnRebootNow)

    $btnCancelReboot = New-Object System.Windows.Forms.Button
    $btnCancelReboot.Size = New-Object System.Drawing.Size(265, 30)
    $btnCancelReboot.Location = New-Object System.Drawing.Point(622, 7)
    $btnCancelReboot.BackColor = [System.Drawing.Color]::FromArgb(217, 119, 6)
    $btnCancelReboot.ForeColor = [System.Drawing.Color]::White
    $btnCancelReboot.Font = New-Object System.Drawing.Font("Segoe UI Bold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnCancelReboot.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCancelReboot.FlatAppearance.BorderSize = 0
    $btnCancelReboot.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnCancelReboot.Visible = $false
    $pnlInstallButtons.Controls.Add($btnCancelReboot)

    $btnOpenLog = New-Object System.Windows.Forms.Button
    $btnOpenLog.Size = New-Object System.Drawing.Size(120, 30)
    $btnOpenLog.Location = New-Object System.Drawing.Point(920, 7)
    $btnOpenLog.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnOpenLog.BackColor = [System.Drawing.Color]::White
    $btnOpenLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlInstallButtons.Controls.Add($btnOpenLog)

    $btnOpenFolder = New-Object System.Windows.Forms.Button
    $btnOpenFolder.Size = New-Object System.Drawing.Size(120, 30)
    $btnOpenFolder.Location = New-Object System.Drawing.Point(1050, 7)
    $btnOpenFolder.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnOpenFolder.BackColor = [System.Drawing.Color]::White
    $btnOpenFolder.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenFolder.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlInstallButtons.Controls.Add($btnOpenFolder)

}

function Initialize-SPGuiTabInstallMethods {
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshCurrentUserAdminStatus" -Value {
        param([switch]$ForceCheck)
        if (-not $ForceCheck -and $this.AdminStatusVerified) {
            return [bool]$this.IsCurrentUserAdmin
        }
        $acc = $this.CurrentAccount
        if ([string]::IsNullOrWhiteSpace($acc) -or $acc -match '(?i)(?:^|\\)Administrator$' -or $acc -match 'NetworkService') {
            $this.IsCurrentUserAdmin = $true
            $this.AdminStatusVerified = $true
            return $true
        }
        $foundAdmin = $false
        $shortUser = ($acc -split '\\')[-1]
        if ($this.IsDomainController -and (Get-Command Get-ADGroupMember -ErrorAction SilentlyContinue)) {
            try {
                $admGrpDc = Get-ADGroup -Filter "SID -eq 'S-1-5-32-544'" -ErrorAction SilentlyContinue
                if ($admGrpDc) {
                    $dcMemNames = @(Get-ADGroupMember -Identity $admGrpDc -Recursive -ErrorAction SilentlyContinue | ForEach-Object { [string]$_.SamAccountName })
                    if ($dcMemNames -contains $shortUser) { $foundAdmin = $true }
                }
            } catch { $null = $_ }
        }
        if (-not $foundAdmin) {
            try {
                $escapedShort = [regex]::Escape($shortUser)
                $groupObj = [ADSI]"WinNT://$env:COMPUTERNAME/$($this.AdminGroupName),group"
                $members = @($groupObj.psbase.Invoke("Members"))
                foreach ($m in $members) {
                    $de = New-Object System.DirectoryServices.DirectoryEntry($m)
                    $mName = [string]$de.Name
                    $mPath = [string]$de.Path
                    if ($mName -ieq $shortUser -or $mPath -match "(?i)/$escapedShort$") {
                        $foundAdmin = $true
                        break
                    }
                }
            } catch {
                try {
                    $netOut = & net.exe localgroup "$($this.AdminGroupName)" 2>$null
                    foreach ($ln in @($netOut)) {
                        if ($ln.Trim() -ieq $acc -or $ln.Trim() -ieq $shortUser) {
                            $foundAdmin = $true
                            break
                        }
                    }
                } catch {
                    $foundAdmin = $true
                }
            }
        }
        $this.IsCurrentUserAdmin = $foundAdmin
        $this.AdminStatusVerified = $true
        return $foundAdmin
    }

    # Evaluate installation readiness for the CURRENT OS ($this.DetectedOsCode) and current selections:
    # - Requires the installing user account ($this.CurrentAccount) to be a member of the local Administrators group.
    # - Filters out components for other Windows operating system versions.
    # - Blocks installation if any selected component for the current OS is missing or unprepared in DL/.
    # - Blocks installation if the selected SharePoint edition (2010 - SE) requires Prerequisites that are missing/unchecked or unprepared.
    # - Displays missing elements in Tab 4 ($this.LblInstallMissing) and disk space requirements ($this.LblInstallDiskSpace).
    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshInstallReadiness" -Value {
        $t = $this.CurrentStrings
        if (-not $t) { return }

        $hostOs = $this.DetectedOsCode # "WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", or "WIN11"
        $missingList = New-Object System.Collections.Generic.List[string]
        $spCoreSelected = $false
        $anyForHostSelected = $false
        $unpackTotalMb = 0.0
        $unpackTodoMb = 0.0

        $hostCompat = $null
        if (Get-Command Test-SPOsEditionCompatibility -ErrorAction SilentlyContinue) {
            $hostCompat = Test-SPOsEditionCompatibility -OsCode $hostOs -EditionCode $this.SpEdition -UiCulture $this.CurrentLanguage
            if ($hostCompat -and -not $hostCompat.IsSupported) {
                $missingList.Add("[OS] $($hostCompat.Reason)")
            }
        }

        $isNet35Required = ($this.SpEdition -ne "SPSSE")
        $stNet35 = if ($this.StepStatusMap -and $this.StepStatusMap.ContainsKey("enable-netfx35")) { [string]$this.StepStatusMap["enable-netfx35"].Status } else { "" }
        $isNet35AlreadyEnabled = (-not $isNet35Required) -or ($stNet35 -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system"))
        $hostSxsDet = $this.GetSxsDetails($hostOs)
        if ($isNet35Required -and (-not $isNet35AlreadyEnabled) -and $hostSxsDet -and $hostSxsDet.BuildMismatch -and -not [string]::IsNullOrWhiteSpace($hostSxsDet.BuildMismatchReason)) {
            $missingList.Add("[SxS] $($hostSxsDet.BuildMismatchReason)")
        }

        $isAdminOk = $this.RefreshCurrentUserAdminStatus()
        if (-not $isAdminOk) {
            $tabModeTitle = if ($t.PSObject.Properties["TabMode"] -and $t.TabMode) { $t.TabMode } else { "Installation Mode & Configuration" }
            $adminMissingTpl = if ($t.PSObject.Properties["MissingLocalAdminFmt"] -and $t.MissingLocalAdminFmt) {
                $t.MissingLocalAdminFmt
            } else {
                "Account '{0}' is not a member of local Administrators group ({1}) - add account in the '$tabModeTitle' tab"
            }
            $adminMissingMsg = [string]::Format($adminMissingTpl, $this.CurrentAccount, $this.AdminGroupName)
            $missingList.Add($adminMissingMsg)
        }

        $hostOsCats = switch ($hostOs) {
            "WS2012R2" { @("windows_server_2012r2", "windows_updates_2012r2") }
            "WS2016"   { @("windows_server_2016", "windows_updates_2016") }
            "WS2019"   { @("windows_server_2019", "windows_updates_2019") }
            "WS2022"   { @("windows_server_2022", "windows_updates_2022") }
            "WS2025"   { @("windows_server_2025", "windows_updates_2025") }
            "WIN7SP1"  { @("windows_client_win7sp1") }
            "WIN81"    { @("windows_client_win81") }
            "WIN10"    { @("windows_client_win10", "windows_client_sp2010", "windows_updates_client") }
            "WIN11"    { @("windows_client_win11") }
            default    { @() }
        }
        $sxsCatalogIdSet = @{
            "ws2012r2-netfx35-sxs"  = $true
            "ws2016-netfx35-sxs"    = $true
            "ws2019-netfx35-sxs"    = $true
            "ws2022-netfx35-sxs"    = $true
            "ws2025-netfx35-sxs"    = $true
            "win7sp1-netfx35-sxs"   = $true
            "win81-netfx35-sxs"     = $true
            "win10-netfx35-sxs"     = $true
            "win11-netfx35-sxs"     = $true
            "winclient-netfx35-sxs" = $true
        }
        $osCatOwnerMap = @{
            "windows_server_2012r2"  = "WS2012R2"
            "windows_updates_2012r2" = "WS2012R2"
            "windows_server_2016"    = "WS2016"
            "windows_updates_2016"   = "WS2016"
            "windows_server_2019"    = "WS2019"
            "windows_updates_2019"   = "WS2019"
            "windows_server_2022"    = "WS2022"
            "windows_updates_2022"   = "WS2022"
            "windows_server_2025"    = "WS2025"
            "windows_updates_2025"   = "WS2025"
            "windows_client_win7sp1" = "WIN7SP1"
            "windows_client_win81"   = "WIN81"
            "windows_client_win10"   = "WIN10"
            "windows_client_sp2010"  = "WIN10"
            "windows_updates_client" = "WIN10"
            "windows_client_win11"   = "WIN11"
        }
        $hostSsmsId = if ($hostOs -eq "WIN7SP1" -or $hostOs -eq "WIN81" -or $hostOs -eq "WS2012R2") { "ssms-18-12-1" } else { "ssms-20-2-1" }
        $isCompleteModeNow = [bool]($this.RbComplete -and $this.RbComplete.Checked)
        $modeReqCtx = $this.GetModeRequirementContext()

        if ($this.GridFiles -and $this.GridFiles.Rows.Count -gt 0) {
            foreach ($r in $this.GridFiles.Rows) {
                $it = $r.Tag
                if (-not $it) { continue }
                $cat = $it.category
                $itId = [string]$it.id
                $isChecked = [bool]$r.Cells[0].Value
                $isModeReq = $this.IsItemRequiredForCurrentMode($it, $modeReqCtx)
                $ownerOs = if ($cat) { $osCatOwnerMap[$cat] } else { $null }
                $isHostOsCat = ($ownerOs -eq $hostOs)
                if (-not ($isChecked -or $isModeReq -or $isHostOsCat)) { continue }

                # Ignore items belonging to a different Windows OS than the host OS
                if ($ownerOs -and $ownerOs -ne $hostOs) { continue }

                # Ignore items belonging to another SharePoint edition when multi-edition download is active in Tab 2
                if ($it.PSObject.Properties['editionCodes'] -and $it.editionCodes -and ($it.editionCodes -notcontains "ALL") -and ($it.editionCodes -notcontains $this.SpEdition)) {
                    continue
                }

                # Both Stand-alone (Mode 2) and Single-Server Farm (Mode 3) use SQL Server Express directly before SharePoint Core.
                if ($itId -eq "sql2008r2-sp3-express") { continue }
                if (($itId -eq "ssms-18-12-1" -or $itId -eq "ssms-20-2-1") -and $itId -ne $hostSsmsId) { continue }
                if ($cat -eq "sql_server" -and $itId -ne $hostSsmsId -and $isCompleteModeNow) { continue }

                $anyForHostSelected = $true
                if ($cat -eq "sharepoint_core" -or $cat -eq "sharepoint_cu" -or $cat -eq "sharepoint_cumulative_updates") {
                    $spCoreSelected = $true
                }

                if ($sxsCatalogIdSet.ContainsKey($itId) -and $isNet35AlreadyEnabled) {
                    continue
                }

                $prep = $this.GetItemPreparationInfo($it)
                if ($prep) {
                    if ($prep.RequiresExtract) {
                        $estExMb = $this.GetItemEstimatedUnpackedMb($it)
                        $unpackTotalMb += $estExMb
                        if (-not $prep.Ready) {
                            $unpackTodoMb += $estExMb
                        }
                    }
                    if (-not ($prep.Ready -or $prep.SourceExists)) {
                        if ($it.id -eq "win7-wcf-hotfix-kb976462-x64" -and $hostOs -eq "WIN7SP1" -and ([Environment]::OSVersion.ServicePack -match "Service Pack 1")) {
                            continue
                        }
                        if ($sxsCatalogIdSet.ContainsKey($itId) -and $hostSxsDet -and $hostSxsDet.BuildMismatch) {
                            continue
                        }
                        if ($isHostOsCat -and (-not $sxsCatalogIdSet.ContainsKey($itId))) {
                            $stepIdForIt = if ($it.downloadFileName -ieq "NDP48-x86-x64-AllOS-ENU.exe") {
                                "install-netfx48"
                            } elseif ($it.kb -and ([string]$it.kb -match '^(?i)KB\d+$')) {
                                ([string]$it.kb).Trim().ToLower()
                            } else {
                                ""
                            }
                            if (-not [string]::IsNullOrWhiteSpace($stepIdForIt)) {
                                $stMapVal = if ($this.StepStatusMap -and $this.StepStatusMap.ContainsKey($stepIdForIt)) { [string]$this.StepStatusMap[$stepIdForIt].Status } else { "" }
                                if ([string]::IsNullOrWhiteSpace($stMapVal) -and (Get-Command Get-ProgressStepState -ErrorAction SilentlyContinue)) {
                                    try { $stMapVal = [string](Get-ProgressStepState -StepKey $stepIdForIt).Status } catch { $stMapVal = "" }
                                }
                                if ($stMapVal -in @("ok", "applied_by_system", "APPLIED", "APPLIED BY SYSTEM")) {
                                    continue
                                }
                                $stepExistsInPlan = if ($this.BaseStepIdSet -and $this.BaseStepIdSet.Count -gt 0) {
                                    $this.BaseStepIdSet.Contains($stepIdForIt)
                                } else {
                                    $foundBs = $false
                                    if ($this.BaseStepsList) {
                                        foreach ($bsChk in $this.BaseStepsList) {
                                            if ($bsChk -and ($bsChk.Id -eq $stepIdForIt -or $bsChk.Key -eq $stepIdForIt)) {
                                                $foundBs = $true
                                                break
                                            }
                                        }
                                    }
                                    $foundBs
                                }
                                if ($stepExistsInPlan -and (-not $this.IsStepChecked($stepIdForIt))) {
                                    continue
                                }
                            }
                        }
                        if (-not $missingList.Contains($prep.Name)) {
                            $missingList.Add($prep.Name)
                        }
                    }
                }
            }

            # Rule: If SharePoint Core is selected, ALL SharePoint Prerequisites for the active edition MUST be downloaded or prepared!
            if ($spCoreSelected) {
                $activePrereqCat = switch ($this.SpEdition) {
                    { $_ -in @("SPF2010", "SPS2010") } { "prereq-SP_2010" }
                    { $_ -in @("SPF2013", "SPS2013") } { "prereq-SP_2013" }
                    "SPS2016"                          { "prereq-SP_2016" }
                    "SPS2019"                          { "prereq-SP_2019" }
                    "SPSSE"                            { "prereq-SP_SE" }
                    default                            { "prereq-SP_2013" }
                }
                $prereqMissingAny = $false
                foreach ($r in $this.GridFiles.Rows) {
                    $it = $r.Tag
                    if (-not $it) { continue }
                    if ($it.category -in @($activePrereqCat, "sharepoint_prerequisites")) {
                        if ($it.PSObject.Properties['editionCodes'] -and $it.editionCodes -and ($it.editionCodes -notcontains "ALL") -and ($it.editionCodes -notcontains $this.SpEdition)) {
                            continue
                        }
                        $prep = $this.GetItemPreparationInfo($it)
                        if ($prep -and -not ($prep.Ready -or $prep.SourceExists)) {
                            $prereqMissingAny = $true
                            $pName = if ($prep) { $prep.Name } else { $it.displayName }
                            if (-not $missingList.Contains($pName)) {
                                $missingList.Add($pName)
                            }
                        }
                    }
                }
                if ($prereqMissingAny -and -not $this.ChkFilterPrereq.Checked) {
                    $prereqHdr = if ($t.PSObject.Properties["MissingPrereqForSp"] -and $t.MissingPrereqForSp) { $t.MissingPrereqForSp } else { "Prerequisites (required for SharePoint)" }
                    if (-not $missingList.Contains($prereqHdr)) {
                        $missingList.Insert(0, $prereqHdr)
                    }
                }
            }
        }

        if ($this.BaseStepsList -and $this.BaseStepsList.Count -gt 0) {
            foreach ($bs in $this.BaseStepsList) {
                if (-not $bs -or $bs.IsDynamicRestart) { continue }
                $bsKey = if ($bs.Key) { [string]$bs.Key } else { [string]$bs.Id }
                if (-not $this.IsStepChecked($bsKey)) { continue }
                if ($bsKey -eq "enable-netfx35") { continue }
                $bsState = if ($this.StepStatusMap -and $this.StepStatusMap.ContainsKey($bsKey)) { [string]$this.StepStatusMap[$bsKey].Status } else { "" }
                if ($bsState -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) { continue }
                $anyForHostSelected = $true
                if (-not $this.TestStepIsPrepared($bs)) {
                    $stepMissLbl = if ($bs.Name) { "[Step] $($bs.Name)" } else { "[Step] $bsKey" }
                    if (-not $missingList.Contains($stepMissLbl)) {
                        $missingList.Add($stepMissLbl)
                    }
                }
            }
        }

        if ($this.PSObject.Methods["IsMode3PreConfigRequiredAndMissing"] -and $this.IsMode3PreConfigRequiredAndMissing()) {
            $preCfgMissLbl = if ($this.CurrentLanguage -like "pl*") {
                "Wst$([char]0x0119)pna konfiguracja w kreatorze (wymagana w Trybie 3 — zak$([char]0x0142)adka 1)"
            } else {
                "Pre-configuration in Configuration Wizard (required in Mode 3 — Tab 1)"
            }
            if (-not $missingList.Contains($preCfgMissLbl)) {
                $missingList.Insert(0, $preCfgMissLbl)
            }
        }

        if ($this.ChkAcceptEula -and -not $this.ChkAcceptEula.Checked) {
            $eulaMissLbl = if ($t -and $t.PSObject.Properties["MissingEulaAcceptance"] -and $t.MissingEulaAcceptance) {
                $t.MissingEulaAcceptance
            } elseif ($this.CurrentLanguage -like "pl*") {
                "Akceptacja warunk$([char]0x00F3)w licencyjnych (EULA) w zak$([char]0x0142)adce 1"
            } else {
                "License terms (EULA) acceptance in Tab 1"
            }
            if (-not $missingList.Contains($eulaMissLbl)) {
                $missingList.Insert(0, $eulaMissLbl)
            }
        }

        $needsLicUnlock = $false
        if ((-not $hostCompat -or $hostCompat.IsSupported) -and (Get-Command Test-SPLicenseOverrideAuthorized -ErrorAction SilentlyContinue)) {
            $effModeLic = if ($this.RbStandalone -and $this.RbStandalone.Checked) {
                "2"
            } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
                "3"
            } elseif ($this.RbComplete -and $this.RbComplete.Checked) {
                "1"
            } else {
                ""
            }
            $licAuthReady = Test-SPLicenseOverrideAuthorized `
                -OsCode $this.DetectedOsCode `
                -EditionCode $this.SpEdition `
                -ModeInput $effModeLic `
                -UiCulture $this.CurrentLanguage `
                -StateDir $this.StateDir `
                -RootPath $this.ParentDir
            if (-not $licAuthReady.IsAuthorized) {
                $needsLicUnlock = $true
                $licMissLbl = if ($this.CurrentLanguage -like "pl*") {
                    "Odblokowanie zastrze$([char]0x017C)onego wariantu licencyjnego (kliknij 'Odblokuj wariant...')"
                } else {
                    "Restricted license variant unlock (click 'Unlock Variant...')"
                }
                if (-not $missingList.Contains($licMissLbl)) {
                    $missingList.Insert(0, $licMissLbl)
                }
            }
        }

        $this.MissingComponents = @($missingList)
        $this.IsInstallReady = ($anyForHostSelected -and $missingList.Count -eq 0)

        if ($this.LblInstallMissing) {
            if ($this.IsInstallReady) {
                $readyTpl = if ($t.PSObject.Properties["LblInstallReadyTemplate"] -and $t.LblInstallReadyTemplate) {
                    $t.LblInstallReadyTemplate
                } else {
                    "All required components for the current OS ({0}) are prepared and ready for installation."
                }
                $this.LblInstallMissing.Text = [string]::Format($readyTpl, $hostOs)
                $this.LblInstallMissing.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } else {
                $summaryItems = if ($missingList.Count -gt 0) {
                    if ($missingList.Count -le 4) {
                        ($missingList -join ", ")
                    } else {
                        (($missingList | Select-Object -First 4) -join ", ") + " (+$($missingList.Count - 4))"
                    }
                } else {
                    $noCompFmt = if ($t.NoComponentsSelectedFmt) { $t.NoComponentsSelectedFmt } else { "No components selected for {0}" }
                    [string]::Format($noCompFmt, $hostOs)
                }
                $missTpl = if ($t.PSObject.Properties["LblInstallMissingTemplate"] -and $t.LblInstallMissingTemplate) {
                    $t.LblInstallMissingTemplate
                } else {
                    "Installation blocked - missing prepared components in 'Installer Preparation': {0}"
                }
                $this.LblInstallMissing.Text = [string]::Format($missTpl, $summaryItems)
                $this.LblInstallMissing.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            }
        }

        # Calculate disk space for unpacking installers + installed components (incl. SQL Server & SharePoint SQL databases)
        if ($this.LblInstallDiskSpace) {
            $effMode = if ($this.RbStandalone -and $this.RbStandalone.Checked) {
                "2"
            } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
                "3"
            } else {
                "1"
            }

            $compTodoMb = 0.0
            $sqlAndDbTodoMb = 0.0

            if ($this.GridSteps -and $this.GridSteps.Rows.Count -gt 0) {
                foreach ($sr in $this.GridSteps.Rows) {
                    $sObj = $sr.Tag
                    if (-not $sObj) { continue }
                    $isStepChk = [bool]$sr.Cells["Select"].Value
                    if (-not $isStepChk) { continue }

                    $sKey = [string]$sObj.Key
                    $sCat = [string]$sObj.Category
                    if ($sCat -eq "reboot_check") { continue }

                    $stCode = if ($this.StepStatusMap.ContainsKey($sKey)) { [string]$this.StepStatusMap[$sKey].Status } else { "TODO" }
                    if ($stCode -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) { continue }

                    $stepMb = 0.0
                    $stepSqlMb = 0.0

                    switch -Wildcard ($sKey) {
                        "enable-netfx35" {
                            $sxsItemId = switch ($hostOs) {
                                "WS2016"  { "ws2016-netfx35-sxs" }
                                "WS2019"  { "ws2019-netfx35-sxs" }
                                "WS2022"  { "ws2022-netfx35-sxs" }
                                "WS2025"  { "ws2025-netfx35-sxs" }
                                "WIN7SP1" { "win7sp1-netfx35-sxs" }
                                "WIN81"   { "win81-netfx35-sxs" }
                                "WIN10"   { "win10-netfx35-sxs" }
                                "WIN11"   { "win11-netfx35-sxs" }
                                default   { "ws2012r2-netfx35-sxs" }
                            }
                            $catMb = $this.GetCatalogItemInstalledMb($sxsItemId, "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 350.0 }
                        }
                        "install-netfx48" {
                            $net48ItemId = switch ($hostOs) {
                                "WS2016" { "ws2016-dotnet48-exe" }
                                "WS2019" { "ws2019-dotnet48-exe" }
                                default  { "dotnet48-offline-installer-exe" }
                            }
                            $catMb = $this.GetCatalogItemInstalledMb($net48ItemId, "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 450.0 }
                        }
                        "role-adds-dns" { $stepMb = 250.0 }
                        "role-*" {
                            $rolePkgMb = switch ($sKey) {
                                "role-was"              { 25.0 }
                                "role-iis-core"         { 85.0 }
                                "role-iis-appdev"       { 65.0 }
                                "role-iis-health-sec"   { 45.0 }
                                "role-iis-mgmt"         { 35.0 }
                                "role-wcf-activation"   { 25.0 }
                                "role-app-server"       { 40.0 }
                                "role-wif"              { 15.0 }
                                "role-media-foundation" { 35.0 }
                                default                 { 40.0 }
                            }
                            $stepMb = $rolePkgMb
                        }
                        "install-adds-environment" { $stepMb = 200.0 }
                        "prereq-*" {
                            $prereqMapId = switch ($sKey) {
                                "prereq-sqlncli"           { "sqlncli-2012-package" }
                                "prereq-odbc11"            { "msodbcsql-11-x64" }
                                "prereq-sqlncli-2008r2"    { "sqlncli-2008r2-sp3" }
                                "prereq-sqlclr-2008r2"     { "sqlsysclrtypes-2008r2-sp3" }
                                "prereq-adomd-2008r2"      { "adomd-2008r2-sp3" }
                                "prereq-filterpack-2010"   { "filterpack-2010-x64" }
                                "prereq-mschart"           { "mschart-net35" }
                                "prereq-speech-2010"       { "speech-platform-runtime-x64" }
                                "prereq-sync"              { "sync-framework-v1-package" }
                                "prereq-identity"          { "identity-extensions" }
                                "prereq-msipc"             { "msipc-client" }
                                "prereq-wcf50"             { "wcf-data-services-50" }
                                "prereq-wcf56"             { "wcf-data-services-56" }
                                "prereq-appfabric"         { "appfabric-11-rtm" }
                                "prereq-appfabric-cu1"     { "appfabric-11-cu1" }
                                "prereq-appfabric-cu7"     { "appfabric-11-cu7" }
                                "prereq-appfabric-hf"      { "appfabric-11-hotfix-kb3199763" }
                                "prereq-vcredist2012"      { "vcredist-2012-x64-sp2016" }
                                "prereq-vcredist-v14"      { "vcredist-v14-x64-spse" }
                                default                    { "" }
                            }
                            $catMb = if ($prereqMapId) { $this.GetCatalogItemInstalledMb($prereqMapId, "") } else { 0.0 }
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 20.0 }
                        }
                        "sql-install" {
                            $sqlProf = $this.GetActiveSqlTargetProfile()
                            $sqlItemId = if ($sqlProf -and $sqlProf.InstallerItemId) { [string]$sqlProf.InstallerItemId } else { "sql2017-express-adv" }
                            $catMb = $this.GetCatalogItemInstalledMb($sqlItemId, "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 3200.0 }
                            $stepSqlMb = $stepMb
                        }
                        "sql-cu-update" {
                            $sqlProf = $this.GetActiveSqlTargetProfile()
                            $sqlUpdId = if ($sqlProf -and $sqlProf.UpdateItemId) { [string]$sqlProf.UpdateItemId } else { "sql2017-cu31-gdr-kb5136062" }
                            $sqlKbId  = if ($sqlProf -and $sqlProf.UpdateHotfixId) { [string]$sqlProf.UpdateHotfixId } else { "KB5136062" }
                            $catMb = $this.GetCatalogItemInstalledMb($sqlUpdId, $sqlKbId)
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 320.0 }
                            $stepSqlMb = $stepMb
                        }
                        "sql-upgrade" {
                            $stepMb = 1500.0
                            $stepSqlMb = 1500.0
                        }
                        "ssms-install" {
                            $ssmsMbId = if ($this.DetectedOsCode -in @("WIN7SP1", "WIN81", "WS2012R2")) { "ssms-18-12-1" } else { "ssms-20-2-1" }
                            $catMb = $this.GetCatalogItemInstalledMb($ssmsMbId, "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 900.0 }
                            $stepSqlMb = $stepMb
                        }
                        "sp-install" {
                            $baseKey = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
                            $spCoreMb = switch ($this.SpEdition) {
                                "SPF2010" { $this.GetCatalogItemInstalledMb("spf2010-sp2-rtm-$baseKey", "") }
                                "SPS2010" {
                                    ($this.GetCatalogItemInstalledMb("sps2010-rtm-$baseKey", "") +
                                     $this.GetCatalogItemInstalledMb("sps2010-sp2-$baseKey-kb2687453", ""))
                                }
                                "SPS2013" {
                                    ($this.GetCatalogItemInstalledMb("sps2013-sp1-rtm-$baseKey", "") +
                                     $this.GetCatalogItemInstalledMb("sps2013-sp1-mark2-$baseKey-kb2880552", "") +
                                     $this.GetCatalogItemInstalledMb("svrsetup-15-0-4709-1000", ""))
                                }
                                "SPS2016" { $this.GetCatalogItemInstalledMb("sps2016-rtm-$baseKey", "") }
                                "SPS2019" { $this.GetCatalogItemInstalledMb("sps2019-rtm-$baseKey", "") }
                                "SPSSE"   { $this.GetCatalogItemInstalledMb("spsse-rtm-$baseKey", "") }
                                default {
                                    ($this.GetCatalogItemInstalledMb("spf2013-sp1-rtm-$baseKey", "") +
                                     $this.GetCatalogItemInstalledMb("spf2013-sp1-mark2-$baseKey-kb2880551", "") +
                                     $this.GetCatalogItemInstalledMb("wsssetup-15-0-4709-1000", ""))
                                }
                            }
                            if ($spCoreMb -le 0) { $spCoreMb = if ($this.SpEdition -in @("SPF2010", "SPS2010")) { 1200.0 } elseif ($this.SpEdition -in @("SPS2016", "SPS2019", "SPSSE")) { 2600.0 } else { 2100.0 } }
                            if ($effMode -eq "2") {
                                # Stand-alone installs SharePoint Core + embedded SQL Express engine (800 MB)
                                $stepMb = $spCoreMb + 800.0
                                $stepSqlMb = 800.0
                            } else {
                                $stepMb = $spCoreMb
                            }
                        }
                        "lp-install-*" {
                            $lpCult = ($sKey -replace '^lp-install-', '').ToLower()
                            $lpMb = switch ($this.SpEdition) {
                                "SPF2010" { $this.GetCatalogItemInstalledMb("spf2010-lp-$lpCult-sp2", "") }
                                "SPS2010" { $this.GetCatalogItemInstalledMb("sps2010-lp-$lpCult-sp2", "") }
                                "SPS2013" {
                                    ($this.GetCatalogItemInstalledMb("sps2013-lp-$lpCult-sp1-mark1", "") +
                                     $this.GetCatalogItemInstalledMb("sps2013-lp-$lpCult-sp1-mark2-kb2880554", ""))
                                }
                                "SPS2016" { $this.GetCatalogItemInstalledMb("sps2016-lp-$lpCult", "") }
                                "SPS2019" { $this.GetCatalogItemInstalledMb("sps2019-lp-$lpCult", "") }
                                "SPSSE"   { $this.GetCatalogItemInstalledMb("spsse-lp-$lpCult", "") }
                                default {
                                    $spf13LpIdTag = switch ($lpCult) {
                                        "pl-pl"      { "pl" }
                                        "sr-cyrl-cs" { "sr-cyrl-rs" }
                                        "sr-latn-cs" { "sr-latn-rs" }
                                        default      { $lpCult }
                                    }
                                    ($this.GetCatalogItemInstalledMb("spf2013-lp-$spf13LpIdTag-sp1-mark1", "") +
                                     $this.GetCatalogItemInstalledMb("spf2013-lp-$spf13LpIdTag-sp1-mark2-kb2880555", ""))
                                }
                            }
                            $stepMb = if ($lpMb -gt 0) { $lpMb } else { 650.0 }
                        }
                        "proofing-kb2920730-*" {
                            $prfCult = ($sKey -replace '^proofing-kb2920730-', '').ToLower()
                            $prfId = if ($this.SpEdition -eq "SPF2013") { "spf2013-proofing-tools-kb2920730-$prfCult" } else { "proofing-tools-kb2920730-$prfCult" }
                            $catMb = $this.GetCatalogItemInstalledMb($prfId, "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 25.0 }
                        }
                        "sp-cu-update" {
                            $catMb = switch ($this.SpEdition) {
                                "SPF2010" { $this.GetCatalogItemInstalledMb("spf2010-cu-april2021-kb4504709", "KB4504709") }
                                "SPS2010" { $this.GetCatalogItemInstalledMb("sps2010-cu-april2021-kb4504701", "KB4504701") }
                                "SPS2013" { $this.GetCatalogItemInstalledMb("sps2013-cu-april2023-kb5002381", "KB5002381") }
                                "SPS2016" { ($this.GetCatalogItemInstalledMb("sps2016-cu-aug2026-kb5002905", "KB5002905") + $this.GetCatalogItemInstalledMb("sps2016-cu-loc-aug2026-kb5002906", "KB5002906")) }
                                "SPS2019" { ($this.GetCatalogItemInstalledMb("sps2019-cu-aug2026-kb5002894", "KB5002894") + $this.GetCatalogItemInstalledMb("sps2019-cu-loc-aug2026-kb5002896", "KB5002896")) }
                                "SPSSE"   { $this.GetCatalogItemInstalledMb("spsse-cu-dec2026-kb5002953", "KB5002953") }
                                default   { $this.GetCatalogItemInstalledMb("spf2013-cu-april2023-kb5002379", "KB5002379") }
                            }
                            $stepMb = if ($catMb -gt 0) { $catMb } else { if ($this.SpEdition -in @("SPF2010", "SPS2010")) { 350.0 } elseif ($this.SpEdition -in @("SPS2016", "SPS2019", "SPSSE")) { 1800.0 } else { 1400.0 } }
                        }
                        "psconfig" {
                            if ($effMode -eq "2") {
                                # Stand-alone SharePoint SQL databases (Config, AdminContent, Content, Logging, Search + logs)
                                $stepMb = 3500.0
                                $stepSqlMb = 3500.0
                            } elseif ($effMode -eq "3") {
                                # Single-Server Farm SharePoint SQL databases (Config, AdminContent, Content, Logging, Search/BDC/Settings + logs)
                                $stepMb = 4000.0
                                $stepSqlMb = 4000.0
                            } else {
                                # Complete mode (external SQL Server): local IIS virtual directories & config cache only
                                $stepMb = 150.0
                            }
                        }
                        "ulsviewer-install" {
                            $catMb = $this.GetCatalogItemInstalledMb("uls-viewer", "")
                            $stepMb = if ($catMb -gt 0) { $catMb } else { 5.0 }
                        }
                        "env-shortcuts-psprofile" { $stepMb = 5.0 }
                        "sp-workgroup-sddl-fix" { $stepMb = 1.0 }
                        "sp-postconfig-verify-and-site" { $stepMb = 5.0 }
                        default {
                            if ($sKey -like "kb*") {
                                $kbLookup = if ($sObj.HotfixId) { [string]$sObj.HotfixId } else { $sKey.ToUpper() }
                                $catMb = $this.GetCatalogItemInstalledMb("", $kbLookup)
                                $stepMb = if ($catMb -gt 0) { $catMb } else { 150.0 }
                            } elseif ($sCat -like "windows_updates_*") {
                                $stepMb = 150.0
                            }
                        }
                    }

                    $compTodoMb += $stepMb
                    $sqlAndDbTodoMb += $stepSqlMb
                }
            } else {
                $lpCnt = if ($this.SelectedSpLanguages) { $this.SelectedSpLanguages.Count } else { 0 }
                $baseCompMb = 2700.0 + 3500.0 + ($lpCnt * 650.0)
                if ($effMode -eq "2") {
                    $sqlAndDbTodoMb = 6100.0 + 900.0
                    $compTodoMb = $baseCompMb + $sqlAndDbTodoMb
                } elseif ($effMode -eq "3") {
                    $sqlAndDbTodoMb = 7200.0 + 900.0
                    $compTodoMb = $baseCompMb + $sqlAndDbTodoMb
                } else {
                    $sqlAndDbTodoMb = 900.0
                    $compTodoMb = $baseCompMb + 150.0 + $sqlAndDbTodoMb
                }
            }

            $unpackTotalRound = [math]::Round($unpackTotalMb, 0)
            $unpackTodoRound = [math]::Round($unpackTodoMb, 0)
            $compTodoRound = [math]::Round($compTodoMb, 0)
            $sqlAndDbRound = [math]::Round($sqlAndDbTodoMb, 0)
            $totalNeededNowMb = $unpackTodoRound + $compTodoRound
            $totalNeededNowGb = [math]::Round(($totalNeededNowMb / 1024.0), 1)

            $sqlNote = if ($effMode -eq "2") {
                $fmt2 = if ($t.PSObject.Properties["InstallSqlNoteStandaloneFmt"] -and $t.InstallSqlNoteStandaloneFmt) {
                    $t.InstallSqlNoteStandaloneFmt
                } else {
                    "incl. SQL + Stand-alone SP DBs: {0} MB"
                }
                [string]::Format($fmt2, $sqlAndDbRound)
            } elseif ($effMode -eq "3") {
                $fmt3 = if ($t.PSObject.Properties["InstallSqlNoteSingleFmt"] -and $t.InstallSqlNoteSingleFmt) {
                    $t.InstallSqlNoteSingleFmt
                } else {
                    "incl. SQL + Single-Server SP DBs: {0} MB"
                }
                [string]::Format($fmt3, $sqlAndDbRound)
            } else {
                $fmt1 = if ($t.PSObject.Properties["InstallSqlNoteCompleteFmt"] -and $t.InstallSqlNoteCompleteFmt) {
                    $t.InstallSqlNoteCompleteFmt
                } else {
                    "ext. SQL, local SQL/SSMS: {0} MB"
                }
                [string]::Format($fmt1, $sqlAndDbRound)
            }

            $driveInfo = $this.GetDefaultInstallDriveSpace()
            $instDiskFmt = if ($t.PSObject.Properties["InstallDiskSpaceFmt"] -and $t.InstallDiskSpaceFmt) {
                $t.InstallDiskSpaceFmt
            } else {
                "Disk ({0}): unpacking: {1} MB (remaining: {2} MB) | components: {3} MB ({4}) | Required: {5} MB ({6} GB) | Free: {7} MB ({8} GB)"
            }
            $instDiskText = [string]::Format(
                $instDiskFmt,
                $driveInfo.DriveLabel,
                $unpackTotalRound,
                $unpackTodoRound,
                $compTodoRound,
                $sqlNote,
                $totalNeededNowMb,
                $totalNeededNowGb,
                $driveInfo.FreeMb,
                $driveInfo.FreeGb
            )

            $isInstDiskLow = ($totalNeededNowMb -gt 0 -and $driveInfo.FreeMb -lt $totalNeededNowMb)
            if ($isInstDiskLow) {
                $lowTag = if ($t.PSObject.Properties["DiskSpaceLowTag"] -and $t.DiskSpaceLowTag) { $t.DiskSpaceLowTag } else { " [INSUFFICIENT DISK SPACE!]" }
                $instDiskText += $lowTag
                $this.LblInstallDiskSpace.ForeColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
            } else {
                $this.LblInstallDiskSpace.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
            }
            $this.LblInstallDiskSpace.Text = $instDiskText
        }

        if ($this.StartButton -and -not $this.IsRunning) {
            $this.StartButton.Enabled = $this.IsInstallReady
            if ($this.IsInstallReady) {
                $this.StartButton.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
            } else {
                $this.StartButton.BackColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
            }
        }
        if ($this.LblInstallMissing) {
            $this.LblInstallMissing.Cursor = if ($needsLicUnlock -and (-not $this.IsRunning)) { [System.Windows.Forms.Cursors]::Hand } else { [System.Windows.Forms.Cursors]::Default }
            $this.LblInstallMissing.Tag = if ($needsLicUnlock -and (-not $this.IsRunning)) { "UnlockRequired" } else { "" }
        }
        if ($this.BtnUnlockInstallVariant) {
            $isPlInst = ($this.CurrentLanguage -like "pl*")
            $this.BtnUnlockInstallVariant.Text = if ($isPlInst) { "Odblokuj wariant..." } else { "Unlock Variant..." }
            $showInstUnlock = ((-not $this.IsRunning) -and $needsLicUnlock)
            $this.BtnUnlockInstallVariant.Visible = $showInstUnlock
            if ($showInstUnlock) { $this.BtnUnlockInstallVariant.BringToFront() }
        }
    }


    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateAutoLogonStatusLabel" -Value {
        if (-not $this.LblAutoLogonStatus -or -not $this.ChkAutoLogon) { return }
        $t = $this.CurrentStrings
        $isChecked = [bool]$this.ChkAutoLogon.Checked
        $hasPass = ($this.TxtAutoLogonPass -and -not [string]::IsNullOrEmpty($this.TxtAutoLogonPass.Text))

        if ($this.TxtAutoLogonPass) { $this.TxtAutoLogonPass.Enabled = $isChecked }
        if ($this.ChkShowAutoPass)  { $this.ChkShowAutoPass.Enabled = $isChecked }

        if ($isChecked -and $hasPass) {
            $this.LblAutoLogonStatus.Text = if ($t -and $t.AutoLogonStatusActive) {
                $t.AutoLogonStatusActive
            } else {
                "[OK] Active - required reboot will run automatically (15s timeout)"
            }
            $this.LblAutoLogonStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        }
        elseif ($isChecked -and -not $hasPass) {
            $this.LblAutoLogonStatus.Text = if ($t -and $t.AutoLogonStatusNoPass) {
                $t.AutoLogonStatusNoPass
            } else {
                "[!] Enter account password to configure Winlogon AutoAdminLogon"
            }
            $this.LblAutoLogonStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
        }
        else {
            $this.LblAutoLogonStatus.Text = if ($t -and $t.AutoLogonStatusManual) {
                $t.AutoLogonStatusManual
            } else {
                "Manual mode - installer will pause before rebooting"
            }
            $this.LblAutoLogonStatus.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "IsAutoLogonTimestampExpired" -Value {
        param([string]$UtcIsoString)
        if ([string]::IsNullOrWhiteSpace($UtcIsoString)) { return $true }
        $parsedDto = [datetimeoffset]::MinValue
        if (-not [datetimeoffset]::TryParse($UtcIsoString, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsedDto)) {
            if (-not [datetimeoffset]::TryParse($UtcIsoString, [ref]$parsedDto)) {
                return $true
            }
        }
        $elapsedHours = ([datetimeoffset]::UtcNow - $parsedDto.ToUniversalTime()).TotalHours
        if ($elapsedHours -ge 6.0 -or $elapsedHours -lt -0.1) {
            return $true
        }
        return $false
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "TestAccountCredential" -Value {
        param(
            [string]$Domain,
            [string]$UserName,
            [string]$Password
        )
        if ([string]::IsNullOrWhiteSpace($UserName)) { return $false }
        $effDom = if ([string]::IsNullOrWhiteSpace($Domain) -or $Domain -eq ".") { $env:COMPUTERNAME } else { $Domain }
        return (Test-SPWindowsCredentials -Account $UserName -Domain $effDom -Password $Password -LogonType 2 -FallbackLocalDomain)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ClearAutoLogonPassword" -Value {
        param([bool]$UncheckBox = $false)
        $prevUpdating = [bool]$this.IsUpdatingAutoLogon
        $this.IsUpdatingAutoLogon = $true
        try {
            $this.AutoLogonPassUpdatedUtc = ""
            if ($this.TxtAutoLogonPass) {
                $this.TxtAutoLogonPass.Text = ""
            }
            if ($UncheckBox -and $this.ChkAutoLogon) {
                $this.ChkAutoLogon.Checked = $false
            }
            if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                $null = Disable-SPWinlogonAutoLogon -StateDir $this.StateDir -AccountName ([string]$this.CurrentAccount)
            } else {
                $winlogonPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
                try {
                    New-ItemProperty -Path $winlogonPath -Name "AutoAdminLogon" -Value "0" -PropertyType String -Force -ErrorAction SilentlyContinue | Out-Null
                    New-ItemProperty -Path $winlogonPath -Name "ForceAutoLogon" -Value "0" -PropertyType String -Force -ErrorAction SilentlyContinue | Out-Null
                    Remove-ItemProperty -Path $winlogonPath -Name "DefaultPassword" -Force -ErrorAction SilentlyContinue
                    Remove-ItemProperty -Path $winlogonPath -Name "AutoLogonCount" -Force -ErrorAction SilentlyContinue
                    Remove-ItemProperty -Path $winlogonPath -Name "AutoLogonSID" -Force -ErrorAction SilentlyContinue
                } catch { $null = $_ }
            }
            try {
                if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
                $stateObj = @{
                    enabled              = [bool]($this.ChkAutoLogon -and $this.ChkAutoLogon.Checked)
                    account              = [string]$this.CurrentAccount
                    passwordUpdatedAtUtc = ""
                    protectedPassword    = ""
                }
                $jsonAl = $stateObj | ConvertTo-Json -Depth 2
                [System.IO.File]::WriteAllText($this.AutoLogonStateFile, $jsonAl, [System.Text.Encoding]::UTF8)
                if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                    Set-SPPrivateStateFileAcl -FilePath $this.AutoLogonStateFile
                }
            } catch { $null = $_ }
        }
        finally {
            $this.IsUpdatingAutoLogon = $prevUpdating
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "CheckAutoLogonPasswordExpiration" -Value {
        if ($this.IsRunning) { return $false }
        $hasPass = ($this.TxtAutoLogonPass -and -not [string]::IsNullOrEmpty($this.TxtAutoLogonPass.Text))
        $hasTs = (-not [string]::IsNullOrWhiteSpace($this.AutoLogonPassUpdatedUtc))
        if ($hasPass -or $hasTs) {
            if ($this.IsAutoLogonTimestampExpired($this.AutoLogonPassUpdatedUtc)) {
                $this.ClearAutoLogonPassword($true)
                $this.UpdateAutoLogonStatusLabel()
                return $true
            }
        }
        return $false
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "LoadAutoLogonState" -Value {
        $this.IsUpdatingAutoLogon = $true
        try {
            $accRaw = [string]$this.CurrentAccount
            $currDom = $env:COMPUTERNAME
            $currUsr = $accRaw
            if ($accRaw -match '^([^\\]+)\\(.+)$') {
                $currDom = $matches[1]
                $currUsr = $matches[2]
            }
            if ([string]::IsNullOrWhiteSpace($currDom) -or $currDom -eq ".") {
                $currDom = if ($this.IsDomainController -and $this.DetectedDomainNetBios) { $this.DetectedDomainNetBios } else { $env:COMPUTERNAME }
            } elseif ($this.IsDomainController -and $this.DetectedDomainNetBios -and ($currDom -ieq $env:COMPUTERNAME)) {
                $currDom = $this.DetectedDomainNetBios
            }

            $winlogonPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
            $regUser = ""
            $regPass = ""
            try {
                $wl = Get-ItemProperty -Path $winlogonPath -ErrorAction SilentlyContinue
                if ($wl) {
                    if ($wl.PSObject.Properties["DefaultUserName"]) { $regUser = [string]$wl.DefaultUserName }
                    if ($wl.PSObject.Properties["DefaultPassword"]) { $regPass = [string]$wl.DefaultPassword }
                }
            } catch { $null = $_ }

            # Always immediately disarm any one-shot Winlogon AutoLogon armed by our installer before the reboot
            if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                $null = Disable-SPWinlogonAutoLogon -StateDir $this.StateDir -AccountName "$currDom\$currUsr" -OnlyIfArmedByInstaller
            }

            $savedEnabled = $null
            $savedAccount = ""
            $savedUpdatedUtc = ""
            $savedProtectedPass = ""
            if ($this.AutoLogonStateFile -and (Test-Path -LiteralPath $this.AutoLogonStateFile -ErrorAction SilentlyContinue)) {
                try {
                    $rawAl = Get-Content -LiteralPath $this.AutoLogonStateFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
                    if ($rawAl) {
                        $objAl = ConvertFrom-Json -InputObject $rawAl -ErrorAction SilentlyContinue
                        if ($objAl) {
                            if ($objAl.PSObject.Properties["enabled"]) {
                                $savedEnabled = [bool]$objAl.enabled
                            }
                            if ($objAl.PSObject.Properties["account"] -and $null -ne $objAl.account) {
                                $savedAccount = [string]$objAl.account
                            }
                            if ($objAl.PSObject.Properties["passwordUpdatedAtUtc"] -and $null -ne $objAl.passwordUpdatedAtUtc) {
                                $savedUpdatedUtc = [string]$objAl.passwordUpdatedAtUtc
                            }
                            if ($objAl.PSObject.Properties["protectedPassword"] -and $null -ne $objAl.protectedPassword) {
                                $savedProtectedPass = [string]$objAl.protectedPassword
                            }
                        }
                    }
                } catch { $null = $_ }
            }

            # 1. Check if started under a different user account than the one stored in autologon.json
            $isDifferentAccount = $false
            if (-not [string]::IsNullOrWhiteSpace($savedAccount)) {
                $sUsr = if ($savedAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $savedAccount }
                if ($sUsr -ine $currUsr) {
                    $isDifferentAccount = $true
                }
            }

            if ($isDifferentAccount) {
                $this.ClearAutoLogonPassword($true)
                $this.UpdateAutoLogonStatusLabel()
                return
            }

            # 2. If user explicitly disabled AutoLogon (or completed installation), keep it disabled and clean Winlogon
            if ($savedEnabled -eq $false) {
                $this.ClearAutoLogonPassword($true)
                $this.UpdateAutoLogonStatusLabel()
                return
            }

            $resolvedPass = ""
            $resolvedUtc  = ""
            $isExpired = $this.IsAutoLogonTimestampExpired($savedUpdatedUtc)

            # Prefer DPAPI-protected carryover secret in autologon.json (never rely on persistent Winlogon DefaultPassword)
            if (-not [string]::IsNullOrWhiteSpace($savedProtectedPass) -and (-not $isExpired)) {
                if (Get-Command Unprotect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
                    $decPass = Unprotect-SPAutoLogonSecret -ProtectedText $savedProtectedPass
                    if (-not [string]::IsNullOrEmpty($decPass)) {
                        $resolvedPass = $decPass
                        $resolvedUtc  = $savedUpdatedUtc
                    }
                }
            }

            # Legacy migration: if upgrading from an older installer that left Winlogon DefaultPassword for this same account
            if ([string]::IsNullOrEmpty($resolvedPass) -and (-not [string]::IsNullOrEmpty($regPass)) -and ($savedEnabled -eq $true) -and (-not $isExpired) -and ([string]::IsNullOrWhiteSpace($regUser) -or ($regUser -ieq $currUsr))) {
                $resolvedPass = $regPass
                $resolvedUtc  = $savedUpdatedUtc
                # Immediately strip legacy persistent Winlogon AutoAdminLogon & DefaultPassword!
                if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                    $null = Disable-SPWinlogonAutoLogon -StateDir $this.StateDir -AccountName "$currDom\$currUsr"
                }
            } elseif ([string]::IsNullOrEmpty($resolvedPass) -and ($null -eq $savedEnabled)) {
                # First run (autologon.json does not exist yet): check configured SharePoint/SQL service account password if it matches current user
                $planAlInit = $this.GetPlannedAdDomainInfo()
                if ($planAlInit -and -not [string]::IsNullOrEmpty($planAlInit.DefaultPassword)) {
                    $cand = [string]$planAlInit.DefaultPassword
                    if ($this.TestAccountCredential($currDom, $currUsr, $cand)) {
                        $resolvedPass = $cand
                        $resolvedUtc  = [datetime]::UtcNow.ToString("o")
                    }
                }
            }

            if ([string]::IsNullOrEmpty($resolvedPass)) {
                $this.ClearAutoLogonPassword($true)
                $this.UpdateAutoLogonStatusLabel()
                return
            }

            # 3. Valid active AutoLogon preference within 6-hour window: keep in memory + DPAPI state file ONLY.
            # NEVER enable Winlogon AutoAdminLogon here — Winlogon is armed JIT immediately before an actual reboot/logoff.
            $this.AutoLogonPassUpdatedUtc = $resolvedUtc
            $this.TxtAutoLogonPass.Text = $resolvedPass
            $this.ChkAutoLogon.Checked = $true

            try {
                if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
                $encPass = if (Get-Command Protect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
                    Protect-SPAutoLogonSecret -PlainText $resolvedPass
                } else { "" }
                $stateObj = @{
                    enabled              = $true
                    account              = "$currDom\$currUsr"
                    passwordUpdatedAtUtc = [string]$this.AutoLogonPassUpdatedUtc
                    protectedPassword    = $encPass
                }
                $jsonAl = $stateObj | ConvertTo-Json -Depth 2
                [System.IO.File]::WriteAllText($this.AutoLogonStateFile, $jsonAl, [System.Text.Encoding]::UTF8)
                if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                    Set-SPPrivateStateFileAcl -FilePath $this.AutoLogonStateFile
                }
            } catch { $null = $_ }

            $this.UpdateAutoLogonStatusLabel()
        }
        finally {
            $this.IsUpdatingAutoLogon = $false
        }
    }

    # Persists AutoLogon preference + DPAPI secret in state file ONLY (does NOT leave Winlogon AutoAdminLogon enabled while running)
    $controller | Add-Member -MemberType ScriptMethod -Name "SyncAutoLogonRegistry" -Value {
        if ($this.IsUpdatingAutoLogon) { return }

        # When unchecked, immediately clear password from UI, Winlogon registry, and state file
        if (-not $this.ChkAutoLogon.Checked) {
            $this.ClearAutoLogonPassword($false)
            $this.UpdateAutoLogonStatusLabel()
            return
        }

        # Enforce 6-hour password expiration if a password is present
        if ($this.CheckAutoLogonPasswordExpiration()) {
            return
        }

        $hasPass = ($this.TxtAutoLogonPass -and -not [string]::IsNullOrEmpty($this.TxtAutoLogonPass.Text))
        if ($hasPass -and [string]::IsNullOrWhiteSpace($this.AutoLogonPassUpdatedUtc)) {
            $this.AutoLogonPassUpdatedUtc = [datetime]::UtcNow.ToString("o")
        }
        elseif (-not $hasPass) {
            $this.AutoLogonPassUpdatedUtc = ""
        }

        $accRaw = [string]$this.CurrentAccount
        $currDom = $env:COMPUTERNAME
        $currUsr = $accRaw
        if ($accRaw -match '^([^\\]+)\\(.+)$') {
            $currDom = $matches[1]
            $currUsr = $matches[2]
        }
        if ([string]::IsNullOrWhiteSpace($currDom) -or $currDom -eq "." -or ($this.IsDomainController -and $this.DetectedDomainNetBios -and $currDom -ieq $env:COMPUTERNAME)) {
            $currDom = if ($this.IsDomainController -and $this.DetectedDomainNetBios) { $this.DetectedDomainNetBios } else { $env:COMPUTERNAME }
        }

        try {
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            $encPass = if ($hasPass -and (Get-Command Protect-SPAutoLogonSecret -ErrorAction SilentlyContinue)) {
                Protect-SPAutoLogonSecret -PlainText $this.TxtAutoLogonPass.Text
            } else { "" }
            $stateObj = @{
                enabled              = [bool]$this.ChkAutoLogon.Checked
                account              = "$currDom\$currUsr"
                passwordUpdatedAtUtc = [string]$this.AutoLogonPassUpdatedUtc
                protectedPassword    = $encPass
            }
            $jsonAl = $stateObj | ConvertTo-Json -Depth 2
            [System.IO.File]::WriteAllText($this.AutoLogonStateFile, $jsonAl, [System.Text.Encoding]::UTF8)
            if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                Set-SPPrivateStateFileAcl -FilePath $this.AutoLogonStateFile
            }
        } catch { $null = $_ }

        # Keep Winlogon AutoAdminLogon disarmed while running; it is only armed JIT right before reboot/logoff
        if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
            $null = Disable-SPWinlogonAutoLogon -StateDir $this.StateDir -AccountName "$currDom\$currUsr" -OnlyIfArmedByInstaller
        }

        $this.UpdateAutoLogonStatusLabel()
    }

    # Just-In-Time (JIT) arming of one-shot Winlogon AutoAdminLogon (AutoLogonCount=1) immediately before an actual reboot or logoff
    $controller | Add-Member -MemberType ScriptMethod -Name "ArmOneShotWinlogonAutoLogon" -Value {
        param(
            [bool]$ForLogoff = $false,
            [string]$OverrideDomain = "",
            [string]$OverrideUser = ""
        )
        if (-not ($this.ChkAutoLogon -and $this.ChkAutoLogon.Checked)) { return $false }
        if ($this.CheckAutoLogonPasswordExpiration()) { return $false }
        $passPlain = if ($this.TxtAutoLogonPass) { [string]$this.TxtAutoLogonPass.Text } else { "" }
        if ([string]::IsNullOrEmpty($passPlain)) { return $false }

        $accRaw = [string]$this.CurrentAccount
        $effDom = $env:COMPUTERNAME
        $effUsr = $accRaw
        if ($accRaw -match '^([^\\]+)\\(.+)$') {
            $effDom = $matches[1]
            $effUsr = $matches[2]
        }
        if (-not [string]::IsNullOrWhiteSpace($OverrideDomain)) { $effDom = $OverrideDomain.Trim() }
        if (-not [string]::IsNullOrWhiteSpace($OverrideUser))   { $effUsr = $OverrideUser.Trim() }
        if ([string]::IsNullOrWhiteSpace($effDom) -or $effDom -eq "." -or ($this.IsDomainController -and $this.DetectedDomainNetBios -and $effDom -ieq $env:COMPUTERNAME)) {
            $effDom = if ($this.IsDomainController -and $this.DetectedDomainNetBios) { $this.DetectedDomainNetBios } else { $env:COMPUTERNAME }
        }

        # Persist DPAPI-encrypted carryover in autologon.json for subsequent reboots within the same installation
        try {
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            if ($this.IsRunning -or [string]::IsNullOrWhiteSpace($this.AutoLogonPassUpdatedUtc)) {
                $this.AutoLogonPassUpdatedUtc = [datetime]::UtcNow.ToString("o")
            }
            $encPass = if (Get-Command Protect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
                Protect-SPAutoLogonSecret -PlainText $passPlain
            } else { "" }
            $stateObj = @{
                enabled              = $true
                account              = "$effDom\$effUsr"
                passwordUpdatedAtUtc = [string]$this.AutoLogonPassUpdatedUtc
                protectedPassword    = $encPass
            }
            [System.IO.File]::WriteAllText($this.AutoLogonStateFile, ($stateObj | ConvertTo-Json -Depth 2), [System.Text.Encoding]::UTF8)
            if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                Set-SPPrivateStateFileAcl -FilePath $this.AutoLogonStateFile
            }
        } catch { $null = $_ }

        if (Get-Command Enable-SPWinlogonAutoLogonOnce -ErrorAction SilentlyContinue) {
            return (Enable-SPWinlogonAutoLogonOnce -Domain $effDom -UserName $effUsr -Password $passPlain -StateDir $this.StateDir -ForLogoff:$ForLogoff)
        }
        return $false
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SaveStepChecksState" -Value {
        try {
            if (-not (Test-Path $this.StateDir)) { New-Item -ItemType Directory -Path $this.StateDir -Force | Out-Null }
            $json = $this.StepCheckOverrides | ConvertTo-Json -Depth 3
            [System.IO.File]::WriteAllText($this.StepChecksFile, $json, [System.Text.Encoding]::UTF8)
            if ($this.StepRestartsFile) {
                $rJson = $this.StepRestartOverrides | ConvertTo-Json -Depth 3
                [System.IO.File]::WriteAllText($this.StepRestartsFile, $rJson, [System.Text.Encoding]::UTF8)
            }
            if ($this.StopBeforeStepFile) {
                if (-not [string]::IsNullOrWhiteSpace($this.StopBeforeStepId)) {
                    [System.IO.File]::WriteAllText($this.StopBeforeStepFile, $this.StopBeforeStepId.Trim(), [System.Text.Encoding]::UTF8)
                } elseif (Test-Path -LiteralPath $this.StopBeforeStepFile -ErrorAction SilentlyContinue) {
                    Remove-Item -LiteralPath $this.StopBeforeStepFile -Force -ErrorAction SilentlyContinue
                }
            }
            if ($this.OpenPsConfigWizardFile) {
                $wizFlagVal = if ($this.OpenPsConfigWizard) { "1" } else { "0" }
                [System.IO.File]::WriteAllText($this.OpenPsConfigWizardFile, $wizFlagVal, [System.Text.Encoding]::UTF8)
            }
        } catch { $null = $_ }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "LoadStepChecksState" -Value {
        if ($this.StepChecksFile -and (Test-Path -LiteralPath $this.StepChecksFile -ErrorAction SilentlyContinue)) {
            try {
                $raw = Get-Content -LiteralPath $this.StepChecksFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
                if ($raw) {
                    $obj = ConvertFrom-Json -InputObject $raw -ErrorAction SilentlyContinue
                    if ($obj) {
                        foreach ($p in $obj.PSObject.Properties) {
                            $this.StepCheckOverrides[$p.Name] = [bool]$p.Value
                        }
                    }
                }
            } catch { $null = $_ }
        }
        if ($this.StepRestartsFile -and (Test-Path -LiteralPath $this.StepRestartsFile -ErrorAction SilentlyContinue)) {
            try {
                $rawR = Get-Content -LiteralPath $this.StepRestartsFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
                if ($rawR) {
                    $objR = ConvertFrom-Json -InputObject $rawR -ErrorAction SilentlyContinue
                    if ($objR) {
                        foreach ($p in $objR.PSObject.Properties) {
                            $this.StepRestartOverrides[$p.Name] = [string]$p.Value
                        }
                    }
                }
            } catch { $null = $_ }
        }
        if ($this.StopBeforeStepFile -and (Test-Path -LiteralPath $this.StopBeforeStepFile -ErrorAction SilentlyContinue)) {
            try {
                $rawStop = Get-Content -LiteralPath $this.StopBeforeStepFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
                $this.StopBeforeStepId = if ($rawStop) { $rawStop.Trim() } else { "" }
            } catch { $null = $_ }
        }
        if ($this.OpenPsConfigWizardFile -and (Test-Path -LiteralPath $this.OpenPsConfigWizardFile -ErrorAction SilentlyContinue)) {
            try {
                $rawWiz = Get-Content -LiteralPath $this.OpenPsConfigWizardFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
                if ($rawWiz -and $rawWiz.Trim() -in @("1", "true", "True", "yes")) {
                    $this.OpenPsConfigWizard = $true
                } else {
                    $this.OpenPsConfigWizard = $false
                }
            } catch { $null = $_ }
        } else {
            $this.OpenPsConfigWizard = $false
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ResetInstallTabSettingsToDefault" -Value {
        param([bool]$RefreshGrid = $true, [bool]$ClearStatusMap = $false)
        if (-not $this.IsInitialized) { return }
        if ($this.StepCheckOverrides)   { $this.StepCheckOverrides.Clear() }
        if ($this.StepRestartOverrides) { $this.StepRestartOverrides.Clear() }
        if ($this.StepStatusMap) {
            if ($ClearStatusMap) {
                $this.StepStatusMap.Clear()
            } else {
                foreach ($kSt in @($this.StepStatusMap.Keys)) {
                    if ($kSt -like "prep-*") {
                        $null = $this.StepStatusMap.Remove($kSt)
                    }
                }
            }
        }
        $this.InvalidateSelectionCache()
        $this.StopBeforeStepId = ""
        $this.OpenPsConfigWizard = $false
        $this.SaveStepChecksState()
        if ($RefreshGrid) {
            if ($this.TabControl -and $this.TabInstall -and ($this.TabControl.SelectedTab -ne $this.TabInstall)) {
                $this.IsStepsGridDirty = $true
            } else {
                $this.RefreshStepsGrid()
            }
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "TestStepIsPrepared" -Value {
        param($StepObj)
        if (-not $StepObj) { return $true }
        if ($StepObj.IsDynamicRestart) { return $true }

        $sId = [string]$StepObj.Id
        if ($sId -and $this.StepPreparedCache -and $this.StepPreparedCache.ContainsKey($sId)) {
            return [bool]$this.StepPreparedCache[$sId]
        }

        $sCat = [string]$StepObj.Category
        $hostOs = if ($this.DetectedOsCode) { $this.DetectedOsCode } else { "WS2012R2" }

        if ($sId -eq "enable-netfx35") {
            $st35 = if ($this.StepStatusMap -and $this.StepStatusMap.ContainsKey("enable-netfx35")) { [string]$this.StepStatusMap["enable-netfx35"].Status } else { "" }
            $res35 = if ($st35 -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) {
                $true
            } else {
                $det = $this.GetSxsDetails($hostOs)
                [bool]($det -and $det.Present -and (-not $det.BuildMismatch))
            }
            if ($this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $res35 }
            return $res35
        }

        # Built-in OS/script steps that do not require an external installer file
        if ($sCat -in @("os_roles", "env_config", "reboot_check") -or
            $sId -in @("sql-optimize", "sql-standalone-reg-spoof", "sql-standalone-reg-restore", "sql-alias-config", "psconfig", "sp-postconfig-verify-and-site")) {
            if ($sId -and $this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $true }
            return $true
        }

        $catIdx = $this.GetCatalogItemIndex()

        # For prep-* steps: check if already unpacked OR if source archive exists in DL
        if ($sId -like "prep-*") {
            $prepSt = $this.GetPrepStepState($sId)
            if ($prepSt -and $prepSt.Status -eq "ok") {
                if ($this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $true }
                return $true
            }
            $prepRes = switch -Wildcard ($sId) {
                "prep-7zip"            { [bool]($this.FindExistingPath("DL\tools\7z2607-x64.exe") -or $this.FindExistingPath("DL\7z2607-x64.exe")); break }
                "prep-ulsviewer"       { [bool]($this.FindExistingPath("DL\tools\ulsviewer.zip") -or $this.FindExistingPath("DL\ulsviewer.zip")); break }
                "prep-sqlncli"         {
                    if ($this.SpEdition -in @("SPF2010", "SPS2010")) {
                        [bool]($this.FindExistingPath("DL\prerequisities-2010\sqlserver2008r2-kb4057113-x64_7b9e28a50fd475fa74e90d2c10c02ff5aa34087f.exe") -or $this.FindExistingPath("DL\sqlserver2008r2-kb4057113-x64_7b9e28a50fd475fa74e90d2c10c02ff5aa34087f.exe") -or $this.FindExistingPath("DL\prerequisities-2010\sqlncli_2008r2_sp3_x64.msi"))
                    } else {
                        [bool]($this.FindExistingPath("DL\prerequisities-2013\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe") -or $this.FindExistingPath("DL\prerequisities-2016\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe") -or $this.FindExistingPath("DL\prerequisities-2019\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe"))
                    }
                    break
                }
                "prep-sync"            { [bool]($this.FindExistingPath("DL\prerequisities-2010\SyncSetup_en.x64.zip") -or $this.FindExistingPath("DL\prerequisities-2013\SyncSetup_en.x64.zip") -or $this.FindExistingPath("DL\prerequisities-2010\Synchronization.msi") -or $this.FindExistingPath("DL\prerequisities-2016\SyncSetup_en.x64.zip") -or $this.FindExistingPath("DL\prerequisities-2019\SyncSetup_en.x64.zip")); break }
                "prep-msipc"           { [bool]($this.FindExistingPath("DL\prerequisities-2013\setup_msipc_x64.exe") -or $this.FindExistingPath("DL\prerequisities-2016\setup_msipc_x64.exe") -or $this.FindExistingPath("DL\prerequisities-2019\setup_msipc_x64.exe")); break }
                "prep-filterpack-2010" { [bool]($this.FindExistingPath("DL\prerequisities-2010\FilterPack64bit.exe") -or $this.FindExistingPath("DL\FilterPack64bit.exe")); break }
                "prep-sql-installer" {
                    $sqlProf = $this.GetActiveSqlTargetProfile()
                    $dlFn = if ($sqlProf -and $sqlProf.DownloadFileName) { [string]$sqlProf.DownloadFileName } else { "SQLEXPRADV_2017_x64_ENU.exe" }
                    [bool]($this.FindExistingPath("DL\sql\$dlFn") -or $this.FindExistingPath("DL\$dlFn"))
                    break
                }
                "prep-wsssetup"        { [bool]($this.FindExistingPath("DL\sharePointFundation-2013\updates\wsssetup_15-0-4709-1000_x64.zip") -or $this.FindExistingPath("DL\wsssetup_15-0-4709-1000_x64.zip")); break }
                "prep-svrsetup"        { [bool]($this.FindExistingPath("DL\sharePointServer-2013\updates\svrsetup_15-0-4709-1000_x64.zip") -or $this.FindExistingPath("DL\svrsetup_15-0-4709-1000_x64.zip")); break }
                default {
                    $defOk = $false
                    if ($sId -eq "prep-proofing-cabs") {
                        $foundAnyPrf = $false
                        $allPrfOk = $true
                        foreach ($itPrf in $catIdx.ProofingItems) {
                            if ($this.IsItemRequiredForCurrentMode($itPrf)) {
                                $foundAnyPrf = $true
                                $piPrf = $this.GetItemPreparationInfo($itPrf)
                                if (-not ($piPrf -and ($piPrf.Ready -or $piPrf.SourceExists))) {
                                    $allPrfOk = $false
                                    break
                                }
                            }
                        }
                        $defOk = ($foundAnyPrf -and $allPrfOk)
                    }
                    elseif ($sId -eq "prep-sp2010-cu-cabs") {
                        $foundAny2010 = $false
                        $all2010Ok = $true
                        foreach ($it2010 in $catIdx.CuAnd2010Items) {
                            if ($this.ShouldItemBeChecked($it2010)) {
                                $foundAny2010 = $true
                                $pi2010 = $this.GetItemPreparationInfo($it2010)
                                if (-not ($pi2010 -and ($pi2010.Ready -or $pi2010.SourceExists))) {
                                    $all2010Ok = $false
                                    break
                                }
                            }
                        }
                        $defOk = ($foundAny2010 -and $all2010Ok)
                    }
                    elseif ($sId -eq "prep-sp-core") {
                        foreach ($it in $catIdx.SpCoreItems) {
                            if ((-not $it.kb -or $this.SpEdition -eq "SPF2010") -and ($it.id -notin @("wsssetup-15-0-4709-1000", "svrsetup-15-0-4709-1000")) -and $this.IsItemRequiredForCurrentMode($it)) {
                                $pi = $this.GetItemPreparationInfo($it)
                                if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $defOk = $true; break }
                            }
                        }
                    }
                    elseif ($sId -eq "prep-sp-sp1-mark2") {
                        foreach ($it in $catIdx.SpCoreItems) {
                            if (($it.id -like "spf2013-sp1-mark2-*" -or $it.id -like "sps2013-sp1-mark2-*" -or $it.id -like "sps2010-sp2-*") -and $this.IsItemRequiredForCurrentMode($it)) {
                                $pi = $this.GetItemPreparationInfo($it)
                                if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $defOk = $true; break }
                            }
                        }
                    }
                    elseif ($sId -like "prep-lp-sp1-mark2-*") {
                        $lpCChk = ($sId -replace '^prep-lp-sp1-mark2-', '').ToLower()
                        $hasLpMark2 = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
                            Test-SP2013CultureHasLpSp1Mark2 -EditionCode $this.SpEdition -Culture $lpCChk
                        } else {
                            -not ($this.SpEdition -in @("SPF2013", "SPS2013") -and $lpCChk -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
                        }
                        if (-not $hasLpMark2) {
                            $defOk = $true
                        } elseif ($catIdx.LpMark2ByCult.ContainsKey($lpCChk)) {
                            foreach ($it in $catIdx.LpMark2ByCult[$lpCChk]) {
                                $pi = $this.GetItemPreparationInfo($it)
                                if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $defOk = $true; break }
                            }
                        }
                    }
                    elseif ($sId -like "prep-lp-*") {
                        $lpC = ($sId -replace '^prep-lp-', '').ToLower()
                        if ($catIdx.LpBaseByCult.ContainsKey($lpC)) {
                            foreach ($it in $catIdx.LpBaseByCult[$lpC]) {
                                if (-not $it.kb -or $this.SpEdition -in @("SPF2010", "SPS2010")) {
                                    $pi = $this.GetItemPreparationInfo($it)
                                    if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $defOk = $true; break }
                                }
                            }
                        }
                    }
                    $defOk
                }
            }
            $prepBool = [bool]$prepRes
            if ($this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $prepBool }
            return $prepBool
        }

        # For steps that have a prep-* dependency in Requires: if prep-* is unpacked (ok) OR prep-* has its archive in DL, consider ready when prep-* is checked
        if ($StepObj.Requires) {
            foreach ($reqId in $StepObj.Requires) {
                if ($reqId -like "prep-*") {
                    $prepSt = $this.GetPrepStepState($reqId)
                    $reqRes = if ($prepSt -and $prepSt.Status -eq "ok") {
                        $true
                    } else {
                        $dummyPrep = @{ Id = $reqId; Key = $reqId; Category = "prep_extract"; IsDynamicRestart = $false }
                        [bool]($this.TestStepIsPrepared($dummyPrep))
                    }
                    if ($sId -and $this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $reqRes }
                    return $reqRes
                }
            }
        }

        # For direct-install steps (OS updates, prerequisites, CUs, SSMS): check if package exists in DL via O(1) CatalogItemIndex
        $directOk = $true
        $hotfix = if ($StepObj.HotfixId) { ([string]$StepObj.HotfixId).Trim().ToLower() } else { "" }
        if ($sId -eq "sp-cu-update") {
            $foundAnyCu = $false
            foreach ($itCu in $catIdx.CuItems) {
                if ($this.IsItemRequiredForCurrentMode($itCu)) {
                    $foundAnyCu = $true
                    $piCu = $this.GetItemPreparationInfo($itCu)
                    if (-not ($piCu -and ($piCu.Ready -or $piCu.SourceExists))) {
                        $directOk = $false
                        break
                    }
                }
            }
            if ($foundAnyCu -and $directOk) {
                if ($this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $true }
                return $true
            }
            if (-not $directOk) {
                if ($this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $false }
                return $false
            }
        }
        if ($sId -eq "install-netfx48" -and $catIdx.Netfx48Items.Count -gt 0) {
            $directOk = $false
            foreach ($it48 in $catIdx.Netfx48Items) {
                $pi = $this.GetItemPreparationInfo($it48)
                if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $directOk = $true; break }
            }
        }
        elseif ($sId -eq "prereq-vcredist-v14") {
            $directOk = [bool](
                $this.FindExistingPath("DL\prerequisities-SE\vc_redist.v14.x64.exe") -or
                $this.FindExistingPath("DL\prerequisities-2019\vc_redist.v14.x64.exe") -or
                $this.FindExistingPath("DL\prerequisities-2016\vc_redist.v14.x64.exe")
            )
        }
        elseif ($sId -eq "ssms-install") {
            $hostSsmsPrepId = if ($hostOs -in @("WIN7SP1", "WIN81", "WS2012R2")) { "ssms-18-12-1" } else { "ssms-20-2-1" }
            if ($catIdx.ById.ContainsKey($hostSsmsPrepId)) {
                $pi = $this.GetItemPreparationInfo($catIdx.ById[$hostSsmsPrepId])
                if ($pi) { $directOk = [bool]($pi.Ready -or $pi.SourceExists) }
            }
        }
        elseif ($sId -eq "sql-cu-update") {
            $sqlProf = $this.GetActiveSqlTargetProfile()
            $updItemId = if ($sqlProf -and $sqlProf.UpdateItemId) { [string]$sqlProf.UpdateItemId } else { "sql2017-cu31-gdr-kb5136062" }
            if ($catIdx.ById.ContainsKey($updItemId)) {
                $pi = $this.GetItemPreparationInfo($catIdx.ById[$updItemId])
                if ($pi) { $directOk = [bool]($pi.Ready -or $pi.SourceExists) }
            } elseif (-not [string]::IsNullOrWhiteSpace($hotfix) -and $catIdx.ByKb.ContainsKey($hotfix)) {
                $directOk = $false
                foreach ($itKb in $catIdx.ByKb[$hotfix]) {
                    $pi = $this.GetItemPreparationInfo($itKb)
                    if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $directOk = $true; break }
                }
            }
        }
        elseif (-not [string]::IsNullOrWhiteSpace($hotfix) -and $catIdx.ByKb.ContainsKey($hotfix)) {
            $directOk = $false
            foreach ($itKb in $catIdx.ByKb[$hotfix]) {
                $pi = $this.GetItemPreparationInfo($itKb)
                if ($pi -and ($pi.Ready -or $pi.SourceExists)) { $directOk = $true; break }
            }
        }

        if ($sId -and $this.StepPreparedCache) { $this.StepPreparedCache[$sId] = $directOk }
        return $directOk
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetMissingRequiredStepIds" -Value {
        param($StepObj)
        $missing = New-Object System.Collections.Generic.List[string]
        if (-not $StepObj -or -not $StepObj.Requires -or $StepObj.Requires.Count -eq 0) {
            return $missing.ToArray()
        }
        foreach ($reqId in $StepObj.Requires) {
            if ([string]::IsNullOrWhiteSpace($reqId)) { continue }
            $reqSt = if ($this.StepStatusMap.ContainsKey($reqId)) { [string]$this.StepStatusMap[$reqId].Status } else { "" }
            if ($reqSt -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) {
                continue
            }
            if (-not $this.IsStepChecked($reqId)) {
                $missing.Add($reqId)
            }
        }
        return $missing.ToArray()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ApplyStepRowVisualState" -Value {
        param($Row)
        if (-not $Row -or -not $Row.Tag) { return }
        $stepObj = $Row.Tag
        $sKey = [string]$stepObj.Key
        $isChecked = [bool]$Row.Cells["Select"].Value
        $isPl = ($this.CurrentLanguage -like "pl*")

        $savedSt = if ($this.StepStatusMap.ContainsKey($sKey)) {
            $this.StepStatusMap[$sKey]
        } else {
            @{ Status = "TODO"; Reason = "" }
        }
        $stCode = [string]$savedSt.Status
        $reasonTxt = [string]$savedSt.Reason

        $missingReqs = @($this.GetMissingRequiredStepIds($stepObj))
        $isPrepOk    = $this.TestStepIsPrepared($stepObj)

        $displayStatus = "UNPREPARED"
        $tooltipText   = ""

        switch ($stCode) {
            { $_ -in @("applied_by_system", "APPLIED BY SYSTEM") } {
                $displayStatus = "APPLIED BY SYSTEM"
                $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(17, 94, 89)
                $tooltipText = if ($reasonTxt) { $reasonTxt } elseif ($isPl) { "Zastosowano przez system Windows (wbudowane w ten build OS)." } else { "Applied by Windows OS (built into this OS build)." }
            }
            { $_ -in @("ok", "APPLIED") } {
                $displayStatus = "APPLIED"
                $Row.DefaultCellStyle.ForeColor = if ($isChecked) {
                    [System.Drawing.Color]::FromArgb(22, 101, 52)
                } else {
                    [System.Drawing.Color]::FromArgb(148, 163, 184)
                }
                $tooltipText = if ($reasonTxt) { $reasonTxt } elseif ($isPl) { "Zainstalowano / zastosowano pomy$([char]0x015B)lnie." } else { "Successfully applied." }
            }
            { $_ -in @("running", "active", "IN PROGRESS") } {
                $displayStatus = "IN PROGRESS"
                $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
                $tooltipText = if ($isPl) { "W trakcie wykonywania..." } else { "Step is currently in progress..." }
            }
            { $_ -in @("failure", "FAIL") } {
                $displayStatus = "FAIL"
                $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(220, 38, 38)
                $tooltipText = if ($reasonTxt) { $reasonTxt } else { "Step execution failed." }
            }
            default {
                if ($stepObj.IsDynamicRestart) {
                    $displayStatus = "READY TO APPLY"
                    $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                    $enforcedStr = if ($stepObj.RestartEnforcedByIds -and $stepObj.RestartEnforcedByIds.Count -gt 0) { ($stepObj.RestartEnforcedByIds -join ", ") } else { [string]$stepObj.ParentStepId }
                    $tooltipText = if ($isPl) { "Dynamiczny restart wymuszony przez: $enforcedStr" } else { "Dynamic system restart enforced by: $enforcedStr" }
                }
                elseif ($missingReqs.Count -gt 0 -and $isChecked) {
                    $displayStatus = "BLOCKED"
                    $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(194, 65, 12)
                    $reqListTxt = ($missingReqs -join ", ")
                    $tooltipText = if ($isPl) {
                        "BLOCKED - brak zaznaczonego wymaganego ID: $reqListTxt"
                    } else {
                        "BLOCKED - missing required checked ID(s): $reqListTxt"
                    }
                }
                elseif (-not $isPrepOk) {
                    $displayStatus = "UNPREPARED"
                    $Row.DefaultCellStyle.ForeColor = if ($isChecked) {
                        [System.Drawing.Color]::FromArgb(180, 83, 9)
                    } else {
                        [System.Drawing.Color]::FromArgb(148, 163, 184)
                    }
                    $sxsDetStep = if ($sKey -eq "enable-netfx35") { $this.GetSxsDetails($this.DetectedOsCode) } else { $null }
                    if ($sxsDetStep -and $sxsDetStep.BuildMismatch -and -not [string]::IsNullOrWhiteSpace($sxsDetStep.BuildMismatchReason)) {
                        $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                        $tooltipText = "UNPREPARED - $($sxsDetStep.BuildMismatchReason)"
                    } else {
                        $tooltipText = if ($isPl) {
                            "UNPREPARED - brak pobranego lub rozpakowanego instalatora dla kroku '$sKey'."
                        } else {
                            "UNPREPARED - installer package for '$sKey' is not downloaded or unpacked yet."
                        }
                    }
                }
                else {
                    $displayStatus = "READY TO APPLY"
                    $Row.DefaultCellStyle.ForeColor = if ($isChecked) {
                        [System.Drawing.Color]::FromArgb(30, 41, 59)
                    } else {
                        [System.Drawing.Color]::FromArgb(148, 163, 184)
                    }
                    $tooltipText = if ($isPl) {
                        "READY TO APPLY - gotowy do zastosowania."
                    } else {
                        "READY TO APPLY - ready for installation."
                    }
                }
            }
        }

        if ($sKey -eq "psconfig" -and $this.OpenPsConfigWizard) {
            $wizTipExtra = if ($isPl) {
                "TRYB OKNA KONFIGURACJI: Na tym etapie instalator otworzy okno konfiguracji (weryfikacja ustawie$([char]0x0144) automatycznych oraz mo$([char]0x017C)liwo$([char]0x015B)$([char]0x0107) uruchomienia natywnego psconfigui.exe)."
            } else {
                "CONFIG WINDOW MODE: At this stage the installer will open the configuration window (verify automatic settings or launch native psconfigui.exe)."
            }
            switch ($displayStatus) {
                "READY TO APPLY" {
                    $displayStatus = "CONFIG WINDOW"
                    if ($isChecked) {
                        $Row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(67, 56, 202)
                    }
                }
                "FAIL"        { $displayStatus = "FAIL [CONFIG UI]" }
                "BLOCKED"     { $displayStatus = "BLOCKED [CONFIG UI]" }
                "UNPREPARED"  { $displayStatus = "UNPREPARED [UI]" }
                "IN PROGRESS" { $displayStatus = "IN PROGRESS [UI]" }
                "APPLIED"     { $displayStatus = "APPLIED [CONFIG UI]" }
            }
            $tooltipText = if ($tooltipText) { "$wizTipExtra | $tooltipText" } else { $wizTipExtra }
        }

        $Row.Cells["Status"].Value = $displayStatus
        $Row.Cells["Status"].ToolTipText = $tooltipText

        $hasStopMarker = ((-not [string]::IsNullOrWhiteSpace($this.StopBeforeStepId)) -and ($this.StopBeforeStepId -eq $sKey))
        $pauseSym = [string][char]0x23F8
        $stopPrefix = if ($hasStopMarker) {
            if ($isPl) { "$pauseSym [ZATRZYMAJ PRZED] " } else { "$pauseSym [STOP BEFORE] " }
        } else {
            ""
        }
        $Row.Cells["Name"].Value = $stopPrefix + [string]$stepObj.Name
        if ($Row.Index -ge 0 -and $Row.DataGridView -and $Row.DataGridView.Columns.Contains("StepNum")) {
            $Row.Cells["StepNum"].Value = if ($hasStopMarker) { "$pauseSym $($Row.Index + 1)" } else { "$($Row.Index + 1)" }
        }
        $Row.DefaultCellStyle.BackColor = if ($stepObj.IsDynamicRestart) {
            [System.Drawing.Color]::FromArgb(254, 242, 242)
        } elseif ($hasStopMarker) {
            [System.Drawing.Color]::FromArgb(254, 243, 199)
        } else {
            [System.Drawing.Color]::White
        }

        $hasTipFn = [bool]$script:SPGuiHasFieldTipCmd
        $curLangForTip = $this.CurrentLanguage
        $selectCellTip = if ($hasTipFn) {
            Get-SPFieldTooltipText -Key "InstallStepsSelect" -Language $curLangForTip
        } else { "" }
        $getTipLoc = {
            param([string]$TipKey, [string]$DefPl, [string]$DefEn)
            if ($hasTipFn) {
                $resolvedTip = Get-SPFieldTooltipText -Key $TipKey -Language $curLangForTip
                if (-not [string]::IsNullOrWhiteSpace($resolvedTip)) { return $resolvedTip }
            }
            if ($isPl) { return $DefPl }
            return $DefEn
        }

        if ($stepObj.IsDynamicRestart) {
            $dynSelNote = & $getTipLoc "StepDynRestartCheckedNote" `
                "Dynamiczna pozycja restartu pozostaje automatycznie zaznaczona." `
                "Dynamic restart checkpoint remains automatically checked."
            $Row.Cells["Select"].ToolTipText = if ($selectCellTip) { "$dynSelNote`n`n$selectCellTip" } else { $dynSelNote }
        } else {
            $Row.Cells["Select"].ToolTipText = $selectCellTip
        }

        $stepDesc = ""
        if ($stepObj.IsDynamicRestart) {
            $stepDesc = & $getTipLoc "StepDynRestartDesc" `
                "Automatyczny punkt restartu systemu Windows wstawiony w potoku instalacji. Pozwala doko$([char]0x0144)czy$([char]0x0107) rejestracj$([char]0x0119) r$([char]0x00F3)l, us$([char]0x0142)ug lub poprawek wymagaj$([char]0x0105)cych ponownego uruchomienia przed kolejnymi etapami." `
                "Automatic Windows reboot checkpoint inserted into the installation pipeline. Completes pending role, service, or update registrations that require a restart before subsequent stages."
        } else {
            if (-not [string]::IsNullOrWhiteSpace([string]$stepObj.Description)) {
                $stepDesc = [string]$stepObj.Description
            } elseif ($isPl) {
                if ($stepObj.DescriptionPl) { $stepDesc = [string]$stepObj.DescriptionPl }
                elseif ($stepObj.DescriptionEn) { $stepDesc = [string]$stepObj.DescriptionEn }
            } else {
                if ($stepObj.DescriptionEn) { $stepDesc = [string]$stepObj.DescriptionEn }
                elseif ($stepObj.DescriptionPl) { $stepDesc = [string]$stepObj.DescriptionPl }
            }
        }

        $metaParts = New-Object 'System.Collections.Generic.List[string]'
        $metaParts.Add("ID: $sKey")
        $verMeta = if ($stepObj.Version -and ([string]$stepObj.Version).Trim() -ne "-") { ([string]$stepObj.Version).Trim() } else { "" }
        if (-not [string]::IsNullOrWhiteSpace($verMeta)) {
            $verLbl = (& $getTipLoc "StepMetaVersionLbl" "Wersja" "Version").Trim()
            $metaParts.Add("${verLbl}: $verMeta")
        }
        if ($stepObj.Requires -and $stepObj.Requires.Count -gt 0) {
            $reqLbl = (& $getTipLoc "StepMetaRequiresLbl" "Wymaga" "Requires").Trim()
            $metaParts.Add("${reqLbl}: $($stepObj.Requires -join ', ')")
        }
        $metaLine = ($metaParts -join " | ")

        $tipSections = New-Object 'System.Collections.Generic.List[string]'
        $tipTitle = [string]$stepObj.Name
        if (-not [string]::IsNullOrWhiteSpace($tipTitle)) { $tipSections.Add($tipTitle) }
        if (-not [string]::IsNullOrWhiteSpace($stepDesc)) { $tipSections.Add($stepDesc) }
        if ($hasStopMarker) {
            $stopTipFmt = & $getTipLoc "StepStopMarkerNoteFmt" `
                "{0} ZNACZNIK ZATRZYMANIA: Potok instalacji zatrzyma si$([char]0x0119) przed wykonaniem tego elementu." `
                "{0} STOP MARKER: Installation pipeline will stop before executing this item."
            $tipSections.Add(([string]::Format($stopTipFmt, $pauseSym)))
        }
        if ($missingReqs.Count -gt 0 -and $displayStatus -eq "BLOCKED" -and (-not [string]::IsNullOrWhiteSpace($tooltipText))) {
            $tipSections.Add($tooltipText)
        }
        $tipSections.Add($metaLine)
        $stepInfoTip = ($tipSections -join "`n`n")

        $Row.Cells["Name"].ToolTipText = $stepInfoTip
        if ($Row.DataGridView -and $Row.DataGridView.Columns.Contains("StepNum")) {
            $Row.Cells["StepNum"].ToolTipText = $stepInfoTip
        }
        if ($Row.DataGridView -and $Row.DataGridView.Columns.Contains("Version")) {
            $Row.Cells["Version"].ToolTipText = $stepInfoTip
        }
        if ($Row.DataGridView -and $Row.DataGridView.Columns.Contains("Category")) {
            $catFullNameTip = if ($stepObj.CategoryFullName) { [string]$stepObj.CategoryFullName } elseif ($stepObj.Phase) { [string]$stepObj.Phase } else { [string]$stepObj.Category }
            $catPrefixLbl = (& $getTipLoc "StepMetaCategoryLbl" "Kategoria" "Category").Trim()
            $Row.Cells["Category"].ToolTipText = if (-not [string]::IsNullOrWhiteSpace($stepDesc)) {
                "${catPrefixLbl}: $catFullNameTip`n`n$stepDesc"
            } else {
                "${catPrefixLbl}: $catFullNameTip"
            }
        }

        # Populate Restart column & tooltip
        if ($Row.DataGridView -and $Row.DataGridView.Columns.Contains("Restart")) {
            if ($stepObj.IsDynamicRestart) {
                $Row.Cells["Restart"].Value = "[RESTART]"
                $enforcedBy = if ($stepObj.RestartEnforcedByIds -and $stepObj.RestartEnforcedByIds.Count -gt 0) { ($stepObj.RestartEnforcedByIds -join ", ") } else { [string]$stepObj.ParentStepId }
                $dynRstFmt = & $getTipLoc "StepDynRestartEnforcedFmt" `
                    "Dynamiczna pozycja restartu wygenerowana na li$([char]0x015B)cie. Wymuszona przez: {0}" `
                    "Dynamic restart entry generated on the list. Enforced by: {0}"
                $Row.Cells["Restart"].ToolTipText = [string]::Format($dynRstFmt, $enforcedBy)
            } else {
                $effRst = if ($stepObj.EffectiveRestart) { [string]$stepObj.EffectiveRestart } elseif ($stepObj.RestartMode) { [string]$stepObj.RestartMode } else { "DETECT AFTER INSTALL" }
                $Row.Cells["Restart"].Value = $effRst

                $rstTip = switch ($effRst) {
                    "DETECT AFTER INSTALL" {
                        & $getTipLoc "StepRestartTipDetect" `
                            "DETECT AFTER INSTALL (domy$([char]0x015B)lne): Wymusi restart systemu po instalacji tylko przy wykryciu takiej potrzeby (CBS / PendingFileRenameOperations). Kliknij, aby otworzy$([char]0x0107) menu wyboru." `
                            "DETECT AFTER INSTALL (default): Forces a system restart after installation only if a pending reboot is detected. Click to open selection menu."
                    }
                    "FORCE SKIP until NEXT" {
                        $chainTxt = if ($stepObj.RestartChainIds -and $stepObj.RestartChainIds.Count -gt 0) { ($stepObj.RestartChainIds -join " -> ") } else { $sKey }
                        $enfTxt   = if ($stepObj.RestartEnforcedByIds -and $stepObj.RestartEnforcedByIds.Count -gt 0) { ($stepObj.RestartEnforcedByIds -join ", ") } else { "NEXT" }
                        $skipFmt = & $getTipLoc "StepRestartTipSkipFmt" `
                            "FORCE SKIP until NEXT: Pomija restart po tym kroku i przenosi go na kolejny aktywny krok w $([char]0x0142)a$([char]0x0144)cuchu ({0}). Restart wykona: {1}. Kliknij, aby otworzy$([char]0x0107) menu wyboru." `
                            "FORCE SKIP until NEXT: Defers restart until the next active step in the chain ({0}). Restart executed on: {1}. Click to open selection menu."
                        [string]::Format($skipFmt, $chainTxt, $enfTxt)
                    }
                    "FORCED RESTART" {
                        $enfTxt = if ($stepObj.RestartEnforcedByIds -and $stepObj.RestartEnforcedByIds.Count -gt 0) { ($stepObj.RestartEnforcedByIds -join ", ") } else { $sKey }
                        if ($stepObj.IsChainFallbackRestart) {
                            $chainAll = if ($stepObj.RestartChainIds) { ($stepObj.RestartChainIds -join " -> ") } else { $enfTxt }
                            $fbFmt = & $getTipLoc "StepRestartTipForcedFallbackFmt" `
                                "FORCED RESTART (wymuszony w potoku FORCE SKIP until NEXT, poniewa$([char]0x017C) dalsze linie w $([char]0x0142)a$([char]0x0144)cuchu [{0}] s$([char]0x0105) odznaczone lub maj$([char]0x0105) status APPLIED / APPLIED BY SYSTEM). Linie wymuszaj$([char]0x0105)ce: {1}. Kliknij, aby otworzy$([char]0x0107) menu wyboru." `
                                "FORCED RESTART (enforced in FORCE SKIP until NEXT pipeline because subsequent line(s) in chain [{0}] are unchecked or APPLIED / APPLIED BY SYSTEM). Enforcing lines: {1}. Click to open selection menu."
                            [string]::Format($fbFmt, $chainAll, $enfTxt)
                        } else {
                            $endFmt = & $getTipLoc "StepRestartTipForcedEndFmt" `
                                "FORCED RESTART (koniec potoku FORCE SKIP until NEXT). Linie wymuszaj$([char]0x0105)ce ten restart: {0}. Kliknij, aby otworzy$([char]0x0107) menu wyboru." `
                                "FORCED RESTART (end of FORCE SKIP until NEXT pipeline). Lines enforcing this restart: {0}. Click to open selection menu."
                            [string]::Format($endFmt, $enfTxt)
                        }
                    }
                    "FORCE RESTART" {
                        $manFmt = & $getTipLoc "StepRestartTipForceManualFmt" `
                            "FORCE RESTART (ustawione r$([char]0x0119)cznie): Bezwarunkowo wymusza restart systemu po tym kroku ({0}). Kliknij, aby otworzy$([char]0x0107) menu wyboru." `
                            "FORCE RESTART (manual setting): Unconditionally forces a system restart after this step ({0}). Click to open selection menu."
                        [string]::Format($manFmt, $sKey)
                    }
                    default { "" }
                }
                $Row.Cells["Restart"].ToolTipText = $rstTip
            }
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetEffectiveStepRestartMode" -Value {
        param($StepObj)
        if (-not $StepObj) { return "DETECT AFTER INSTALL" }
        if ($StepObj.EffectiveRestart) { return [string]$StepObj.EffectiveRestart }
        $sid = if ($StepObj.Id) { [string]$StepObj.Id } elseif ($StepObj.Key) { [string]$StepObj.Key } else { "" }
        if ($sid -and $this.StepRestartOverrides -and $this.StepRestartOverrides.ContainsKey($sid)) {
            return [string]$this.StepRestartOverrides[$sid]
        }
        if ($StepObj.RestartMode) { return [string]$StepObj.RestartMode }
        if ($StepObj.Restart) { return [string]$StepObj.Restart }
        return "DETECT AFTER INSTALL"
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetStepRestartMode" -Value {
        param([string]$StepId, [string]$NewMode)
        if ([string]::IsNullOrWhiteSpace($StepId) -or -not $this.BaseStepsList -or $this.BaseStepsList.Count -eq 0) { return }

        $baseSteps = @($this.BaseStepsList | Where-Object { $_ -and -not $_.IsDynamicRestart })
        $targetIdx = -1
        for ($i = 0; $i -lt $baseSteps.Count; $i++) {
            if ($baseSteps[$i].Id -eq $StepId -or $baseSteps[$i].Key -eq $StepId) {
                $targetIdx = $i
                break
            }
        }
        if ($targetIdx -lt 0) { return }

        $curStep = $baseSteps[$targetIdx]

        if ($NewMode -eq "__DEFAULT__") {
            $null = $this.StepRestartOverrides.Remove($StepId)
            $this.SaveStepChecksState()
            $this.RefreshStepsGrid()
            return
        }

        if ($NewMode -notin @("DETECT AFTER INSTALL", "FORCE SKIP until NEXT", "FORCED RESTART", "FORCE RESTART")) {
            $NewMode = "DETECT AFTER INSTALL"
        }

        $isLastStep = ($targetIdx -eq ($baseSteps.Count - 1))
        if ($isLastStep -and $NewMode -eq "FORCE SKIP until NEXT") {
            $NewMode = "FORCE RESTART"
        }

        $prevIsSkipChain = ($targetIdx -gt 0 -and (
            $(if ($this.StepRestartOverrides.ContainsKey($baseSteps[$targetIdx - 1].Id)) { $this.StepRestartOverrides[$baseSteps[$targetIdx - 1].Id] } else { $baseSteps[$targetIdx - 1].RestartMode }) -eq "FORCE SKIP until NEXT"
        ))

        $this.StepRestartOverrides[$StepId] = $NewMode

        if ($NewMode -eq "FORCE SKIP until NEXT" -and ($targetIdx + 1) -lt $baseSteps.Count) {
            # Next line (NEXT) must become FORCED RESTART or FORCE SKIP until NEXT (or manual FORCE RESTART)
            $nextStepObj = $baseSteps[$targetIdx + 1]
            $nextStepId  = [string]$nextStepObj.Id
            $nextCurMode = if ($this.StepRestartOverrides.ContainsKey($nextStepId)) {
                [string]$this.StepRestartOverrides[$nextStepId]
            } elseif ($nextStepObj.RestartMode) {
                [string]$nextStepObj.RestartMode
            } else {
                "DETECT AFTER INSTALL"
            }
            if ($nextCurMode -notin @("FORCED RESTART", "FORCE RESTART", "FORCE SKIP until NEXT")) {
                $this.StepRestartOverrides[$nextStepId] = "FORCED RESTART"
            }
        }
        elseif ($NewMode -ne "FORCE SKIP until NEXT" -and ($targetIdx + 1) -lt $baseSteps.Count) {
            # If this step was previously FORCE SKIP until NEXT and the next step was FORCED RESTART, clean up the next step's FORCED RESTART override
            $nextStepId = [string]$baseSteps[$targetIdx + 1].Id
            if ($this.StepRestartOverrides.ContainsKey($nextStepId) -and $this.StepRestartOverrides[$nextStepId] -eq "FORCED RESTART") {
                $null = $this.StepRestartOverrides.Remove($nextStepId)
            }
        }

        if ($NewMode -eq "DETECT AFTER INSTALL" -and $prevIsSkipChain) {
            # If user sets the NEXT terminator of a FORCE SKIP until NEXT chain to DETECT AFTER INSTALL,
            # the preceding step becomes the last step of that chain (FORCED RESTART)
            $prevStepId = [string]$baseSteps[$targetIdx - 1].Id
            $this.StepRestartOverrides[$prevStepId] = "FORCED RESTART"
        }

        $this.SaveStepChecksState()
        $this.RefreshStepsGrid()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenStepRestartMenu" -Value {
        param($Row, [int]$ColIndex, [int]$RowIndex)
        if (-not $Row -or -not $Row.Tag -or -not $this.CtxStepRestart -or -not $this.GridSteps) { return }
        $stepObj = $Row.Tag
        if ($stepObj.IsDynamicRestart) { return }

        $stepId = [string]$stepObj.Id
        $isPl   = ($this.CurrentLanguage -like "pl*")

        $baseSteps = @($this.BaseStepsList | Where-Object { $_ -and -not $_.IsDynamicRestart })
        $targetIdx = -1
        for ($i = 0; $i -lt $baseSteps.Count; $i++) {
            if ($baseSteps[$i].Id -eq $stepId -or $baseSteps[$i].Key -eq $stepId) {
                $targetIdx = $i
                break
            }
        }
        if ($targetIdx -lt 0) { return }

        $isLastStep = ($targetIdx -eq ($baseSteps.Count - 1))
        $prevIsSkipChain = ($targetIdx -gt 0 -and (
            $(if ($this.StepRestartOverrides.ContainsKey($baseSteps[$targetIdx - 1].Id)) { $this.StepRestartOverrides[$baseSteps[$targetIdx - 1].Id] } else { $baseSteps[$targetIdx - 1].RestartMode }) -eq "FORCE SKIP until NEXT"
        ))

        $curMode = if ($stepObj.RestartMode) { [string]$stepObj.RestartMode } else { "DETECT AFTER INSTALL" }
        $effMode = if ($stepObj.EffectiveRestart) { [string]$stepObj.EffectiveRestart } else { $curMode }
        $defMode = if ($stepObj.Restart) { [string]$stepObj.Restart } else { "DETECT AFTER INSTALL" }

        $this.CtxStepRestart.Items.Clear()

        $options = @(
            @{
                Mode    = "DETECT AFTER INSTALL"
                Text    = "DETECT AFTER INSTALL"
                Enabled = $true
                Checked = ($effMode -eq "DETECT AFTER INSTALL")
                ForeRgb = @(71, 85, 105)
            },
            @{
                Mode    = "FORCE SKIP until NEXT"
                Text    = "FORCE SKIP until NEXT"
                Enabled = (-not $isLastStep)
                Checked = ($effMode -eq "FORCE SKIP until NEXT")
                ForeRgb = @(107, 33, 168)
            },
            @{
                Mode    = "FORCED RESTART"
                Text    = $(if ($prevIsSkipChain) { "FORCED RESTART" } elseif ($isPl) { "FORCED RESTART (tylko potok FORCE SKIP)" } else { "FORCED RESTART (FORCE SKIP pipeline only)" })
                Enabled = $prevIsSkipChain
                Checked = ($effMode -eq "FORCED RESTART")
                ForeRgb = @(194, 65, 12)
            },
            @{
                Mode    = "FORCE RESTART"
                Text    = "FORCE RESTART"
                Enabled = $true
                Checked = ($effMode -eq "FORCE RESTART")
                ForeRgb = @(185, 28, 28)
            }
        )

        foreach ($opt in $options) {
            $mi = New-Object System.Windows.Forms.ToolStripMenuItem
            $mi.Text    = [string]$opt.Text
            $mi.Tag     = "$stepId|$($opt.Mode)"
            $mi.Enabled = [bool]$opt.Enabled
            $mi.Checked = [bool]$opt.Checked
            if ($opt.Enabled) {
                $mi.ForeColor = [System.Drawing.Color]::FromArgb($opt.ForeRgb[0], $opt.ForeRgb[1], $opt.ForeRgb[2])
            }
            $mi.Add_Click({
                param($s, $ev)
                $c = $script:ActiveGUIController
                if ($c -and $s.Tag) {
                    $parts = ([string]$s.Tag) -split '\|', 2
                    if ($parts.Count -eq 2) {
                        $c.SetStepRestartMode($parts[0], $parts[1])
                    }
                }
            })
            $null = $this.CtxStepRestart.Items.Add($mi)
        }

        $null = $this.CtxStepRestart.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
        $miDef = New-Object System.Windows.Forms.ToolStripMenuItem
        $miDef.Text = if ($isPl) { "Przywr$([char]0x00F3)$([char]0x0107) domy$([char]0x015B)lne ($defMode)" } else { "Reset to default ($defMode)" }
        $miDef.Tag  = "$stepId|__DEFAULT__"
        $miDef.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        $miDef.Add_Click({
            param($s, $ev)
            $c = $script:ActiveGUIController
            if ($c -and $s.Tag) {
                $parts = ([string]$s.Tag) -split '\|', 2
                if ($parts.Count -eq 2) {
                    $c.SetStepRestartMode($parts[0], $parts[1])
                }
            }
        })
        $null = $this.CtxStepRestart.Items.Add($miDef)

        $cellRect = $this.GridSteps.GetCellDisplayRectangle($ColIndex, $RowIndex, $true)
        $showPt = New-Object System.Drawing.Point($cellRect.Left, $cellRect.Bottom)
        $this.CtxStepRestart.Show($this.GridSteps, $showPt)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetStr" -Value {
        param([string]$Key)
        if (-not [string]::IsNullOrWhiteSpace($Key) -and $this.CurrentStrings -and $this.CurrentStrings.PSObject.Properties[$Key]) {
            $val = [string]$this.CurrentStrings.$Key
            if (-not [string]::IsNullOrWhiteSpace($val)) { return $val }
        }
        return $Key
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "OpenStepRunContextMenu" -Value {
        param($Row, [int]$ColIndex, [int]$RowIndex, [System.Drawing.Point]$MouseLoc)
        if (-not $Row -or -not $this.CtxStepRun) { return }
        $sObj = $Row.Tag
        if (-not $sObj -or $sObj.IsDynamicRestart) { return }

        $stepId = if ($sObj.Id) { [string]$sObj.Id } else { [string]$sObj.Key }
        $canRunNow = (-not $this.IsRunning)
        $this.CtxStepRun.Items.Clear()

        $playSym = [string][char]0x25B6
        $ffSym   = [string][char]0x23E9
        $stopSym = [string][char]0x23F9
        $pauseSymMenu = [string][char]0x23F8

        $txtOnly = $this.GetStr("CtxStepRunOnlyThis")
        if (-not $txtOnly -or $txtOnly -eq "CtxStepRunOnlyThis") {
            $txtOnly = if ($this.CurrentLanguage -like "pl*") { "$playSym Uruchom tylko ten element" } else { "$playSym Run only this item" }
        }
        $txtSub = $this.GetStr("CtxStepRunThisAndSubsequent")
        if (-not $txtSub -or $txtSub -eq "CtxStepRunThisAndSubsequent") {
            $txtSub = if ($this.CurrentLanguage -like "pl*") { "$ffSym Uruchom ten element i kolejne" } else { "$ffSym Run this item and subsequent items" }
        }

        $miOnly = New-Object System.Windows.Forms.ToolStripMenuItem($txtOnly)
        $miOnly.Tag = "$stepId|only"
        $miOnly.Enabled = $canRunNow
        $miOnly.Add_Click({
            param($s, $ev)
            $c = $script:ActiveGUIController
            if ($c -and $s.Tag) {
                $parts = ([string]$s.Tag) -split '\|', 2
                if ($parts.Count -eq 2) {
                    $c.RunStepsFromContextMenu($parts[0], $parts[1])
                }
            }
        })
        $null = $this.CtxStepRun.Items.Add($miOnly)

        $miSub = New-Object System.Windows.Forms.ToolStripMenuItem($txtSub)
        $miSub.Tag = "$stepId|from_here"
        $miSub.Enabled = $canRunNow
        $miSub.Add_Click({
            param($s, $ev)
            $c = $script:ActiveGUIController
            if ($c -and $s.Tag) {
                $parts = ([string]$s.Tag) -split '\|', 2
                if ($parts.Count -eq 2) {
                    $c.RunStepsFromContextMenu($parts[0], $parts[1])
                }
            }
        })
        $null = $this.CtxStepRun.Items.Add($miSub)

        $null = $this.CtxStepRun.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))

        $isAlreadyStopTarget = ((-not [string]::IsNullOrWhiteSpace($this.StopBeforeStepId)) -and ($this.StopBeforeStepId -eq $stepId))
        $stCode = if ($this.StepStatusMap.ContainsKey($stepId)) { [string]$this.StepStatusMap[$stepId].Status } else { "TODO" }
        $cellSt = [string]$Row.Cells["Status"].Value
        $isExecutedOrActive = (
            $stCode -in @("ok", "applied_by_system", "APPLIED", "APPLIED BY SYSTEM", "running", "active", "IN PROGRESS") -or
            $cellSt -in @("APPLIED", "APPLIED BY SYSTEM", "IN PROGRESS")
        )
        if ((-not $isExecutedOrActive) -and $this.IsRunning -and $this.GridSteps) {
            for ($ri = $RowIndex + 1; $ri -lt $this.GridSteps.Rows.Count; $ri++) {
                if ([string]$this.GridSteps.Rows[$ri].Cells["Status"].Value -eq "IN PROGRESS") {
                    $isExecutedOrActive = $true
                    break
                }
            }
        }

        $txtStop = if ($isAlreadyStopTarget) {
            $tClear = $this.GetStr("CtxStepClearStopBeforeThis")
            if (-not $tClear -or $tClear -eq "CtxStepClearStopBeforeThis") {
                if ($this.CurrentLanguage -like "pl*") { "$stopSym Usu$([char]0x0144) znacznik zatrzymania przed tym elementem" } else { "$stopSym Remove stop marker before this item" }
            } else {
                $tClear
            }
        } else {
            $tSet = $this.GetStr("CtxStepStopBeforeThis")
            if (-not $tSet -or $tSet -eq "CtxStepStopBeforeThis") {
                if ($this.CurrentLanguage -like "pl*") { "$pauseSymMenu Zatrzymaj przed tym elementem" } else { "$pauseSymMenu Stop before this item" }
            } else {
                $tSet
            }
        }

        $miStop = New-Object System.Windows.Forms.ToolStripMenuItem($txtStop)
        $miStop.Tag = $stepId
        $miStop.Checked = $isAlreadyStopTarget
        $miStop.Enabled = ($isAlreadyStopTarget -or (-not $isExecutedOrActive))
        if ($miStop.Enabled) {
            $miStop.ForeColor = if ($isAlreadyStopTarget) {
                [System.Drawing.Color]::FromArgb(185, 28, 28)
            } else {
                [System.Drawing.Color]::FromArgb(180, 83, 9)
            }
        }
        $miStop.Add_Click({
            param($s, $ev)
            $c = $script:ActiveGUIController
            if ($c -and $s.Tag) {
                $c.SetStopBeforeStep([string]$s.Tag)
            }
        })
        $null = $this.CtxStepRun.Items.Add($miStop)

        if ($stepId -eq "psconfig") {
            $null = $this.CtxStepRun.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
            $gearSym = [string][char]0x2699
            $isWizOn = [bool]$this.OpenPsConfigWizard
            $isPlCtx = ($this.CurrentLanguage -like "pl*")
            $modeTagCtx = if ($this.RbStandalone -and $this.RbStandalone.Checked) {
                if ($isPlCtx) { "Autonomiczny" } else { "Stand-alone" }
            } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
                if ($isPlCtx) { "Farma pojedynczego serwera" } else { "Single-Server Farm" }
            } else {
                if ($isPlCtx) { "Pe$([char]0x0142)na farma" } else { "Complete Farm" }
            }
            $txtCfgWin = if ($isWizOn) {
                $tDis = $this.GetStr("CtxStepDisableConfigWindow")
                if (-not $tDis -or $tDis -eq "CtxStepDisableConfigWindow") {
                    if ($isPlCtx) { "$gearSym Wy$([char]0x0142)$([char]0x0105)cz okno konfiguracji — $modeTagCtx (tryb automatyczny)" } else { "$gearSym Disable configuration window — $modeTagCtx (automatic mode)" }
                } else {
                    "$tDis ($modeTagCtx)"
                }
            } else {
                $tOpen = $this.GetStr("CtxStepOpenConfigWindow")
                if (-not $tOpen -or $tOpen -eq "CtxStepOpenConfigWindow") {
                    if ($isPlCtx) { "$gearSym Uruchom okno konfiguracji ($modeTagCtx)" } else { "$gearSym Open configuration window ($modeTagCtx)" }
                } else {
                    "$tOpen ($modeTagCtx)"
                }
            }
            $miCfgWin = New-Object System.Windows.Forms.ToolStripMenuItem($txtCfgWin)
            $miCfgWin.Checked = $isWizOn
            $miCfgWin.ForeColor = [System.Drawing.Color]::FromArgb(67, 56, 202)
            $miCfgWin.Add_Click({
                param($s, $ev)
                $c = $script:ActiveGUIController
                if ($c) {
                    $c.TogglePsConfigWizardMode()
                }
            })
            $null = $this.CtxStepRun.Items.Add($miCfgWin)
        }

        $safeCol = if ($ColIndex -ge 0) { $ColIndex } else { 2 }
        $cellRect = $this.GridSteps.GetCellDisplayRectangle($safeCol, $RowIndex, $true)
        $showPt = New-Object System.Drawing.Point(($cellRect.Left + $MouseLoc.X), ($cellRect.Top + $MouseLoc.Y))
        $this.CtxStepRun.Show($this.GridSteps, $showPt)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "TogglePsConfigWizardMode" -Value {
        $this.OpenPsConfigWizard = (-not [bool]$this.OpenPsConfigWizard)
        $this.SaveStepChecksState()
        if ($this.GridSteps -and $this.GridSteps.Rows.Count -gt 0) {
            foreach ($r in $this.GridSteps.Rows) {
                if ($r.Tag -and ($r.Tag.Key -eq "psconfig" -or $r.Tag.Id -eq "psconfig")) {
                    $this.ApplyStepRowVisualState($r)
                }
            }
            $this.GridSteps.Invalidate()
        }
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "SetStopBeforeStep" -Value {
        param([string]$StepId)
        if ([string]::IsNullOrWhiteSpace($StepId) -or ($this.StopBeforeStepId -eq $StepId)) {
            $this.StopBeforeStepId = ""
        } else {
            $this.StopBeforeStepId = $StepId
        }
        $this.SaveStepChecksState()
        if ($this.GridSteps -and $this.GridSteps.Rows.Count -gt 0) {
            foreach ($r in $this.GridSteps.Rows) {
                $this.ApplyStepRowVisualState($r)
            }
            $this.GridSteps.Invalidate()
        }
        $this.DoEvents()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RunStepsFromContextMenu" -Value {
        param([string]$StepId, [string]$RunScope)
        if ([string]::IsNullOrWhiteSpace($StepId)) { return }
        if ($this.IsRunning) { return }

        $this.IsUpdatingStepChecks = $true
        try {
            $reachedTarget = $false
            foreach ($bs in $this.BaseStepsList) {
                if (-not $bs) { continue }
                $bsKey = if ($bs.Id) { [string]$bs.Id } else { [string]$bs.Key }
                if ($bsKey -eq $StepId) {
                    $reachedTarget = $true
                }
                if ($RunScope -eq "only") {
                    $this.StepCheckOverrides[$bsKey] = ($bsKey -eq $StepId)
                } else {
                    $this.StepCheckOverrides[$bsKey] = $reachedTarget
                }
            }

            if ($this.StopBeforeStepId -eq $StepId) {
                $this.StopBeforeStepId = ""
            }
            $this.ForceRunStepId = $StepId
            $this.StepStatusMap[$StepId] = @{
                Status = "TODO"
                Reason = ""
            }
            $this.SaveStepChecksState()
        }
        finally {
            $this.IsUpdatingStepChecks = $false
        }

        $this.RefreshStepsGrid()
        if ($this.StartButton) {
            $this.StartButton.Enabled = $true
            $this.StartButton.PerformClick()
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "PropagateStepCheckChange" -Value {
        param($ChangedStep, [bool]$IsChecked)
        if (-not $ChangedStep -or $ChangedStep.IsDynamicRestart) { return }
        $stepId  = [string]$ChangedStep.Id
        $stepKey = if ($ChangedStep.Key) { [string]$ChangedStep.Key } else { $stepId }

        $this.IsUpdatingStepChecks = $true
        try {
            $this.StepCheckOverrides[$stepId] = $IsChecked
            if ($stepKey -and $stepKey -ne $stepId) {
                $this.StepCheckOverrides[$stepKey] = $IsChecked
            }

            if ($IsChecked -and $this.BaseStepsList -and $this.BaseStepsList.Count -gt 0) {
                # Cycle-safe BFS traversal of requirementChain (Requires + TriggersAfter + reverse OrderBefore prep-* steps)
                # When checking a step, auto-check its required upstream IDs and associated prep-* extractors unless already APPLIED.
                $stepLookup = @{}
                $prepByTarget = @{}
                foreach ($bs in $this.BaseStepsList) {
                    if ($bs -and $bs.Id) {
                        $bsId = [string]$bs.Id
                        $stepLookup[$bsId] = $bs
                        if ($bs.Category -eq "prep_extract" -and $bs.OrderBefore) {
                            foreach ($obId in @($bs.OrderBefore)) {
                                if ([string]::IsNullOrWhiteSpace($obId)) { continue }
                                if (-not $prepByTarget.ContainsKey($obId)) {
                                    $prepByTarget[$obId] = New-Object System.Collections.Generic.List[string]
                                }
                                $prepByTarget[$obId].Add($bsId)
                            }
                        }
                    }
                }

                $queue   = New-Object System.Collections.Generic.Queue[string]
                $visited = New-Object System.Collections.Generic.HashSet[string] ([System.StringComparer]::OrdinalIgnoreCase)
                $null = $visited.Add($stepId)
                $queue.Enqueue($stepId)

                $maxBfs = ($this.BaseStepsList.Count * 2) + 10
                $bfsCnt = 0
                while ($queue.Count -gt 0 -and $bfsCnt -lt $maxBfs) {
                    $bfsCnt++
                    $curId = $queue.Dequeue()
                    if (-not $stepLookup.ContainsKey($curId)) { continue }
                    $curObj = $stepLookup[$curId]

                    $depsToAutoCheck = @()
                    if ($curObj.Requires)      { $depsToAutoCheck += @($curObj.Requires) }
                    if ($curObj.TriggersAfter) { $depsToAutoCheck += @($curObj.TriggersAfter) }
                    if ($prepByTarget.ContainsKey($curId)) { $depsToAutoCheck += $prepByTarget[$curId].ToArray() }

                    foreach ($depId in $depsToAutoCheck) {
                        if ([string]::IsNullOrWhiteSpace($depId) -or $visited.Contains($depId)) { continue }
                        $null = $visited.Add($depId)
                        if ($stepLookup.ContainsKey($depId)) {
                            $depSt = if ($this.StepStatusMap.ContainsKey($depId)) { [string]$this.StepStatusMap[$depId].Status } else { "" }
                            if ($depSt -notin @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) {
                                $this.StepCheckOverrides[$depId] = $true
                            }
                            $queue.Enqueue($depId)
                        }
                    }
                }
            } elseif (-not $IsChecked -and $this.BaseStepsList -and $this.BaseStepsList.Count -gt 0) {
                # When unchecking a step on the installation list, cascade-uncheck all subsequent steps below it
                $foundChanged = $false
                foreach ($bs in $this.BaseStepsList) {
                    if (-not $bs) { continue }
                    $bsId  = if ($bs.Id) { [string]$bs.Id } else { "" }
                    $bsKey = if ($bs.Key) { [string]$bs.Key } else { $bsId }
                    if (-not $foundChanged) {
                        if (($bsId -and $bsId -eq $stepId) -or ($bsKey -and $bsKey -eq $stepKey)) {
                            $foundChanged = $true
                        }
                    }
                    if ($foundChanged) {
                        if ($bsKey) { $this.StepCheckOverrides[$bsKey] = $false }
                        if ($bsId -and $bsId -ne $bsKey) { $this.StepCheckOverrides[$bsId] = $false }
                    }
                }
            }

            $this.SaveStepChecksState()
        }
        finally {
            $this.IsUpdatingStepChecks = $false
        }

        $this.RefreshStepsGrid()
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "IsStepChecked" -Value {
        param([string]$StepKey)
        if ([string]::IsNullOrWhiteSpace($StepKey)) { return $false }
        if ($this.StepRowIndex -and $this.StepRowIndex.ContainsKey($StepKey)) {
            $r = $this.StepRowIndex[$StepKey]
            if ($r -and $r.DataGridView) {
                return [bool]$r.Cells[0].Value
            }
        }
        if ($this.StepCheckOverrides.ContainsKey($StepKey)) {
            return [bool]$this.StepCheckOverrides[$StepKey]
        }
        return $true
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "ResolveProofingCabPath" -Value {
        param([string]$CultureCode)
        if ([string]::IsNullOrWhiteSpace($CultureCode)) { return $null }
        $pcLow = $CultureCode.Trim().ToLower()
        if ($this.ProofingCabPathCache -and $this.ProofingCabPathCache.ContainsKey($pcLow)) {
            $cachedCab = $this.ProofingCabPathCache[$pcLow]
            return $(if ([string]::IsNullOrEmpty($cachedCab)) { $null } else { $cachedCab })
        }

        $edSub = if ($this.SpDlSubfolder) { $this.SpDlSubfolder } else { "sharePointFundation-2013" }
        $prfDlCult = if (Get-Command Format-SPDlCultureFolderName -ErrorAction SilentlyContinue) { Format-SPDlCultureFolderName -Culture $pcLow } else { $pcLow -replace '-', '_' }

        # 1. Fast in-memory DlFileIndex lookup via FindExistingPath
        foreach ($exactRel in @(
            "DL\$edSub\$prfDlCult\svrproof-$pcLow.cab",
            "DL\sharePointFundation-2013\$prfDlCult\svrproof-$pcLow.cab",
            "DL\sharePointServer-2013\$prfDlCult\svrproof-$pcLow.cab",
            "DL\svrproof-$pcLow.cab"
        )) {
            $foundExact = $this.FindExistingPath($exactRel)
            if ($foundExact) {
                if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache[$pcLow] = $foundExact }
                return $foundExact
            }
        }

        # 2. Check O(1) CatalogItemIndex for matching proofing_tools item
        $catIdx = $this.GetCatalogItemIndex()
        if ($catIdx -and $catIdx.PrfByCult.ContainsKey($pcLow)) {
            $itPrf = $catIdx.PrfByCult[$pcLow]
            $cand = $this.ResolveItemDestinationPath($itPrf)
            if ($cand -and (Test-Path -LiteralPath $cand -ErrorAction SilentlyContinue)) {
                if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache[$pcLow] = $cand }
                return $cand
            }
        }

        # 3. Fallback wildcard check in DL directories
        $dlRoots = @()
        if ($this.DlDir) { $dlRoots += $this.DlDir }
        if ($this.LocalDlDir -and $this.LocalDlDir -ne $this.DlDir) { $dlRoots += $this.LocalDlDir }
        foreach ($dlRoot in ($dlRoots | Select-Object -Unique)) {
            foreach ($subDir in @(
                (Join-Path (Join-Path $dlRoot $edSub) $prfDlCult),
                (Join-Path (Join-Path $dlRoot "sharePointFundation-2013") $prfDlCult),
                (Join-Path (Join-Path $dlRoot "sharePointServer-2013") $prfDlCult),
                $dlRoot
            )) {
                if (Test-Path -LiteralPath $subDir -ErrorAction SilentlyContinue) {
                    $wcMatch = Get-ChildItem -LiteralPath $subDir -Filter "svrproof-$pcLow*.cab" -File -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($wcMatch) {
                        if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache[$pcLow] = $wcMatch.FullName }
                        return $wcMatch.FullName
                    }
                }
            }
        }
        if ($this.ProofingCabPathCache) { $this.ProofingCabPathCache[$pcLow] = "" }
        return $null
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "GetPrepStepState" -Value {
        param([string]$StepKey)
        if ([string]::IsNullOrWhiteSpace($StepKey)) { return $null }
        if ($this.PrepStepStateCache -and $this.PrepStepStateCache.ContainsKey($StepKey)) {
            return $this.PrepStepStateCache[$StepKey]
        }

        $spFolderName = if ($this.SpFolderName) { $this.SpFolderName } else { "SharePointFundation2013" }
        $baseCult = if ($this.BaseSpLanguage) { $this.BaseSpLanguage.ToLower() } else { "en-us" }
        $cultFolder = if ($baseCult -match '^([a-z]{2,3})-([a-z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $baseCult }

        $stateRes = switch -Wildcard ($StepKey) {
            "prep-7zip" {
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\7zip\7z.exe"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-ulsviewer" {
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\ulsviewer.exe"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sqlncli" {
                $targetMsi = if ($this.SpEdition -in @("SPF2010", "SPS2010")) { "InstallersUnpacked\sqlncli_2008r2.msi" } else { "InstallersUnpacked\sqlncli.msi" }
                $ok = [bool]($this.FindExistingPath($targetMsi))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sync" {
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\Synchronization.msi"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-msipc" {
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\setup_msipc.msi"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-filterpack-2010" {
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\FilterPack.msi") -and $this.FindExistingPath("InstallersUnpacked\FilterPk.cab"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sql-installer" {
                $sqlProf = $this.GetActiveSqlTargetProfile()
                $unpFolder = if ($sqlProf -and $sqlProf.UnpackedFolder) { [string]$sqlProf.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\$unpFolder\SETUP.EXE"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sp-core" {
                $hasSetup = [bool]($this.FindExistingPath("$spFolderName\$cultFolder\setup.exe"))
                if ($this.SpEdition -eq "SPF2013") {
                    $hasMarker = [bool]($this.FindExistingPath("$spFolderName\$cultFolder\osrv.$baseCult\setup.xml"))
                    $ok = ($hasSetup -and $hasMarker)
                } else {
                    $ok = $hasSetup
                }
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sp-sp1-mark2" {
                if ($this.SpEdition -eq "SPS2010") {
                    $ok = [bool](
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\oserver-x-none.msp") -or
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\oserversp-x-none.msp") -or
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\wss-x-none.msp")
                    )
                } else {
                    $hasSp1Core = [bool](
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\coreserversp-x-none.msp") -or
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\oserversp-x-none.msp")
                    )
                    $hasSp1Mui = [bool](
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\coreservermuisp-$baseCult.msp") -or
                        $this.FindExistingPath("$spFolderName\$cultFolder\updates\oservermuisp-$baseCult.msp")
                    )
                    $ok = ($hasSp1Core -and $hasSp1Mui)
                }
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-wsssetup" {
                $ok = [bool]($this.FindExistingPath("$spFolderName\$cultFolder\updates\wsssetup.dll"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-svrsetup" {
                $ok = [bool]($this.FindExistingPath("$spFolderName\$cultFolder\updates\svrsetup.dll"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-sp2010-cu-cabs" {
                $hasWss = [bool]($this.FindExistingPath("InstallersUnpacked\SP2010_CU_cabs\wss-x-none.msp"))
                $hasSrv = if ($this.SpEdition -eq "SPS2010") {
                    [bool]($this.FindExistingPath("InstallersUnpacked\SP2010_CU_cabs\wdsrv-x-none.msp"))
                } else {
                    $true
                }
                $ok = ($hasWss -and $hasSrv)
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-lp-sp1-mark2-*" {
                $lpCult = ($StepKey -replace '^prep-lp-sp1-mark2-', '').ToLower()
                $lpFolder = if ($this.SpEdition -eq "SPS2013") { "svr_lpk_sp1_x64_$lpCult" } else { "spf_lpk_sp1_x64_$lpCult" }
                $hasLpMark2St = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
                    Test-SP2013CultureHasLpSp1Mark2 -EditionCode $this.SpEdition -Culture $lpCult
                } else {
                    -not ($this.SpEdition -in @("SPF2013", "SPS2013") -and $lpCult -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
                }
                if (-not $hasLpMark2St) {
                    $okLip = [bool]($this.FindExistingPath("InstallersUnpacked\$lpFolder\setup.exe"))
                    @{ Status = $(if ($okLip) { "ok" } else { "TODO" }); Reason = "" }
                } else {
                    $ok = [bool](
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\wssloc-x-none.msp") -or
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\coreserverloc-x-none.msp") -or
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\coreservermuisp-$lpCult.msp") -or
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\osmuisp-$lpCult.msp") -or
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\wssmui-$lpCult.msp") -or
                        $this.FindExistingPath("InstallersUnpacked\$lpFolder\updates\svrproofsp-$lpCult.msp") -or
                        (@(Get-ChildItem -Path (Join-Path $this.UnpackedDir "$lpFolder\updates") -Filter "*.msp" -File -ErrorAction SilentlyContinue).Count -gt 0) -or
                        ($this.LocalUnpackedDir -and $this.LocalUnpackedDir -ne $this.UnpackedDir -and @(Get-ChildItem -Path (Join-Path $this.LocalUnpackedDir "$lpFolder\updates") -Filter "*.msp" -File -ErrorAction SilentlyContinue).Count -gt 0)
                    )
                    @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                }
                break
            }
            "prep-lp-*" {
                $lpCult = ($StepKey -replace '^prep-lp-', '').ToLower()
                $lpFolderPrep = switch ($this.SpEdition) {
                    "SPF2010" { "spf2010_lpk_sp2_x64_$lpCult" }
                    "SPS2010" { "sps2010_lpk_sp2_x64_$lpCult" }
                    "SPS2013" { "svr_lpk_sp1_x64_$lpCult" }
                    "SPS2016" { "sps2016_lpk_x64_$lpCult" }
                    "SPS2019" { "sps2019_lpk_x64_$lpCult" }
                    "SPSSE"   { "spsse_lpk_x64_$lpCult" }
                    default   { "spf_lpk_sp1_x64_$lpCult" }
                }
                $ok = [bool]($this.FindExistingPath("InstallersUnpacked\$lpFolderPrep\setup.exe"))
                @{ Status = $(if ($ok) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            "prep-proofing-cabs" {
                $selLangs = @($this.SelectedSpLanguages.Keys | Where-Object { $_ -ine $baseCult } | Sort-Object)
                $proofCults = if (Get-Command Get-SPRequiredProofingCultures -ErrorAction SilentlyContinue) {
                    @(Get-SPRequiredProofingCultures -BaseLanguage $baseCult -SelectedLanguages $selLangs -EditionCode $this.SpEdition)
                } else {
                    @("en-us")
                }
                $anyMspReady = $false
                $allAvailableReady = ($proofCults.Count -gt 0)
                foreach ($pc in $proofCults) {
                    $pcLow = $pc.ToLower()
                    if ($this.FindExistingPath("InstallersUnpacked\KB2920730_cabs\svrproof-$pcLow.msp")) {
                        $anyMspReady = $true
                    } elseif ($this.ResolveProofingCabPath($pcLow)) {
                        $allAvailableReady = $false
                        break
                    }
                }
                $isReady = ($anyMspReady -and $allAvailableReady)
                @{ Status = $(if ($isReady) { "ok" } else { "TODO" }); Reason = "" }
                break
            }
            default {
                $null
                break
            }
        }

        if ($null -ne $stateRes -and $this.PrepStepStateCache) {
            $this.PrepStepStateCache[$StepKey] = $stateRes
        }
        return $stateRes
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "InvokeSinglePrepStep" -Value {
        param([string]$StepKey)
        $c = $this
        $c.InvalidateDiskCache()
        $writeSpDir = $c.GetWriteSpDir()
        $writeUnpackedDir = $c.GetWriteUnpackedDir()
        if (-not (Test-Path -LiteralPath $writeSpDir)) { New-Item -ItemType Directory -Path $writeSpDir -Force -ErrorAction SilentlyContinue | Out-Null }
        if (-not (Test-Path -LiteralPath $writeUnpackedDir)) { New-Item -ItemType Directory -Path $writeUnpackedDir -Force -ErrorAction SilentlyContinue | Out-Null }

        $spFolderName = if ($c.SpFolderName) { $c.SpFolderName } else { "SharePointFundation2013" }
        $edSub = if ($c.SpDlSubfolder) { $c.SpDlSubfolder } else { "sharePointFundation-2013" }
        $baseCult = if ($c.BaseSpLanguage) { $c.BaseSpLanguage.ToLower() } else { "en-us" }
        $cultFolder = if ($baseCult -match '^([a-z]{2,3})-([a-z]{2,4})$') { $matches[1].ToLower() + "-" + $matches[2].ToUpper() } else { $baseCult }
        $dlCultFolder = if (Get-Command Format-SPDlCultureFolderName -ErrorAction SilentlyContinue) { Format-SPDlCultureFolderName -Culture $baseCult } else { $cultFolder -replace '-', '_' }

        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
        $7zExe = $c.FindExistingPath("InstallersUnpacked\7zip\7z.exe")
        if ($StepKey -ne "prep-7zip" -and -not ($7zExe -and (Test-Path -LiteralPath $7zExe))) {
            $c.AppendLog("  -> [Prep] 7-Zip not unpacked yet; running prep-7zip prerequisite first...", "Info")
            $null = $c.InvokeSinglePrepStep("prep-7zip")
            $7zExe = $c.FindExistingPath("InstallersUnpacked\7zip\7z.exe")
        }
        $active7z = if ($7zExe -and (Test-Path -LiteralPath $7zExe)) { $7zExe } else { "7z.exe" }

        $invokePrepNativeExtract = {
            param(
                [string]$SourceExe,
                [string]$ArgList,
                [string]$DestDir,
                [string]$Label,
                [double]$Ratio = 1.25
            )
            $env:SEE_MASK_NOZONECHECKS = "1"
            $runExe = $SourceExe
            $stagedTempExe = $null
            if ($SourceExe -and $SourceExe.StartsWith("\\")) {
                $stageDirPrep = Join-Path $env:TEMP "sp-installer-stage"
                if (-not (Test-Path -LiteralPath $stageDirPrep)) { New-Item -ItemType Directory -Path $stageDirPrep -Force -ErrorAction SilentlyContinue | Out-Null }
                $stagedTempExe = Join-Path $stageDirPrep (Split-Path -Leaf $SourceExe)
                $needStageCopy = $true
                try {
                    if (Test-Path -LiteralPath $stagedTempExe) {
                        $srcFiPrep = Get-Item -LiteralPath $SourceExe -ErrorAction Stop
                        $dstFiPrep = Get-Item -LiteralPath $stagedTempExe -ErrorAction Stop
                        if ($srcFiPrep.Length -gt 0 -and $srcFiPrep.Length -eq $dstFiPrep.Length) { $needStageCopy = $false }
                    }
                } catch { $needStageCopy = $true }
                if ($needStageCopy) {
                    $c.AppendLog("  -> Staging network installer locally: $stagedTempExe...", "Info")
                    Copy-Item -LiteralPath $SourceExe -Destination $stagedTempExe -Force -ErrorAction Stop
                }
                Unblock-File -LiteralPath $stagedTempExe -ErrorAction SilentlyContinue
                $runExe = $stagedTempExe
            }
            try {
                $procPrep = $null
                $lastStartErr = $null
                for ($tryStart = 1; $tryStart -le 3; $tryStart++) {
                    try {
                        $procPrep = Start-Process -FilePath $runExe -ArgumentList $ArgList -WindowStyle Hidden -PassThru -ErrorAction Stop
                        $lastStartErr = $null
                        break
                    } catch {
                        $lastStartErr = $_
                        if ($tryStart -lt 3) { Start-Sleep -Milliseconds (1500 * $tryStart) }
                    }
                }
                if ($null -ne $lastStartErr) { throw $lastStartErr }
                $c.WaitExtractWithProgress($procPrep, $DestDir, $runExe, $Label, $Ratio)
            } finally {
                if ($stagedTempExe -and (Test-Path -LiteralPath $stagedTempExe)) {
                    Remove-Item -LiteralPath $stagedTempExe -Force -ErrorAction SilentlyContinue
                }
            }
        }

        switch -Wildcard ($StepKey) {
            "prep-7zip" {
                $existing7z = $c.FindExistingPath("InstallersUnpacked\7zip\7z.exe")
                if ($existing7z) {
                    $c.Refresh7zStatus()
                    $c.AppendLog("  -> [OK] 7-Zip already unpacked: $existing7z", "Success")
                    return $true
                }
                $expected7zSha = "8E060D5A418D7F546BFE731676C8ECCF7955F529F17B15A33BF4059200C37E49"
                $7zArch = $c.FindExistingPath("DL\tools\7z2607-x64.exe")
                if (-not $7zArch) { $7zArch = $c.FindExistingPath("DL\7z2607-x64.exe") }
                if (-not $7zArch) {
                    try {
                        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
                        $targetDl = $c.GetWriteDlDir()
                        $toolsDlDir = Join-Path $targetDl "tools"
                        if (-not (Test-Path -LiteralPath $toolsDlDir)) { New-Item -ItemType Directory -Path $toolsDlDir -Force | Out-Null }
                        $dl7zDest = Join-Path $toolsDlDir "7z2607-x64.exe"
                        $dl7zPart = "$dl7zDest.part"
                        $c.AppendLog("  -> [Prep] Downloading missing 7z2607-x64.exe to $dl7zDest...", "Info")
                        $wc7z = New-Object System.Net.WebClient
                        try {
                            $wc7z.DownloadFile("https://github.com/ip7z/7zip/releases/download/26.07/7z2607-x64.exe", $dl7zPart)
                        } finally {
                            $wc7z.Dispose()
                        }
                        $actual7zSha = (Get-FileHash -LiteralPath $dl7zPart -Algorithm SHA256).Hash
                        if ($actual7zSha -ine $expected7zSha) {
                            Remove-Item -LiteralPath $dl7zPart -Force -ErrorAction SilentlyContinue
                            throw "7z2607-x64.exe SHA-256 verification failed (expected $expected7zSha, got $actual7zSha)."
                        }
                        Move-Item -LiteralPath $dl7zPart -Destination $dl7zDest -Force
                        $c.InvalidateDiskCache()
                        if (Test-Path -LiteralPath $dl7zDest) { $7zArch = $dl7zDest }
                    } catch {
                        $c.AppendLog("  -> [Prep] Failed downloading/verifying 7z2607-x64.exe: $($_.Exception.Message)", "Error")
                        throw
                    }
                }
                if (-not $7zArch) {
                    throw "Missing 7z2607-x64.exe in DL\tools!"
                }
                $verify7zSha = (Get-FileHash -LiteralPath $7zArch -Algorithm SHA256).Hash
                if ($verify7zSha -ine $expected7zSha) {
                    throw "7z2607-x64.exe SHA-256 mismatch at '$7zArch' (expected $expected7zSha, got $verify7zSha). Refusing to execute."
                }
                $7zFullDir = Join-Path $writeUnpackedDir "7zip"
                if (-not (Test-Path -LiteralPath $7zFullDir)) { New-Item -ItemType Directory -Path $7zFullDir -Force | Out-Null }
                $c.AppendLog("  -> Unpacking 7-Zip ($7zArch) to $7zFullDir...", "Info")
                & $invokePrepNativeExtract $7zArch "/S /D=`"$7zFullDir`"" $7zFullDir "7-Zip" 2.2
                $c.InvalidateDiskCache()
                $c.Refresh7zStatus()
                if (-not (Test-Path -LiteralPath (Join-Path $7zFullDir "7z.exe"))) {
                    throw "Failed to unpack 7-Zip (7z.exe not found in $7zFullDir)."
                }
                $c.AppendLog("  -> [OK] 7-Zip unpacked.", "Success")
                return $true
            }
            "prep-ulsviewer" {
                $existingUls = $c.FindExistingPath("InstallersUnpacked\ulsviewer.exe")
                if ($existingUls) {
                    $c.AppendLog("  -> [OK] Microsoft ULS Viewer already unpacked: $existingUls", "Success")
                    return $true
                }
                $ulsZip = $c.FindExistingPath("DL\tools\ulsviewer.zip")
                if (-not $ulsZip) { $ulsZip = $c.FindExistingPath("DL\ulsviewer.zip") }
                if (-not $ulsZip) {
                    throw "Missing ulsviewer.zip in DL\tools!"
                }
                $c.AppendLog("  -> Unpacking ulsviewer.zip to $writeUnpackedDir...", "Info")
                $zip = [System.IO.Compression.ZipFile]::OpenRead($ulsZip)
                try {
                    foreach ($entry in $zip.Entries) {
                        if (-not [string]::IsNullOrWhiteSpace($entry.Name)) {
                            $outFile = Join-Path $writeUnpackedDir $entry.Name
                            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $outFile, $true)
                            Unblock-File -LiteralPath $outFile -ErrorAction SilentlyContinue
                        }
                    }
                } finally {
                    $zip.Dispose()
                }
                $c.InvalidateDiskCache()
                if (-not ($c.FindExistingPath("InstallersUnpacked\ulsviewer.exe"))) {
                    throw "Failed to unpack ulsviewer.exe to $writeUnpackedDir."
                }
                $c.AppendLog("  -> [OK] ulsviewer.exe unpacked.", "Success")
                return $true
            }
            "prep-sqlncli" {
                if ($c.SpEdition -in @("SPF2010", "SPS2010")) {
                    $snac08Msi = $c.FindExistingPath("InstallersUnpacked\sqlncli_2008r2.msi")
                    if (-not $snac08Msi) {
                        $snac08Exe = $c.FindExistingPath("DL\prerequisities-2010\sqlserver2008r2-kb4057113-x64_7b9e28a50fd475fa74e90d2c10c02ff5aa34087f.exe")
                        if (-not $snac08Exe) { $snac08Exe = $c.FindExistingPath("DL\sqlserver2008r2-kb4057113-x64_7b9e28a50fd475fa74e90d2c10c02ff5aa34087f.exe") }
                        if ($snac08Exe) {
                            $c.AppendLog("  -> Unpacking sqlncli_2008r2.msi (TLS 1.2) from $snac08Exe...", "Info")
                            $snac08Temp = Join-Path $writeUnpackedDir "snac08_temp"
                            New-Item -ItemType Directory -Path $snac08Temp -Force | Out-Null
                            $pSnac08 = Start-Process -FilePath $active7z -ArgumentList "e `"$snac08Exe`" -o`"$snac08Temp`" `"1033_enu_lp\x64\setup\x64\sqlncli.msi`" -aoa -bso0 -bd" -WindowStyle Hidden -PassThru
                            $c.WaitExtractWithProgress($pSnac08, $snac08Temp, $snac08Exe, "SQL Native Client 2008 R2", 1.0)
                            if (Test-Path (Join-Path $snac08Temp "sqlncli.msi")) {
                                Move-Item -LiteralPath (Join-Path $snac08Temp "sqlncli.msi") -Destination (Join-Path $writeUnpackedDir "sqlncli_2008r2.msi") -Force
                            }
                            Remove-Item -Path $snac08Temp -Recurse -Force -ErrorAction SilentlyContinue
                        } else {
                            $legacy08 = $c.FindExistingPath("DL\prerequisities-2010\sqlncli_2008r2_sp3_x64.msi")
                            if ($legacy08) {
                                Copy-Item -LiteralPath $legacy08 -Destination (Join-Path $writeUnpackedDir "sqlncli_2008r2.msi") -Force
                            } else {
                                throw "Missing sqlserver2008r2-kb4057113-x64 package in DL\prerequisities-2010!"
                            }
                        }
                        $c.InvalidateDiskCache()
                        $snac08Msi = $c.FindExistingPath("InstallersUnpacked\sqlncli_2008r2.msi")
                    }
                    if (-not $snac08Msi) {
                        throw "Failed to unpack sqlncli_2008r2.msi to $writeUnpackedDir."
                    }
                    Unblock-File -LiteralPath $snac08Msi -ErrorAction SilentlyContinue
                    $c.AppendLog("  -> [OK] sqlncli_2008r2.msi (TLS 1.2) ready.", "Success")
                    return $true
                }
                $snacMsi = $c.FindExistingPath("InstallersUnpacked\sqlncli.msi")
                if (-not $snacMsi) {
                    $snacExe = $null
                    foreach ($snacCand in @(
                        "DL\prerequisities-2013\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe",
                        "DL\prerequisities-2016\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe",
                        "DL\prerequisities-2019\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe",
                        "DL\prerequisities-SE\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe",
                        "DL\sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe"
                    )) {
                        $snacExe = $c.FindExistingPath($snacCand)
                        if ($snacExe) { break }
                    }
                    if (-not $snacExe) {
                        throw "Missing sqlserver2012-kb4583465-x64 package in DL!"
                    }
                    $c.AppendLog("  -> Unpacking sqlncli.msi from $snacExe...", "Info")
                    $null = $c.Run7zWithProgress($active7z, "e", $snacExe, $writeUnpackedDir, "`"1033_enu_lp\x64\setup\x64\sqlncli.msi`"", "sqlncli.msi")
                    $c.InvalidateDiskCache()
                    $snacMsi = $c.FindExistingPath("InstallersUnpacked\sqlncli.msi")
                }
                if (-not $snacMsi) {
                    throw "Failed to unpack sqlncli.msi to $writeUnpackedDir."
                }
                $prereqDestDir = Join-Path $writeSpDir "prerequisiteinstallerfiles"
                if (-not (Test-Path -LiteralPath $prereqDestDir)) { New-Item -ItemType Directory -Path $prereqDestDir -Force | Out-Null }
                Copy-Item -LiteralPath $snacMsi -Destination (Join-Path $prereqDestDir "sqlncli.msi") -Force -ErrorAction SilentlyContinue
                Unblock-File -LiteralPath $snacMsi -ErrorAction SilentlyContinue
                $c.AppendLog("  -> [OK] sqlncli.msi ready.", "Success")
                return $true
            }
            "prep-sync" {
                $syncMsi = $c.FindExistingPath("InstallersUnpacked\Synchronization.msi")
                if (-not $syncMsi) {
                    $directSync = $c.FindExistingPath("DL\prerequisities-2010\Synchronization.msi")
                    if ($directSync) {
                        Copy-Item -LiteralPath $directSync -Destination (Join-Path $writeUnpackedDir "Synchronization.msi") -Force
                    } else {
                        $syncZip = $null
                        foreach ($syncCand in @(
                            "DL\prerequisities-2013\SyncSetup_en.x64.zip",
                            "DL\prerequisities-2010\SyncSetup_en.x64.zip",
                            "DL\prerequisities-2016\SyncSetup_en.x64.zip",
                            "DL\prerequisities-2019\SyncSetup_en.x64.zip",
                            "DL\prerequisities-SE\SyncSetup_en.x64.zip",
                            "DL\SyncSetup_en.x64.zip"
                        )) {
                            $syncZip = $c.FindExistingPath($syncCand)
                            if ($syncZip) { break }
                        }
                        if (-not $syncZip) {
                            throw "Missing SyncSetup_en.x64.zip / Synchronization.msi in DL!"
                        }
                        $c.AppendLog("  -> Unpacking Synchronization.msi from $syncZip...", "Info")
                        $zip = [System.IO.Compression.ZipFile]::OpenRead($syncZip)
                        try {
                            $entry = $zip.Entries | Where-Object { $_.Name -ieq "Synchronization.msi" } | Select-Object -First 1
                            if ($entry) {
                                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $writeUnpackedDir "Synchronization.msi"), $true)
                            }
                        } finally {
                            $zip.Dispose()
                        }
                    }
                    $c.InvalidateDiskCache()
                    $syncMsi = $c.FindExistingPath("InstallersUnpacked\Synchronization.msi")
                }
                if (-not $syncMsi) {
                    throw "Failed to unpack Synchronization.msi to $writeUnpackedDir."
                }
                $prereqDestDir = Join-Path $writeSpDir "prerequisiteinstallerfiles"
                if (-not (Test-Path -LiteralPath $prereqDestDir)) { New-Item -ItemType Directory -Path $prereqDestDir -Force | Out-Null }
                Copy-Item -LiteralPath $syncMsi -Destination (Join-Path $prereqDestDir "Synchronization.msi") -Force -ErrorAction SilentlyContinue
                Unblock-File -LiteralPath $syncMsi -ErrorAction SilentlyContinue
                $c.AppendLog("  -> [OK] Synchronization.msi ready.", "Success")
                return $true
            }
            "prep-msipc" {
                $msipcMsi = $c.FindExistingPath("InstallersUnpacked\setup_msipc.msi")
                if (-not $msipcMsi) {
                    $msipcExe = $null
                    foreach ($msipcCand in @(
                        "DL\prerequisities-2013\setup_msipc_x64.exe",
                        "DL\prerequisities-2016\setup_msipc_x64.exe",
                        "DL\prerequisities-2019\setup_msipc_x64.exe",
                        "DL\prerequisities-SE\setup_msipc_x64.exe",
                        "DL\setup_msipc_x64.exe"
                    )) {
                        $msipcExe = $c.FindExistingPath($msipcCand)
                        if ($msipcExe) { break }
                    }
                    if (-not $msipcExe) {
                        throw "Missing setup_msipc_x64.exe in DL!"
                    }
                    $c.AppendLog("  -> Unpacking setup_msipc.msi from $msipcExe...", "Info")
                    $msipcTemp = Join-Path $writeUnpackedDir "msipc_temp"
                    if (-not (Test-Path -LiteralPath $msipcTemp)) { New-Item -ItemType Directory -Path $msipcTemp -Force | Out-Null }
                    & $invokePrepNativeExtract $msipcExe "/extract `"$msipcTemp`" /quiet" $msipcTemp "MSIPC (setup_msipc.msi)" 1.3
                    if (Test-Path -LiteralPath (Join-Path $msipcTemp "setup_msipc.msi")) {
                        Move-Item -LiteralPath (Join-Path $msipcTemp "setup_msipc.msi") -Destination (Join-Path $writeUnpackedDir "setup_msipc.msi") -Force
                    }
                    Remove-Item -LiteralPath $msipcTemp -Recurse -Force -ErrorAction SilentlyContinue
                    $c.InvalidateDiskCache()
                    $msipcMsi = $c.FindExistingPath("InstallersUnpacked\setup_msipc.msi")
                }
                if (-not $msipcMsi) {
                    throw "Failed to unpack setup_msipc.msi to $writeUnpackedDir."
                }
                $prereqDestDir = Join-Path $writeSpDir "prerequisiteinstallerfiles"
                if (-not (Test-Path -LiteralPath $prereqDestDir)) { New-Item -ItemType Directory -Path $prereqDestDir -Force | Out-Null }
                Copy-Item -LiteralPath $msipcMsi -Destination (Join-Path $prereqDestDir "setup_msipc.msi") -Force -ErrorAction SilentlyContinue
                Unblock-File -LiteralPath $msipcMsi -ErrorAction SilentlyContinue
                $c.AppendLog("  -> [OK] setup_msipc.msi ready.", "Success")
                return $true
            }
            "prep-filterpack-2010" {
                $fpMsi = $c.FindExistingPath("InstallersUnpacked\FilterPack.msi")
                $fpCab = $c.FindExistingPath("InstallersUnpacked\FilterPk.cab")
                if (-not $fpMsi -or -not $fpCab) {
                    $fpExe = $c.FindExistingPath("DL\prerequisities-2010\FilterPack64bit.exe")
                    if (-not $fpExe) { $fpExe = $c.FindExistingPath("DL\FilterPack64bit.exe") }
                    if (-not $fpExe) {
                        throw "Missing FilterPack64bit.exe in DL\prerequisities-2010!"
                    }
                    $c.AppendLog("  -> Unpacking FilterPack.msi (+ FilterPk.cab) from $fpExe...", "Info")
                    $fpTemp = Join-Path $writeUnpackedDir "fp2010_temp"
                    if (-not (Test-Path -LiteralPath $fpTemp)) { New-Item -ItemType Directory -Path $fpTemp -Force | Out-Null }
                    & $invokePrepNativeExtract $fpExe "/extract:`"$fpTemp`" /quiet" $fpTemp "Office Filter Pack 2010" 1.3
                    foreach ($fpItem in (Get-ChildItem -Path $fpTemp -Recurse -File -ErrorAction SilentlyContinue)) {
                        Move-Item -LiteralPath $fpItem.FullName -Destination (Join-Path $writeUnpackedDir $fpItem.Name) -Force
                    }
                    Remove-Item -LiteralPath $fpTemp -Recurse -Force -ErrorAction SilentlyContinue
                    $c.InvalidateDiskCache()
                    $fpMsi = $c.FindExistingPath("InstallersUnpacked\FilterPack.msi")
                    $fpCab = $c.FindExistingPath("InstallersUnpacked\FilterPk.cab")
                }
                if (-not $fpMsi) {
                    throw "Failed to unpack FilterPack.msi to $writeUnpackedDir."
                }
                $prereqDestDir = Join-Path $writeSpDir "prerequisiteinstallerfiles"
                if (-not (Test-Path -LiteralPath $prereqDestDir)) { New-Item -ItemType Directory -Path $prereqDestDir -Force | Out-Null }
                Copy-Item -LiteralPath $fpMsi -Destination (Join-Path $prereqDestDir "FilterPack.msi") -Force -ErrorAction SilentlyContinue
                if ($fpCab) {
                    Copy-Item -LiteralPath $fpCab -Destination (Join-Path $prereqDestDir "FilterPk.cab") -Force -ErrorAction SilentlyContinue
                }
                $fpCat = $c.FindExistingPath("InstallersUnpacked\files14.cat")
                if ($fpCat) {
                    Copy-Item -LiteralPath $fpCat -Destination (Join-Path $prereqDestDir "files14.cat") -Force -ErrorAction SilentlyContinue
                }
                Unblock-File -LiteralPath $fpMsi -ErrorAction SilentlyContinue
                $c.AppendLog("  -> [OK] FilterPack.msi ready.", "Success")
                return $true
            }
            "prep-sql-installer" {
                $sqlProf = $c.GetActiveSqlTargetProfile()
                $unpFolder = if ($sqlProf -and $sqlProf.UnpackedFolder) { [string]$sqlProf.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
                $dlFn      = if ($sqlProf -and $sqlProf.DownloadFileName) { [string]$sqlProf.DownloadFileName } else { "SQLEXPRADV_2017_x64_ENU.exe" }
                $sqlLabel  = if ($sqlProf -and $sqlProf.StepNameEn) { [string]$sqlProf.StepNameEn } else { "SQL Server 2017 Express" }
                $prepIntegrityLog = { param([string]$m, [string]$lvl) $c.AppendLog("  -> $m", $lvl) }
                $existingSqlSetup = $c.FindExistingPath("InstallersUnpacked\$unpFolder\SETUP.EXE")
                if ($existingSqlSetup) {
                    if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                        $null = Assert-SPPackageIntegrityBeforeUse -FilePath $existingSqlSetup -RequireMicrosoftSignature -DisplayName "$sqlLabel (SETUP.EXE)" -LogCallback $prepIntegrityLog
                    }
                    $c.AppendLog("  -> [OK] $sqlLabel already unpacked: $existingSqlSetup", "Success")
                    return $true
                }
                $sqlSrc = $c.FindExistingPath("DL\sql\$dlFn")
                if (-not $sqlSrc) { $sqlSrc = $c.FindExistingPath("DL\$dlFn") }
                if (-not $sqlSrc) {
                    throw "Missing $dlFn in DL\sql!"
                }
                if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                    $isSqlExeSrc = ($dlFn -match '(?i)\.exe$')
                    $null = Assert-SPPackageIntegrityBeforeUse -FilePath $sqlSrc -ConfigDir $c.ConfigDir -RequireMicrosoftSignature:$isSqlExeSrc -DisplayName "$sqlLabel ($dlFn)" -LogCallback $prepIntegrityLog
                }
                $sqlDest = Join-Path $writeUnpackedDir $unpFolder
                $c.AppendLog("  -> Unpacking $sqlLabel ($sqlSrc) to $sqlDest...", "Info")
                $env:SEE_MASK_NOZONECHECKS = "1"
                if ($dlFn -match '\.iso$') {
                    if (-not (Test-Path -LiteralPath $sqlDest)) { New-Item -ItemType Directory -Path $sqlDest -Force | Out-Null }
                    $null = $c.Run7zWithProgress($active7z, "x", $sqlSrc, $sqlDest, "", $sqlLabel)
                } else {
                    & $invokePrepNativeExtract $sqlSrc "/q /x:`"$sqlDest`"" $sqlDest $sqlLabel 1.35
                }
                $c.SetSubProgress(100, "$sqlLabel [OK]")
                $c.InvalidateDiskCache()
                $unpackedSqlSetup = $c.FindExistingPath("InstallersUnpacked\$unpFolder\SETUP.EXE")
                if (-not $unpackedSqlSetup) {
                    throw "Failed to unpack $sqlLabel to $sqlDest."
                }
                if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                    $null = Assert-SPPackageIntegrityBeforeUse -FilePath $unpackedSqlSetup -RequireMicrosoftSignature -DisplayName "$sqlLabel (SETUP.EXE)" -LogCallback $prepIntegrityLog
                }
                $c.AppendLog("  -> [OK] $sqlLabel unpacked.", "Success")
                return $true
            }
            "prep-sp-core" {
                $langSpDir = Join-Path $writeSpDir $cultFolder
                if ($c.SpEdition -eq "SPF2010") {
                    $spExeName = "SharePoint_SP2_$baseCult.exe"
                    $spSetup = $c.FindExistingPath("$spFolderName\$cultFolder\setup.exe")
                    if (-not $spSetup) {
                        $spExe = $c.FindExistingPath("DL\sharePointFundation-2010\$dlCultFolder\$spExeName")
                        if (-not $spExe) { $spExe = $c.FindExistingPath("DL\$spExeName") }
                        if (-not $spExe) { throw "Missing $spExeName in DL\sharePointFundation-2010\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpDir)) { New-Item -ItemType Directory -Path $langSpDir -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $spExeName to $langSpDir...", "Info")
                        & $invokePrepNativeExtract $spExe "/extract:`"$langSpDir`" /quiet" $langSpDir "SharePoint Foundation 2010 ($cultFolder)" 1.25
                    }
                    $c.InvalidateDiskCache()
                    if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\setup.exe"))) {
                        throw "Failed to unpack SharePoint Foundation 2010 ($cultFolder) to $langSpDir."
                    }
                } elseif ($c.SpEdition -eq "SPS2010") {
                    $spExeName = if ($baseCult -eq "en-us") { "SharePointServer.exe" } else { "SharePointServer_$baseCult.exe" }
                    $spSetup = $c.FindExistingPath("$spFolderName\$cultFolder\setup.exe")
                    if (-not $spSetup) {
                        $spExe = $c.FindExistingPath("DL\sharePointServer-2010\$dlCultFolder\$spExeName")
                        if (-not $spExe -and $baseCult -ne "en-us") { $spExe = $c.FindExistingPath("DL\sharePointServer-2010\$dlCultFolder\SharePointServer.exe") }
                        if (-not $spExe) { $spExe = $c.FindExistingPath("DL\$spExeName") }
                        if (-not $spExe) { throw "Missing $spExeName in DL\sharePointServer-2010\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpDir)) { New-Item -ItemType Directory -Path $langSpDir -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $spExeName to $langSpDir...", "Info")
                        & $invokePrepNativeExtract $spExe "/extract:`"$langSpDir`" /quiet" $langSpDir "SharePoint Server 2010 ($cultFolder)" 1.25
                    }
                    $c.InvalidateDiskCache()
                    if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\setup.exe"))) {
                        throw "Failed to unpack SharePoint Server 2010 ($cultFolder) to $langSpDir."
                    }
                } elseif ($c.SpEdition -in @("SPS2016", "SPS2019", "SPSSE")) {
                    $spImgName = switch ($c.SpEdition) {
                        "SPS2016" { if ($baseCult -eq "en-us") { "officeserver2016.img" } else { "officeserver2016_$baseCult.img" } }
                        "SPS2019" { if ($baseCult -eq "en-us") { "officeserver2019.img" } else { "officeserver2019_$baseCult.img" } }
                        "SPSSE"   { if ($baseCult -eq "en-us") { "officeserverSE.iso" } else { "officeserverSE_$baseCult.iso" } }
                    }
                    $spSetup = $c.FindExistingPath("$spFolderName\$cultFolder\setup.exe")
                    if (-not $spSetup) {
                        $spImg = $c.FindExistingPath("DL\$edSub\$dlCultFolder\$spImgName")
                        if (-not $spImg -and $c.SpEdition -eq "SPSSE") {
                            $altSeImg = $spImgName -replace '\.iso$', '.img'
                            $spImg = $c.FindExistingPath("DL\$edSub\$dlCultFolder\$altSeImg")
                        }
                        if (-not $spImg) { $spImg = $c.FindExistingPath("DL\$spImgName") }
                        if (-not $spImg -and $c.GridFiles) {
                            foreach ($r in $c.GridFiles.Rows) {
                                $it = $r.Tag
                                if ($it -and $it.category -eq "sharepoint_core" -and (@($it.cultureCodes | ForEach-Object { ([string]$_).ToLower() }) -contains $baseCult)) {
                                    $cand = $c.ResolveItemDestinationPath($it)
                                    if ($cand -and (Test-Path -LiteralPath $cand)) { $spImg = $cand; break }
                                }
                            }
                        }
                        if (-not $spImg) { throw "Missing $spImgName in DL\$edSub\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpDir)) { New-Item -ItemType Directory -Path $langSpDir -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $spImgName to $langSpDir...", "Info")
                        $null = $c.Run7zWithProgress($active7z, "x", $spImg, $langSpDir, "", "$($c.SpEdition) Core ($cultFolder)")
                    }
                    $c.InvalidateDiskCache()
                    if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\setup.exe"))) {
                        throw "Failed to unpack SharePoint ($cultFolder) to $langSpDir."
                    }
                } else {
                    $spExeName = if ($c.SpEdition -eq "SPS2013") {
                        if ($baseCult -eq "en-us") { "officeserver.img" } else { "officeserver_$baseCult.img" }
                    } else {
                        if ($baseCult -eq "en-us") { "sharepoint.exe" } else { "sharepoint_sp1_$baseCult.exe" }
                    }
                    $spSetup = $c.FindExistingPath("$spFolderName\$cultFolder\setup.exe")
                    $spLangMarker = $c.FindExistingPath("$spFolderName\$cultFolder\osrv.$baseCult\setup.xml")
                    if (-not $spSetup -or (-not $spLangMarker -and $c.SpEdition -eq "SPF2013")) {
                        $spExe = $c.FindExistingPath("DL\$edSub\$dlCultFolder\$spExeName")
                        if (-not $spExe) { $spExe = $c.FindExistingPath("DL\$spExeName") }
                        if (-not $spExe -and $c.GridFiles) {
                            foreach ($r in $c.GridFiles.Rows) {
                                $it = $r.Tag
                                if ($it -and $it.category -eq "sharepoint_core" -and (-not $it.kb) -and (@($it.cultureCodes | ForEach-Object { ([string]$_).ToLower() }) -contains $baseCult)) {
                                    $cand = $c.ResolveItemDestinationPath($it)
                                    if ($cand -and (Test-Path -LiteralPath $cand)) { $spExe = $cand; break }
                                }
                            }
                        }
                        if (-not $spExe) { throw "Missing $spExeName in DL\$edSub\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpDir)) { New-Item -ItemType Directory -Path $langSpDir -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $spExeName to $langSpDir...", "Info")
                        if ($spExe -match '\.(img|iso)$') {
                            $null = $c.Run7zWithProgress($active7z, "x", $spExe, $langSpDir, "", "$($c.SpEdition) Core ($cultFolder)")
                        } else {
                            & $invokePrepNativeExtract $spExe "/extract:`"$langSpDir`" /quiet" $langSpDir "$($c.SpEdition) Core ($cultFolder)" 1.25
                        }
                    }
                    $c.InvalidateDiskCache()
                    if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\setup.exe"))) {
                        throw "Failed to unpack SharePoint ($cultFolder) to $langSpDir."
                    }
                }
                $c.SetSubProgress(100, "$($c.SpEdition) Core ($cultFolder) [OK]")
                $c.AppendLog("  -> [OK] SharePoint Core ($cultFolder) ready in $langSpDir.", "Success")
                return $true
            }
            "prep-sp-sp1-mark2" {
                $langSpDir = Join-Path $writeSpDir $cultFolder
                $langSpUpdates = Join-Path $langSpDir "updates"
                if ($c.SpEdition -eq "SPS2010") {
                    $sp2ExeName = "oserversp2010-kb2687453-fullfile-x64-$baseCult.exe"
                    $sp2Exe = $c.FindExistingPath("DL\sharePointServer-2010\$dlCultFolder\$sp2ExeName")
                    if (-not $sp2Exe) { $sp2Exe = $c.FindExistingPath("DL\$sp2ExeName") }
                    $existingSp2Msps = @(Get-ChildItem -Path $langSpUpdates -Filter "*.msp" -File -ErrorAction SilentlyContinue)
                    if ($existingSp2Msps.Count -eq 0) {
                        if (-not $sp2Exe) { throw "Missing $sp2ExeName in DL\sharePointServer-2010\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpUpdates)) { New-Item -ItemType Directory -Path $langSpUpdates -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $sp2ExeName to $langSpUpdates...", "Info")
                        $null = $c.Run7zWithProgress($active7z, "x", $sp2Exe, $langSpUpdates, "", "SPS 2010 SP2 ($cultFolder)")
                    }
                    if (Get-Command Repair-SPS2010CoreSetupFiles -ErrorAction SilentlyContinue) {
                        $null = Repair-SPS2010CoreSetupFiles -SpCoreDir $langSpDir
                    }
                } else {
                    $sp1ExeName = if ($c.SpEdition -eq "SPS2013") {
                        "officeserversp2013-kb2880552-fullfile-x64-$baseCult.exe"
                    } else {
                        "sharepointsp2013-kb2880551-fullfile-x64-$baseCult.exe"
                    }
                    $sp1Exe = $c.FindExistingPath("DL\$edSub\$dlCultFolder\$sp1ExeName")
                    if (-not $sp1Exe) { $sp1Exe = $c.FindExistingPath("DL\$sp1ExeName") }
                    $sp1Msp = ($c.FindExistingPath("$spFolderName\$cultFolder\updates\coreserversp-x-none.msp") -or $c.FindExistingPath("$spFolderName\$cultFolder\updates\oserversp-x-none.msp"))
                    $sp1MuiMsp = ($c.FindExistingPath("$spFolderName\$cultFolder\updates\coreservermuisp-$baseCult.msp") -or $c.FindExistingPath("$spFolderName\$cultFolder\updates\oservermuisp-$baseCult.msp"))
                    if (-not $sp1Msp -or -not $sp1MuiMsp) {
                        if (-not $sp1Exe) { throw "Missing $sp1ExeName in DL\$edSub\$dlCultFolder!" }
                        if (-not (Test-Path -LiteralPath $langSpUpdates)) { New-Item -ItemType Directory -Path $langSpUpdates -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $sp1ExeName to $langSpUpdates...", "Info")
                        $null = $c.Run7zWithProgress($active7z, "x", $sp1Exe, $langSpUpdates, "", "$($c.SpEdition) SP1 Mark 2 ($cultFolder)")
                    }
                    if ($c.SpEdition -eq "SPS2013" -and (Get-Command Protect-SPOserverMsiArpTick -ErrorAction SilentlyContinue)) {
                        $null = Protect-SPOserverMsiArpTick -SpCoreDir $langSpDir
                    }
                }
                $c.SetSubProgress(100, "Service Pack ($cultFolder) [OK]")
                $c.InvalidateDiskCache()
                $stSp1 = $c.GetPrepStepState("prep-sp-sp1-mark2")
                if (-not $stSp1 -or $stSp1.Status -ne "ok") {
                    throw "Failed to extract SharePoint Service Pack updates into $langSpUpdates."
                }
                $c.AppendLog("  -> [OK] SharePoint Service Pack updates ready in $langSpUpdates.", "Success")
                return $true
            }
            "prep-wsssetup" {
                $langSpDir = Join-Path $writeSpDir $cultFolder
                $langSpUpdates = Join-Path $langSpDir "updates"
                $wssExisting = $c.FindExistingPath("$spFolderName\$cultFolder\updates\wsssetup.dll")
                if (-not $wssExisting) {
                    $wssZip = $c.FindExistingPath("DL\$edSub\updates\wsssetup_15-0-4709-1000_x64.zip")
                    if (-not $wssZip) { $wssZip = $c.FindExistingPath("DL\sharePointFundation-2013\updates\wsssetup_15-0-4709-1000_x64.zip") }
                    if (-not $wssZip) { $wssZip = $c.FindExistingPath("DL\wsssetup_15-0-4709-1000_x64.zip") }
                    if (-not $wssZip) { throw "Missing wsssetup_15-0-4709-1000_x64.zip in DL\sharePointFundation-2013\updates!" }
                    if (-not (Test-Path -LiteralPath $langSpUpdates)) { New-Item -ItemType Directory -Path $langSpUpdates -Force | Out-Null }
                    $c.AppendLog("  -> Extracting wsssetup.dll (15.0.4709.1000 - KB3087184) into $langSpUpdates...", "Info")
                    $zip = [System.IO.Compression.ZipFile]::OpenRead($wssZip)
                    try {
                        $entry = $zip.Entries | Where-Object { $_.Name -ieq "wsssetup.dll" } | Select-Object -First 1
                        if ($entry) {
                            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $langSpUpdates "wsssetup.dll"), $true)
                        }
                    } finally {
                        $zip.Dispose()
                    }
                    Copy-Item -LiteralPath (Join-Path $langSpUpdates "wsssetup.dll") -Destination (Join-Path $langSpDir "wsssetup.dll") -Force -ErrorAction SilentlyContinue
                }
                $c.InvalidateDiskCache()
                if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\updates\wsssetup.dll"))) {
                    throw "Failed to extract wsssetup.dll into $langSpUpdates."
                }
                $c.AppendLog("  -> [OK] wsssetup.dll (KB3087184) ready in $langSpUpdates.", "Success")
                return $true
            }
            "prep-svrsetup" {
                $langSpDir = Join-Path $writeSpDir $cultFolder
                $langSpUpdates = Join-Path $langSpDir "updates"
                $svrExisting = $c.FindExistingPath("$spFolderName\$cultFolder\updates\svrsetup.dll")
                if (-not $svrExisting) {
                    $svrZip = $c.FindExistingPath("DL\$edSub\updates\svrsetup_15-0-4709-1000_x64.zip")
                    if (-not $svrZip) { $svrZip = $c.FindExistingPath("DL\sharePointServer-2013\updates\svrsetup_15-0-4709-1000_x64.zip") }
                    if (-not $svrZip) { $svrZip = $c.FindExistingPath("DL\svrsetup_15-0-4709-1000_x64.zip") }
                    if (-not $svrZip) { throw "Missing svrsetup_15-0-4709-1000_x64.zip in DL\sharePointServer-2013\updates!" }
                    if (-not (Test-Path -LiteralPath $langSpUpdates)) { New-Item -ItemType Directory -Path $langSpUpdates -Force | Out-Null }
                    $c.AppendLog("  -> Extracting svrsetup.dll (15.0.4709.1000 - KB3087184) into $langSpUpdates...", "Info")
                    $zip = [System.IO.Compression.ZipFile]::OpenRead($svrZip)
                    try {
                        $entry = $zip.Entries | Where-Object { $_.Name -ieq "svrsetup.dll" } | Select-Object -First 1
                        if ($entry) {
                            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $langSpUpdates "svrsetup.dll"), $true)
                        }
                    } finally {
                        $zip.Dispose()
                    }
                    Copy-Item -LiteralPath (Join-Path $langSpUpdates "svrsetup.dll") -Destination (Join-Path $langSpDir "svrsetup.dll") -Force -ErrorAction SilentlyContinue
                }
                $c.InvalidateDiskCache()
                if (-not ($c.FindExistingPath("$spFolderName\$cultFolder\updates\svrsetup.dll"))) {
                    throw "Failed to extract svrsetup.dll into $langSpUpdates."
                }
                $c.AppendLog("  -> [OK] svrsetup.dll (KB3087184) ready in $langSpUpdates.", "Success")
                return $true
            }
            "prep-sp2010-cu-cabs" {
                $sp2010CabDest = Join-Path $writeUnpackedDir "SP2010_CU_cabs"
                if (-not (Test-Path -LiteralPath $sp2010CabDest)) { New-Item -ItemType Directory -Path $sp2010CabDest -Force | Out-Null }
                $cabsToUnpack2010 = New-Object 'System.Collections.Generic.List[object]'
                foreach ($r in $c.GridFiles.Rows) {
                    $it = $r.Tag
                    if (-not $it) { continue }
                    if ($it.id -match "^(spf2010-cu-april2021-kb4504709|sps2010-wss-cu-april2021-kb4504709|sps2010-cu-april2021-kb4504701|sps2010-cu-nov2020-kb4486736|sps?2010-kb4504709-mui-)") {
                        if (-not [bool]$r.Cells["Select"].Value -and -not $c.IsItemRequiredForCurrentMode($it)) { continue }
                        $cabFile = $c.ResolveItemDestinationPath($it)
                        if (Test-Path -LiteralPath $cabFile) {
                            $cabsToUnpack2010.Add(@{ Item = $it; Path = $cabFile })
                        }
                    }
                }
                for ($ci2010 = 0; $ci2010 -lt $cabsToUnpack2010.Count; $ci2010++) {
                    $entry2010 = $cabsToUnpack2010[$ci2010]
                    $c.AppendLog("  -> Unpacking SP2010 CU CAB ($($ci2010 + 1)/$($cabsToUnpack2010.Count): $($entry2010.Item.downloadFileName))...", "Info")
                    $baseP = ($ci2010 * 100.0) / [math]::Max(1, $cabsToUnpack2010.Count)
                    $maxP  = (($ci2010 + 1) * 100.0) / [math]::Max(1, $cabsToUnpack2010.Count)
                    $null = $c.Run7zWithProgress($active7z, "e", $entry2010.Path, $sp2010CabDest, "", "SP2010 CU CAB ($($ci2010 + 1)/$($cabsToUnpack2010.Count): $($entry2010.Item.downloadFileName))", $baseP, $maxP)
                }
                $c.SetSubProgress(100, "SharePoint 2010 CU CABs [OK]")
                $c.InvalidateDiskCache()
                if (-not ($c.FindExistingPath("InstallersUnpacked\SP2010_CU_cabs\wss-x-none.msp"))) {
                    throw "Failed to unpack SharePoint 2010 April 2021 CU CABs (wss-x-none.msp missing)."
                }
                $c.AppendLog("  -> [OK] SharePoint 2010 CU CABs unpacked.", "Success")
                return $true
            }
            "prep-lp-sp1-mark2-*" {
                $lpCult = ($StepKey -replace '^prep-lp-sp1-mark2-', '').ToLower()
                $lpDlCult = if (Get-Command Format-SPDlCultureFolderName -ErrorAction SilentlyContinue) { Format-SPDlCultureFolderName -Culture $lpCult } else { $lpCult -replace '-', '_' }
                $lpFolder = if ($c.SpEdition -eq "SPS2013") { "svr_lpk_sp1_x64_$lpCult" } else { "spf_lpk_sp1_x64_$lpCult" }
                $lpDest = Join-Path $writeUnpackedDir $lpFolder
                $lpUpdatesDir = Join-Path $lpDest "updates"
                $lpSp1Exe = $null
                if ($c.SpEdition -eq "SPS2013") {
                    foreach ($lpUpdCand in @(
                        "DL\$edSub\$lpDlCult\serverlpksp2013-kb2880554-fullfile-x64-$lpCult.exe",
                        "DL\$edSub\$lpDlCult\serverlanguagepacksp2013-kb2880556-fullfile-x64-$lpCult.exe",
                        "DL\sharePointServer-2013\$lpDlCult\serverlpksp2013-kb2880554-fullfile-x64-$lpCult.exe",
                        "DL\sharePointServer-2013\$lpDlCult\serverlanguagepacksp2013-kb2880556-fullfile-x64-$lpCult.exe",
                        "DL\serverlpksp2013-kb2880554-fullfile-x64-$lpCult.exe",
                        "DL\serverlanguagepacksp2013-kb2880556-fullfile-x64-$lpCult.exe"
                    )) {
                        $lpSp1Exe = $c.FindExistingPath($lpUpdCand)
                        if ($lpSp1Exe) { break }
                    }
                } else {
                    foreach ($lpUpdCand in @(
                        "DL\$edSub\$lpDlCult\sharepointlpksp2013-kb2880555-fullfile-x64-$lpCult.exe",
                        "DL\sharePointFundation-2013\$lpDlCult\sharepointlpksp2013-kb2880555-fullfile-x64-$lpCult.exe",
                        "DL\sharepointlpksp2013-kb2880555-fullfile-x64-$lpCult.exe"
                    )) {
                        $lpSp1Exe = $c.FindExistingPath($lpUpdCand)
                        if ($lpSp1Exe) { break }
                    }
                }
                $hasLpMark2Pkg = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
                    Test-SP2013CultureHasLpSp1Mark2 -EditionCode $c.SpEdition -Culture $lpCult
                } else {
                    -not ($c.SpEdition -in @("SPF2013", "SPS2013") -and $lpCult -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
                }
                $existingMsps = @(Get-ChildItem -Path $lpUpdatesDir -Filter "*.msp" -File -ErrorAction SilentlyContinue)
                if ($existingMsps.Count -eq 0) {
                    if ($lpSp1Exe) {
                        if (-not (Test-Path -LiteralPath $lpUpdatesDir)) { New-Item -ItemType Directory -Path $lpUpdatesDir -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking Language Pack SP1 Mark 2 update ($lpCult) to $lpUpdatesDir...", "Info")
                        $null = $c.Run7zWithProgress($active7z, "x", $lpSp1Exe, $lpUpdatesDir, "", "LP SP1 Mark 2 ($lpCult)")
                    } elseif (-not $hasLpMark2Pkg) {
                        if (-not (Test-Path -LiteralPath $lpUpdatesDir)) { New-Item -ItemType Directory -Path $lpUpdatesDir -Force | Out-Null }
                        $c.AppendLog("  -> [Info] Language Pack ($lpCult) is an integrated SP1 LIP (no standalone KB2880555/KB2880554 Mark 2 package published by Microsoft).", "Info")
                    } else {
                        $reqKbMsg = if ($c.SpEdition -eq "SPS2013") { "KB2880554" } else { "KB2880555" }
                        throw "Missing Language Pack SP1 Mark 2 update ($reqKbMsg - $lpCult) in DL!"
                    }
                }
                $setupDllName = if ($c.SpEdition -eq "SPS2013") { "svrsetup.dll" } else { "wsssetup.dll" }
                $setupDllSource = $c.FindExistingPath("$spFolderName\$cultFolder\updates\$setupDllName")
                if (-not $setupDllSource) { $setupDllSource = $c.FindExistingPath("$spFolderName\en-US\updates\$setupDllName") }
                if (-not $setupDllSource -and (Test-Path -LiteralPath $lpDest)) {
                    $zipLp = $null
                    $zipPathLp = if ($c.SpEdition -eq "SPS2013") {
                        $z = $c.FindExistingPath("DL\$edSub\updates\svrsetup_15-0-4709-1000_x64.zip")
                        if (-not $z) { $z = $c.FindExistingPath("DL\sharePointServer-2013\updates\svrsetup_15-0-4709-1000_x64.zip") }
                        if (-not $z) { $z = $c.FindExistingPath("DL\svrsetup_15-0-4709-1000_x64.zip") }
                        $z
                    } else {
                        $z = $c.FindExistingPath("DL\$edSub\updates\wsssetup_15-0-4709-1000_x64.zip")
                        if (-not $z) { $z = $c.FindExistingPath("DL\sharePointFundation-2013\updates\wsssetup_15-0-4709-1000_x64.zip") }
                        if (-not $z) { $z = $c.FindExistingPath("DL\wsssetup_15-0-4709-1000_x64.zip") }
                        $z
                    }
                    if ($zipPathLp) {
                        if (-not (Test-Path -LiteralPath $lpUpdatesDir)) { New-Item -ItemType Directory -Path $lpUpdatesDir -Force | Out-Null }
                        $zipLp = [System.IO.Compression.ZipFile]::OpenRead($zipPathLp)
                        try {
                            $entryLp = $zipLp.Entries | Where-Object { $_.Name -ieq $setupDllName } | Select-Object -First 1
                            if ($entryLp) {
                                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entryLp, (Join-Path $lpUpdatesDir $setupDllName), $true)
                                $setupDllSource = Join-Path $lpUpdatesDir $setupDllName
                            }
                        } finally {
                            $zipLp.Dispose()
                        }
                    }
                }
                if ($setupDllSource -and (Test-Path -LiteralPath $lpDest)) {
                    if (-not (Test-Path -LiteralPath $lpUpdatesDir)) { New-Item -ItemType Directory -Path $lpUpdatesDir -Force | Out-Null }
                    if ($setupDllSource -ine (Join-Path $lpUpdatesDir $setupDllName)) {
                        Copy-Item -LiteralPath $setupDllSource -Destination (Join-Path $lpUpdatesDir $setupDllName) -Force -ErrorAction SilentlyContinue
                    }
                    Copy-Item -LiteralPath $setupDllSource -Destination (Join-Path $lpDest $setupDllName) -Force -ErrorAction SilentlyContinue
                }
                $c.SetSubProgress(100, "LP SP1 Mark 2 ($lpCult) [OK]")
                $c.InvalidateDiskCache()
                $stNow = $c.GetPrepStepState($StepKey)
                if (-not $stNow -or $stNow.Status -ne "ok") {
                    throw "Failed to extract Language Pack SP1 Mark 2 ($lpCult)."
                }
                $c.AppendLog("  -> [OK] Language Pack SP1 Mark 2 ($lpCult) unpacked.", "Success")
                return $true
            }
            "prep-lp-*" {
                $lpCult = ($StepKey -replace '^prep-lp-', '').ToLower()
                $lpDlCult = if (Get-Command Format-SPDlCultureFolderName -ErrorAction SilentlyContinue) { Format-SPDlCultureFolderName -Culture $lpCult } else { $lpCult -replace '-', '_' }
                if ($c.SpEdition -eq "SPF2010") {
                    $lpDest2010 = Join-Path $writeUnpackedDir "spf2010_lpk_sp2_x64_$lpCult"
                    if (-not ($c.FindExistingPath("InstallersUnpacked\spf2010_lpk_sp2_x64_$lpCult\setup.exe"))) {
                        $srcFile = $c.FindExistingPath("DL\sharePointFundation-2010\$lpDlCult\SharePointLanguagePack_SP2_$lpCult.exe")
                        if (-not $srcFile) { $srcFile = $c.FindExistingPath("DL\SharePointLanguagePack_SP2_$lpCult.exe") }
                        if (-not $srcFile) { throw "Missing SharePointLanguagePack_SP2_$lpCult.exe in DL!" }
                        if (-not (Test-Path -LiteralPath $lpDest2010)) { New-Item -ItemType Directory -Path $lpDest2010 -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking SharePoint Foundation 2010 LP ($lpCult)...", "Info")
                        & $invokePrepNativeExtract $srcFile "/extract:`"$lpDest2010`" /quiet" $lpDest2010 "SPF 2010 LP ($lpCult)" 1.25
                    }
                } elseif ($c.SpEdition -eq "SPS2010") {
                    $lpDest2010S = Join-Path $writeUnpackedDir "sps2010_lpk_sp2_x64_$lpCult"
                    if (-not ($c.FindExistingPath("InstallersUnpacked\sps2010_lpk_sp2_x64_$lpCult\setup.exe"))) {
                        $srcFile = $c.FindExistingPath("DL\sharePointServer-2010\$lpDlCult\ServerLanguagePack_SP2_$lpCult.exe")
                        if (-not $srcFile) { $srcFile = $c.FindExistingPath("DL\ServerLanguagePack_SP2_$lpCult.exe") }
                        if (-not $srcFile) { throw "Missing ServerLanguagePack_SP2_$lpCult.exe in DL!" }
                        if (-not (Test-Path -LiteralPath $lpDest2010S)) { New-Item -ItemType Directory -Path $lpDest2010S -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking SharePoint Server 2010 LP ($lpCult)...", "Info")
                        & $invokePrepNativeExtract $srcFile "/extract:`"$lpDest2010S`" /quiet" $lpDest2010S "SPS 2010 LP ($lpCult)" 1.25
                    }
                } elseif ($c.SpEdition -in @("SPS2016", "SPS2019", "SPSSE")) {
                    $lpFolder16 = switch ($c.SpEdition) {
                        "SPS2016" { "sps2016_lpk_x64_$lpCult" }
                        "SPS2019" { "sps2019_lpk_x64_$lpCult" }
                        "SPSSE"   { "spsse_lpk_x64_$lpCult" }
                    }
                    $lpDest16 = Join-Path $writeUnpackedDir $lpFolder16
                    if (-not ($c.FindExistingPath("InstallersUnpacked\$lpFolder16\setup.exe"))) {
                        $srcLp16 = $null
                        $candList16 = switch ($c.SpEdition) {
                            "SPS2016" { @(
                                "DL\$edSub\$lpDlCult\serverlanguagepack2016_$lpCult.exe",
                                "DL\sharePointServer-2016\$lpDlCult\serverlanguagepack2016_$lpCult.exe",
                                "DL\$edSub\$lpDlCult\SP2016_LangPack_$lpCult.exe",
                                "DL\$edSub\$lpDlCult\serverlanguagepack2016_$lpCult.img",
                                "DL\serverlanguagepack2016_$lpCult.exe"
                            ) }
                            "SPS2019" { @(
                                "DL\$edSub\$lpDlCult\serverlanguagepack2019_$lpCult.exe",
                                "DL\sharePointServer-2019\$lpDlCult\serverlanguagepack2019_$lpCult.exe",
                                "DL\$edSub\$lpDlCult\SP2019_LangPack_$lpCult.exe",
                                "DL\$edSub\$lpDlCult\serverlanguagepack2019_$lpCult.img",
                                "DL\serverlanguagepack2019_$lpCult.exe"
                            ) }
                            "SPSSE" { @(
                                "DL\$edSub\$lpDlCult\serverlanguagepackSE_$lpCult.iso",
                                "DL\sharePointServer-SE\$lpDlCult\serverlanguagepackSE_$lpCult.iso",
                                "DL\$edSub\$lpDlCult\serverlanguagepackSE_$lpCult.img",
                                "DL\$edSub\$lpDlCult\serverlanguagepackSE_$lpCult.exe",
                                "DL\serverlanguagepackSE_$lpCult.iso"
                            ) }
                        }
                        foreach ($cand16 in $candList16) {
                            $srcLp16 = $c.FindExistingPath($cand16)
                            if ($srcLp16) { break }
                        }
                        if (-not $srcLp16 -and $c.GridFiles) {
                            foreach ($r in $c.GridFiles.Rows) {
                                $it = $r.Tag
                                if ($it -and $it.category -eq "sharepoint_language_packs" -and (@($it.cultureCodes | ForEach-Object { ([string]$_).ToLower() }) -contains $lpCult)) {
                                    $cand = $c.ResolveItemDestinationPath($it)
                                    if (Test-Path -LiteralPath $cand) { $srcLp16 = $cand; break }
                                }
                            }
                        }
                        if (-not $srcLp16) { throw "Missing $($c.SpEdition) Language Pack ($lpCult) in DL!" }
                        if (-not (Test-Path -LiteralPath $lpDest16)) { New-Item -ItemType Directory -Path $lpDest16 -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking $($c.SpEdition) Language Pack ($lpCult) to $lpDest16...", "Info")
                        if ($srcLp16 -match '\.(iso|img)$') {
                            $null = $c.Run7zWithProgress($active7z, "x", $srcLp16, $lpDest16, "", "$($c.SpEdition) LP ($lpCult)")
                        } else {
                            & $invokePrepNativeExtract $srcLp16 "/extract:`"$lpDest16`" /quiet" $lpDest16 "$($c.SpEdition) LP ($lpCult)" 1.25
                        }
                    }
                } else {
                    $lpFolder = if ($c.SpEdition -eq "SPS2013") { "svr_lpk_sp1_x64_$lpCult" } else { "spf_lpk_sp1_x64_$lpCult" }
                    $lpDest = Join-Path $writeUnpackedDir $lpFolder
                    if (-not ($c.FindExistingPath("InstallersUnpacked\$lpFolder\setup.exe"))) {
                        $lpImg = $null
                        $imgCandList = if ($c.SpEdition -eq "SPS2013") {
                            @(
                                "DL\$edSub\$lpDlCult\svr_lpk_sp1_x64_$lpCult.img",
                                "DL\sharePointServer-2013\$lpDlCult\svr_lpk_sp1_x64_$lpCult.img",
                                "DL\svr_lpk_sp1_x64_$lpCult.img"
                            )
                        } else {
                            @(
                                "DL\$edSub\$lpDlCult\spf_lpk_sp1_x64_$lpCult.img",
                                "DL\sharePointFundation-2013\$lpDlCult\spf_lpk_sp1_x64_$lpCult.img",
                                "DL\spf_lpk_sp1_x64_$lpCult.img"
                            )
                        }
                        foreach ($imgCand in $imgCandList) {
                            $lpImg = $c.FindExistingPath($imgCand)
                            if ($lpImg) { break }
                        }
                        if (-not $lpImg -and $c.GridFiles) {
                            foreach ($r in $c.GridFiles.Rows) {
                                $it = $r.Tag
                                if ($it -and $it.category -eq "sharepoint_language_packs" -and $it.downloadFileName -match "\.img$" -and (@($it.cultureCodes | ForEach-Object { ([string]$_).ToLower() }) -contains $lpCult)) {
                                    $cand = $c.ResolveItemDestinationPath($it)
                                    if (Test-Path -LiteralPath $cand) { $lpImg = $cand; break }
                                }
                            }
                        }
                        if (-not $lpImg) { throw "Missing Language Pack image ($lpCult) in DL!" }
                        if (-not (Test-Path -LiteralPath $lpDest)) { New-Item -ItemType Directory -Path $lpDest -Force | Out-Null }
                        $c.AppendLog("  -> Unpacking Language Pack ($lpCult) to $lpDest...", "Info")
                        $null = $c.Run7zWithProgress($active7z, "x", $lpImg, $lpDest, "", "$($c.SpEdition) LP ($lpCult)")
                    }
                    # Always inject KB3087184 wsssetup.dll / svrsetup.dll (15.0.4709.1000) into unpacked SP2013 LP (especially LIPs without KB2880555)
                    $lpSetupDllName = if ($c.SpEdition -eq "SPS2013") { "svrsetup.dll" } else { "wsssetup.dll" }
                    $lpSetupDllSrc = $c.FindExistingPath("$spFolderName\$cultFolder\updates\$lpSetupDllName")
                    if (-not $lpSetupDllSrc) { $lpSetupDllSrc = $c.FindExistingPath("$spFolderName\en-US\updates\$lpSetupDllName") }
                    if ($lpSetupDllSrc -and (Test-Path -LiteralPath $lpDest)) {
                        $lpUpdSub = Join-Path $lpDest "updates"
                        if (-not (Test-Path -LiteralPath $lpUpdSub)) { New-Item -ItemType Directory -Path $lpUpdSub -Force -ErrorAction SilentlyContinue | Out-Null }
                        Copy-Item -LiteralPath $lpSetupDllSrc -Destination (Join-Path $lpUpdSub $lpSetupDllName) -Force -ErrorAction SilentlyContinue
                        Copy-Item -LiteralPath $lpSetupDllSrc -Destination (Join-Path $lpDest $lpSetupDllName) -Force -ErrorAction SilentlyContinue
                    }
                }
                $c.SetSubProgress(100, "Language Pack ($lpCult) [OK]")
                $c.InvalidateDiskCache()
                $stNow = $c.GetPrepStepState($StepKey)
                if (-not $stNow -or $stNow.Status -ne "ok") {
                    throw "Failed to unpack Language Pack ($lpCult)."
                }
                $c.AppendLog("  -> [OK] Language Pack ($lpCult) unpacked.", "Success")
                return $true
            }
            "prep-proofing-cabs" {
                $cabDest = Join-Path $writeUnpackedDir "KB2920730_cabs"
                if (-not (Test-Path -LiteralPath $cabDest)) { New-Item -ItemType Directory -Path $cabDest -Force | Out-Null }
                $selLangs = @($c.SelectedSpLanguages.Keys | Where-Object { $_ -ine $baseCult } | Sort-Object)
                $proofCults = if (Get-Command Get-SPRequiredProofingCultures -ErrorAction SilentlyContinue) {
                    @(Get-SPRequiredProofingCultures -BaseLanguage $baseCult -SelectedLanguages $selLangs -EditionCode $c.SpEdition)
                } else {
                    @("en-us")
                }
                for ($pci = 0; $pci -lt $proofCults.Count; $pci++) {
                    $pcLow = $proofCults[$pci].ToLower()
                    $targetMsp = $c.FindExistingPath("InstallersUnpacked\KB2920730_cabs\svrproof-$pcLow.msp")
                    if (-not $targetMsp) {
                        $cabFile = $c.ResolveProofingCabPath($pcLow)
                        if ($cabFile) {
                            $c.AppendLog("  -> Unpacking Proofing Tools CAB ($($pci + 1)/$($proofCults.Count): $pcLow)...", "Info")
                            $basePrf = ($pci * 100.0) / [math]::Max(1, $proofCults.Count)
                            $maxPrf  = (($pci + 1) * 100.0) / [math]::Max(1, $proofCults.Count)
                            $null = $c.Run7zWithProgress($active7z, "e", $cabFile, $cabDest, "", "Proofing CAB ($($pci + 1)/$($proofCults.Count): $pcLow)", $basePrf, $maxPrf)
                        }
                    }
                }
                $c.SetSubProgress(100, "Proofing Tools CABs [OK]")
                $c.InvalidateDiskCache()
                $stNow = $c.GetPrepStepState($StepKey)
                if (-not $stNow -or $stNow.Status -ne "ok") {
                    throw "Failed to unpack Office Proofing Tools 2013 CABs (KB2920730)."
                }
                $c.AppendLog("  -> [OK] Office Proofing Tools 2013 CABs unpacked.", "Success")
                return $true
            }
            default {
                return $true
            }
        }
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "RefreshStepsGrid" -Value {
        if (-not $this.GridSteps) { return }
        $this.IsStepsGridDirty = $false
        $this.InvalidateSelectionCache()

        $effMode = if ($this.RbComplete -and $this.RbComplete.Checked) {
            "1"
        } elseif ($this.RbStandalone -and $this.RbStandalone.Checked) {
            "2"
        } elseif ($this.RbSingleServer -and $this.RbSingleServer.Checked) {
            "3"
        } elseif ($this.CurrentModeNumber -in @("1", "2", "3")) {
            $this.CurrentModeNumber
        } else {
            "1"
        }

        $effOs = if ($this.DetectedOsCode -in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")) {
            $this.DetectedOsCode
        } elseif ($this.RbOs2012 -and $this.RbOs2012.Checked) {
            "WS2012R2"
        } elseif ($this.RbOs2016 -and $this.RbOs2016.Checked) {
            "WS2016"
        } elseif ($this.RbOs2019 -and $this.RbOs2019.Checked) {
            "WS2019"
        } elseif ($this.RbOs2022 -and $this.RbOs2022.Checked) {
            "WS2022"
        } elseif ($this.RbOs2025 -and $this.RbOs2025.Checked) {
            "WS2025"
        } elseif ($this.RbOsWin7 -and $this.RbOsWin7.Checked) {
            "WIN7SP1"
        } elseif ($this.RbOsWin81 -and $this.RbOsWin81.Checked) {
            "WIN81"
        } elseif ($this.RbOsWin10 -and $this.RbOsWin10.Checked) {
            "WIN10"
        } elseif ($this.RbOsWin11 -and $this.RbOsWin11.Checked) {
            "WIN11"
        } else {
            "WS2012R2"
        }

        $baseLang = if ($this.BaseSpLanguage) { $this.BaseSpLanguage } else { "en-US" }
        $selLangs = @($this.SelectedSpLanguages.Keys | Where-Object { $_ -ine $baseLang } | Sort-Object)

        $baseSteps = if (Get-Command Get-SPInstallationSteps -ErrorAction SilentlyContinue) {
            @(Get-SPInstallationSteps -ModeNumber $effMode -OsCode $effOs -SelectedLanguages $selLangs -BaseLanguage $baseLang -UiCulture $this.CurrentLanguage -EditionCode $this.SpEdition -ConfigDir $this.ConfigDir)
        } else {
            @($this.StepsList)
        }
        $this.BaseStepsList = $baseSteps
        if ($this.BaseStepIdSet) { $this.BaseStepIdSet.Clear() }

        # Pre-populate status map for all base steps before resolving dynamic restart chains
        foreach ($bs in $baseSteps) {
            $sKey = [string]$bs.Key
            if ($this.BaseStepIdSet) {
                if ($bs.Id) { $null = $this.BaseStepIdSet.Add([string]$bs.Id) }
                if ($sKey)  { $null = $this.BaseStepIdSet.Add($sKey) }
            }

            if ($sKey -like "prep-*") {
                $existingSt = if ($this.StepStatusMap.ContainsKey($sKey)) { [string]$this.StepStatusMap[$sKey].Status } else { "" }
                if ($existingSt -notin @("running", "active", "IN PROGRESS", "failure", "FAIL")) {
                    $prepSt = $this.GetPrepStepState($sKey)
                    if ($prepSt) {
                        $this.StepStatusMap[$sKey] = @{
                            Status = [string]$prepSt.Status
                            Reason = [string]$prepSt.Reason
                        }
                    }
                }
            } elseif (-not $this.StepStatusMap.ContainsKey($sKey) -and (Get-Command Get-ProgressStepState -ErrorAction SilentlyContinue)) {
                try {
                    $sysSt = Get-ProgressStepState -StepKey $sKey
                    if ($sysSt) {
                        $this.StepStatusMap[$sKey] = @{
                            Status = [string]$sysSt.Status
                            Reason = [string]$sysSt.Reason
                        }
                    }
                } catch { $null = $_ }
            }
        }

        # Resolve Restart chains ("DETECT AFTER INSTALL", "FORCE SKIP until NEXT", "FORCE RESTART")
        # and dynamically insert Restart rows right after active FORCE RESTART steps
        $dynSteps = if (Get-Command Resolve-SPRestartChainAndRows -ErrorAction SilentlyContinue) {
            @(Resolve-SPRestartChainAndRows -BaseSteps $baseSteps -CheckMap $this.StepCheckOverrides -StatusMap $this.StepStatusMap -RestartOverrides $this.StepRestartOverrides -UiCulture $this.CurrentLanguage)
        } else {
            $baseSteps
        }

        $this.StepsList = $dynSteps
        if (Get-Variable -Name "AllSteps" -Scope Script -ErrorAction SilentlyContinue) {
            $script:AllSteps = $dynSteps
        }

        # Populate status map for dynamically generated restart-after-* rows
        foreach ($ds in $dynSteps) {
            if ($ds -and $ds.IsDynamicRestart -and $ds.Key) {
                $dKey = [string]$ds.Key
                if (Get-Command Get-ProgressStepState -ErrorAction SilentlyContinue) {
                    try {
                        $dynSt = Get-ProgressStepState -StepKey $dKey
                        if ($dynSt) {
                            $this.StepStatusMap[$dKey] = @{
                                Status = [string]$dynSt.Status
                                Reason = [string]$dynSt.Reason
                            }
                        }
                    } catch { $null = $_ }
                }
            }
        }

        $this.IsUpdatingStepChecks = $true
        $this.GridSteps.SuspendLayout()
        try {
            # Fast in-place update when row count & step keys match existing GridSteps (avoids Rows.Clear flicker & scroll jump on checkbox toggle!)
            $canUpdateInPlace = ($this.GridSteps.Rows.Count -eq $dynSteps.Count -and $dynSteps.Count -gt 0)
            if ($canUpdateInPlace) {
                for ($ci = 0; $ci -lt $dynSteps.Count; $ci++) {
                    $exTag = $this.GridSteps.Rows[$ci].Tag
                    if (-not $exTag -or ([string]$exTag.Key -ne [string]$dynSteps[$ci].Key)) {
                        $canUpdateInPlace = $false
                        break
                    }
                }
            }

            if ($canUpdateInPlace) {
                for ($ci = 0; $ci -lt $dynSteps.Count; $ci++) {
                    $s = $dynSteps[$ci]
                    $sKey = [string]$s.Key
                    $row = $this.GridSteps.Rows[$ci]
                    $isChk = if ($s.IsDynamicRestart) {
                        $true
                    } elseif ($this.StepCheckOverrides.ContainsKey($sKey)) {
                        [bool]$this.StepCheckOverrides[$sKey]
                    } else {
                        $true
                    }
                    $catVal = if ($s.Category) { [string]$s.Category } else { "other" }
                    $catFull = if ($this.CurrentStrings -and $this.CurrentStrings.Categories -and $this.CurrentStrings.Categories.PSObject.Properties[$catVal]) {
                        [string]$this.CurrentStrings.Categories.$catVal
                    } elseif ($s.Phase) {
                        [string]$s.Phase
                    } else {
                        $catVal
                    }
                    if ($s.Phase -and ([string]$s.Phase -ine $catFull) -and ([string]$s.Phase -ine $catVal)) {
                        $catFull = "$catFull ($([string]$s.Phase))"
                    }
                    if ($s -is [System.Collections.IDictionary]) {
                        $s["CategoryFullName"] = $catFull
                    } else {
                        $s | Add-Member -MemberType NoteProperty -Name "CategoryFullName" -Value $catFull -Force
                    }
                    $row.Tag = $s
                    if ([bool]$row.Cells[0].Value -ne $isChk) {
                        $row.Cells[0].Value = $isChk
                    }
                    if ($this.StepRowIndex) {
                        if ($sKey) { $this.StepRowIndex[$sKey] = $row }
                        if ($s.Id) { $this.StepRowIndex[[string]$s.Id] = $row }
                    }
                    $this.ApplyStepRowVisualState($row)
                }
            } else {
                if ($this.StepRowIndex) { $this.StepRowIndex.Clear() }
                $this.GridSteps.Rows.Clear()
                $idx = 0
                foreach ($s in $dynSteps) {
                    $idx++
                    $sKey = [string]$s.Key
                    $isChk = if ($s.IsDynamicRestart) {
                        $true
                    } elseif ($this.StepCheckOverrides.ContainsKey($sKey)) {
                        [bool]$this.StepCheckOverrides[$sKey]
                    } else {
                        $true
                    }

                    $catVal = if ($s.Category) { [string]$s.Category } else { "other" }
                    $cultVal = if ($s.Culture) { [string]$s.Culture } else { "" }
                    $catFull = if ($this.CurrentStrings -and $this.CurrentStrings.Categories -and $this.CurrentStrings.Categories.PSObject.Properties[$catVal]) {
                        [string]$this.CurrentStrings.Categories.$catVal
                    } elseif ($s.Phase) {
                        [string]$s.Phase
                    } else {
                        $catVal
                    }
                    if ($s.Phase -and ([string]$s.Phase -ine $catFull) -and ([string]$s.Phase -ine $catVal)) {
                        $catFull = "$catFull ($([string]$s.Phase))"
                    }
                    $catBadge = if (Get-Command Get-SPCatalogCategoryBadge -ErrorAction SilentlyContinue) {
                        Get-SPCatalogCategoryBadge -Category $catVal -Culture $cultVal -FullCategoryName $catFull
                    } else {
                        @{ Code = $catVal; FullName = $catFull }
                    }
                    $verText = if ($s.Version) { [string]$s.Version } else { "-" }
                    $rstInit = if ($s.IsDynamicRestart) { "[RESTART]" } elseif ($s.EffectiveRestart) { [string]$s.EffectiveRestart } else { "DETECT AFTER INSTALL" }

                    $rIdx = $this.GridSteps.Rows.Add($isChk, "$idx", [string]$s.Name, [string]$catBadge.Code, $verText, "UNPREPARED", $rstInit)
                    $row = $this.GridSteps.Rows[$rIdx]
                    $row.Tag = $s
                    if ($this.StepRowIndex) {
                        if ($sKey) { $this.StepRowIndex[$sKey] = $row }
                        if ($s.Id) { $this.StepRowIndex[[string]$s.Id] = $row }
                    }
                    if ($s.IsDynamicRestart) {
                        $row.Cells[0].ReadOnly = $true
                        $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(254, 242, 242)
                    }
                    if ($s -is [System.Collections.IDictionary]) {
                        $s["CategoryFullName"] = [string]$catBadge.FullName
                    } else {
                        $s | Add-Member -MemberType NoteProperty -Name "CategoryFullName" -Value ([string]$catBadge.FullName) -Force
                    }
                    $row.Cells["Category"].ToolTipText = [string]$catBadge.FullName
                    $this.ApplyStepRowVisualState($row)
                }
            }
        }
        finally {
            $this.GridSteps.ResumeLayout($false)
            $this.GridSteps.Invalidate()
            $this.IsUpdatingStepChecks = $false
        }
        $this.RefreshInstallReadiness()
        $this.RefreshOverallProgress($false)
    }

    $controller | Add-Member -MemberType ScriptMethod -Name "UpdateStepVisual" -Value {
        param([string]$StepKey, [string]$Status, [string]$Reason = "", [bool]$SkipReadiness = $false)
        if ([string]::IsNullOrWhiteSpace($StepKey)) { return }
        $this.StepStatusMap[$StepKey] = @{
            Status = $Status
            Reason = $Reason
        }
        if ($Status -in @("running", "active", "IN PROGRESS")) {
            $this.ActiveStepKey = $StepKey
            $this.CurrentSubProgressPct = 0.0
        } elseif ($this.ActiveStepKey -eq $StepKey -and $Status -in @("ok", "applied_by_system", "skipped", "APPLIED", "APPLIED BY SYSTEM")) {
            $this.CurrentSubProgressPct = 100.0
            $this.ActiveStepKey = ""
        } elseif ($this.ActiveStepKey -eq $StepKey -and $Status -in @("failure", "FAIL")) {
            $this.ActiveStepKey = ""
        }
        if ($this.GridSteps -and $this.GridSteps.Rows.Count -gt 0) {
            $targetRow = $null
            if ($this.StepRowIndex -and $this.StepRowIndex.ContainsKey($StepKey)) {
                $candRow = $this.StepRowIndex[$StepKey]
                if ($candRow -and $candRow.DataGridView) {
                    $targetRow = $candRow
                }
            }
            if (-not $targetRow) {
                foreach ($row in $this.GridSteps.Rows) {
                    $sObj = $row.Tag
                    if ($sObj -and ($sObj.Key -eq $StepKey -or $sObj.Id -eq $StepKey)) {
                        $targetRow = $row
                        break
                    }
                }
            }
            if ($targetRow) {
                $sObj = $targetRow.Tag
                if ($sObj) {
                    if ($sObj.Id)  { $this.StepStatusMap[[string]$sObj.Id]  = $this.StepStatusMap[$StepKey] }
                    if ($sObj.Key) { $this.StepStatusMap[[string]$sObj.Key] = $this.StepStatusMap[$StepKey] }
                }
                $this.ApplyStepRowVisualState($targetRow)
                if ($Status -in @("running", "active")) {
                    try {
                        $this.GridSteps.ClearSelection()
                        $targetRow.Selected = $true
                        if ($targetRow.Index -ge 0 -and $targetRow.Index -lt $this.GridSteps.Rows.Count) {
                            $this.GridSteps.FirstDisplayedScrollingRowIndex = [math]::Max(0, $targetRow.Index - 2)
                        }
                    } catch { $null = $_ }
                }
            }
            if (-not $this.IsBatchUpdatingSteps) {
                $this.GridSteps.Invalidate()
            }
        }
        if (-not $this.IsBatchUpdatingSteps) {
            $this.RefreshOverallProgress($false)
        }
        if (-not ($SkipReadiness -or $this.IsBatchUpdatingSteps)) {
            if ($Status -eq "ok" -and (-not $this.IsRunning)) {
                $this.RefreshInstallReadiness()
            }
            $this.DoEvents()
        }
    }

}

function Initialize-SPGuiTabInstallEvents {
    # Tab 4: AutoLogon Controls & Installation Pipeline Control Buttons
    $chkAutoLogon.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingAutoLogon) {
            if (-not $c.ChkAutoLogon.Checked) {
                $c.ClearAutoLogonPassword($false)
                $c.UpdateAutoLogonStatusLabel()
            } else {
                if ($c.TxtAutoLogonPass -and [string]::IsNullOrEmpty($c.TxtAutoLogonPass.Text)) {
                    $accRaw = [string]$c.CurrentAccount
                    $currDom = if ($accRaw -match '^([^\\]+)\\(.+)$') { $matches[1] } else { $env:COMPUTERNAME }
                    $currUsr = if ($accRaw -match '^([^\\]+)\\(.+)$') { $matches[2] } else { $accRaw }
                    if ([string]::IsNullOrWhiteSpace($currDom) -or $currDom -eq ".") { $currDom = $env:COMPUTERNAME }
                    $planAlChk = $c.GetPlannedAdDomainInfo()
                    if ($planAlChk -and -not [string]::IsNullOrEmpty($planAlChk.DefaultPassword)) {
                        $cand = [string]$planAlChk.DefaultPassword
                        if ($c.TestAccountCredential($currDom, $currUsr, $cand)) {
                            $c.IsUpdatingAutoLogon = $true
                            try {
                                $c.TxtAutoLogonPass.Text = $cand
                                $c.AutoLogonPassUpdatedUtc = [datetime]::UtcNow.ToString("o")
                            } finally {
                                $c.IsUpdatingAutoLogon = $false
                            }
                        }
                    }
                }
                $c.SyncAutoLogonRegistry()
            }
        }
    })

    $autoLogonDebounceTimer = New-Object System.Windows.Forms.Timer
    $autoLogonDebounceTimer.Interval = 500
    $autoLogonDebounceTimer.Add_Tick({
        param($tmr, $e)
        $tmr.Stop()
        $c = Get-Variable -Name ActiveGUIController -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($c -and -not $c.IsUpdatingAutoLogon) {
            $c.SyncAutoLogonRegistry()
        }
    })
    $controller | Add-Member -MemberType NoteProperty -Name "AutoLogonDebounceTimer" -Value $autoLogonDebounceTimer -Force
    $controller | Add-Member -MemberType NoteProperty -Name "PendingCloseAfterAbort" -Value $false -Force

    $txtAutoLogonPass.Add_TextChanged({
        $c = $script:ActiveGUIController
        if ($c -and -not $c.IsUpdatingAutoLogon) {
            if ($c.TxtAutoLogonPass -and -not [string]::IsNullOrEmpty($c.TxtAutoLogonPass.Text)) {
                $c.AutoLogonPassUpdatedUtc = [datetime]::UtcNow.ToString("o")
            } else {
                $c.AutoLogonPassUpdatedUtc = ""
            }
            if ($c.AutoLogonDebounceTimer) {
                $c.AutoLogonDebounceTimer.Stop()
                $c.AutoLogonDebounceTimer.Start()
            } else {
                $c.SyncAutoLogonRegistry()
            }
        }
    })

    $chkShowAutoPass.Add_CheckedChanged({
        $c = $script:ActiveGUIController
        if ($c -and $c.TxtAutoLogonPass) {
            $c.TxtAutoLogonPass.UseSystemPasswordChar = (-not $c.ChkShowAutoPass.Checked)
        }
    })

    $autoLogonExpiryTimer = New-Object System.Windows.Forms.Timer
    $autoLogonExpiryTimer.Interval = 30000
    $autoLogonExpiryTimer.Add_Tick({
        $c = Get-Variable -Name ActiveGUIController -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($c -and -not $c.IsUpdatingAutoLogon) {
            [void]$c.CheckAutoLogonPasswordExpiration()
        }
    })
    $autoLogonExpiryTimer.Start()
    $controller.AutoLogonExpiryTimer = $autoLogonExpiryTimer

    $langSyncTimer = New-Object System.Windows.Forms.Timer
    $langSyncTimer.Interval = 180
    $langSyncTimer.Add_Tick({
        $c = Get-Variable -Name ActiveGUIController -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($c) {
            $c.FlushPendingLanguageSync($false)
        }
    })
    $controller.LangSyncTimer = $langSyncTimer


    $btnRetry.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.InvalidateDiskCache()
            $c.UserActionRequested = "Retry"
            $c.RetryButton.Visible = $false
            $c.SkipButton.Visible = $false
        }
    })

    $btnSkip.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.UserActionRequested = "Skip"
            $c.RetryButton.Visible = $false
            $c.SkipButton.Visible = $false
        }
    })

    $btnCancelReboot.Add_Click({
        $c = $script:ActiveGUIController
        if ($c) {
            $c.CancelAutoRebootRequested = $true
            $c.UserActionRequested = "CancelReboot"
            $c.CancelRebootButton.Visible = $false
        }
    })

    $btnRebootNow.Add_Click({
        $c = $script:ActiveGUIController
        $t = if ($c) { $c.CurrentStrings } else { $null }
        $hasLocalCopy = [bool]($c -and $c.LocalWorkRoot -and (Test-Path -LiteralPath (Join-Path $c.LocalWorkRoot "install-sp.ps1") -ErrorAction SilentlyContinue))
        $isNet = [bool](-not $hasLocalCopy -and ($script:IsNetworkSource -or ($c -and $c.ParentDir -like "\\*")))
        $msg = if ($isNet) {
            if ($t -and $t.ConfirmRebootNetShareMsg) { $t.ConfirmRebootNetShareMsg } else { "Restart the server now? Because the installer is running from a network share, you must manually run the installer again after the system restarts." }
        } else {
            if ($t -and $t.ConfirmRebootMsg) { $t.ConfirmRebootMsg } else { "Restart the server now? The installer has registered automatic resumption after logon." }
        }
        $ttl = if ($t -and $t.ConfirmRebootTitle) { $t.ConfirmRebootTitle } else { "Confirm Restart" }
        $res = if ($c) {
            $c.ShowMessage($msg, $ttl, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
        } else {
            [System.Windows.Forms.MessageBox]::Show($msg, $ttl, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
        }
        if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
            if ($c) {
                $c.SaveModeStateQuiet()
                $c.SaveStepChecksState()
                $c.SyncAutoLogonRegistry()
                $c.RegisterAutoResume($c.CurrentAccount, $false) | Out-Null
                $pendFlag = Join-Path $c.StateDir "pending_reboot.flag"
                if (Test-Path -LiteralPath $pendFlag -ErrorAction SilentlyContinue) {
                    Remove-Item -LiteralPath $pendFlag -Force -ErrorAction SilentlyContinue
                }
                if ($c.ArmOneShotWinlogonAutoLogon($false)) {
                    $c.KeepArmedAutoLogonOnClose = $true
                }
            }
            if ($script:InstallMutex) {
                try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
                try { $script:InstallMutex.Dispose() } catch { $null = $_ }
                $script:InstallMutex = $null
            }
            Restart-Computer -Force
        }
    })

    if ($btnUnlockInstallVariant) {
        $btnUnlockInstallVariant.Add_Click({
            $c = $script:ActiveGUIController
            if ($c -and (-not $c.IsRunning) -and $c.PSObject.Methods["EnsureLicenseOverrideAuthorized"]) {
                $null = $c.EnsureLicenseOverrideAuthorized()
            }
        })
    }
    if ($lblInstallMissingInfo) {
        $lblInstallMissingInfo.Add_Click({
            $c = $script:ActiveGUIController
            if ($c -and (-not $c.IsRunning) -and $c.LblInstallMissing -and $c.LblInstallMissing.Tag -eq "UnlockRequired" -and $c.PSObject.Methods["EnsureLicenseOverrideAuthorized"]) {
                $null = $c.EnsureLicenseOverrideAuthorized()
            }
        })
    }

}
