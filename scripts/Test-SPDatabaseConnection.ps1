<#
.SYNOPSIS
    SQL Server connectivity and engine diagnostics dialog (WPF) and non-interactive probe for SharePoint (2010 - Subscription Edition).

.DESCRIPTION
    Tests and validates SQL Server connectivity, 32-bit/64-bit SQL Client aliases (cliconfg.exe),
    engine version and compatibility level (on the model database), MAXDOP, memory settings, TempDB layout,
    and Setup/Farm account server roles (dbcreator, securityadmin). Provides interactive one-click
    SQL Server remediation via WPF GUI or headless execution via -NonInteractive.

.PARAMETER TargetServer
    Target SQL Server host or instance (e.g., "localhost\SHAREPOINT" or "sql01.corp.local").

.PARAMETER AliasName
    Optional SQL Client alias name (e.g., "sql-complete" or "sql-single-server-farm").

.PARAMETER ModeNumber
    SharePoint installation mode: "1" (Complete Farm), "2" (Stand-alone), or "3" (Single-Server Farm).

.PARAMETER SetupAccount
    Windows account executing SharePoint Setup (requires dbcreator and securityadmin).

.PARAMETER FarmAccount
    SharePoint Farm service account (Database Access Account).

.PARAMETER FarmPassword
    Password for the SharePoint Farm service account.

.PARAMETER Language
    UI culture code (e.g., "pl-PL", "en-US").

.PARAMETER NonInteractive
    Runs the diagnostic probe headlessly and returns the result object without opening a WPF window.

.EXAMPLE
    .\scripts\Test-SPDatabaseConnection.ps1 -TargetServer "localhost\SHAREPOINT" -ModeNumber "3"

.NOTES
    File Name: Test-SPDatabaseConnection.ps1
    Requires:  PowerShell 5.1+, .NET Framework 4.8
    Encoding:  UTF-8 with BOM
#>
param(
    [string]$TargetServer = "localhost\SHAREPOINT",
    [string]$AliasName = "",
    [string]$ModeNumber = "1",
    [string]$EditionCode = "SPF2013",
    [string]$SetupAccount = "",
    [string]$FarmAccount = "",
    [string]$FarmPassword = "",
    [Alias("Lang", "UiLanguage")]
    [string]$Language = "",
    [switch]$NonInteractive
)

foreach ($_m in @("SPInstaller.Core.ps1", "SPInstaller.Catalog.ps1", "SPInstaller.SqlDiagnostics.ps1")) {
    $_mPath = Join-Path $PSScriptRoot "modules\$_m"
    if (Test-Path -LiteralPath $_mPath) {
        . $_mPath
    }
}

function Show-SPDatabaseTestDialog {
    [CmdletBinding()]
    param(
        [string]$TargetServer = "localhost\SHAREPOINT",
        [string]$AliasName = "",
        [string]$AliasTarget = "",
        [string]$ModeNumber = "1",
        [string]$EditionCode = "SPF2013",
        [string]$SetupAccount = "",
        [string]$FarmAccount = "",
        [string]$FarmPassword = "",
        [Alias("Lang", "UiLanguage")]
        [string]$Language = "",
        $OwnerForm = $null,
        [switch]$NonInteractive
    )

    if ([string]::IsNullOrWhiteSpace($SetupAccount)) {
        $SetupAccount = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" }
    }

    $parentRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).Path }
    $stateDirDiag = if (Get-Command Resolve-SPStateDirectory -ErrorAction SilentlyContinue) {
        Resolve-SPStateDirectory -ProjectRoot $parentRoot -UserHint $SetupAccount
    } else {
        Join-Path $parentRoot "config\state"
    }
    $resolvedLang = if (Get-Command Resolve-SPUiLanguage -ErrorAction SilentlyContinue) {
        Resolve-SPUiLanguage -ExplicitLanguage $Language -StateDir $stateDirDiag -DefaultCulture "en-US"
    } else {
        Resolve-SPLanguageCulture -Code $(if ($Language) { $Language } else { "en-US" }) -DefaultCulture "en-US"
    }

    if ($NonInteractive -or ($env:__SP_NONINTERACTIVE -eq "1") -or (-not [System.Environment]::UserInteractive)) {
        return Invoke-SPDatabaseDiagnosticProbe `
            -TargetServer $TargetServer `
            -AliasName $AliasName `
            -ModeNumber $ModeNumber `
            -EditionCode $EditionCode `
            -SetupAccount $SetupAccount `
            -FarmAccount $FarmAccount `
            -FarmPassword $FarmPassword `
            -Language $resolvedLang
    }

    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

    $defaultAdminLogin = if ($SetupAccount -match '^([^\\]+)\\') { "$($matches[1])\Administrator" } else { "sa" }
    $script:LastProbeResult = $null
    $script:CurrentDialogLang = $resolvedLang

    [xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="SQL Server Diagnostics"
        Width="960" Height="690" MinWidth="880" MinHeight="630"
        WindowStartupLocation="CenterScreen"
        Background="#F1F5F9" FontFamily="Segoe UI" FontSize="12.5">
    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- HEADER WITH COMPACT PICTOGRAM PILLS AND 49-LANGUAGE SELECTOR -->
        <Border Grid.Row="0" Background="#0F172A" Padding="16,10">
            <DockPanel LastChildFill="True">
                <Button DockPanel.Dock="Right" Name="BtnToggleLang" Content="&#x1F310; pl-PL &#x25BE;" MinWidth="148" Height="26" Padding="10,2"
                        Background="#1E293B" Foreground="#E2E8F0" BorderBrush="#475569" BorderThickness="1"
                        FontWeight="SemiBold" FontSize="11.5" Cursor="Hand" VerticalAlignment="Top" Margin="10,0,0,0"/>
                <StackPanel>
                    <TextBlock Name="TxtHeaderTitle" Text="SQL Server Diagnostics for SharePoint Foundation 2013"
                               Foreground="White" FontSize="15.5" FontWeight="SemiBold"/>
                    <WrapPanel Margin="0,6,0,0">
                        <Border Name="PillMode" Background="#1E293B" BorderBrush="#38BDF8" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,0">
                            <TextBlock Name="TxtPillMode" Text="[M1: FARM]" Foreground="#BAE6FD" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillAlias" Background="#1E293B" BorderBrush="#818CF8" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,0">
                            <TextBlock Name="TxtPillAlias" Text="[ALIAS]" Foreground="#E0E7FF" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillEngine" Background="#1E293B" BorderBrush="#FBBF24" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,0">
                            <TextBlock Name="TxtPillEngine" Text="[SQL: ...]" Foreground="#FEF3C7" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillModel" Background="#1E293B" BorderBrush="#2DD4BF" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,0">
                            <TextBlock Name="TxtPillModel" Text="[MODEL: ...]" Foreground="#CCFBF1" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillMaxDop" Background="#1E293B" BorderBrush="#C084FC" BorderThickness="1" CornerRadius="4" Padding="8,2">
                            <TextBlock Name="TxtPillMaxDop" Text="[MAXDOP: ...]" Foreground="#F3E8FF" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                    </WrapPanel>
                </StackPanel>
            </DockPanel>
        </Border>

        <!-- 4-STEP DIAGNOSTIC PROGRESS BAR -->
        <Border Grid.Row="1" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Margin="14,8,14,6" Padding="10,7">
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <UniformGrid Grid.Row="0" Rows="1" Columns="4" Margin="0,0,0,5">
                    <Border Name="Step1Badge" Background="#E2E8F0" CornerRadius="3" Margin="0,0,5,0" Padding="6,3">
                        <TextBlock Name="Step1Text" Text="1. Network, IP &amp; SQL Alias" HorizontalAlignment="Center" FontWeight="SemiBold" Foreground="#334155" FontSize="11.5"/>
                    </Border>
                    <Border Name="Step2Badge" Background="#E2E8F0" CornerRadius="3" Margin="3,0,3,0" Padding="6,3">
                        <TextBlock Name="Step2Text" Text="2. SQL Version, model=120, MAXDOP" HorizontalAlignment="Center" FontWeight="SemiBold" Foreground="#334155" FontSize="11.5"/>
                    </Border>
                    <Border Name="Step3Badge" Background="#E2E8F0" CornerRadius="3" Margin="3,0,3,0" Padding="6,3">
                        <TextBlock Name="Step3Text" Text="3. SQL Logins &amp; Roles" HorizontalAlignment="Center" FontWeight="SemiBold" Foreground="#334155" FontSize="11.5"/>
                    </Border>
                    <Border Name="Step4Badge" Background="#E2E8F0" CornerRadius="3" Margin="5,0,0,0" Padding="6,3">
                        <TextBlock Name="Step4Text" Text="4. SQL Readiness" HorizontalAlignment="Center" FontWeight="SemiBold" Foreground="#334155" FontSize="11.5"/>
                    </Border>
                </UniformGrid>
                <TextBlock Grid.Row="1" Name="TxtLiveSummary" Text="..."
                           FontWeight="SemiBold" Foreground="#1E40AF" FontSize="12"/>
            </Grid>
        </Border>

        <!-- MAIN RESULTS TABLES -->
        <Grid Grid.Row="2" Margin="14,0,14,6">
            <Grid.RowDefinitions>
                <RowDefinition Height="1.18*"/>
                <RowDefinition Height="0.92*"/>
            </Grid.RowDefinitions>

            <!-- TABLE 1: SQL ENGINE, MODEL=120, MAXDOP, PARALLELISM, MEMORY & NETWORK -->
            <Border Grid.Row="0" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Padding="10,7" Margin="0,0,0,6">
                <DockPanel>
                    <TextBlock DockPanel.Dock="Top" Name="TxtSection1Title" Text="1. SQL Server Parameters"
                               FontWeight="SemiBold" Foreground="#0F172A" Margin="0,0,0,5"/>
                    <DataGrid Name="GridEngine" AutoGenerateColumns="False" IsReadOnly="True"
                              HeadersVisibility="Column" GridLinesVisibility="Horizontal"
                              HorizontalGridLinesBrush="#E2E8F0" Background="White" BorderThickness="0"
                              RowHeight="27" CanUserAddRows="False" SelectionMode="Single">
                        <DataGrid.Columns>
                            <DataGridTemplateColumn Header="Cat." Width="82">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <Border Background="{Binding BadgeBg}" CornerRadius="3" Padding="5,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                            <TextBlock Text="{Binding Badge}" Foreground="{Binding BadgeFg}" FontSize="10.5" FontWeight="Bold"/>
                                        </Border>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>
                            <DataGridTextColumn Header="Parameter" Binding="{Binding Parameter}" Width="225"/>
                            <DataGridTextColumn Header="Current Value" Binding="{Binding CurrentValue}" Width="*"/>
                            <DataGridTextColumn Header="Required for SharePoint 2013" Binding="{Binding RequiredValue}" Width="225"/>
                            <DataGridTemplateColumn Header="Status" Width="88">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <Border Background="{Binding StatusBg}" CornerRadius="3" Padding="6,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                            <TextBlock Text="{Binding StatusBadge}" Foreground="{Binding StatusFg}" FontSize="10.5" FontWeight="Bold"/>
                                        </Border>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>
                        </DataGrid.Columns>
                    </DataGrid>
                </DockPanel>
            </Border>

            <!-- TABLE 2: ACCOUNTS EXCLUSIVELY ON SQL SERVER -->
            <Border Grid.Row="1" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Padding="10,7">
                <DockPanel>
                    <TextBlock DockPanel.Dock="Top" Name="TxtSection2Title" Text="2. Accounts &amp; Roles on SQL Server"
                               FontWeight="SemiBold" Foreground="#0F172A" Margin="0,0,0,5"/>
                    <DataGrid Name="GridAccounts" AutoGenerateColumns="False" IsReadOnly="True"
                              HeadersVisibility="Column" GridLinesVisibility="Horizontal"
                              HorizontalGridLinesBrush="#E2E8F0" Background="White" BorderThickness="0"
                              RowHeight="27" CanUserAddRows="False" SelectionMode="Single">
                        <DataGrid.Columns>
                            <DataGridTemplateColumn Header="Cat." Width="82">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <Border Background="{Binding BadgeBg}" CornerRadius="3" Padding="5,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                            <TextBlock Text="{Binding Badge}" Foreground="{Binding BadgeFg}" FontSize="10.5" FontWeight="Bold"/>
                                        </Border>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>
                            <DataGridTextColumn Header="Checked SQL Permission" Binding="{Binding CheckItem}" Width="225"/>
                            <DataGridTextColumn Header="Account" Binding="{Binding Account}" Width="145"/>
                            <DataGridTextColumn Header="State on SQL Server" Binding="{Binding CurrentValue}" Width="*"/>
                            <DataGridTextColumn Header="Required on SQL" Binding="{Binding RequiredValue}" Width="205"/>
                            <DataGridTemplateColumn Header="Status" Width="88">
                                <DataGridTemplateColumn.CellTemplate>
                                    <DataTemplate>
                                        <Border Background="{Binding StatusBg}" CornerRadius="3" Padding="6,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                            <TextBlock Text="{Binding StatusBadge}" Foreground="{Binding StatusFg}" FontSize="10.5" FontWeight="Bold"/>
                                        </Border>
                                    </DataTemplate>
                                </DataGridTemplateColumn.CellTemplate>
                            </DataGridTemplateColumn>
                        </DataGrid.Columns>
                    </DataGrid>
                </DockPanel>
            </Border>
        </Grid>

        <!-- REMEDIATION PANEL: GRANT SETUP ACCOUNT & OPTIMIZE SQL -->
        <Border Grid.Row="3" Name="BorderRemediation" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Margin="14,0,14,8" Padding="12,7">
            <StackPanel>
                <TextBlock Name="TxtRemediationTitle" Text="3. Configure Setup Account &amp; Parameters on SQL Server"
                           FontWeight="SemiBold" Foreground="#0F172A" Margin="0,0,0,5"/>
                <Grid Margin="0,0,0,4">
                    <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="Auto"/>
                        <ColumnDefinition Width="140"/>
                        <ColumnDefinition Width="Auto"/>
                        <ColumnDefinition Width="120"/>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                    </Grid.ColumnDefinitions>
                    <TextBlock Grid.Column="0" Name="LblAdminUser" Text="SQL Admin Login:" VerticalAlignment="Center" Margin="0,0,6,0"/>
                    <TextBox Grid.Column="1" Name="TxtAdminUser" Height="26" VerticalContentAlignment="Center" Padding="4,0"/>
                    <TextBlock Grid.Column="2" Name="LblAdminPass" Text="Password:" VerticalAlignment="Center" Margin="10,0,6,0"/>
                    <PasswordBox Grid.Column="3" Name="PwdAdminPass" Height="26" VerticalContentAlignment="Center" Padding="4,0"/>
                    <StackPanel Grid.Column="4" Orientation="Vertical" Margin="12,0,8,0" VerticalAlignment="Center">
                        <CheckBox Name="ChkGrantSetup" Content="Add setup account (dbcreator + securityadmin)" IsChecked="True" Margin="0,0,0,2"/>
                        <CheckBox Name="ChkOptimizeSql" Content="Set MAXDOP = 1 and model DB = 120 (SQL 2014)" IsChecked="True"/>
                    </StackPanel>
                    <Button Grid.Column="5" Name="BtnApplySql" Content="Apply on SQL" Width="128" Height="32"
                            Background="#D97706" Foreground="White" FontWeight="SemiBold" BorderThickness="0" Cursor="Hand"/>
                </Grid>
                <TextBlock Name="TxtRemediationStatus" Text="" FontSize="11.5" FontWeight="SemiBold" Foreground="#1E40AF"/>
            </StackPanel>
        </Border>

        <!-- BOTTOM BUTTON BAR -->
        <Border Grid.Row="4" Background="White" BorderBrush="#CBD5E1" BorderThickness="0,1,0,0" Padding="14,8">
            <DockPanel>
                <Button Name="BtnRetest" Content="Refresh SQL Test" Width="165" Height="32"
                        Background="#2563EB" Foreground="White" FontWeight="SemiBold" BorderThickness="0" Cursor="Hand" HorizontalAlignment="Left"/>
                <Button Name="BtnClose" Content="Close" Width="130" Height="32"
                        Background="#334155" Foreground="White" FontWeight="SemiBold" BorderThickness="0" Cursor="Hand" HorizontalAlignment="Right"/>
            </DockPanel>
        </Border>
    </Grid>
</Window>
"@

    $reader = New-Object System.Xml.XmlNodeReader($xaml)
    try {
        $win = [Windows.Markup.XamlReader]::Load($reader)
    } finally {
        if ($reader) { $reader.Close() }
    }

    $btnToggleLang        = $win.FindName("BtnToggleLang")
    $txtHeaderTitle       = $win.FindName("TxtHeaderTitle")
    $txtPillMode          = $win.FindName("TxtPillMode")
    $txtPillAlias         = $win.FindName("TxtPillAlias")
    $txtPillEngine        = $win.FindName("TxtPillEngine")
    $txtPillModel         = $win.FindName("TxtPillModel")
    $txtPillMaxDop        = $win.FindName("TxtPillMaxDop")
    $stepBadges           = @($win.FindName("Step1Badge"), $win.FindName("Step2Badge"), $win.FindName("Step3Badge"), $win.FindName("Step4Badge"))
    $stepTexts            = @($win.FindName("Step1Text"),  $win.FindName("Step2Text"),  $win.FindName("Step3Text"),  $win.FindName("Step4Text"))
    $txtLiveSummary       = $win.FindName("TxtLiveSummary")
    $txtSection1Title     = $win.FindName("TxtSection1Title")
    $txtSection2Title     = $win.FindName("TxtSection2Title")
    $gridEngine           = $win.FindName("GridEngine")
    $gridAccounts         = $win.FindName("GridAccounts")
    $borderRemediation    = $win.FindName("BorderRemediation")
    $txtRemediationTitle  = $win.FindName("TxtRemediationTitle")
    $lblAdminUser         = $win.FindName("LblAdminUser")
    $txtAdminUser         = $win.FindName("TxtAdminUser")
    $lblAdminPass         = $win.FindName("LblAdminPass")
    $pwdAdminPass         = $win.FindName("PwdAdminPass")
    $chkGrantSetup        = $win.FindName("ChkGrantSetup")
    $chkOptimizeSql       = $win.FindName("ChkOptimizeSql")
    $btnApplySql          = $win.FindName("BtnApplySql")
    $txtRemediationStatus = $win.FindName("TxtRemediationStatus")
    $btnRetest            = $win.FindName("BtnRetest")
    $btnClose             = $win.FindName("BtnClose")

    # Leave SQL Admin Login blank by default so Integrated Security works immediately without manually clearing the box.
    $txtAdminUser.Text = ""
    $script:IsDiagBusy = $false

    $brushConverter = New-Object System.Windows.Media.BrushConverter
    $getBrush = { param([string]$Hex) return $brushConverter.ConvertFromString($Hex) }

    $langCatalog = Get-SPLanguagesCatalog
    $osUiCult = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" }
    $normOsCult = Resolve-SPLanguageCulture -Code $osUiCult -DefaultCulture "en-US"
    $sortedLangsList = New-Object System.Collections.Generic.List[object]
    $seenCults = @{}
    foreach ($pc in (@($normOsCult, "en-US", "pl-PL") | Select-Object -Unique)) {
        if ($langCatalog.Map.ContainsKey($pc.ToLower())) {
            $loItem = $langCatalog.Map[$pc.ToLower()]
            $sortedLangsList.Add($loItem)
            $seenCults[$loItem.culture.ToLower()] = $true
        }
    }
    foreach ($lo in ($langCatalog.List | Sort-Object nameEn)) {
        if (-not $seenCults.ContainsKey($lo.culture.ToLower())) {
            $sortedLangsList.Add($lo)
            $seenCults[$lo.culture.ToLower()] = $true
        }
    }
    $sortedLangs = $sortedLangsList.ToArray()

    $ctxLangMenu = New-Object System.Windows.Controls.ContextMenu
    foreach ($lo in $sortedLangs) {
        $mi = New-Object System.Windows.Controls.MenuItem
        $mi.Header = "$($lo.nativeName) ($($lo.culture))"
        $mi.Tag = [string]$lo.culture
        $mi.IsCheckable = $true
        $mi.IsChecked = ($lo.culture -ieq $script:CurrentDialogLang)
        $mi.Add_Click({
            param($srcObj, $e)
            if ($script:IsDiagBusy) { return }
            $selCult = [string]$srcObj.Tag
            if (-not [string]::IsNullOrWhiteSpace($selCult)) {
                $script:CurrentDialogLang = $selCult
                if (Get-Command Set-SPConsoleLanguage -ErrorAction SilentlyContinue) {
                    Set-SPConsoleLanguage -Language $selCult | Out-Null
                }
                $txtRemediationStatus.Text = ""
                try {
                    if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                        Save-SPInstallerSettings -StateDir $stateDirDiag -Updates @{ UiLanguage = $selCult }
                    } else {
                        if (-not (Test-Path $stateDirDiag)) { New-Item -ItemType Directory -Path $stateDirDiag -Force | Out-Null }
                        $selCult | Out-File -FilePath (Join-Path $stateDirDiag "install_language.txt") -Encoding UTF8 -Force
                    }
                } catch { $null = $_ }
                & $runProbeUI
            }
        })
        $null = $ctxLangMenu.Items.Add($mi)
    }
    $btnToggleLang.ContextMenu = $ctxLangMenu

    $edInfoDiag = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $EditionCode } else { $null }
    $edTitleDiag = if ($edInfoDiag -and $edInfoDiag.Title) { [string]$edInfoDiag.Title } else { "SharePoint Foundation 2013" }
    $edShortDiag = if ($edInfoDiag -and $edInfoDiag.ShortTitle) { [string]$edInfoDiag.ShortTitle } else { "SharePoint 2013" }
    $diagSqlProf = if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
        try { (Get-SPPipelineExceptionMatrix -EditionCode $EditionCode.ToUpperInvariant() -OsCode "WS2016" -ModeInput $ModeNumber).SqlProfile } catch { $null }
    } else { $null }
    $reqCompatLvl = if ($diagSqlProf -and $diagSqlProf.RequiredModelCompatLevel) {
        [int]$diagSqlProf.RequiredModelCompatLevel
    } else {
        switch ($EditionCode.ToUpperInvariant()) {
            "SPF2010" { 100 }
            "SPS2010" { 100 }
            "SPF2013" { 120 }
            "SPS2013" { 120 }
            "SPS2016" { 130 }
            "SPS2019" { 150 }
            "SPSSE"   { 150 }
            default   { 120 }
        }
    }
    $reqCompatSqlName = switch ($reqCompatLvl) {
        100 { "SQL 2008" }
        110 { "SQL 2012" }
        120 { "SQL 2014" }
        130 { "SQL 2016" }
        140 { "SQL 2017" }
        150 { "SQL 2019" }
        160 { "SQL 2022" }
        default { "SQL 2014" }
    }

    $applyDialogLocalization = {
        $langObj = Get-SPLanguageObject -Culture $script:CurrentDialogLang
        $t = Get-SPLanguageStrings -Culture $script:CurrentDialogLang
        $escapedSetupAcc = $SetupAccount.Replace("_", "__")
        $nativeLabel = if ($langObj -and $langObj.nativeName) { "$($langObj.nativeName) ($($langObj.culture))" } else { $script:CurrentDialogLang }
        $btnToggleLang.Content = "$([char]::ConvertFromUtf32(0x1F310)) $nativeLabel $([char]0x25BE)"
        foreach ($mi in $ctxLangMenu.Items) {
            $mi.IsChecked = ($mi.Tag -ieq $script:CurrentDialogLang)
        }

        $win.Title                      = ([string]$t.SqlDiagWindowTitle) -replace '\b120\b', "$reqCompatLvl"
        $txtHeaderTitle.Text            = ([string]$t.SqlDiagHeaderTitle) -replace 'SharePoint Foundation 2013', $edTitleDiag -replace 'SharePoint 2013', $edShortDiag
        $stepTexts[0].Text              = [string]$t.SqlDiagStep1
        $stepTexts[1].Text              = ([string]$t.SqlDiagStep2) -replace '\b120\b', "$reqCompatLvl"
        $stepTexts[2].Text              = [string]$t.SqlDiagStep3
        $stepTexts[3].Text              = [string]$t.SqlDiagStep4
        $txtSection1Title.Text          = [string]$t.SqlDiagSection1Title
        $txtSection2Title.Text          = [string]$t.SqlDiagSection2Title
        $gridEngine.Columns[0].Header   = [string]$t.SqlDiagColCat
        $gridEngine.Columns[1].Header   = [string]$t.SqlDiagColParam
        $gridEngine.Columns[2].Header   = [string]$t.SqlDiagColCurrent
        $gridEngine.Columns[3].Header   = ([string]$t.SqlDiagColRequiredSp) -replace 'SharePoint 2013', $edShortDiag
        $gridEngine.Columns[4].Header   = [string]$t.SqlDiagColStatus
        $gridAccounts.Columns[0].Header = [string]$t.SqlDiagColCat
        $gridAccounts.Columns[1].Header = [string]$t.SqlDiagColPermission
        $gridAccounts.Columns[2].Header = [string]$t.SqlDiagColAccount
        $gridAccounts.Columns[3].Header = [string]$t.SqlDiagColStateOnSql
        $gridAccounts.Columns[4].Header = [string]$t.SqlDiagColRequiredSql
        $gridAccounts.Columns[5].Header = [string]$t.SqlDiagColStatus
        $txtRemediationTitle.Text       = [string]$t.SqlDiagRemediationTitle
        $lblAdminUser.Text              = [string]$t.SqlDiagLblAdminUser
        $txtAdminUser.ToolTip           = if ($t.PSObject.Properties["SqlDiagTipAdminUserFmt"] -and $t.SqlDiagTipAdminUserFmt) {
            [string]::Format([string]$t.SqlDiagTipAdminUserFmt, $defaultAdminLogin)
        } else {
            "Leave empty to use current Windows session (Integrated Security), or enter a SQL/Windows admin login (e.g. $defaultAdminLogin)."
        }
        $lblAdminPass.Text              = [string]$t.SqlDiagLblAdminPass
        $chkGrantSetup.Content          = [string]::Format($t.SqlDiagChkGrantSetupFmt, $escapedSetupAcc)
        $chkOptimizeSql.Content         = ([string]$t.SqlDiagChkOptimizeSql) -replace '\b120\b', "$reqCompatLvl" -replace 'SQL 2014', $reqCompatSqlName
        $btnApplySql.Content            = [string]$t.SqlDiagBtnApply
        $btnRetest.Content              = [string]$t.SqlDiagBtnRetest
        $btnClose.Content               = [string]$t.BtnClose
    }

    $getStatusVisual = {
        param([string]$St)
        $t = Get-SPLanguageStrings -Culture $script:CurrentDialogLang
        switch ($St) {
            "OK"    { return @{ Text = [string]$t.SqlDiagStatusOk;   Bg = "#DCFCE7"; Fg = "#166534" } }
            "WARN"  { return @{ Text = [string]$t.SqlDiagStatusWarn; Bg = "#FEF3C7"; Fg = "#B45309" } }
            "FAIL"  { return @{ Text = [string]$t.SqlDiagStatusFail; Bg = "#FEE2E2"; Fg = "#B91C1C" } }
            default { return @{ Text = [string]$t.SqlDiagStatusInfo; Bg = "#E2E8F0"; Fg = "#334155" } }
        }
    }

    $setStepColor = {
        param([int]$Idx, [string]$State)
        switch ($State) {
            "OK" {
                $stepBadges[$Idx].Background = (& $getBrush "#DCFCE7")
                $stepTexts[$Idx].Foreground  = (& $getBrush "#166534")
            }
            "WARN" {
                $stepBadges[$Idx].Background = (& $getBrush "#FEF3C7")
                $stepTexts[$Idx].Foreground  = (& $getBrush "#B45309")
            }
            "FAIL" {
                $stepBadges[$Idx].Background = (& $getBrush "#FEE2E2")
                $stepTexts[$Idx].Foreground  = (& $getBrush "#B91C1C")
            }
            "ACTIVE" {
                $stepBadges[$Idx].Background = (& $getBrush "#DBEAFE")
                $stepTexts[$Idx].Foreground  = (& $getBrush "#1E40AF")
            }
            default {
                $stepBadges[$Idx].Background = (& $getBrush "#E2E8F0")
                $stepTexts[$Idx].Foreground  = (& $getBrush "#334155")
            }
        }
    }

    $doEventsWpf = {
        $frame = New-Object System.Windows.Threading.DispatcherFrame
        [System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
            [System.Windows.Threading.DispatcherPriority]::Background,
            [System.Windows.Threading.DispatcherOperationCallback]{
                param($f)
                $f.Continue = $false
                return $null
            },
            $frame
        ) | Out-Null
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }

    $runProbeUI = {
        if ($script:IsDiagBusy) { return }
        $script:IsDiagBusy = $true
        try {
            & $applyDialogLocalization
            $t = Get-SPLanguageStrings -Culture $script:CurrentDialogLang
            $btnRetest.IsEnabled = $false
            $btnApplySql.IsEnabled = $false
            $btnToggleLang.IsEnabled = $false
            for ($i = 0; $i -lt 4; $i++) { & $setStepColor $i "IDLE" }
            & $doEventsWpf

            $cb = {
                param([int]$StepIdx, [string]$Msg)
                for ($k = 0; $k -lt 4; $k++) {
                    if ($k -lt ($StepIdx - 1)) { & $setStepColor $k "OK" }
                    elseif ($k -eq ($StepIdx - 1)) { & $setStepColor $k "ACTIVE" }
                }
                $txtLiveSummary.Foreground = (& $getBrush "#1E40AF")
                $txtLiveSummary.Text = $Msg
                & $doEventsWpf
            }

            $admU = $txtAdminUser.Text.Trim()
            $admP = $pwdAdminPass.Password

            $r = Invoke-SPDatabaseDiagnosticProbe `
                -TargetServer $TargetServer `
                -AliasName $AliasName `
                -ModeNumber $ModeNumber `
                -EditionCode $EditionCode `
                -SetupAccount $SetupAccount `
                -FarmAccount $FarmAccount `
                -FarmPassword $FarmPassword `
                -AdminUser $admU `
                -AdminPassword $admP `
                -Language $script:CurrentDialogLang `
                -OnStepProgress $cb

            $r | Add-Member -NotePropertyName "SelectedLanguage" -NotePropertyValue $script:CurrentDialogLang -Force
            $script:LastProbeResult = $r

            # Update 5 header pills
            $txtPillMode.Text = [string]$r.ModeName
            $txtPillAlias.Text = if ($r.AliasName) { "[ALIAS] $($r.AliasName) -> $($r.TargetServer)" } else { [string]::Format($t.SqlDiagPillServerFmt, $r.TargetServer) }
            $txtPillEngine.Text = if ($r.SqlConnected) {
                [string]::Format($t.SqlDiagPillEngineFmt, "$($r.SqlProductName) $($r.SqlProductLevel) ($($r.SqlProductVersion))")
            } else {
                [string]$t.SqlDiagPillEngineDisc
            }
            $txtPillModel.Text = if ($r.SqlConnected) {
                if ($r.ModelCompatOk) {
                    [string]::Format($t.SqlDiagPillModelOkFmt, $r.ModelCompatLevel)
                } else {
                    ([string]::Format($t.SqlDiagPillModelReqFmt, $r.ModelCompatLevel)) -replace '\b120\b', "$reqCompatLvl"
                }
            } else { "[MODEL] -" }
            $txtPillMaxDop.Text = if ($r.SqlConnected) {
                [string]::Format($t.SqlDiagPillMaxDopFmt, $r.MaxDop, $r.CostThresholdParallelism)
            } else { "[MAXDOP] -" }

            # Step badge colors
            & $setStepColor 0 $(if ($r.TcpReachable -or $r.SqlConnected -or ($r.IsSameServer -and $ModeNumber -in @("2", "3"))) { "OK" } else { "FAIL" })
            $engineHardFail = $r.SqlConnected -and ((-not $r.SqlVersionSupportedOk) -or (-not $r.SqlEditionTierOk))
            $engineAllOk = $r.SqlConnected -and $r.SqlVersionSupportedOk -and $r.SqlEditionTierOk -and $r.SqlCollationOk -and $r.FullTextOk -and $r.ModelCompatOk -and $r.MaxDopOk
            & $setStepColor 1 $(if ($engineAllOk) { "OK" } elseif ($engineHardFail) { "FAIL" } elseif ($r.SqlConnected -or ($r.IsSameServer -and -not $r.LocalSqlInstalled)) { "WARN" } else { "FAIL" })
            & $setStepColor 2 $(if ($r.SetupRightsOk) { "OK" } elseif ($r.IsSameServer -and -not $r.LocalSqlInstalled -and $ModeNumber -in @("2", "3")) { "ACTIVE" } else { "FAIL" })
            & $setStepColor 3 $(if ($r.OverallStatus -eq "OK") { "OK" } elseif ($r.OverallStatus -like "WARN*") { "WARN" } else { "FAIL" })

            $txtLiveSummary.Text = [string]$r.SummaryText
            if ($r.OverallStatus -eq "OK") {
                $txtLiveSummary.Foreground = (& $getBrush "#166534")
                $borderRemediation.Background = (& $getBrush "#F0FDF4")
            } elseif ($r.OverallStatus -like "WARN*") {
                $txtLiveSummary.Foreground = (& $getBrush "#B45309")
                $borderRemediation.Background = (& $getBrush "#FFFBEB")
            } else {
                $txtLiveSummary.Foreground = (& $getBrush "#B91C1C")
                $borderRemediation.Background = (& $getBrush "#FFFFFF")
            }

            $engItems = @()
            foreach ($er in $r.EngineRows) {
                $sv = & $getStatusVisual $er.Status
                $engItems += [pscustomobject]@{
                    Badge         = $(if ($er.PSObject.Properties['Badge']) { $er.Badge } else { "SQL" })
                    BadgeBg       = $(if ($er.PSObject.Properties['BadgeBg']) { $er.BadgeBg } else { "#F1F5F9" })
                    BadgeFg       = $(if ($er.PSObject.Properties['BadgeFg']) { $er.BadgeFg } else { "#334155" })
                    Parameter     = $er.Parameter
                    CurrentValue  = $er.CurrentValue
                    RequiredValue = $er.RequiredValue
                    StatusBadge   = $sv.Text
                    StatusBg      = $sv.Bg
                    StatusFg      = $sv.Fg
                }
            }
            $gridEngine.ItemsSource = $engItems

            $accItems = @()
            foreach ($ar in $r.AccountRows) {
                $sv = & $getStatusVisual $ar.Status
                $accItems += [pscustomobject]@{
                    Badge         = $(if ($ar.PSObject.Properties['Badge']) { $ar.Badge } else { "ROLE" })
                    BadgeBg       = $(if ($ar.PSObject.Properties['BadgeBg']) { $ar.BadgeBg } else { "#E0F2FE" })
                    BadgeFg       = $(if ($ar.PSObject.Properties['BadgeFg']) { $ar.BadgeFg } else { "#0369A1" })
                    CheckItem     = $ar.CheckItem
                    Account       = $ar.Account
                    CurrentValue  = $ar.CurrentValue
                    RequiredValue = $ar.RequiredValue
                    StatusBadge   = $sv.Text
                    StatusBg      = $sv.Bg
                    StatusFg      = $sv.Fg
                }
            }
            $gridAccounts.ItemsSource = $accItems
        } finally {
            $script:IsDiagBusy = $false
            $btnRetest.IsEnabled = $true
            $btnApplySql.IsEnabled = $true
            $btnToggleLang.IsEnabled = $true
            & $doEventsWpf
        }
    }

    $btnToggleLang.Add_Click({
        if ($script:IsDiagBusy) { return }
        if ($btnToggleLang.ContextMenu) {
            $btnToggleLang.ContextMenu.PlacementTarget = $btnToggleLang
            $btnToggleLang.ContextMenu.Placement = [System.Windows.Controls.Primitives.PlacementMode]::Bottom
            $btnToggleLang.ContextMenu.IsOpen = $true
        }
    })

    $btnRetest.Add_Click({
        if ($script:IsDiagBusy) { return }
        $txtRemediationStatus.Text = ""
        & $runProbeUI
    })

    $btnApplySql.Add_Click({
        if ($script:IsDiagBusy) { return }
        $t = Get-SPLanguageStrings -Culture $script:CurrentDialogLang
        $admU = $txtAdminUser.Text.Trim()
        $admP = $pwdAdminPass.Password
        # If the user entered their own current Windows session account without a password, fall back to Integrated Security
        if (-not [string]::IsNullOrWhiteSpace($admU) -and [string]::IsNullOrWhiteSpace($admP)) {
            if ($admU -ieq $SetupAccount) {
                $admU = ""
            } else {
                $msg = [string]::Format($t.SqlDiagMsgAdminPassReqFmt, $admU)
                $ttl = [string]$t.SqlDiagMsgAdminPassTitle
                [System.Windows.MessageBox]::Show(
                    $win,
                    $msg,
                    $ttl,
                    [System.Windows.MessageBoxButton]::OK,
                    [System.Windows.MessageBoxImage]::Warning
                ) | Out-Null
                return
            }
        }

        $doGrant = [bool]$chkGrantSetup.IsChecked
        $doOpt   = [bool]$chkOptimizeSql.IsChecked
        if (-not $doGrant -and -not $doOpt) {
            $txtRemediationStatus.Foreground = (& $getBrush "#B45309")
            $txtRemediationStatus.Text = if ($t -and $t.PSObject.Properties["SqlDiagMsgSelectOption"] -and $t.SqlDiagMsgSelectOption) {
                [string]$t.SqlDiagMsgSelectOption
            } elseif ($script:CurrentDialogLang -like "pl*") {
                "[!] Zaznacz co najmniej jedna opcje konfiguracji SQL."
            } else {
                "[!] Select at least one SQL configuration option to apply."
            }
            return
        }

        $script:IsDiagBusy = $true
        $txtRemediationStatus.Foreground = (& $getBrush "#1E40AF")
        $txtRemediationStatus.Text = [string]::Format($t.SqlDiagMsgApplyingFmt, $TargetServer)
        $btnApplySql.IsEnabled = $false
        $btnRetest.IsEnabled = $false
        $btnToggleLang.IsEnabled = $false
        & $doEventsWpf

        $applySucceeded = $false
        try {
            $epToUse = if (-not [string]::IsNullOrWhiteSpace($AliasName)) { $AliasName } else { $TargetServer }
            $isHostDomainJoinedSql = try {
                if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
                    [bool](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).PartOfDomain
                } else {
                    [bool](Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop).PartOfDomain
                }
            } catch { $false }
            $isPlannedPreAdFarmAcct = ($ModeNumber -eq "3" -and (-not $isHostDomainJoinedSql) -and -not [string]::IsNullOrWhiteSpace($FarmAccount) -and ($FarmAccount -match '^([^\\]+)\\') -and ($matches[1] -ne '.') -and ($matches[1] -ine $env:COMPUTERNAME))
            $createFarm = ($doGrant -and -not [string]::IsNullOrWhiteSpace($FarmAccount) -and (-not $isPlannedPreAdFarmAcct))
            try {
                $null = Invoke-SPSqlServerRemediation `
                    -ServerInstance $epToUse `
                    -EditionCode $EditionCode `
                    -AdminUser $admU `
                    -AdminPassword $admP `
                    -SetupAccountToGrant $SetupAccount `
                    -FarmAccountToCreate $FarmAccount `
                    -GrantSetupRoles $doGrant `
                    -CreateFarmLogin $createFarm `
                    -OptimizeSqlParams $doOpt
            } catch {
                $errMsg = [string]$_.Exception.Message
                $isAuthFailure = ($errMsg -match '(?i)LogonUser|Login failed|18456|does not have sysadmin|password|untrusted domain|SSPI')
                if (($epToUse -ne $TargetServer) -and (-not $isAuthFailure)) {
                    $null = Invoke-SPSqlServerRemediation `
                        -ServerInstance $TargetServer `
                        -EditionCode $EditionCode `
                        -AdminUser $admU `
                        -AdminPassword $admP `
                        -SetupAccountToGrant $SetupAccount `
                        -FarmAccountToCreate $FarmAccount `
                        -GrantSetupRoles $doGrant `
                        -CreateFarmLogin $createFarm `
                        -OptimizeSqlParams $doOpt
                } else {
                    throw $_
                }
            }

            $applySucceeded = $true
            $txtRemediationStatus.Foreground = (& $getBrush "#166534")
            $okMsg = ([string]::Format($t.SqlDiagMsgApplyOkFmt, $SetupAccount)) -replace 'model=120', "model=$reqCompatLvl"
            $txtRemediationStatus.Text = $okMsg
            & $doEventsWpf
        } catch {
            $txtRemediationStatus.Foreground = (& $getBrush "#B91C1C")
            $errPrefix = [string]$t.SqlDiagMsgApplyErrPrefix
            $txtRemediationStatus.Text = "${errPrefix}: $($_.Exception.Message)"
        } finally {
            $script:IsDiagBusy = $false
            $btnApplySql.IsEnabled = $true
            $btnRetest.IsEnabled = $true
            $btnToggleLang.IsEnabled = $true
        }
        if ($applySucceeded) {
            & $runProbeUI
        }
    })

    $btnClose.Add_Click({
        $win.Close()
    })

    & $applyDialogLocalization

    $win.Add_ContentRendered({
        & $runProbeUI
    })

    if ($OwnerForm -and ($OwnerForm -is [System.Windows.Forms.Form]) -and $OwnerForm.Visible) {
        $interop = New-Object System.Windows.Interop.WindowInteropHelper($win)
        $interop.Owner = $OwnerForm.Handle
    }

    $null = $win.ShowDialog()
    return $script:LastProbeResult
}

if ($MyInvocation.InvocationName -ne '.') {
    Show-SPDatabaseTestDialog `
        -TargetServer $TargetServer `
        -AliasName $AliasName `
        -ModeNumber $ModeNumber `
        -EditionCode $EditionCode `
        -SetupAccount $SetupAccount `
        -FarmAccount $FarmAccount `
        -FarmPassword $FarmPassword `
        -Language $Language `
        -NonInteractive:$NonInteractive
}
