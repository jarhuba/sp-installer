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
    Optional SQL Client alias name (e.g., "sql-server").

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
    [string]$FarmOperation = "",
    [string]$ConfigDbName = "",
    [string]$AdminDbName = "",
    [int]$CentralAdminPort = 0,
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
        [string]$FarmOperation = "",
        [string]$ConfigDbName = "",
        [string]$AdminDbName = "",
        [int]$CentralAdminPort = 0,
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
            -FarmOperation $FarmOperation `
            -ConfigDbName $ConfigDbName `
            -AdminDbName $AdminDbName `
            -CentralAdminPort $CentralAdminPort `
            -Language $resolvedLang
    }

    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

    $defaultAdminLogin = if ($SetupAccount -match '^([^\\]+)\\') { "$($matches[1])\Administrator" } else { "sa" }
    $script:LastProbeResult = $null
    $script:PreApplyProbeResult = $null
    $script:ApplyExecuted = $false
    $script:LastApplyMeta = $null
    $script:LastApplyChangedBadges = @()
    $script:LastApplyNeedsSysAdmin = $false
    $script:CurrentDialogLang = $resolvedLang

    [xml]$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="SQL Server Diagnostics"
        Width="1260" Height="780" MinWidth="960" MinHeight="640"
        WindowStartupLocation="CenterScreen"
        Background="#F1F5F9" FontFamily="Segoe UI" FontSize="12.5">
    <Window.Resources>
        <Style TargetType="{x:Type ToolTip}">
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="Foreground" Value="#0F172A"/>
            <Setter Property="BorderBrush" Value="#64748B"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="11,9"/>
            <Setter Property="MaxWidth" Value="560"/>
            <Setter Property="HasDropShadow" Value="True"/>
            <Setter Property="ContentTemplate">
                <Setter.Value>
                    <DataTemplate>
                        <TextBlock Text="{Binding}" TextWrapping="Wrap" MaxWidth="534"
                                   FontFamily="Segoe UI" FontSize="12" LineHeight="17"/>
                    </DataTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="DiagDataGridRowStyle" TargetType="{x:Type DataGridRow}">
            <Setter Property="Background" Value="{Binding RowBg}"/>
            <Setter Property="BorderBrush" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="ToolTip" Value="{Binding RowToolTip}"/>
            <Setter Property="ToolTipService.InitialShowDelay" Value="250"/>
            <Setter Property="ToolTipService.ShowDuration" Value="60000"/>
            <Setter Property="ToolTipService.BetweenShowDelay" Value="100"/>
            <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="Background" Value="{Binding RowHoverBg}"/>
                </Trigger>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{Binding RowSelectedBg}"/>
                    <Setter Property="Foreground" Value="#0F172A"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="DiagDataGridCellStyle" TargetType="{x:Type DataGridCell}">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="Foreground" Value="#0F172A"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="Transparent"/>
                    <Setter Property="Foreground" Value="#0F172A"/>
                    <Setter Property="BorderBrush" Value="Transparent"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="DiagCellTextStyle" TargetType="{x:Type TextBlock}">
            <Setter Property="VerticalAlignment" Value="Center"/>
            <Setter Property="Padding" Value="4,3"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="LineHeight" Value="16"/>
        </Style>
        <Style TargetType="{x:Type TabItem}">
            <Setter Property="Padding" Value="10,4"/>
            <Setter Property="HeaderTemplate">
                <Setter.Value>
                    <DataTemplate>
                        <TextBlock Text="{Binding}" FontWeight="SemiBold"/>
                    </DataTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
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
                        <Border Name="PillMode" Background="#1E293B" BorderBrush="#38BDF8" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillMode" Text="[M1: FARM]" Foreground="#BAE6FD" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillAlias" Background="#1E293B" BorderBrush="#818CF8" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillAlias" Text="[ALIAS]" Foreground="#E0E7FF" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillSession" Background="#1E293B" BorderBrush="#34D399" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillSession" Text="[SQL LOGIN: ...]" Foreground="#A7F3D0" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillEngine" Background="#1E293B" BorderBrush="#FBBF24" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillEngine" Text="[SQL: ...]" Foreground="#FEF3C7" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillModel" Background="#1E293B" BorderBrush="#2DD4BF" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillModel" Text="[MODEL: ...]" Foreground="#CCFBF1" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillMaxDop" Background="#1E293B" BorderBrush="#C084FC" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,6,3">
                            <TextBlock Name="TxtPillMaxDop" Text="[MAXDOP: ...]" Foreground="#F3E8FF" FontSize="11" FontWeight="SemiBold"/>
                        </Border>
                        <Border Name="PillDatabases" Background="#1E293B" BorderBrush="#60A5FA" BorderThickness="1" CornerRadius="4" Padding="8,2" Margin="0,0,0,3" Cursor="Hand">
                            <TextBlock Name="TxtPillDatabases" Text="[DBs: ...]" Foreground="#BFDBFE" FontSize="11" FontWeight="SemiBold"/>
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
                           FontWeight="SemiBold" Foreground="#1E40AF" FontSize="12" TextWrapping="Wrap"/>
            </Grid>
        </Border>

        <!-- MAIN RESULTS TABS -->
        <TabControl Name="TabResults" Grid.Row="2" Margin="14,0,14,6" Background="Transparent" BorderThickness="0">
            <TabItem Name="TabSqlParams" Header="1. SQL Parameters &amp; Accounts">
                <Grid Margin="0,4,0,0">
                    <Grid.RowDefinitions>
                        <RowDefinition Height="1.18*"/>
                        <RowDefinition Height="0.92*"/>
                    </Grid.RowDefinitions>

                    <!-- TABLE 1: SQL ENGINE, MODEL=120, MAXDOP, PARALLELISM, MEMORY & NETWORK -->
                    <Border Grid.Row="0" Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Padding="10,7" Margin="0,0,0,6">
                        <DockPanel>
                            <DockPanel DockPanel.Dock="Top" Margin="0,0,0,5">
                                <TextBlock DockPanel.Dock="Right" Name="TxtRowTooltipHint"
                                           Text="&#x2139; Hover any row for details, pre-'Apply on SQL' state &amp; possible values"
                                           Foreground="#64748B" FontSize="11" VerticalAlignment="Center" Margin="10,0,0,0"/>
                                <TextBlock Name="TxtSection1Title" Text="1. SQL Server Parameters"
                                           FontWeight="SemiBold" Foreground="#0F172A" VerticalAlignment="Center"/>
                            </DockPanel>
                            <DataGrid Name="GridEngine" AutoGenerateColumns="False" IsReadOnly="True"
                                      HeadersVisibility="Column" GridLinesVisibility="Horizontal"
                                      HorizontalGridLinesBrush="#E2E8F0" Background="White" BorderThickness="0"
                                      MinRowHeight="28" CanUserAddRows="False" SelectionMode="Single"
                                      HorizontalScrollBarVisibility="Disabled"
                                      RowStyle="{StaticResource DiagDataGridRowStyle}"
                                      CellStyle="{StaticResource DiagDataGridCellStyle}">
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
                                    <DataGridTextColumn Header="Parameter" Binding="{Binding Parameter}" Width="1.15*" MinWidth="200" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTextColumn Header="Current Value" Binding="{Binding CurrentValue}" Width="1.65*" MinWidth="260" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTextColumn Header="Required for SharePoint 2013" Binding="{Binding RequiredValue}" Width="1.20*" MinWidth="210" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTemplateColumn Header="Status" Width="118">
                                        <DataGridTemplateColumn.CellTemplate>
                                            <DataTemplate>
                                                <Border Background="{Binding StatusBg}" BorderBrush="{Binding StatusBorder}" BorderThickness="1" CornerRadius="3" Padding="6,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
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
                                      MinRowHeight="28" CanUserAddRows="False" SelectionMode="Single"
                                      HorizontalScrollBarVisibility="Disabled"
                                      RowStyle="{StaticResource DiagDataGridRowStyle}"
                                      CellStyle="{StaticResource DiagDataGridCellStyle}">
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
                                    <DataGridTextColumn Header="Checked SQL Permission" Binding="{Binding CheckItem}" Width="1.15*" MinWidth="195" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTextColumn Header="Account" Binding="{Binding Account}" Width="170" MinWidth="145" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTextColumn Header="State on SQL Server" Binding="{Binding CurrentValue}" Width="1.35*" MinWidth="220" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTextColumn Header="Required on SQL" Binding="{Binding RequiredValue}" Width="1.15*" MinWidth="200" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                    <DataGridTemplateColumn Header="Status" Width="118">
                                        <DataGridTemplateColumn.CellTemplate>
                                            <DataTemplate>
                                                <Border Background="{Binding StatusBg}" BorderBrush="{Binding StatusBorder}" BorderThickness="1" CornerRadius="3" Padding="6,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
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
            </TabItem>

            <!-- TAB 2: EXISTING USER DATABASES & SHAREPOINT FARMS (OWNER + DETECTED FARM ACCOUNTS) -->
            <TabItem Name="TabDatabases" Header="2. Existing Databases &amp; Farms (0)">
                <Border Background="White" BorderBrush="#CBD5E1" BorderThickness="1" CornerRadius="4" Padding="10,7" Margin="0,4,0,0">
                    <DockPanel>
                        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,5">
                            <TextBlock DockPanel.Dock="Right" Name="TxtDbTooltipHint"
                                       Text="&#x2139; Hover any database row for full owner &amp; SharePoint DB role details"
                                       Foreground="#64748B" FontSize="11" VerticalAlignment="Center" Margin="10,0,0,0"/>
                            <TextBlock Name="TxtSection3Title" Text="Existing User Databases on SQL Server (Owner &amp; Detected Farm Accounts)"
                                       FontWeight="SemiBold" Foreground="#0F172A" VerticalAlignment="Center"/>
                        </DockPanel>
                        <TextBlock DockPanel.Dock="Top" Name="TxtNoDatabasesHint" Text=""
                                   Foreground="#475569" FontStyle="Italic" FontSize="12" Margin="2,4,2,6" TextWrapping="Wrap" Visibility="Collapsed"/>
                        <DataGrid Name="GridDatabases" AutoGenerateColumns="False" IsReadOnly="True"
                                  HeadersVisibility="Column" GridLinesVisibility="Horizontal"
                                  HorizontalGridLinesBrush="#E2E8F0" Background="White" BorderThickness="0"
                                  MinRowHeight="28" CanUserAddRows="False" SelectionMode="Single"
                                  HorizontalScrollBarVisibility="Disabled"
                                  RowStyle="{StaticResource DiagDataGridRowStyle}"
                                  CellStyle="{StaticResource DiagDataGridCellStyle}">
                            <DataGrid.Columns>
                                <DataGridTemplateColumn Header="Type" Width="88">
                                    <DataGridTemplateColumn.CellTemplate>
                                        <DataTemplate>
                                            <Border Background="{Binding BadgeBg}" CornerRadius="3" Padding="5,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                                <TextBlock Text="{Binding Badge}" Foreground="{Binding BadgeFg}" FontSize="10.5" FontWeight="Bold"/>
                                            </Border>
                                        </DataTemplate>
                                    </DataGridTemplateColumn.CellTemplate>
                                </DataGridTemplateColumn>
                                <DataGridTextColumn Header="Database" Binding="{Binding DbName}" Width="1.05*" MinWidth="175" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                <DataGridTextColumn Header="Owner (Creator)" Binding="{Binding OwnerName}" Width="170" MinWidth="145" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                <DataGridTextColumn Header="Detected Farm / DB Accounts" Binding="{Binding FarmAccountsSummary}" Width="1.65*" MinWidth="260" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                <DataGridTextColumn Header="Compat / Size" Binding="{Binding CompatSize}" Width="118" ElementStyle="{StaticResource DiagCellTextStyle}"/>
                                <DataGridTemplateColumn Header="Status" Width="118">
                                    <DataGridTemplateColumn.CellTemplate>
                                        <DataTemplate>
                                            <Border Background="{Binding StatusBg}" BorderBrush="{Binding StatusBorder}" BorderThickness="1" CornerRadius="3" Padding="6,1" Margin="3,2" HorizontalAlignment="Center" VerticalAlignment="Center">
                                                <TextBlock Text="{Binding StatusBadge}" Foreground="{Binding StatusFg}" FontSize="10.5" FontWeight="Bold"/>
                                            </Border>
                                        </DataTemplate>
                                    </DataGridTemplateColumn.CellTemplate>
                                </DataGridTemplateColumn>
                            </DataGrid.Columns>
                        </DataGrid>
                    </DockPanel>
                </Border>
            </TabItem>
        </TabControl>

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
                <TextBlock Name="TxtRemediationStatus" Text="" FontSize="11.5" FontWeight="SemiBold" Foreground="#1E40AF" TextWrapping="Wrap"/>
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
    $pillSession          = $win.FindName("PillSession")
    $txtPillSession       = $win.FindName("TxtPillSession")
    $txtPillEngine        = $win.FindName("TxtPillEngine")
    $txtPillModel         = $win.FindName("TxtPillModel")
    $txtPillMaxDop        = $win.FindName("TxtPillMaxDop")
    $pillDatabases        = $win.FindName("PillDatabases")
    $txtPillDatabases     = $win.FindName("TxtPillDatabases")
    $stepBadges           = @($win.FindName("Step1Badge"), $win.FindName("Step2Badge"), $win.FindName("Step3Badge"), $win.FindName("Step4Badge"))
    $stepTexts            = @($win.FindName("Step1Text"),  $win.FindName("Step2Text"),  $win.FindName("Step3Text"),  $win.FindName("Step4Text"))
    $txtLiveSummary       = $win.FindName("TxtLiveSummary")
    $tabResults           = $win.FindName("TabResults")
    $tabSqlParams         = $win.FindName("TabSqlParams")
    $tabDatabases         = $win.FindName("TabDatabases")
    $txtSection1Title     = $win.FindName("TxtSection1Title")
    $txtRowTooltipHint    = $win.FindName("TxtRowTooltipHint")
    $txtSection2Title     = $win.FindName("TxtSection2Title")
    $txtSection3Title     = $win.FindName("TxtSection3Title")
    $txtDbTooltipHint     = $win.FindName("TxtDbTooltipHint")
    $txtNoDatabasesHint   = $win.FindName("TxtNoDatabasesHint")
    $gridEngine           = $win.FindName("GridEngine")
    $gridAccounts         = $win.FindName("GridAccounts")
    $gridDatabases        = $win.FindName("GridDatabases")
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
                if (-not $script:ApplyExecuted) {
                    $txtRemediationStatus.Text = ""
                }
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

        $isPlUi = ($script:CurrentDialogLang -like "pl*")
        $locOr = {
            param([string]$Key, [string]$EnFallback, [string]$PlFallback)
            if ($t -and $t.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$t.$Key)) {
                return [string]$t.$Key
            }
            if ($isPlUi) { return $PlFallback }
            return $EnFallback
        }

        $win.Title                      = ([string]$t.SqlDiagWindowTitle) -replace '\b120\b', "$reqCompatLvl"
        $txtHeaderTitle.Text            = ([string]$t.SqlDiagHeaderTitle) -replace 'SharePoint Foundation 2013', $edTitleDiag -replace 'SharePoint 2013', $edShortDiag
        $stepTexts[0].Text              = [string]$t.SqlDiagStep1
        $stepTexts[1].Text              = ([string]$t.SqlDiagStep2) -replace '\b120\b', "$reqCompatLvl"
        $stepTexts[2].Text              = [string]$t.SqlDiagStep3
        $stepTexts[3].Text              = [string]$t.SqlDiagStep4
        $tabSqlParams.Header            = (& $locOr "SqlDiagTabParams" "1. SQL Parameters & Accounts" "1. Parametry SQL i konta")
        $curDbCountForTab               = if ($script:LastProbeResult -and $script:LastProbeResult.PSObject.Properties['UserDatabases']) { @($script:LastProbeResult.UserDatabases).Count } else { 0 }
        $tabDatabases.Header            = [string]::Format((& $locOr "SqlDiagTabDatabasesFmt" "2. Existing Databases & Farms ({0})" "2. Istniejące bazy i farmy ({0})"), $curDbCountForTab)
        $txtSection1Title.Text          = [string]$t.SqlDiagSection1Title
        if ($txtRowTooltipHint) {
            $txtRowTooltipHint.Text = & $locOr "SqlDiagTipRowHint" "ℹ Hover any row for details, pre-'Apply on SQL' state & possible values" "ℹ Najedź na dowolny wiersz: opis, stan przed 'Zastosuj na SQL' i inne wartości"
        }
        $txtSection2Title.Text          = [string]$t.SqlDiagSection2Title
        $txtSection3Title.Text          = (& $locOr "SqlDiagSection3Title" "Existing User Databases on SQL Server (Owner & Detected Farm Accounts)" "Istniejące bazy użytkownika na SQL Server (Właściciel i wykryte konta farmy)")
        if ($txtDbTooltipHint) {
            $txtDbTooltipHint.Text = & $locOr "SqlDiagTipRowHint" "ℹ Hover any row for details, pre-'Apply on SQL' state & possible values" "ℹ Najedź na dowolny wiersz: opis, stan przed 'Zastosuj na SQL' i inne wartości"
        }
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
        $gridDatabases.Columns[0].Header = (& $locOr "SqlDiagColDbType" "Type" "Typ")
        $gridDatabases.Columns[1].Header = (& $locOr "SqlDiagColDbName" "Database" "Baza danych")
        $gridDatabases.Columns[2].Header = (& $locOr "SqlDiagColDbOwner" "Owner (Creator)" "Właściciel (Twórca)")
        $gridDatabases.Columns[3].Header = (& $locOr "SqlDiagColDbAccounts" "Detected Farm / DB Accounts" "Wykryte konta farmy / role DB")
        $gridDatabases.Columns[4].Header = (& $locOr "SqlDiagColDbCompatSize" "Compat / Size" "Zgodn. / Rozmiar")
        $gridDatabases.Columns[5].Header = [string]$t.SqlDiagColStatus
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

        $pillDatabases.ToolTip = if ($isPlUi) {
            "Kliknij, aby przejść do zakładki 2: lista istniejących baz użytkownika na SQL Server, ich właścicieli (twórców) oraz wykrytych kont farmy SharePoint."
        } else {
            "Click to open Tab 2: existing user databases on SQL Server, their owners (creators), and inferred SharePoint farm/service accounts."
        }
        $chkGrantSetup.ToolTip = if ($isPlUi) {
            "Tworzy i włącza login Windows dla konta '$SetupAccount' na SQL Server, nadaje role serwera [dbcreator] i [securityadmin], a w domenie AD opcjonalnie tworzy także login konta farmy.`nWymaga konta z rolą sysadmin lub securityadmin."
        } else {
            "Creates/enables the Windows login for '$SetupAccount' on SQL Server, grants [dbcreator] and [securityadmin] server roles, and (when domain-joined) optionally pre-creates the Farm Account Windows login.`nRequires sysadmin or securityadmin."
        }
        $chkOptimizeSql.ToolTip = if ($isPlUi) {
            "Konfiguruje parametry silnika SQL wymagane przez ${edShortDiag}:`n• MAXDOP = 1`n• Cost Threshold for Parallelism = 25 (jeśli < 25)`n• clr enabled = 1`n• Poziom zgodności bazy [model] = $reqCompatLvl ($reqCompatSqlName)`n• LEGACY_CARDINALITY_ESTIMATION (SQL 2016+) oraz PSPO = OFF (SQL 2022+, SP 2010–2016)`n`nCelowo NIE zmienia: limitu RAM, plików TempDB, Collation, Full-Text ani aliasu SQL.`nWymaga konta z rolą sysadmin."
        } else {
            "Configures SQL Server engine settings required by ${edShortDiag}:`n• MAXDOP = 1`n• Cost Threshold for Parallelism = 25 (if currently < 25)`n• clr enabled = 1`n• Template DB [model] compatibility level = $reqCompatLvl ($reqCompatSqlName)`n• LEGACY_CARDINALITY_ESTIMATION (SQL 2016+) & PSPO = OFF (SQL 2022+, SP 2010–2016)`n`nIntentionally does NOT modify: RAM limit, TempDB files, Collation, Full-Text, or SQL Client Alias.`nRequires sysadmin."
        }
        $btnApplySql.ToolTip = if ($isPlUi) {
            "Zapisuje stan początkowy (przed zmianą), stosuje zaznaczone opcje na SQL Server i odświeża test.`nZmienione wiersze zostaną podświetlone na zielono, a dymek każdego wiersza pokaże dokładny stan przed i po 'Zastosuj na SQL'."
        } else {
            "Snapshots the pre-Apply state, applies the selected options on SQL Server, and refreshes diagnostics.`nChanged rows are highlighted in soft green, and hovering any row shows the exact before/after state."
        }
        $btnRetest.ToolTip = if ($isPlUi) {
            "Ponownie uruchamia test SQL (tylko do odczytu). Jeśli wcześniej kliknięto 'Zastosuj na SQL', stan przed zmianą pozostaje zachowany w dymkach wierszy."
        } else {
            "Re-runs the read-only SQL diagnostic probe. If 'Apply on SQL' was already executed in this session, the pre-Apply baseline is preserved in row tooltips."
        }
        foreach ($tipCtrl in @($pillSession, $pillDatabases, $txtAdminUser, $chkGrantSetup, $chkOptimizeSql, $btnApplySql, $btnRetest)) {
            [System.Windows.Controls.ToolTipService]::SetInitialShowDelay($tipCtrl, 250)
            [System.Windows.Controls.ToolTipService]::SetShowDuration($tipCtrl, 60000)
            [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($tipCtrl, $true)
        }
    }

    $getStatusVisual = {
        param([string]$St)
        return (Get-SPSqlDiagnosticStatusInfo -Status $St -Language $script:CurrentDialogLang)
    }

    $updatePostApplyStatusBanner = {
        if (-not $script:ApplyExecuted) { return }
        $tLoc = Get-SPLanguageStrings -Culture $script:CurrentDialogLang
        $isPlLoc = ($script:CurrentDialogLang -like "pl*")
        $changedList = @($script:LastApplyChangedBadges)
        if ($changedList.Count -gt 0) {
            $txtRemediationStatus.Foreground = (& $getBrush "#166534")
            $fmt = if ($tLoc.PSObject.Properties["SqlDiagMsgApplyChangedFmt"] -and $tLoc.SqlDiagMsgApplyChangedFmt) {
                [string]$tLoc.SqlDiagMsgApplyChangedFmt
            } elseif ($isPlLoc) {
                "[OK] Zastosuj na SQL zakończone — zmieniono ({0}): {1}. Najedź na wiersz, aby porównać przed/po."
            } else {
                "[OK] Apply on SQL completed — changed ({0}): {1}. Hover any row to compare before/after."
            }
            $txtRemediationStatus.Text = [string]::Format($fmt, $changedList.Count, ($changedList -join ", "))
        } elseif ($script:LastApplyNeedsSysAdmin) {
            $txtRemediationStatus.Foreground = (& $getBrush "#B45309")
            $txtRemediationStatus.Text = if ($tLoc.PSObject.Properties["SqlDiagMsgApplyNeedSysAdmin"] -and $tLoc.SqlDiagMsgApplyNeedSysAdmin) {
                [string]$tLoc.SqlDiagMsgApplyNeedSysAdmin
            } elseif ($isPlLoc) {
                "[!] Zastosuj na SQL zakończone bez zmian parametrów silnika — zmiana MAXDOP, model i Cost/CLR wymaga konta z rolą sysadmin."
            } else {
                "[!] Apply on SQL completed with 0 engine changes — modifying SQL parameters (MAXDOP, model, Cost/CLR) requires a sysadmin login."
            }
        } else {
            $txtRemediationStatus.Foreground = (& $getBrush "#1E40AF")
            $txtRemediationStatus.Text = if ($tLoc.PSObject.Properties["SqlDiagMsgApplyNoChange"] -and $tLoc.SqlDiagMsgApplyNoChange) {
                [string]$tLoc.SqlDiagMsgApplyNoChange
            } elseif ($isPlLoc) {
                "[OK] Zastosuj na SQL zakończone — 0 zmian (wszystkie wybrane ustawienia SQL były już skonfigurowane). Najedź na wiersz po szczegóły."
            } else {
                "[OK] Apply on SQL completed — 0 changes (all selected SQL settings were already configured). Hover any row for details."
            }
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
                -FarmOperation $FarmOperation `
                -ConfigDbName $ConfigDbName `
                -AdminDbName $AdminDbName `
                -CentralAdminPort $CentralAdminPort `
                -Language $script:CurrentDialogLang `
                -OnStepProgress $cb

            $r | Add-Member -NotePropertyName "SelectedLanguage" -NotePropertyValue $script:CurrentDialogLang -Force
            $script:LastProbeResult = $r

            $isPlRun = ($script:CurrentDialogLang -like "pl*")
            $locRun = {
                param([string]$Key, [string]$EnFallback, [string]$PlFallback)
                if ($t -and $t.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$t.$Key)) {
                    return [string]$t.$Key
                }
                if ($isPlRun) { return $PlFallback }
                return $EnFallback
            }

            # Update header pills (including SQL Session Login & Existing Databases pill)
            $txtPillMode.Text = [string]$r.ModeName
            $txtPillAlias.Text = if ($r.AliasName) { "[ALIAS] $($r.AliasName) -> $($r.TargetServer)" } else { [string]::Format($t.SqlDiagPillServerFmt, $r.TargetServer) }
            if ($r.SqlConnected) {
                $txtPillSession.Text = "[SQL LOGIN] $($r.SqlConnectedLogin)"
                $pillSession.BorderBrush = (& $getBrush "#34D399")
                $pillSession.ToolTip = if ($isPlRun) {
                    "Konto użyte do nawiązania połączenia z SQL Server: $($r.SqlConnectedLogin).`nDomyślnie test używa bieżącej sesji Windows (Integrated Security — konta instalacyjnego '$SetupAccount'). Po wpisaniu danych w sekcji 3 może użyć podanego konta admina SQL."
                } else {
                    "Account used to connect to SQL Server: $($r.SqlConnectedLogin).`nBy default, the test uses the current Windows session (Integrated Security — Setup Account '$SetupAccount'). If SQL Admin credentials are entered in section 3, those can be used as fallback."
                }
            } else {
                $txtPillSession.Text = "[SQL LOGIN] $SetupAccount (n/a)"
                $pillSession.BorderBrush = (& $getBrush "#F87171")
                $pillSession.ToolTip = if ($isPlRun) {
                    "Próbowano połączyć się z SQL Server jako bieżąca sesja Windows ($SetupAccount — Integrated Security), ale połączenie nie powiodło się."
                } else {
                    "Attempted to connect to SQL Server using the current Windows session ($SetupAccount — Integrated Security), but the connection did not succeed."
                }
            }
            $txtPillEngine.Text = if ($r.SqlConnected) {
                [string]::Format($t.SqlDiagPillEngineFmt, "$($r.SqlProductName) $($r.SqlProductLevel) ($($r.SqlProductVersion))")
            } else {
                [string]$t.SqlDiagPillEngineDisc
            }
            $txtPillModel.Text = if ($r.SqlConnected) {
                if ($r.ModelCompatOk) {
                    ([string]::Format($t.SqlDiagPillModelOkFmt, $r.ModelCompatLevel)) -replace 'SQL 2014', $reqCompatSqlName
                } else {
                    ([string]::Format($t.SqlDiagPillModelReqFmt, $r.ModelCompatLevel)) -replace '\b120\b', "$reqCompatLvl"
                }
            } else { "[MODEL] -" }
            $txtPillMaxDop.Text = if ($r.SqlConnected) {
                [string]::Format($t.SqlDiagPillMaxDopFmt, $r.MaxDop, $r.CostThresholdParallelism)
            } else { "[MAXDOP] -" }

            $userDbList = if ($r.PSObject.Properties['UserDatabases'] -and $r.UserDatabases) { @($r.UserDatabases) } else { @() }
            $userDbCount = $userDbList.Count
            $spDbCount = @($userDbList | Where-Object { $_.IsSharePointDb }).Count
            $dbRowsRaw = if ($r.PSObject.Properties['DatabaseRows'] -and $r.DatabaseRows) { @($r.DatabaseRows) } else { @() }
            $hasDbFail = (@($dbRowsRaw | Where-Object { $_.Status -eq "FAIL" }).Count -gt 0)
            $hasDbWarn = (@($dbRowsRaw | Where-Object { $_.Status -eq "WARN" }).Count -gt 0)
            $hasDbMatch = (@($dbRowsRaw | Where-Object { $_.PSObject.Properties['IsTargetMatch'] -and [bool]$_.IsTargetMatch }).Count -gt 0)
            $tabDatabases.Header = [string]::Format((& $locRun "SqlDiagTabDatabasesFmt" "2. Existing Databases & Farms ({0})" "2. Istniejące bazy i farmy ({0})"), $userDbCount)
            if ($r.SqlConnected) {
                $txtPillDatabases.Text = [string]::Format((& $locRun "SqlDiagPillDbsFmt" "[DBs] {0} ({1} SP)" "[BAZY] {0} ({1} SP)"), $userDbCount, $spDbCount)
                $pillDatabases.BorderBrush = if ($hasDbFail) {
                    (& $getBrush "#F87171")
                } elseif ($hasDbWarn) {
                    (& $getBrush "#FBBF24")
                } elseif ($hasDbMatch) {
                    (& $getBrush "#34D399")
                } else {
                    (& $getBrush "#60A5FA")
                }
            } else {
                $txtPillDatabases.Text = if ($isPlRun) { "[BAZY] -" } else { "[DBs] -" }
                $pillDatabases.BorderBrush = (& $getBrush "#64748B")
            }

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

            $preEngineByKey = @{}
            $preAccountByKey = @{}
            if ($script:ApplyExecuted -and $script:PreApplyProbeResult) {
                $preBuilt = Build-SPSqlDiagnosticRows -ProbeResult $script:PreApplyProbeResult -Language $script:CurrentDialogLang
                foreach ($per in @($preBuilt.EngineRows)) {
                    if ($per.PSObject.Properties['RowKey'] -and $per.RowKey) { $preEngineByKey[$per.RowKey] = $per }
                }
                foreach ($par in @($preBuilt.AccountRows)) {
                    if ($par.PSObject.Properties['RowKey'] -and $par.RowKey) { $preAccountByKey[$par.RowKey] = $par }
                }
            }

            $changedSummaryItems = New-Object 'System.Collections.Generic.List[string]'
            $optimizeChangedCount = 0
            $optimizeStillWarn = $false

            $engItems = @()
            foreach ($er in $r.EngineRows) {
                $sv = & $getStatusVisual $er.Status
                $preRow = if ($er.PSObject.Properties['RowKey'] -and $er.RowKey -and $preEngineByKey.ContainsKey($er.RowKey)) { $preEngineByKey[$er.RowKey] } else { $null }
                $ttInfo = Format-SPSqlDiagnosticRowToolTip `
                    -Row $er `
                    -ProbeResult $r `
                    -PreApplyRow $preRow `
                    -PreApplyProbeResult $script:PreApplyProbeResult `
                    -ApplyExecuted $script:ApplyExecuted `
                    -LastApplyMeta $script:LastApplyMeta `
                    -Language $script:CurrentDialogLang
                $isChg = [bool]$ttInfo.WasChangedByApply
                if ($isChg) {
                    $changedSummaryItems.Add([string]$er.Badge)
                    if ($er.PSObject.Properties['ManagedByApply'] -and $er.ManagedByApply -eq "OPTIMIZE") {
                        $optimizeChangedCount++
                    }
                }
                if ($er.PSObject.Properties['ManagedByApply'] -and $er.ManagedByApply -eq "OPTIMIZE" -and $er.Status -in @("WARN", "FAIL")) {
                    $optimizeStillWarn = $true
                }
                $engItems += [pscustomobject]@{
                    RowKey            = $(if ($er.PSObject.Properties['RowKey']) { $er.RowKey } else { "" })
                    Badge             = $(if ($er.PSObject.Properties['Badge']) { $er.Badge } else { "SQL" })
                    BadgeBg           = $(if ($er.PSObject.Properties['BadgeBg']) { $er.BadgeBg } else { "#F1F5F9" })
                    BadgeFg           = $(if ($er.PSObject.Properties['BadgeFg']) { $er.BadgeFg } else { "#334155" })
                    Parameter         = $er.Parameter
                    CurrentValue      = $er.CurrentValue
                    RequiredValue     = $er.RequiredValue
                    StatusBadge       = $sv.Text
                    StatusBg          = $sv.Bg
                    StatusFg          = $sv.Fg
                    StatusBorder      = $(if ($isChg) { "#16A34A" } else { "Transparent" })
                    RowBg             = $(if ($isChg) { "#F0FDF4" } else { "#FFFFFF" })
                    RowHoverBg        = $(if ($isChg) { "#DCFCE7" } else { "#F8FAFC" })
                    RowSelectedBg     = $(if ($isChg) { "#D1FAE5" } else { "#EFF6FF" })
                    RowToolTip        = $ttInfo.ToolTip
                    WasChangedByApply = $isChg
                }
            }
            $gridEngine.ItemsSource = $engItems

            $accItems = @()
            foreach ($ar in $r.AccountRows) {
                $sv = & $getStatusVisual $ar.Status
                $preRow = if ($ar.PSObject.Properties['RowKey'] -and $ar.RowKey -and $preAccountByKey.ContainsKey($ar.RowKey)) { $preAccountByKey[$ar.RowKey] } else { $null }
                $ttInfo = Format-SPSqlDiagnosticRowToolTip `
                    -Row $ar `
                    -ProbeResult $r `
                    -PreApplyRow $preRow `
                    -PreApplyProbeResult $script:PreApplyProbeResult `
                    -ApplyExecuted $script:ApplyExecuted `
                    -LastApplyMeta $script:LastApplyMeta `
                    -Language $script:CurrentDialogLang
                $isChg = [bool]$ttInfo.WasChangedByApply
                if ($isChg) {
                    $chgLabel = switch ($ar.RowKey) {
                        "SetupLogin"     { "LOGIN" }
                        "SetupDbCreator" { "dbcreator" }
                        "SetupSecAdmin"  { "securityadmin" }
                        "FarmLogin"      { [string]$ar.Badge }
                        default          { [string]$ar.Badge }
                    }
                    $changedSummaryItems.Add($chgLabel)
                }
                $accItems += [pscustomobject]@{
                    RowKey            = $(if ($ar.PSObject.Properties['RowKey']) { $ar.RowKey } else { "" })
                    Badge             = $(if ($ar.PSObject.Properties['Badge']) { $ar.Badge } else { "ROLE" })
                    BadgeBg           = $(if ($ar.PSObject.Properties['BadgeBg']) { $ar.BadgeBg } else { "#E0F2FE" })
                    BadgeFg           = $(if ($ar.PSObject.Properties['BadgeFg']) { $ar.BadgeFg } else { "#0369A1" })
                    CheckItem         = $ar.CheckItem
                    Account           = $ar.Account
                    CurrentValue      = $ar.CurrentValue
                    RequiredValue     = $ar.RequiredValue
                    StatusBadge       = $sv.Text
                    StatusBg          = $sv.Bg
                    StatusFg          = $sv.Fg
                    StatusBorder      = $(if ($isChg) { "#16A34A" } else { "Transparent" })
                    RowBg             = $(if ($isChg) { "#F0FDF4" } else { "#FFFFFF" })
                    RowHoverBg        = $(if ($isChg) { "#DCFCE7" } else { "#F8FAFC" })
                    RowSelectedBg     = $(if ($isChg) { "#D1FAE5" } else { "#EFF6FF" })
                    RowToolTip        = $ttInfo.ToolTip
                    WasChangedByApply = $isChg
                }
            }
            $gridAccounts.ItemsSource = $accItems

            $dbItems = @()
            foreach ($dr in $dbRowsRaw) {
                $sv = & $getStatusVisual $dr.Status
                $ttInfo = Format-SPSqlDiagnosticRowToolTip `
                    -Row $dr `
                    -ProbeResult $r `
                    -PreApplyRow $null `
                    -PreApplyProbeResult $script:PreApplyProbeResult `
                    -ApplyExecuted $script:ApplyExecuted `
                    -LastApplyMeta $script:LastApplyMeta `
                    -Language $script:CurrentDialogLang
                $isDbFailRow  = ($dr.Status -eq "FAIL")
                $isDbWarnRow  = ($dr.Status -eq "WARN")
                $isDbMatchRow = ($dr.PSObject.Properties['IsTargetMatch'] -and [bool]$dr.IsTargetMatch)
                $dRowBg = if ($isDbFailRow) { "#FEF2F2" } elseif ($isDbWarnRow) { "#FFFBEB" } elseif ($isDbMatchRow) { "#F0FDF4" } else { "#FFFFFF" }
                $dRowHover = if ($isDbFailRow) { "#FEE2E2" } elseif ($isDbWarnRow) { "#FEF3C7" } elseif ($isDbMatchRow) { "#DCFCE7" } else { "#F8FAFC" }
                $dRowSel = if ($isDbFailRow) { "#FECACA" } elseif ($isDbWarnRow) { "#FDE68A" } elseif ($isDbMatchRow) { "#D1FAE5" } else { "#EFF6FF" }
                $dBorder = if ($isDbFailRow) { "#DC2626" } elseif ($isDbWarnRow) { "#D97706" } elseif ($isDbMatchRow) { "#16A34A" } else { "Transparent" }
                $dbItems += [pscustomobject]@{
                    RowKey              = $(if ($dr.PSObject.Properties['RowKey']) { $dr.RowKey } else { "" })
                    Badge               = $(if ($dr.PSObject.Properties['Badge']) { $dr.Badge } else { "SQL DB" })
                    BadgeBg             = $(if ($dr.PSObject.Properties['BadgeBg']) { $dr.BadgeBg } else { "#F1F5F9" })
                    BadgeFg             = $(if ($dr.PSObject.Properties['BadgeFg']) { $dr.BadgeFg } else { "#334155" })
                    DbName              = [string]$dr.DbName
                    OwnerName           = [string]$dr.OwnerName
                    FarmAccountsSummary = [string]$dr.FarmAccountsSummary
                    CompatSize          = [string]$dr.CompatSize
                    StatusBadge         = $sv.Text
                    StatusBg            = $sv.Bg
                    StatusFg            = $sv.Fg
                    StatusBorder        = $dBorder
                    RowBg               = $dRowBg
                    RowHoverBg          = $dRowHover
                    RowSelectedBg       = $dRowSel
                    RowToolTip          = $ttInfo.ToolTip
                    WasChangedByApply   = $false
                }
            }
            $gridDatabases.ItemsSource = $dbItems
            if ($dbItems.Count -eq 0) {
                $txtNoDatabasesHint.Text = if ($r.SqlConnected) {
                    (& $locRun "SqlDiagNoUserDbs" "No user databases found on this SQL Server instance (clean SQL instance)." "Brak baz użytkownika na tej instancji SQL Server (czysta instancja SQL).")
                } else {
                    (& $locRun "SqlDiagDbNotConnected" "Connect to SQL Server to inspect existing user databases, owners, and farm accounts." "Połącz się z SQL Server, aby zobaczyć istniejące bazy użytkownika, właścicieli i konta farmy.")
                }
                $txtNoDatabasesHint.Visibility = [System.Windows.Visibility]::Visible
            } else {
                $txtNoDatabasesHint.Visibility = [System.Windows.Visibility]::Collapsed
            }

            if ($script:ApplyExecuted) {
                $script:LastApplyChangedBadges = @($changedSummaryItems.ToArray())
                $script:LastApplyNeedsSysAdmin = ($script:LastApplyMeta -and [bool]$script:LastApplyMeta.OptimizeSql -and $optimizeChangedCount -eq 0 -and $optimizeStillWarn)
                & $updatePostApplyStatusBanner
            }
        } finally {
            $script:IsDiagBusy = $false
            $btnRetest.IsEnabled = $true
            $btnApplySql.IsEnabled = $true
            $btnToggleLang.IsEnabled = $true
            & $doEventsWpf
        }
    }

    $pillDatabases.Add_MouseLeftButtonUp({
        if ($tabResults) {
            $tabResults.SelectedIndex = 1
        }
    })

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
        if (-not $script:ApplyExecuted) {
            $txtRemediationStatus.Text = ""
        }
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
            # Capture the baseline state BEFORE running 'Apply on SQL' (only once per dialog session so repeat runs keep the true pre-Apply baseline).
            # If the prior probe was disconnected or couldn't read [model] scoped configs and admin credentials were provided, run a silent pre-probe first.
            if (-not $script:ApplyExecuted) {
                $needPreProbe = ($null -eq $script:LastProbeResult) -or
                    (-not $script:LastProbeResult.SqlConnected) -or
                    ($script:LastProbeResult.SqlMajorNumber -ge 13 -and $script:LastProbeResult.ModelLegacyCe -eq -1 -and (-not [string]::IsNullOrWhiteSpace($admU)))
                if ($needPreProbe) {
                    try {
                        $preSnap = Invoke-SPDatabaseDiagnosticProbe `
                            -TargetServer $TargetServer `
                            -AliasName $AliasName `
                            -ModeNumber $ModeNumber `
                            -EditionCode $EditionCode `
                            -SetupAccount $SetupAccount `
                            -FarmAccount $FarmAccount `
                            -FarmPassword $FarmPassword `
                            -AdminUser $admU `
                            -AdminPassword $admP `
                            -FarmOperation $FarmOperation `
                            -ConfigDbName $ConfigDbName `
                            -AdminDbName $AdminDbName `
                            -CentralAdminPort $CentralAdminPort `
                            -Language $script:CurrentDialogLang
                        if ($preSnap) {
                            $script:PreApplyProbeResult = $preSnap
                        } else {
                            $script:PreApplyProbeResult = $script:LastProbeResult
                        }
                    } catch {
                        $script:PreApplyProbeResult = $script:LastProbeResult
                    }
                } else {
                    $script:PreApplyProbeResult = $script:LastProbeResult
                }
            }

            $epToUse = if (-not [string]::IsNullOrWhiteSpace($AliasName)) { $AliasName } else { $TargetServer }
            # Microsoft least privilege: SharePoint PSConfig creates the Farm Account SQL login automatically
            # (public server role + db_owner on farm DBs) using the Setup Account's securityadmin + dbcreator roles.
            $createFarm = $false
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
            $script:ApplyExecuted = $true
            $prevGrant = if ($script:LastApplyMeta) { [bool]$script:LastApplyMeta.GrantSetup } else { $false }
            $prevOpt   = if ($script:LastApplyMeta) { [bool]$script:LastApplyMeta.OptimizeSql } else { $false }
            $prevFarm  = if ($script:LastApplyMeta) { [bool]$script:LastApplyMeta.CreateFarm } else { $false }
            $script:LastApplyMeta = [pscustomobject]@{
                Timestamp   = (Get-Date).ToString("HH:mm:ss")
                GrantSetup  = ($prevGrant -or $doGrant)
                OptimizeSql = ($prevOpt -or $doOpt)
                CreateFarm  = ($prevFarm -or $createFarm)
            }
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

    # Clamp initial size cleanly to monitor WorkArea so smaller VM screens never overflow
    try {
        $waRect = [System.Windows.SystemParameters]::WorkArea
        if ($waRect -and $waRect.Width -gt 400 -and $waRect.Height -gt 300) {
            $maxW = [Math]::Max(900, ($waRect.Width - 28))
            $maxH = [Math]::Max(600, ($waRect.Height - 28))
            if ($win.Width -gt $maxW)  { $win.Width = $maxW }
            if ($win.Height -gt $maxH) { $win.Height = $maxH }
            if ($win.MinWidth -gt $maxW)  { $win.MinWidth = $maxW }
            if ($win.MinHeight -gt $maxH) { $win.MinHeight = $maxH }
        }
    } catch { $null = $_ }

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
        -FarmOperation $FarmOperation `
        -ConfigDbName $ConfigDbName `
        -AdminDbName $AdminDbName `
        -CentralAdminPort $CentralAdminPort `
        -Language $Language `
        -NonInteractive:$NonInteractive
}
