<#
.SYNOPSIS
    Unified Modern Graphical User Interface (.NET Framework 4.8 WinForms / High-DPI v2) for Microsoft SharePoint Multi-Edition Installer (2010 - Subscription Edition).

.DESCRIPTION
    Provides a single cohesive window with 4 tabs (implementation modularized into scripts/ui/Tab.*.ps1):
      1. Installation Mode & Configuration (Tab.Mode.ps1): OS detection, dropdown language selector (all 49 SharePoint languages from config/languages/*.json), SharePoint language pack flag selector, edition & architecture mode selection, Accounts/Kerberos & SQL Server diagnostics.
      2. .NET 3.5 Source (SxS & Images, Tab.Sxs.ps1): 7-Zip check/preparation, ISO/IMG SxS extraction into build/language subfolders (<Build>_<Lang>), and manual SxS copy.
      3. Component Downloads (Tab.Download.ps1): Dynamic modular catalog from config/links-*.json with category/edition filters, SHA-256 verification, and HTTP download engine.
      4. Installation Progress & Logs (Tab.Install.ps1 + Tab.Logs.ps1): Integrated package preparation and multi-step deployment dashboard, dual progress bars, automatic reboot/AutoLogon handling, and real-time log console.

.EXAMPLE
    . .\scripts\Show-SPInstallerGUI.ps1
    $gui = New-SPInstallerWindow -InitialTabIndex 0

.NOTES
    File Name: Show-SPInstallerGUI.ps1
    Requires:  PowerShell 5.1+, .NET Framework 4.8
    Encoding:  UTF-8 with BOM
#>

param(
    [ValidateSet("", "Mode", "Download", "Sxs", "Install", "Logs")]
    [string]$InitialTab = "",
    [string]$InitialMode = "",
    [string]$InitialLanguage = "",
    [Alias("AutoStart")]
    [switch]$AutoStartDownload
)

$_spIsWindowsHost = ($env:OS -eq 'Windows_NT') -or (-not (Get-Variable -Name IsLinux -ErrorAction SilentlyContinue)) -or (-not $IsLinux)
if ($_spIsWindowsHost) {
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
        Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue
    } catch { $null = $_ }
}

$_spGuiRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
foreach ($_modName in @("SPInstaller.Core.ps1", "SPInstaller.Catalog.ps1", "SPInstaller.SqlDiagnostics.ps1")) {
    $_modCandidate = Join-Path $_spGuiRoot "modules\$_modName"
    if (Test-Path -LiteralPath $_modCandidate) {
        . $_modCandidate
    }
}
foreach ($_uiPartName in @("UI.Controls.ps1", "Tab.Mode.ps1", "Tab.Download.ps1", "Tab.Install.ps1", "Tab.Logs.ps1")) {
    $_uiPartPath = Join-Path $_spGuiRoot "ui\$_uiPartName"
    if (Test-Path -LiteralPath $_uiPartPath) {
        . $_uiPartPath
    } else {
        throw "Required GUI component not found: $_uiPartPath"
    }
}

if (Get-Command Disable-SPConsoleQuickEdit -ErrorAction SilentlyContinue) {
    Disable-SPConsoleQuickEdit
}
if (Get-Command Set-SPConsoleWindowLayout -ErrorAction SilentlyContinue) {
    Set-SPConsoleWindowLayout
}

try {
    if (-not ([System.Management.Automation.PSTypeName]'SPPowerStateHelper').Type) {
        Add-Type -TypeDefinition @"
        using System;
        using System.Runtime.InteropServices;
        public static class SPPowerStateHelper {
            private const uint ES_CONTINUOUS = 0x80000000;
            private const uint ES_SYSTEM_REQUIRED = 0x00000001;

            [DllImport("kernel32.dll", SetLastError = true)]
            private static extern uint SetThreadExecutionState(uint esFlags);

            public static void PreventSleep() {
                try { SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED); } catch {}
            }

            public static void AllowSleep() {
                try { SetThreadExecutionState(ES_CONTINUOUS); } catch {}
            }
        }
"@ -ErrorAction SilentlyContinue
    }
} catch { $null = $_ }

function New-SPInstallerWindow {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    param(
        [array]$Steps,
        [string]$OsCaption = "Windows Server",
        [string]$CurrentAccount = "",
        [string]$InitialMode = "",
        [string]$InitialLanguage = "",
        [string]$LogFilePath = "",
        [ValidateSet("Mode", "Download", "Sxs", "Install", "Logs")]
        [string]$InitialTab = "Mode"
    )

    $parentDir = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).Path }
    $configDir = Join-Path $parentDir "config"
    $languagesDir = Join-Path $configDir "languages"
    $stateDir = if ($StateDir -and -not (Test-SPIsNetworkPath -PathToCheck $StateDir)) {
        $StateDir
    } elseif (Get-Command Resolve-SPStateDirectory -ErrorAction SilentlyContinue) {
        Resolve-SPStateDirectory -ProjectRoot $parentDir -UserHint $CurrentAccount
    } else {
        $st = Join-Path $configDir "state"
        if (-not (Test-Path $st) -and (Test-Path (Join-Path $parentDir ".state"))) {
            $st = Join-Path $parentDir ".state"
        }
        $st
    }
    if (-not (Test-Path $stateDir)) {
        New-Item -ItemType Directory -Path $stateDir -Force -ErrorAction SilentlyContinue | Out-Null
    }
    $localWorkRoot = if (Get-Command Get-SPInstallerLocalWorkRoot -ErrorAction SilentlyContinue) {
        Get-SPInstallerLocalWorkRoot -ProjectRoot $parentDir -UserHint $CurrentAccount
    } else {
        $parentDir
    }
    if (-not (Test-Path -LiteralPath $localWorkRoot -ErrorAction SilentlyContinue)) {
        New-Item -ItemType Directory -Path $localWorkRoot -Force -ErrorAction SilentlyContinue | Out-Null
    }

    $networkSourceRoot = ""
    if ($script:NetworkSourceRoot -and -not [string]::IsNullOrWhiteSpace($script:NetworkSourceRoot)) {
        $networkSourceRoot = [string]$script:NetworkSourceRoot
    } elseif ((Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) -and (Test-SPIsNetworkPath -PathToCheck $parentDir)) {
        $networkSourceRoot = $parentDir
    } elseif (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
        $netInfoObj = Get-SPNetworkSourceInfo -LocalWorkRoot $localWorkRoot
        if ($netInfoObj) {
            if ($netInfoObj.PSObject.Properties["NetworkRoot"] -and $netInfoObj.NetworkRoot) {
                $networkSourceRoot = [string]$netInfoObj.NetworkRoot
            } elseif ($netInfoObj.PSObject.Properties["NetworkSourcePath"] -and $netInfoObj.NetworkSourcePath) {
                $networkSourceRoot = [string]$netInfoObj.NetworkSourcePath
            }
        }
    }

    $installerVerObj = if ($script:InstallerVersionInfo) {
        $script:InstallerVersionInfo
    } elseif (Get-Command Get-SPInstallerVersionInfo -ErrorAction SilentlyContinue) {
        Get-SPInstallerVersionInfo -RootPath $parentDir
    } else {
        [PSCustomObject]@{ Version = "2.5.0" }
    }
    $installerVersion = if ($installerVerObj -and $installerVerObj.Version) { [string]$installerVerObj.Version } else { "2.5.0" }

    $spEditionStateFile = Join-Path $stateDir "selected_sp_edition.txt"
    $initialSpEdition = "SPF2013"
    if (Test-Path -LiteralPath $spEditionStateFile) {
        try {
            $savedEd = (Get-Content -LiteralPath $spEditionStateFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToUpper()
            if ($savedEd -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013", "SPS2016", "SPS2019", "SPSSE")) {
                $initialSpEdition = $savedEd
            }
        } catch { $null = $_ }
    } elseif (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try {
            $earlyGuiSettings = Get-SPInstallerSettings -StateDir $stateDir
            if ($earlyGuiSettings -and $earlyGuiSettings.SpEdition) {
                $savedEd = ([string](@($earlyGuiSettings.SpEdition)[0])).Trim().ToUpper()
                if ($savedEd -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013", "SPS2016", "SPS2019", "SPSSE")) {
                    $initialSpEdition = $savedEd
                }
            }
        } catch { $null = $_ }
    }
    $edInfoInit = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
        Get-SPEditionInfo -EditionCode $initialSpEdition
    } else {
        [PSCustomObject]@{ Code = "SPF2013"; Title = "Microsoft SharePoint Foundation 2013"; ShortTitle = "SharePoint Foundation 2013"; FolderName = "SharePointFundation2013"; DlSubfolder = "sharePointFundation-2013"; LinksFileName = "links-sp-fundation-2013.json" }
    }
    $spFolderName = $edInfoInit.FolderName
    $spDlSubfolder = if ($edInfoInit.PSObject.Properties['DlSubfolder'] -and $edInfoInit.DlSubfolder) { $edInfoInit.DlSubfolder } else { "sharePointFundation-2013" }
    $linksFile = Join-Path $configDir $edInfoInit.LinksFileName

    $unpackedDir = Join-Path $localWorkRoot "InstallersUnpacked"
    $localUnpackedDir = $unpackedDir
    $spDir = Join-Path $localWorkRoot $spFolderName
    $localSpDir = $spDir

    $isNetShareAvailableInit = $false
    if (-not [string]::IsNullOrWhiteSpace($networkSourceRoot) -and (Test-Path -LiteralPath $networkSourceRoot -ErrorAction SilentlyContinue)) {
        $isNetShareAvailableInit = $true
        $dlDir = Join-Path $networkSourceRoot "DL"
        $isShareWritable = if (Get-Command Test-SPDirectoryWritable -ErrorAction SilentlyContinue) {
            Test-SPDirectoryWritable -DirectoryPath $dlDir
        } else {
            $false
        }
        $localDlDir = if ($isShareWritable) { $dlDir } else { Join-Path $localWorkRoot "DL" }
    } else {
        $dlDir = Join-Path $localWorkRoot "DL"
        $isShareWritable = $false
        $localDlDir = $dlDir
    }
    if (Get-Command Ensure-SPInstallerPublicShortcuts -ErrorAction SilentlyContinue) {
        Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $localWorkRoot
    }

    $langStateFile = Join-Path $stateDir "install_language.txt"
    $modeStateFile = Join-Path $stateDir "install_mode.txt"

    # Enable TLS 1.2
    try {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    } catch { $null = $_ }

    # Initialize High-DPI v2 rendering for .NET Framework 4.8
    try {
        $dpiSource = @"
        using System;
        using System.Runtime.InteropServices;
        public static class DpiAwarenessHelper {
            [DllImport("user32.dll", SetLastError = true)]
            public static extern bool SetProcessDpiAwarenessContext(IntPtr dpiContext);
            [DllImport("shcore.dll", SetLastError = true)]
            public static extern int SetProcessDpiAwareness(int awareness);
            [DllImport("user32.dll", SetLastError = true)]
            public static extern bool SetProcessDPIAware();

            public static void InitializeDpi() {
                try {
                    if (SetProcessDpiAwarenessContext((IntPtr)(-4))) return;
                } catch {}
                try {
                    if (SetProcessDpiAwareness(2) == 0) return;
                } catch {}
                try {
                    SetProcessDPIAware();
                } catch {}
            }
        }
"@
        if (-not ([System.Management.Automation.PSTypeName]'DpiAwarenessHelper').Type) {
            Add-Type -TypeDefinition $dpiSource -ErrorAction SilentlyContinue
        }
        if (([System.Management.Automation.PSTypeName]'DpiAwarenessHelper').Type) {
            [DpiAwarenessHelper]::InitializeDpi()
        }
    } catch { $null = $_ }

    # Define custom double-buffered download progress bar with left-aligned item name and right-aligned percentages & transfer speed
    try {
        $richPbSource = @"
        using System;
        using System.Drawing;
        using System.Drawing.Drawing2D;
        using System.Windows.Forms;

        public class RichDownloadProgressBar : Control {
            private int _minimum = 0;
            private int _maximum = 10000;
            private int _value = 0;
            private double _itemPercent = 0.0;
            private string _leftText = "";
            private string _rightText = "";

            public int Minimum {
                get { return _minimum; }
                set { _minimum = value; this.Invalidate(); }
            }
            public int Maximum {
                get { return _maximum; }
                set { _maximum = Math.Max(1, value); this.Invalidate(); }
            }
            public int Value {
                get { return _value; }
                set {
                    _value = Math.Max(_minimum, Math.Min(_maximum, value));
                    if (_maximum > _minimum) {
                        _itemPercent = ((double)(_value - _minimum) * 100.0) / (double)(_maximum - _minimum);
                    }
                    this.Invalidate();
                }
            }
            public double ItemPercent {
                get { return _itemPercent; }
                set {
                    _itemPercent = Math.Max(0.0, Math.Min(100.0, value));
                    _value = _minimum + (int)Math.Round((_itemPercent / 100.0) * (_maximum - _minimum));
                    this.Invalidate();
                }
            }
            public string LeftText {
                get { return _leftText ?? ""; }
                set { _leftText = value ?? ""; this.Invalidate(); }
            }
            public string RightText {
                get { return _rightText ?? ""; }
                set { _rightText = value ?? ""; this.Invalidate(); }
            }

            private Font _ownedFont;

            public RichDownloadProgressBar() {
                this.SetStyle(
                    ControlStyles.UserPaint |
                    ControlStyles.AllPaintingInWmPaint |
                    ControlStyles.OptimizedDoubleBuffer |
                    ControlStyles.ResizeRedraw,
                    true
                );
                _ownedFont = new Font("Segoe UI Semibold", 8.5f, FontStyle.Bold);
                this.Font = _ownedFont;
                this.Size = new Size(1176, 24);
            }

            protected override void Dispose(bool disposing) {
                if (disposing && _ownedFont != null) {
                    _ownedFont.Dispose();
                    _ownedFont = null;
                }
                base.Dispose(disposing);
            }

            public void SetProgressState(double itemPercent, string leftText, string rightText) {
                _itemPercent = Math.Max(0.0, Math.Min(100.0, itemPercent));
                _value = _minimum + (int)Math.Round((_itemPercent / 100.0) * (_maximum - _minimum));
                _leftText = leftText ?? "";
                _rightText = rightText ?? "";
                this.Invalidate();
                if (this.IsHandleCreated) {
                    this.Update();
                }
            }

            private void DrawOverlayStrings(Graphics g, Brush textBrush, RectangleF leftRect, RectangleF rightRect) {
                if (!string.IsNullOrEmpty(_leftText) && leftRect.Width > 4f) {
                    using (StringFormat sfL = new StringFormat(StringFormatFlags.NoWrap)) {
                        sfL.Alignment = StringAlignment.Near;
                        sfL.LineAlignment = StringAlignment.Center;
                        sfL.Trimming = StringTrimming.EllipsisCharacter;
                        g.DrawString(_leftText, this.Font, textBrush, leftRect, sfL);
                    }
                }
                if (!string.IsNullOrEmpty(_rightText) && rightRect.Width > 4f) {
                    using (StringFormat sfR = new StringFormat(StringFormatFlags.NoWrap)) {
                        sfR.Alignment = StringAlignment.Far;
                        sfR.LineAlignment = StringAlignment.Center;
                        g.DrawString(_rightText, this.Font, textBrush, rightRect, sfR);
                    }
                }
            }

            protected override void OnPaint(PaintEventArgs e) {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.None;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

                int w = this.ClientSize.Width;
                int h = this.ClientSize.Height;
                if (w <= 0 || h <= 0) return;

                Rectangle fullRect = new Rectangle(0, 0, w, h);
                int fillW = (int)Math.Round((w * _itemPercent) / 100.0);
                if (fillW < 0) fillW = 0;
                if (fillW > w) fillW = w;

                Rectangle fillRect = new Rectangle(0, 0, fillW, h);
                Rectangle emptyRect = new Rectangle(fillW, 0, w - fillW, h);

                using (SolidBrush bgBrush = new SolidBrush(Color.FromArgb(226, 232, 240))) {
                    g.FillRectangle(bgBrush, fullRect);
                }

                if (fillW > 0) {
                    using (LinearGradientBrush fillBrush = new LinearGradientBrush(
                        new Rectangle(0, 0, Math.Max(1, fillW), h),
                        Color.FromArgb(2, 132, 199),
                        Color.FromArgb(0, 114, 198),
                        LinearGradientMode.Vertical)) {
                        g.FillRectangle(fillBrush, fillRect);
                    }
                }

                float padX = 8f;
                float rightW = 0f;
                if (!string.IsNullOrEmpty(_rightText)) {
                    SizeF rMeasure = g.MeasureString(_rightText, this.Font);
                    rightW = rMeasure.Width + 12f;
                }

                RectangleF leftRect = new RectangleF(padX, 0f, Math.Max(0f, (float)w - (padX * 2f) - rightW), (float)h);
                RectangleF rightRect = new RectangleF(padX, 0f, Math.Max(0f, (float)w - (padX * 2f)), (float)h);

                if (fillW > 0) {
                    g.SetClip(fillRect);
                    using (SolidBrush whiteBrush = new SolidBrush(Color.White)) {
                        DrawOverlayStrings(g, whiteBrush, leftRect, rightRect);
                    }
                }
                if (fillW < w) {
                    g.SetClip(emptyRect);
                    using (SolidBrush darkBrush = new SolidBrush(Color.FromArgb(15, 23, 42))) {
                        DrawOverlayStrings(g, darkBrush, leftRect, rightRect);
                    }
                }

                g.ResetClip();

                using (Pen borderPen = new Pen(Color.FromArgb(148, 163, 184), 1)) {
                    g.DrawRectangle(borderPen, 0, 0, w - 1, h - 1);
                }
            }
        }
"@
        if (-not ([System.Management.Automation.PSTypeName]'RichDownloadProgressBar').Type) {
            Add-Type -TypeDefinition $richPbSource -ReferencedAssemblies System.Windows.Forms, System.Drawing -ErrorAction SilentlyContinue
        }

        $dlRowComparerSource = @"
        using System;
        using System.Collections;
        using System.Windows.Forms;

        public class SPDownloadGridRowComparer : IComparer {
            public int Compare(object x, object y) {
                DataGridViewRow rx = x as DataGridViewRow;
                DataGridViewRow ry = y as DataGridViewRow;
                if (rx == null || ry == null) return 0;

                bool cx = false;
                bool cy = false;
                if (rx.Cells.Count > 0 && rx.Cells[0].Value is bool) cx = (bool)rx.Cells[0].Value;
                if (ry.Cells.Count > 0 && ry.Cells[0].Value is bool) cy = (bool)ry.Cells[0].Value;

                if (cx != cy) {
                    return cx ? -1 : 1;
                }

                int ix = (rx.Cells.Count > 0 && rx.Cells[0].Tag is int) ? (int)rx.Cells[0].Tag : rx.Index;
                int iy = (ry.Cells.Count > 0 && ry.Cells[0].Tag is int) ? (int)ry.Cells[0].Tag : ry.Index;
                return ix.CompareTo(iy);
            }
        }
"@
        if (-not ([System.Management.Automation.PSTypeName]'SPDownloadGridRowComparer').Type) {
            Add-Type -TypeDefinition $dlRowComparerSource -ReferencedAssemblies System.Windows.Forms -ErrorAction SilentlyContinue
        }
    } catch { $null = $_ }

    # Detect actual Windows OS UI language (InstalledUICulture / Get-UICulture, NOT regional Get-Culture!)
    $detectedOsUiCulture = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "" }
    if ([string]::IsNullOrWhiteSpace($detectedOsUiCulture)) {
        $detectedOsUiCulture = try { (Get-UICulture).Name } catch { "en-US" }
    }
    if ([string]::IsNullOrWhiteSpace($detectedOsUiCulture)) {
        $detectedOsUiCulture = "en-US"
    }

    # Load lightweight 49-locale catalog (O(1) static metadata; full JSON strings are loaded lazily on demand)
    $availableLanguages = @()
    $languageMap = @{}
    if (Get-Command Get-SPLanguagesCatalog -ErrorAction SilentlyContinue) {
        $catBundle = Get-SPLanguagesCatalog -LanguagesDir $languagesDir
        $availableLanguages = if ($catBundle -is [hashtable] -or ($catBundle -and $catBundle.PSObject.Properties["List"])) {
            @($catBundle.List)
        } else {
            @($catBundle)
        }
        foreach ($langMeta in $availableLanguages) {
            if ($langMeta -and $langMeta.culture) {
                $languageMap[$langMeta.culture.ToLowerInvariant()] = $langMeta
            }
        }
    } elseif (Test-Path $languagesDir) {
        $langFiles = @(Get-ChildItem -Path $languagesDir -Filter "*.json" -File -ErrorAction SilentlyContinue | Sort-Object Name)
        foreach ($lf in $langFiles) {
            try {
                $rawLang = Get-Content -Path $lf.FullName -Raw -Encoding UTF8
                $langObj = ConvertFrom-Json -InputObject $rawLang
                if ($langObj -and $langObj.culture) {
                    $availableLanguages += $langObj
                    $languageMap[$langObj.culture.ToLower()] = $langObj
                }
            } catch { $null = $_ }
        }
    }

    # Helper to normalize any language code (e.g. "EN", "PL", "en-US", "pl-PL") to a valid culture in $languageMap
    $NormalizeCultureCode = {
        param([string]$Code, [string]$DefaultCulture)
        if ([string]::IsNullOrWhiteSpace($Code)) { return $DefaultCulture }
        if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) {
            return (Resolve-SPLanguageCulture -Culture $Code -LanguagesDir $languagesDir -DefaultCulture $DefaultCulture)
        }
        $c = $Code.Trim()
        if ($c -ieq "PL") { return "pl-PL" }
        if ($c -ieq "EN") { return "en-US" }
        if ($languageMap.ContainsKey($c.ToLower())) {
            return $languageMap[$c.ToLower()].culture
        }
        $prefix = ($c -split '-')[0].ToLower()
        foreach ($k in $languageMap.Keys) {
            if (($k -split '-')[0] -eq $prefix) {
                return $languageMap[$k].culture
            }
        }
        return $DefaultCulture
    }

    $defaultOsCulture = & $NormalizeCultureCode $detectedOsUiCulture "en-US"

    # Determine initial language from parameter, $env:SP_INSTALL_LANG, saved settings/install_language.txt, or detected Windows OS UI language
    $resolvedInitialCulture = if (Get-Command Resolve-SPUiLanguage -ErrorAction SilentlyContinue) {
        Resolve-SPUiLanguage -ExplicitLanguage $InitialLanguage -StateDir $stateDir -DefaultCulture $defaultOsCulture
    } else {
        ""
    }
    if ([string]::IsNullOrWhiteSpace($resolvedInitialCulture)) {
        if (-not [string]::IsNullOrWhiteSpace($InitialLanguage)) {
            $resolvedInitialCulture = & $NormalizeCultureCode $InitialLanguage $defaultOsCulture
        } elseif (Test-Path $langStateFile) {
            try {
                $savedLangRaw = (Get-Content $langStateFile -Raw -Encoding UTF8).Trim()
                if ($savedLangRaw) {
                    $resolvedInitialCulture = & $NormalizeCultureCode $savedLangRaw $defaultOsCulture
                }
            } catch { $null = $_ }
        }
    }
    if ([string]::IsNullOrWhiteSpace($resolvedInitialCulture)) {
        $resolvedInitialCulture = $defaultOsCulture
    }

    # Put detected OS language, en-US, and pl-PL at the top of the list, followed by all other languages sorted by English name
    $sortedLanguages = @()
    $priorityCultures = @($defaultOsCulture, "en-US", "pl-PL") | Select-Object -Unique
    foreach ($pc in $priorityCultures) {
        if ($languageMap.ContainsKey($pc.ToLower())) {
            $sortedLanguages += $languageMap[$pc.ToLower()]
        }
    }
    foreach ($lo in ($availableLanguages | Sort-Object nameEn)) {
        if ($sortedLanguages.culture -notcontains $lo.culture) {
            $sortedLanguages += $lo
        }
    }

    # Detect Windows Server / Client version (WS2012R2, WS2016, WS2019, WS2022, WS2025, WIN7SP1, WIN81, WIN10, WIN11)
    $osCim = try { Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue } catch { $null = $_ }
    $osBuild = if ($osCim -and $osCim.BuildNumber) { [int]$osCim.BuildNumber } else { 9600 }
    $osProdType = if ($osCim -and $osCim.ProductType) { [int]$osCim.ProductType } else { 3 }
    $detectedOsCode = if (Get-Command Resolve-SPDetectedOsCode -ErrorAction SilentlyContinue) {
        Resolve-SPDetectedOsCode -OsCaption $OsCaption -OsBuild $osBuild -ProductType $osProdType
    } elseif ($osProdType -eq 1 -or ($OsCaption -notmatch "Server" -and $OsCaption -match "Windows\s*(7|8|10|11)")) {
        if ($osBuild -ge 22000 -or $OsCaption -match "Windows\s*11") { "WIN11" }
        elseif ($osBuild -ge 10240 -or $OsCaption -match "Windows\s*10") { "WIN10" }
        elseif ($osBuild -ge 9200 -or $OsCaption -match "Windows\s*8") { "WIN81" }
        else { "WIN7SP1" }
    } elseif ($OsCaption -match "2025" -or $osBuild -ge 26100) {
        "WS2025"
    } elseif ($OsCaption -match "2022" -or $osBuild -ge 20348) {
        "WS2022"
    } elseif ($OsCaption -match "2019" -or $osBuild -eq 17763) {
        "WS2019"
    } elseif ($OsCaption -match "2016" -or $osBuild -eq 14393) {
        "WS2016"
    } else {
        "WS2012R2"
    }

    # Detect Active Directory Domain Membership & Domain Name dynamically (no hardcoded domain)
    $accModPath = Join-Path $PSScriptRoot "modules\SPInstaller.Accounts.ps1"
    if (-not (Get-Command Get-SPDomainDetectionInfo -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $accModPath)) {
        try { . $accModPath } catch { $null = $_ }
    }
    $isDomainJoined = $false
    $isDomainController = $false
    $detectedDomainFqdn = ""
    $detectedDomainNetBios = ""
    if (Get-Command Get-SPDomainDetectionInfo -ErrorAction SilentlyContinue) {
        $domInfoStartup = Get-SPDomainDetectionInfo
        $isDomainJoined = [bool]$domInfoStartup.IsDomainJoined
        $isDomainController = [bool]$domInfoStartup.IsDomainController
        $detectedDomainFqdn = [string]$domInfoStartup.DomainFqdn
        $detectedDomainNetBios = [string]$domInfoStartup.DomainNetBios
    } else {
        try {
            $csStartup = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
            if ($csStartup) {
                $isDomainJoined = [bool]$csStartup.PartOfDomain
                $isDomainController = ([int]$csStartup.DomainRole -ge 4)
                if ($isDomainJoined -and $csStartup.Domain) {
                    $detectedDomainFqdn = [string]$csStartup.Domain
                    $candEnvDom = [string]$env:USERDOMAIN
                    $detectedDomainNetBios = if ($candEnvDom -and ($candEnvDom -ine $env:COMPUTERNAME) -and ($candEnvDom -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
                        $candEnvDom
                    } else {
                        ($detectedDomainFqdn.Split('.')[0]).ToUpperInvariant()
                    }
                }
            }
        } catch { $null = $_ }
    }

    if ($CurrentAccount -match '^([^\\]+)\\(.+)$') {
        $accDomInit = $matches[1]
        $shortUsr = $matches[2]
        if ($isDomainController -and $detectedDomainNetBios -and $accDomInit -ine "NT AUTHORITY" -and $accDomInit -ine "BUILTIN" -and $accDomInit -ine $detectedDomainNetBios) {
            $CurrentAccount = "$detectedDomainNetBios\$shortUsr"
        } elseif ($accDomInit -ne "." -and $accDomInit -ine $env:COMPUTERNAME -and $accDomInit -ine "NT AUTHORITY" -and $accDomInit -ine "BUILTIN" -and ((-not $isDomainJoined) -or ($detectedDomainNetBios -and $accDomInit -ine $detectedDomainNetBios))) {
            $CurrentAccount = if ($isDomainJoined -and $detectedDomainNetBios) {
                "$detectedDomainNetBios\$shortUsr"
            } else {
                try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { ".\Administrator" }
            }
        }
    } elseif ($isDomainController -and $detectedDomainNetBios -and -not [string]::IsNullOrWhiteSpace($CurrentAccount)) {
        $CurrentAccount = "$detectedDomainNetBios\$($CurrentAccount.Trim())"
    }

    # Detect .NET Framework release
    $ndpKey = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
    $netRelease = if ($ndpKey -and $ndpKey.Release) { [int]$ndpKey.Release } else { 0 }
    $netDesc = if ($netRelease -ge 528040) { ".NET Framework 4.8" }
               elseif ($netRelease -ge 461808) { ".NET Framework 4.7.2" }
               elseif ($netRelease -ge 394802) { ".NET Framework 4.6.2" }
               elseif ($netRelease -ge 378389) { ".NET Framework 4.5" }
               else { ".NET CLR $($PSVersionTable.CLRVersion)" }

    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop

    try {
        [System.Windows.Forms.Application]::EnableVisualStyles()
        [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)
    } catch { $null = $_ }


    # --- MAIN APPLICATION WINDOW ---
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Microsoft SharePoint Unified Installer"
    $defaultClientW = 1220
    $defaultClientH = 915
    $minFormW = 1060
    $minFormH = 750
    try {
        $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
        if ($wa.Width -gt 0 -and ($wa.Width - 16) -lt $defaultClientW) {
            $defaultClientW = [Math]::Max(980, ($wa.Width - 16))
            $minFormW = [Math]::Min($minFormW, $wa.Width)
        }
        if ($wa.Height -gt 0 -and ($wa.Height - 36) -lt $defaultClientH) {
            $defaultClientH = [Math]::Max(680, ($wa.Height - 36))
            $minFormH = [Math]::Min($minFormH, $wa.Height)
        }
    } catch { $null = $_ }
    $form.MinimumSize = New-Object System.Drawing.Size($minFormW, $minFormH)
    $form.ClientSize = New-Object System.Drawing.Size($defaultClientW, $defaultClientH)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
    $form.MaximizeBox = $true
    $form.MinimizeBox = $true
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $form.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Dpi
    Enable-ControlDoubleBuffering $form

    # --- HEADER PANEL (SharePoint Blue #0072C6) ---
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Size = New-Object System.Drawing.Size(1220, 88)
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 88
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(0, 114, 198)

    # Main SharePoint Edition Dropdown Menu in place of the static first-line header title
    $ctxHeaderEdition = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxHeaderEdition.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10, [System.Drawing.FontStyle]::Bold)
    $edCatalogList = if (Get-Command Get-SPEditionCatalog -ErrorAction SilentlyContinue) {
        @(Get-SPEditionCatalog)
    } else {
        @($edInfoInit)
    }
    foreach ($edObj in $edCatalogList) {
        $miEd = New-Object System.Windows.Forms.ToolStripMenuItem("$($edObj.Title)   [$($edObj.FolderName)]")
        $miEd.Tag = $edObj.Code
        $miEd.Checked = ($edObj.Code -ieq $initialSpEdition)
        $miEd.Add_Click({
            param($srcObj, $e)
            try {
                if ($script:ActiveGUIController -and $srcObj -and $srcObj.Tag) {
                    $script:ActiveGUIController.SetSpEdition([string]$srcObj.Tag)
                }
            } catch {
                $null = $_
            }
        })
        $null = $ctxHeaderEdition.Items.Add($miEd)
    }

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = "$($edInfoInit.Title) $([char]0x25BE)"
    $lblTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 13.5, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = [System.Drawing.Color]::White
    $lblTitle.Location = New-Object System.Drawing.Point(16, 6)
    $lblTitle.AutoSize = $true
    $lblTitle.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlHeader.Controls.Add($lblTitle)

    $lblTitle.Add_Click({
        try {
            $c = $script:ActiveGUIController
            if ($c -and $c.CtxHeaderEdition -and $c.LblTitle) {
                $c.CtxHeaderEdition.Show($c.LblTitle, 0, $c.LblTitle.Height)
            }
        } catch {
            $null = $_
        }
    })

    $lblSubTitle = New-Object System.Windows.Forms.Label
    $lblSubTitle.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSubTitle.ForeColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $lblSubTitle.Location = New-Object System.Drawing.Point(18, 34)
    $lblSubTitle.AutoSize = $true
    $pnlHeader.Controls.Add($lblSubTitle)

    $lblBadges = New-Object System.Windows.Forms.Label
    $lblBadges.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblBadges.ForeColor = [System.Drawing.Color]::FromArgb(254, 240, 138)
    $lblBadges.Location = New-Object System.Drawing.Point(18, 58)
    $lblBadges.Size = New-Object System.Drawing.Size(780, 20)
    $lblBadges.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlHeader.Controls.Add($lblBadges)

    $lblNetBadge = New-Object System.Windows.Forms.Label
    $lblNetBadge.Text = "[*] Modern WinForms | $netDesc | High-DPI v2"
    $lblNetBadge.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8, [System.Drawing.FontStyle]::Bold)
    $lblNetBadge.ForeColor = [System.Drawing.Color]::FromArgb(186, 230, 253)
    $lblNetBadge.Location = New-Object System.Drawing.Point(720, 10)
    $lblNetBadge.Size = New-Object System.Drawing.Size(480, 20)
    $lblNetBadge.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblNetBadge.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $pnlHeader.Controls.Add($lblNetBadge)

    # Dropdown button in header for language selection
    $btnHeaderLang = New-Object System.Windows.Forms.Button
    $btnHeaderLang.Size = New-Object System.Drawing.Size(230, 32)
    $btnHeaderLang.Location = New-Object System.Drawing.Point(970, 42)
    $btnHeaderLang.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnHeaderLang.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnHeaderLang.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(186, 230, 253)
    $btnHeaderLang.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnHeaderLang.ForeColor = [System.Drawing.Color]::White
    $btnHeaderLang.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnHeaderLang.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlHeader.Controls.Add($btnHeaderLang)

    $ctxHeaderLang = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxHeaderLang.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # --- FOOTER PANEL ---
    $pnlFooter = New-Object System.Windows.Forms.Panel
    $pnlFooter.Size = New-Object System.Drawing.Size(1220, 48)
    $pnlFooter.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlFooter.Height = 48
    $pnlFooter.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $pnlFooter.Padding = New-Object System.Windows.Forms.Padding(16, 8, 16, 8)

    $lblFooterUser = New-Object System.Windows.Forms.Label
    $lblFooterUser.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblFooterUser.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblFooterUser.Location = New-Object System.Drawing.Point(16, 14)
    $lblFooterUser.AutoSize = $true
    $lblFooterUser.AutoEllipsis = $true
    $pnlFooter.Controls.Add($lblFooterUser)

    $btnSupport = New-Object System.Windows.Forms.Button
    $btnSupport.Size = New-Object System.Drawing.Size(160, 30)
    $btnSupport.Location = New-Object System.Drawing.Point(925, 9)
    $btnSupport.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnSupport.BackColor = [System.Drawing.Color]::FromArgb(255, 251, 235)
    $btnSupport.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $btnSupport.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnSupport.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSupport.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $btnSupport.FlatAppearance.MouseOverBackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $btnSupport.FlatAppearance.MouseDownBackColor = [System.Drawing.Color]::FromArgb(253, 230, 138)
    $btnSupport.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnSupport.Text = "Buy me a coffee"
    $btnSupport.UseMnemonic = $false
    if (Get-Command New-SPBuyCoffeeIconBitmap -ErrorAction SilentlyContinue) {
        try {
            $btnSupport.Image = New-SPBuyCoffeeIconBitmap -Size 16
            $btnSupport.ImageAlign = [System.Drawing.ContentAlignment]::MiddleLeft
            $btnSupport.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
            $btnSupport.TextImageRelation = [System.Windows.Forms.TextImageRelation]::ImageBeforeText
            $btnSupport.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 0)
        } catch { $null = $_ }
    }
    $pnlFooter.Controls.Add($btnSupport)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Size = New-Object System.Drawing.Size(100, 30)
    $btnClose.Location = New-Object System.Drawing.Point(1095, 9)
    $btnClose.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnClose.BackColor = [System.Drawing.Color]::White
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClose.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnClose.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlFooter.Controls.Add($btnClose)
    $btnSupport.BringToFront()
    $btnClose.BringToFront()

    # --- TABCONTROL ---
    $tabControl = New-Object System.Windows.Forms.TabControl
    $tabControl.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tabControl.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.5, [System.Drawing.FontStyle]::Bold)
    $tabControl.Padding = New-Object System.Drawing.Point(14, 8)

    $form.Controls.Add($pnlHeader)
    $form.Controls.Add($pnlFooter)
    $form.Controls.Add($tabControl)
    $tabControl.BringToFront()


    # Build Tab UI controls via modular scripts/ui/Tab.*.ps1 components (dot-sourced in local scope)
    . Initialize-SPGuiTabModeControls
    . Initialize-SPGuiTabDownloadControls
    . Initialize-SPGuiTabInstallControls

    # Pre-load catalog items from modular links-*.json manifests in canonical installation pipeline order
    $catalogItems = @()
    try {
        $allRaw = @(if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
            Get-SPLinksManifestItems -ConfigDir $configDir -EditionCode $initialSpEdition -PreferredOsCode $detectedOsCode
        } elseif (Test-Path $linksFile) {
            $rawJson = Get-Content -Path $linksFile -Raw -Encoding UTF8
            $parsedJson = ConvertFrom-Json -InputObject $rawJson
            if ($parsedJson.PSObject.Properties['items']) { $parsedJson.items } else { $parsedJson }
        })
        if ($allRaw.Count -gt 0) {
            $validRaw = @($allRaw | Where-Object { $null -ne $_ -and $_.PSObject.Properties['category'] })
            foreach ($ci in $validRaw) {
                if (-not $ci.PSObject.Properties['cultureCodes'] -and $ci.PSObject.Properties['culture'] -and $ci.culture) {
                    $ci | Add-Member -MemberType NoteProperty -Name "cultureCodes" -Value @([string]$ci.culture) -Force
                }
            }
            $catalogItems = $validRaw
        }
    } catch { $null = $_ }
    $isDlNetworkPath = if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) {
        Test-SPIsNetworkPath -PathToCheck $dlDir
    } else {
        ([string]$dlDir).StartsWith("\\")
    }
    if (-not $isDlNetworkPath -and $isShareWritable -and $catalogItems.Count -gt 0 -and (Get-Command Remove-SPNonCatalogItemsFromDl -ErrorAction SilentlyContinue)) {
        $allEdItems = if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
            @(Get-SPLinksManifestItems -ConfigDir $configDir -IncludeAllEditions)
        } else { $catalogItems }
        $null = Remove-SPNonCatalogItemsFromDl -DlDir $dlDir -CatalogItems $allEdItems
    }

    $savedLangStGui = $null
    if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { $savedLangStGui = Get-SPInstallerSettings -StateDir $stateDir } catch { $savedLangStGui = $null }
    }
    $baseSpLangStateFile = Join-Path $stateDir "base_sp_language.txt"
    $baseSpLanguage = "en-US"
    if ($savedLangStGui -and -not [string]::IsNullOrWhiteSpace([string]$savedLangStGui.BaseSpLanguage)) {
        $baseSpLanguage = & $NormalizeCultureCode ([string]$savedLangStGui.BaseSpLanguage).Trim() "en-US"
    } elseif (Test-Path $baseSpLangStateFile) {
        try {
            $savedBaseRaw = (Get-Content $baseSpLangStateFile -Raw -Encoding UTF8).Trim()
            if ($savedBaseRaw) {
                $baseSpLanguage = & $NormalizeCultureCode $savedBaseRaw "en-US"
            }
        } catch { $null = $_ }
    }

    $spLangsStateFile = Join-Path $stateDir "selected_sp_languages.txt"
    $selectedSpLanguages = @{}
    if ($savedLangStGui -and $savedLangStGui.PSObject.Properties['SelectedSpLanguages'] -and $null -ne $savedLangStGui.SelectedSpLanguages) {
        foreach ($sl in @($savedLangStGui.SelectedSpLanguages)) {
            $cleanSl = ([string]$sl).Trim().ToLower()
            if ($cleanSl -and $cleanSl -ne $baseSpLanguage.ToLower()) {
                $selectedSpLanguages[$cleanSl] = $true
            }
        }
    } elseif (Test-Path $spLangsStateFile) {
        try {
            $savedSpLangs = @(Get-Content $spLangsStateFile -ErrorAction SilentlyContinue)
            foreach ($sl in $savedSpLangs) {
                $cleanSl = $sl.Trim().ToLower()
                if ($cleanSl -and $cleanSl -ne $baseSpLanguage.ToLower()) {
                    $selectedSpLanguages[$cleanSl] = $true
                }
            }
        } catch { $null = $_ }
    } elseif (-not [string]::IsNullOrWhiteSpace($resolvedInitialCulture) -and $resolvedInitialCulture -ine $baseSpLanguage) {
        $selectedSpLanguages[$resolvedInitialCulture.ToLower()] = $true
    }
    $null = $selectedSpLanguages.Remove($baseSpLanguage.ToLower())

    # ==============================================================================
    # CONTROLLER OBJECT (HOLDS ALL STATE, CONTROLS, PATHS & METHODS)
    # ==============================================================================
    $controller = [PSCustomObject]@{
        Form                = $form
        Disposables         = (New-SPGuiDisposableRegistry)
        BgWorkers           = (New-Object 'System.Collections.Generic.List[object]')
        PnlHeader           = $pnlHeader
        CtxHeaderEdition    = $ctxHeaderEdition
        SpEdition           = $initialSpEdition
        SpEditionTitle      = $edInfoInit.Title
        SpShortTitle        = $edInfoInit.ShortTitle
        SpFolderName        = $spFolderName
        SpDlSubfolder       = $spDlSubfolder
        SpEditionStateFile  = $spEditionStateFile
        LblTitle            = $lblTitle
        LblSubTitle         = $lblSubTitle
        BadgesLabel         = $lblBadges
        BtnHeaderLang       = $btnHeaderLang
        CtxHeaderLang       = $ctxHeaderLang
        PnlFooter           = $pnlFooter
        LblFooterUser       = $lblFooterUser
        BtnSupport          = $btnSupport
        CloseButton         = $btnClose
        TabControl          = $tabControl
        TabMode             = $tabMode
        TabSxs              = $tabSxs
        TabDownload         = $tabDownload
        TabInstall          = $tabInstall

        # Tab 1 controls
        GrpSys              = $grpSys
        LblOsPick           = $lblOsPick
        RbOs2012            = $rbOs2012
        RbOs2016            = $rbOs2016
        RbOs2019            = $rbOs2019
        RbOs2022            = $rbOs2022
        RbOs2025            = $rbOs2025
        RbOsWin7            = $rbOsWin7
        RbOsWin81           = $rbOsWin81
        RbOsWin10           = $rbOsWin10
        RbOsWin11           = $rbOsWin11
        LblOsCompatBanner   = $lblOsCompatBanner
        BtnUnlockVariantSys = $btnUnlockVariantSys
        LblLangPick         = $lblLangPick
        CmbLang             = $cmbLang
        GrpSpLangs          = $grpSpLangs
        LangToolTip         = $langToolTip
        GridOrderedLangs    = $gridOrderedLangs
        LangTileControls    = $langTileControls
        LangTileBitmaps     = $langTileBitmaps
        BaseSpLanguage      = $baseSpLanguage
        BaseSpLangStateFile = $baseSpLangStateFile
        CtxBaseSpLang       = $ctxBaseSpLang
        SelectedSpLanguages = $selectedSpLanguages
        SpLangsStateFile    = $spLangsStateFile
        RbLangPl            = $null
        RbLangEn            = $null
        GrpArch             = $grpArch
        PbMode1             = $pbMode1
        PbMode2             = $pbMode2
        PbMode3             = $pbMode3
        RbComplete          = $rbComplete
        LblCompleteDesc     = $lblCompleteDesc
        RbStandalone        = $rbStandalone
        LblStandaloneDesc   = $lblStandaloneDesc
        RbSingleServer      = $rbSingleServer
        LblSingleDesc       = $lblSingleDesc
        GrpFarm             = $grpFarm
        LblInstallLoc       = $lblInstallLoc
        TxtInstallLoc       = $txtInstallLoc
        BtnBrowseInstallLoc = $btnBrowseInstallLoc
        BtnOpenInstallLoc   = $btnOpenInstallLoc
        BtnResetInstallLoc  = $btnResetInstallLoc
        PnlLocationsSep     = $pnlLocationsSep
        EditionInstallLocations = @{}
        EditionDataLocations    = @{}
        IsUpdatingLocations     = $false
        BtnPreConfigWizard       = $btnPreConfigWizard
        LblPreConfigStatus       = $lblPreConfigStatus
        WizardPreConfigValidated = $false
        WizardPreConfigMode      = ""
        WizardPreConfigSummary   = ""
        LblModeNotice       = $lblModeNotice
        ChkUseTrialKey      = $chkUseTrialKey
        CmbTrialKey         = $cmbTrialKey
        LblTrialKeyHint     = $lblTrialKeyHint
        EditionTrialKeys    = @{}
        IsUpdatingTrialKey  = $false
        ChkUseSqlKey        = $chkUseSqlKey
        CmbSqlKey           = $cmbSqlKey
        LblSqlKeyHint       = $lblSqlKeyHint
        EditionSqlKeys      = @{}
        IsUpdatingSqlKey    = $false
        ChkAcceptEula       = $chkAcceptEula
        BtnViewEula         = $btnViewEula
        LblEulaStatus       = $lblEulaStatus
        EulaAcceptedUsers   = @{}
        IsUpdatingEula      = $false
        BtnSaveModeAndNext  = $btnSaveModeAndNext
        BtnGrantLocalAdmin  = $btnGrantLocalAdmin
        BtnUnlockVariantMode= $btnUnlockVariantMode
        LblTab1Warn         = $lblTab1Warn

        # Tab 2 controls
        PnlSxsNotice        = $pnlSxsNotice
        LblSxsNotice1       = $lblSxsNotice1
        LblSxsNotice2       = $lblSxsNotice2
        Grp7z               = $grp7z
        Lbl7zStatus         = $lbl7zStatus
        BtnPrepare7z        = $btnPrepare7z
        GrpIso              = $grpIso
        LblIsoNotice        = $lblIsoNotice
        LblIsoFile          = $lblIsoFile
        TxtIsoPath          = $txtIsoPath
        BtnBrowseIso        = $btnBrowseIso
        BtnExtractIso       = $btnExtractIso
        LblIsoDetectedInfo  = $lblIsoDetectedInfo
        GrpManual           = $grpManual
        LblManualPath       = $lblManualPath
        TxtManualPath       = $txtManualPath
        BtnBrowseManual     = $btnBrowseManual
        BtnCopyManual       = $btnCopyManual
        LblManualDetectedInfo = $lblManualDetectedInfo
        GrpSxsStatus        = $grpSxsStatus
        LblStatus2012       = $lblStatus2012
        LblStatus2016       = $lblStatus2016
        LblStatus2019       = $lblStatus2019
        LblStatus2022       = $lblStatus2022
        LblStatus2025       = $lblStatus2025
        LblStatusWin7       = $lblStatusWin7
        LblStatusWin81      = $lblStatusWin81
        LblStatusWin10      = $lblStatusWin10
        LblStatusWin11      = $lblStatusWin11
        BtnGoToDownload     = $btnGoToDownload

        # Tab 3 controls
        PnlDlFilter         = $pnlDlFilter
        LblFilterTitle      = $lblFilterTitle
        ChkFilter2012       = $chkFilter2012
        ChkFilter2016       = $chkFilter2016
        ChkFilter2019       = $chkFilter2019
        ChkFilter2022       = $chkFilter2022
        ChkFilter2025       = $chkFilter2025
        ChkFilterWin7       = $chkFilterWin7
        ChkFilterWin81      = $chkFilterWin81
        ChkFilterWin10      = $chkFilterWin10
        ChkFilterWin11      = $chkFilterWin11
        ChkFilterPrereq     = $chkFilterPrereq
        BtnDlOsPicker       = $btnDlOsPicker
        CtxDlOsPicker       = $ctxDlOsPicker
        ChkFilterCore       = $chkFilterCore
        ChkFilterLp         = $chkFilterLp
        ChkFilterSql        = $chkFilterSql
        ChkFilterAll        = $chkFilterAll
        BtnDlAllFor         = $btnDlAllFor
        CtxDlAllEditions    = $ctxDlAllEditions
        DownloadAllEditions = @{}
        BtnDlSelectAll      = $btnDlSelectAll
        BtnDlDeselectDone   = $btnDlDeselectDone
        LblNetShareStatus   = $lblNetShareStatus
        BtnRefreshNetShare  = $btnRefreshNetShare
        IsNetworkShareAvailable = $isNetShareAvailableInit
        LblDlStats          = $lblDlStats
        BtnStartDl          = $btnStartDl
        BtnStopDl           = $btnStopDl
        IsDownloading       = $false
        CancelDownloadRequested = $false
        ActiveDownloadRequest   = $null
        ChkFastVerify       = $chkFastVerify
        BtnOpenDl           = $btnOpenDl
        BtnGoToExtract      = $btnGoToExtract
        PbDlOverall         = $pbDlOverall
        GridFiles           = $gridFiles

        # Tab 4 controls (Installation Progress)
        SplitInstall        = $null
        PnlAutoLogon        = $pnlAutoLogon
        ChkAutoLogon        = $chkAutoLogon
        LblAutoLogonPass    = $lblAutoLogonPass
        TxtAutoLogonPass    = $txtAutoLogonPass
        ChkShowAutoPass     = $chkShowAutoPass
        LblAutoLogonStatus  = $lblAutoLogonStatus
        PnlInstallButtons   = $pnlInstallButtons
        PnlCurrentTask      = $pnlCurrentTask
        ListViewSteps       = $lvSteps
        GridSteps           = $lvSteps
        TaskTitleLabel      = $lblCurrentTaskName
        TaskDetailLabel     = $lblCurrentTaskDetail
        CurrentProgressBar  = $pbCurrent
        CurrentStatusLabel  = $lblSubProgress
        LblInstallMissing   = $lblInstallMissingInfo
        LblInstallDiskSpace = $lblInstallDiskSpace
        OverallProgressBar  = $pbOverall
        OverallStatusLabel  = $lblOverallStatus
        StepsGroupBox       = $grpSteps
        GrpLog              = $null
        LogBox              = $null
        StartButton         = $btnStartResume
        BtnUnlockInstallVariant = $btnUnlockInstallVariant
        RetryButton         = $btnRetry
        SkipButton          = $btnSkip
        RebootButton        = $btnRebootNow
        CancelRebootButton  = $btnCancelReboot
        OpenLogButton       = $btnOpenLog
        OpenFolderButton    = $btnOpenFolder

        # Paths & State
        ParentDir           = $parentDir
        NetworkSourceRoot   = $networkSourceRoot
        InstallerVersion    = $installerVersion
        ConfigDir           = $configDir
        LanguagesDir        = $languagesDir
        StateDir            = $stateDir
        DlDir               = $dlDir
        UnpackedDir         = $unpackedDir
        SpDir               = $spDir
        LocalWorkRoot       = $localWorkRoot
        LocalDlDir          = $localDlDir
        LocalUnpackedDir    = $localUnpackedDir
        LocalSpDir          = $localSpDir
        IsShareWritable     = $isShareWritable
        LinksFile           = $linksFile
        LangStateFile       = $langStateFile
        ModeStateFile       = $modeStateFile
        StepChecksFile      = (Join-Path $stateDir "step_checks.json")
        StepRestartsFile    = (Join-Path $stateDir "step_restarts.json")
        StopBeforeStepFile  = (Join-Path $stateDir "stop_before_step.txt")
        OpenPsConfigWizardFile = (Join-Path $stateDir "open_psconfig_wizard.txt")
        AutoLogonStateFile  = (Join-Path $stateDir "autologon.json")
        LogFilePath         = $LogFilePath
        OsCaption           = $OsCaption
        AutoDetectedOsCaption = $OsCaption
        DetectedOsCode      = $detectedOsCode
        AutoDetectedOsCode  = $detectedOsCode
        IsDomainJoined      = $isDomainJoined
        IsDomainController  = $isDomainController
        DetectedDomainFqdn  = $detectedDomainFqdn
        DetectedDomainNetBios = $detectedDomainNetBios
        CurrentAccount      = $CurrentAccount
        AdminGroupName      = $adminGroupName
        IsCurrentUserAdmin  = $isCurrentAccountAdmin
        AdminStatusVerified = $true
        SortedLanguages     = $sortedLanguages
        LanguageMap         = $languageMap
        AllCatalogItems     = $catalogItems
        StepsList           = $Steps
        BaseStepsList       = @()
        StepStatusMap       = @{}
        StepCheckOverrides  = @{}
        StepRestartOverrides= @{}
        CtxStepRestart      = $ctxStepRestart
        CtxStepRun          = $ctxStepRun
        ForceRunStepId      = ""
        StopBeforeStepId    = ""
        OpenPsConfigWizard  = $false
        ActiveStepKey       = ""
        CurrentSubProgressPct = 0.0
        IsInitialized       = $false
        CurrentLanguage     = $resolvedInitialCulture
        CurrentLangObj      = $null
        CurrentStrings      = $null
        CurrentMode         = if ($isDomainController) { "single-server-farm" } elseif ($isDomainJoined) { "complete" } else { "single-server-farm" }
        CurrentModeNumber   = if ($isDomainController) { "3" } elseif ($isDomainJoined) { "1" } else { "3" }
        UserActionRequested = "None"
        CancelAutoRebootRequested = $false
        IsRunning           = $false
        AllowProgrammaticClose = $false
        ShouldStop          = $false
        IsUpdatingLanguage  = $false
        IsUpdatingEdition   = $false
        IsUpdatingFilters   = $false
        IsUpdatingStepChecks= $false
        IsUpdatingAutoLogon = $false
        LastSavedAccountsMode = ""
        CachedAccountsFileTimeUtc = [datetime]::MinValue
        CachedAccountsFileObj = $null
        AutoLogonPassUpdatedUtc = ""
        AutoLogonExpiryTimer = $null
        KeepArmedAutoLogonOnClose = $false
        IsInstallReady      = $false
        MissingComponents   = @()
        SxsPresentCache     = @{}
        SxsDetailsCache     = @{}
        ItemPrepCache       = @{}
        PathCheckCache      = @{}
        PrepStepStateCache  = @{}
        StepPreparedCache   = @{}
        ProofingCabPathCache= @{}
        CatalogItemIndex    = $null
        CachedReqProofSet   = $null
        CachedReqProofKey   = ""
        StepRowIndex        = @{}
        BaseStepIdSet       = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase))
        TileTooltipCache    = $tileTooltipCache
        IsBatchUpdatingSteps= $false
        PendingLanguageSync = $false
        IsExtractGridDirty  = $false
        IsStepsGridDirty    = $false
        LangSyncTimer       = $null
        DlFileIndex         = $null
        CachedDriveSpace    = $null
        CachedDriveSpaceTime= [datetime]::MinValue
    }

    $form.Tag = $controller
    $script:ActiveGUIController = $controller

    # --- CONTROLLER METHODS ---

    if ($controller.Disposables) {
        $null = Register-SPGuiDisposable -Registry $controller.Disposables -Resource $ctxHeaderEdition
        $null = Register-SPGuiDisposable -Registry $controller.Disposables -Resource $ctxHeaderLang
        if ($ctxDlAllEditions) { $null = Register-SPGuiDisposable -Registry $controller.Disposables -Resource $ctxDlAllEditions }
        if ($fntDlAllHdr)      { $null = Register-SPGuiDisposable -Registry $controller.Disposables -Resource $fntDlAllHdr }
        if ($controller.LangToolTip) { $null = Register-SPGuiDisposable -Registry $controller.Disposables -Resource $controller.LangToolTip }
    }

    # Attach modular Tab controller methods
    . Initialize-SPGuiTabModeMethods
    . Initialize-SPGuiTabDownloadMethods
    . Initialize-SPGuiTabInstallMethods
    . Initialize-SPGuiTabLogsMethods

    # --- RESTORE SAVED MODE STATE IF PRESENT ---
    $savedAccCfgInit = $null
    $accCfgFileInit = Join-Path $stateDir "sp_accounts_config.json"
    if (Test-Path -LiteralPath $accCfgFileInit) {
        try {
            $savedAccCfgInit = Get-Content -LiteralPath $accCfgFileInit -Raw -Encoding UTF8 | ConvertFrom-Json
        } catch { $null = $_ }
    }

    if (Test-Path $modeStateFile) {
        try {
            $savedCfg = [System.IO.File]::ReadAllLines($modeStateFile, [System.Text.Encoding]::UTF8)
            if ($savedCfg.Count -gt 0 -and -not $InitialMode) {
                $InitialMode = $savedCfg[0].Trim()
            }
        } catch { $null = $_ }
    }

    if (-not $InitialMode -and (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue)) {
        try {
            $earlySettings = Get-SPInstallerSettings -StateDir $stateDir
            if ($earlySettings -and -not [string]::IsNullOrWhiteSpace([string]$earlySettings.InstallMode)) {
                $InitialMode = ([string]$earlySettings.InstallMode).Trim()
            }
        } catch { $null = $_ }
    }

    $isConsumerHostWgInit = ((-not $isDomainJoined) -and ($detectedOsCode -in @("WIN7SP1", "WIN81", "WIN10", "WIN11")))
    if (-not $InitialMode) {
        if ($isConsumerHostWgInit) {
            $InitialMode = "2"
        } elseif ($isDomainController -or ($savedAccCfgInit -and ($savedAccCfgInit.InstallMode -eq "3" -or $savedAccCfgInit.PromoteToDcInMode3))) {
            $InitialMode = "3"
        } elseif ($isDomainJoined) {
            $InitialMode = "1"
        } else {
            $InitialMode = "3"
        }
    }
    if (-not $isDomainJoined -and $InitialMode -match '^(1|complete)$') {
        $InitialMode = if ($isConsumerHostWgInit) { "2" } else { "3" }
    }
    if (($isDomainController -or ($controller.SpEdition -in @("SPS2016", "SPS2019", "SPSSE"))) -and $InitialMode -match '^(2|stand-alone|standalone)$') {
        $InitialMode = "3"
    }
    if ($isConsumerHostWgInit -and $InitialMode -match '^(3|single-server-farm|singleserver)$') {
        $InitialMode = "2"
    }

    # Restore saved per-user EULA acceptance and Trial Key settings from settings.json
    if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try {
            $initSettings = Get-SPInstallerSettings -StateDir $stateDir
            if ($initSettings) {
                if ($initSettings.PSObject.Properties["EulaAcceptedUsers"] -and $initSettings.EulaAcceptedUsers) {
                    if ($initSettings.EulaAcceptedUsers -is [hashtable]) {
                        foreach ($uk in $initSettings.EulaAcceptedUsers.Keys) {
                            if ($uk -and $null -ne $initSettings.EulaAcceptedUsers[$uk]) {
                                $controller.EulaAcceptedUsers[([string]$uk).Trim().ToLower()] = [string]$initSettings.EulaAcceptedUsers[$uk]
                            }
                        }
                    } else {
                        foreach ($up in $initSettings.EulaAcceptedUsers.PSObject.Properties) {
                            if ($up.Name -and $null -ne $up.Value) {
                                $controller.EulaAcceptedUsers[$up.Name.Trim().ToLower()] = [string]$up.Value
                            }
                        }
                    }
                }
                if ($initSettings.PSObject.Properties["EulaAccepted"] -and [bool]$initSettings.EulaAccepted -and $initSettings.PSObject.Properties["EulaAcceptedBy"] -and -not [string]::IsNullOrWhiteSpace([string]$initSettings.EulaAcceptedBy)) {
                    $legUserKey = ([string]$initSettings.EulaAcceptedBy).Trim().ToLower()
                    if (-not $controller.EulaAcceptedUsers.ContainsKey($legUserKey)) {
                        $controller.EulaAcceptedUsers[$legUserKey] = if ($initSettings.PSObject.Properties["EulaAcceptedAt"] -and $initSettings.EulaAcceptedAt) { [string]$initSettings.EulaAcceptedAt } else { "accepted" }
                    }
                }
                $userAcceptedEula = if (Get-Command Test-SPUserEulaAccepted -ErrorAction SilentlyContinue) {
                    Test-SPUserEulaAccepted -Settings $initSettings -UserAccount $CurrentAccount -IsDomainController $isDomainController
                } else {
                    $accNorm = ([string]$CurrentAccount).Trim().ToLower()
                    [bool]($controller.EulaAcceptedUsers.ContainsKey($accNorm) -and -not [string]::IsNullOrWhiteSpace([string]$controller.EulaAcceptedUsers[$accNorm]))
                }
                $chkAcceptEula.Checked = [bool]$userAcceptedEula
                if ($initSettings.PSObject.Properties["UseTrialKey"] -and $null -ne $initSettings.UseTrialKey) {
                    $chkUseTrialKey.Checked = [bool]$initSettings.UseTrialKey
                }
                if ($initSettings.PSObject.Properties["EditionTrialKeys"] -and $initSettings.EditionTrialKeys) {
                    if ($initSettings.EditionTrialKeys -is [hashtable]) {
                        foreach ($ek in $initSettings.EditionTrialKeys.Keys) {
                            $controller.EditionTrialKeys[$ek.ToUpper()] = [string]$initSettings.EditionTrialKeys[$ek]
                        }
                    } else {
                        foreach ($ep in $initSettings.EditionTrialKeys.PSObject.Properties) {
                            if ($ep.Name -and $null -ne $ep.Value) {
                                $controller.EditionTrialKeys[$ep.Name.ToUpper()] = [string]$ep.Value
                            }
                        }
                    }
                }
                if ($initSettings.PSObject.Properties["UseSqlProductKey"] -and $null -ne $initSettings.UseSqlProductKey) {
                    $chkUseSqlKey.Checked = [bool]$initSettings.UseSqlProductKey
                }
                if ($initSettings.PSObject.Properties["EditionSqlKeys"] -and $initSettings.EditionSqlKeys) {
                    if ($initSettings.EditionSqlKeys -is [hashtable]) {
                        foreach ($sk in $initSettings.EditionSqlKeys.Keys) {
                            $controller.EditionSqlKeys[$sk.ToUpper()] = [string]$initSettings.EditionSqlKeys[$sk]
                        }
                    } else {
                        foreach ($sp in $initSettings.EditionSqlKeys.PSObject.Properties) {
                            if ($sp.Name -and $null -ne $sp.Value) {
                                $controller.EditionSqlKeys[$sp.Name.ToUpper()] = [string]$sp.Value
                            }
                        }
                    }
                }
                if ($initSettings.PSObject.Properties["EditionInstallLocations"] -and $initSettings.EditionInstallLocations) {
                    if ($initSettings.EditionInstallLocations -is [hashtable]) {
                        foreach ($ik in $initSettings.EditionInstallLocations.Keys) {
                            if ($ik -and -not [string]::IsNullOrWhiteSpace([string]$initSettings.EditionInstallLocations[$ik])) {
                                $controller.EditionInstallLocations[$ik.ToUpper()] = [string]$initSettings.EditionInstallLocations[$ik]
                            }
                        }
                    } else {
                        foreach ($ip in $initSettings.EditionInstallLocations.PSObject.Properties) {
                            if ($ip.Name -and -not [string]::IsNullOrWhiteSpace([string]$ip.Value)) {
                                $controller.EditionInstallLocations[$ip.Name.ToUpper()] = [string]$ip.Value
                            }
                        }
                    }
                }
                if ($initSettings.PSObject.Properties["EditionDataLocations"] -and $initSettings.EditionDataLocations) {
                    if ($initSettings.EditionDataLocations -is [hashtable]) {
                        foreach ($dk in $initSettings.EditionDataLocations.Keys) {
                            if ($dk -and -not [string]::IsNullOrWhiteSpace([string]$initSettings.EditionDataLocations[$dk])) {
                                $controller.EditionDataLocations[$dk.ToUpper()] = [string]$initSettings.EditionDataLocations[$dk]
                            }
                        }
                    } else {
                        foreach ($dp in $initSettings.EditionDataLocations.PSObject.Properties) {
                            if ($dp.Name -and -not [string]::IsNullOrWhiteSpace([string]$dp.Value)) {
                                $controller.EditionDataLocations[$dp.Name.ToUpper()] = [string]$dp.Value
                            }
                        }
                    }
                }
                if ($initSettings.PSObject.Properties["WizardPreConfigValidated"] -and $null -ne $initSettings.WizardPreConfigValidated) {
                    $controller.WizardPreConfigValidated = [bool]$initSettings.WizardPreConfigValidated
                }
                if ($initSettings.PSObject.Properties["WizardPreConfigMode"] -and $null -ne $initSettings.WizardPreConfigMode) {
                    $controller.WizardPreConfigMode = ([string]$initSettings.WizardPreConfigMode).Trim()
                }
                if ($initSettings.PSObject.Properties["WizardPreConfigSummary"] -and $null -ne $initSettings.WizardPreConfigSummary) {
                    $controller.WizardPreConfigSummary = ([string]$initSettings.WizardPreConfigSummary).Trim()
                }
            }
        } catch { $null = $_ }
    }

    # Apply initial language across all tabs and controls, then apply initial/restored Mode (defaults to Mode 1 if domain-joined, else Mode 3)
    [void]$controller.LoadStepChecksState()
    [void]$controller.LoadAutoLogonState()
    [void]$controller.SetLanguage($resolvedInitialCulture)
    [void]$controller.SetMode($InitialMode)
    [void]$controller.RelayoutSpLanguageTiles()
    $controller.IsInitialized = $true

    # ==============================================================================
    # EVENT HANDLERS (USING $script:ActiveGUIController - NO FRAGILE CLOSURES!)
    # ==============================================================================


    # Attach modular Tab event handlers after initial state/language/mode load
    . Initialize-SPGuiTabModeEvents
    . Initialize-SPGuiTabDownloadEvents
    . Initialize-SPGuiTabInstallEvents
    . Initialize-SPGuiTabLogsEvents

    # Select requested initial tab (Mode / Download / Sxs / Install / Logs)
    switch ($InitialTab) {
        "Download" { if ($tabDownload) { $tabControl.SelectedTab = $tabDownload } }
        "Sxs"      { if ($tabSxs)      { $tabControl.SelectedTab = $tabSxs } }
        "Install"  { if ($tabInstall)  { $tabControl.SelectedTab = $tabInstall } }
        "Logs"     { if ($tabInstall)  { $tabControl.SelectedTab = $tabInstall } }
        default    { if ($tabMode)     { $tabControl.SelectedTab = $tabMode } }
    }

    # Start the main installer window maximized so all tabs, grids, and settings have ample space
    # (normal restored bounds remain ClientSize centered on screen when user clicks Restore Down)
    $form.WindowState = [System.Windows.Forms.FormWindowState]::Maximized

    return $controller
}

# Allow standalone execution directly from scripts\Show-SPInstallerGUI.ps1
if ($MyInvocation.InvocationName -ne '.') {
    $startGuiScript = Join-Path $PSScriptRoot "Start-SPInstallerGUI.ps1"
    if ([string]::IsNullOrWhiteSpace($InitialTab) -and (Test-Path -LiteralPath $startGuiScript)) {
        & $startGuiScript @args
    } else {
        $tabArg = if (-not [string]::IsNullOrWhiteSpace($InitialTab)) { $InitialTab } else { "Mode" }
        $standaloneGui = New-SPInstallerWindow -InitialTab $tabArg -InitialMode $InitialMode -InitialLanguage $InitialLanguage
        try {
            if ($AutoStartDownload -and $tabArg -eq "Download" -and $standaloneGui.BtnStartDl) {
                $standaloneGui.Form.Add_Shown({
                    if ($script:ActiveGUIController -and $script:ActiveGUIController.BtnStartDl) {
                        $script:ActiveGUIController.BtnStartDl.PerformClick()
                    }
                })
            }
            [void]$standaloneGui.Form.ShowDialog()
        } finally {
            if ($standaloneGui -and $standaloneGui.Form) { $standaloneGui.Form.Dispose() }
        }
    }
}
