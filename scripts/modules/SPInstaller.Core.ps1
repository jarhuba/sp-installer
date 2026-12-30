<#
.SYNOPSIS
    Shared core infrastructure, console localization, network trust, and auto-resume helpers
    for the Unified SharePoint Installer (2010 / 2013 / 2016 / 2019 / SE).

.DESCRIPTION
    Provides lightweight, zero-WinForms, PowerShell 2.0+ compatible utilities shared across
    CLI entrypoints, GUI stages, post-configuration scripts, and administrative tools:
      1. Console Quick-Edit suppression and UAC / Administrator / interactive user detection.
      2. Provider-prefix stripping, network / SMB path canonicalization, and ZoneMap / ExecutionPolicy trust.
      3. Unified reboot auto-resume registration & cleanup plus safe one-time Winlogon AutoAdminLogon reset.
      4. Zero-overhead lazy localization engine (static 49-locale metadata + on-demand single-file JSON loading
         with English fallback into an O(1) case-insensitive hashtable) for both Console and GUI callers.
      5. Dynamic SharePoint Hive (14 / 15 / 16) and Management Shell snap-in discovery.

.NOTES
    Module:   SPInstaller.Core.ps1
    Requires: PowerShell 2.0+ (.NET Framework 2.0+ / 4.8 for GUI consumers)
#>

$_spCoreModDir = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Path) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
} else {
    (Get-Location).Path
}
$_spCoreScriptsDir = Split-Path -Parent $_spCoreModDir
$_spCoreProjectRoot = Split-Path -Parent $_spCoreScriptsDir
$script:SPInstallerDefaultLanguagesDir = Join-Path (Join-Path $_spCoreProjectRoot "config") "languages"

function New-SPCustomObject {
    param([System.Collections.IDictionary]$Properties)
    if ($null -eq $Properties) { return (New-Object PSObject) }
    if ($PSVersionTable.PSVersion.Major -ge 3) {
        return (New-Object PSObject -Property $Properties)
    }
    $obj = New-Object PSObject
    foreach ($k in $Properties.Keys) {
        Add-Member -InputObject $obj -MemberType NoteProperty -Name ([string]$k) -Value $Properties[$k] -Force
    }
    return $obj
}

if (-not (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue)) {
    function ConvertFrom-Json {
        [CmdletBinding()]
        param(
            [Parameter(ValueFromPipeline = $true, Position = 0)]
            [string]$InputObject
        )
        process {
            if ([string]::IsNullOrEmpty($InputObject)) { return $null }
            Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
            $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
            $ser.MaxJsonLength = 67108864
            $raw = $ser.DeserializeObject($InputObject)
            function _ConvertPs2JsonNode($node) {
                if ($null -eq $node) { return $null }
                if ($node -is [System.Collections.IDictionary]) {
                    $psObj = New-Object PSObject
                    foreach ($key in $node.Keys) {
                        Add-Member -InputObject $psObj -MemberType NoteProperty -Name ([string]$key) -Value (_ConvertPs2JsonNode $node[$key]) -Force
                    }
                    return $psObj
                }
                if (($node -is [System.Collections.IEnumerable]) -and -not ($node -is [string])) {
                    $arr = New-Object System.Collections.ArrayList
                    foreach ($el in $node) {
                        [void]$arr.Add((_ConvertPs2JsonNode $el))
                    }
                    return ,($arr.ToArray())
                }
                return $node
            }
            return (_ConvertPs2JsonNode $raw)
        }
    }
}

if (-not (Get-Command ConvertTo-Json -ErrorAction SilentlyContinue)) {
    function ConvertTo-Json {
        param(
            [Parameter(ValueFromPipeline = $true, Position = 0)]
            $InputObject,
            [int]$Depth = 4,
            [switch]$Compress
        )
        process {
            $null = $Depth
            $null = $Compress
            if ($null -eq $InputObject) { return "null" }
            Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
            $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
            $ser.MaxJsonLength = 67108864
            function _UnwrapPs2Node($val) {
                if ($null -eq $val) { return $null }
                if (($val -is [string]) -or ($val -is [ValueType])) { return $val }
                if ($val -is [System.Collections.IDictionary]) {
                    $ht = @{}
                    foreach ($k in $val.Keys) { $ht[[string]$k] = (_UnwrapPs2Node $val[$k]) }
                    return $ht
                }
                if ($val -is [System.Collections.IEnumerable]) {
                    $list = New-Object System.Collections.ArrayList
                    foreach ($it in $val) { [void]$list.Add((_UnwrapPs2Node $it)) }
                    return ,($list.ToArray())
                }
                if ($val -is [PSObject]) {
                    $ht = @{}
                    foreach ($p in $val.PSObject.Properties) { $ht[$p.Name] = (_UnwrapPs2Node $p.Value) }
                    return $ht
                }
                return $val
            }
            return $ser.Serialize((_UnwrapPs2Node $InputObject))
        }
    }
}

function Get-SPCoreSharedState {
    [CmdletBinding()]
    param()
    $slotName = "SPInstaller.CoreSharedState.v1"
    $store = [System.AppDomain]::CurrentDomain.GetData($slotName)
    if ($null -eq $store) {
        $store = @{
            LangObjCache        = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
            StaticCatalogByDir  = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
            ActiveLanguage      = "en-US"
            ActiveLanguagesDir  = $script:SPInstallerDefaultLanguagesDir
            ActiveConsoleMap    = $null
        }
        [System.AppDomain]::CurrentDomain.SetData($slotName, $store)
    }
    return $store
}

$script:SPStaticLanguagesJson = @'
[
    {"lcid":1025,"culture":"ar-SA","nameEn":"Arabic","namePl":"Arabski","nativeName":"\u0627\u0644\u0639\u0631\u0628\u064a\u0629","flag":"SA"},
    {"lcid":1068,"culture":"az-Latn-AZ","nameEn":"Azerbaijani (Latin)","namePl":"Azerbejd\u017ca\u0144ski (\u0142aci\u0144ski)","nativeName":"Az\u0259rbaycan dili (Lat\u0131n)","flag":"AZ"},
    {"lcid":5146,"culture":"bs-Latn-BA","nameEn":"Bosnian (Latin)","namePl":"Bo\u015bniacki (\u0142aci\u0144ski)","nativeName":"Bosanski (latinica)","flag":"BA"},
    {"lcid":1026,"culture":"bg-BG","nameEn":"Bulgarian","namePl":"Bu\u0142garski","nativeName":"\u0411\u044a\u043b\u0433\u0430\u0440\u0441\u043a\u0438","flag":"BG"},
    {"lcid":1027,"culture":"ca-ES","nameEn":"Catalan","namePl":"Katalo\u0144ski","nativeName":"Catal\u00e0","flag":"ES"},
    {"lcid":1029,"culture":"cs-CZ","nameEn":"Czech","namePl":"Czeski","nativeName":"\u010ce\u0161tina","flag":"CZ"},
    {"lcid":1106,"culture":"cy-GB","nameEn":"Welsh","namePl":"Walijski","nativeName":"Cymraeg","flag":"GB"},
    {"lcid":1030,"culture":"da-DK","nameEn":"Danish","namePl":"Du\u0144ski","nativeName":"Dansk","flag":"DK"},
    {"lcid":1031,"culture":"de-DE","nameEn":"German","namePl":"Niemiecki","nativeName":"Deutsch","flag":"DE"},
    {"lcid":1032,"culture":"el-GR","nameEn":"Greek","namePl":"Grecki","nativeName":"\u0395\u03bb\u03bb\u03b7\u03bd\u03b9\u03ba\u03ac","flag":"GR"},
    {"lcid":1033,"culture":"en-US","nameEn":"English","namePl":"Angielski","nativeName":"English","flag":"US"},
    {"lcid":3082,"culture":"es-ES","nameEn":"Spanish","namePl":"Hiszpa\u0144ski","nativeName":"Espa\u00f1ol","flag":"ES"},
    {"lcid":1061,"culture":"et-EE","nameEn":"Estonian","namePl":"Esto\u0144ski","nativeName":"Eesti","flag":"EE"},
    {"lcid":1069,"culture":"eu-ES","nameEn":"Basque","namePl":"Baskijski","nativeName":"Euskara","flag":"ES"},
    {"lcid":1035,"culture":"fi-FI","nameEn":"Finnish","namePl":"Fi\u0144ski","nativeName":"Suomi","flag":"FI"},
    {"lcid":1036,"culture":"fr-FR","nameEn":"French","namePl":"Francuski","nativeName":"Fran\u00e7ais","flag":"FR"},
    {"lcid":2108,"culture":"ga-IE","nameEn":"Irish (Ireland)","namePl":"Irlandzki","nativeName":"Gaeilge","flag":"IE"},
    {"lcid":1110,"culture":"gl-ES","nameEn":"Galician","namePl":"Galicyjski","nativeName":"Galego","flag":"ES"},
    {"lcid":1037,"culture":"he-IL","nameEn":"Hebrew","namePl":"Hebrajski","nativeName":"\u05e2\u05d1\u05e8\u05d9\u05ea","flag":"IL"},
    {"lcid":1081,"culture":"hi-IN","nameEn":"Hindi","namePl":"Hindi","nativeName":"\u0939\u093f\u0928\u094d\u0926\u0940","flag":"IN"},
    {"lcid":1050,"culture":"hr-HR","nameEn":"Croatian","namePl":"Chorwacki","nativeName":"Hrvatski","flag":"HR"},
    {"lcid":1038,"culture":"hu-HU","nameEn":"Hungarian","namePl":"W\u0119gierski","nativeName":"Magyar","flag":"HU"},
    {"lcid":1057,"culture":"id-ID","nameEn":"Indonesian","namePl":"Indonezyjski","nativeName":"Bahasa Indonesia","flag":"ID"},
    {"lcid":1040,"culture":"it-IT","nameEn":"Italian","namePl":"W\u0142oski","nativeName":"Italiano","flag":"IT"},
    {"lcid":1041,"culture":"ja-JP","nameEn":"Japanese","namePl":"Japo\u0144ski","nativeName":"\u65e5\u672c\u8a9e","flag":"JP"},
    {"lcid":1087,"culture":"kk-KZ","nameEn":"Kazakh","namePl":"Kazachski","nativeName":"\u049a\u0430\u0437\u0430\u049b \u0442\u0456\u043b\u0456","flag":"KZ"},
    {"lcid":1042,"culture":"ko-KR","nameEn":"Korean","namePl":"Korea\u0144ski","nativeName":"\ud55c\uad6d\uc5b4","flag":"KR"},
    {"lcid":1063,"culture":"lt-LT","nameEn":"Lithuanian","namePl":"Litewski","nativeName":"Lietuvi\u0173","flag":"LT"},
    {"lcid":1062,"culture":"lv-LV","nameEn":"Latvian","namePl":"\u0141otewski","nativeName":"Latvie\u0161u","flag":"LV"},
    {"lcid":1071,"culture":"mk-MK","nameEn":"Macedonian (North Macedonia)","namePl":"Macedo\u0144ski","nativeName":"\u041c\u0430\u043a\u0435\u0434\u043e\u043d\u0441\u043a\u0438","flag":"MK"},
    {"lcid":1086,"culture":"ms-MY","nameEn":"Malay (Malaysia)","namePl":"Malajski","nativeName":"Bahasa Melayu","flag":"MY"},
    {"lcid":1044,"culture":"nb-NO","nameEn":"Norwegian (Bokm\u00e5l)","namePl":"Norweski (Bokm\u00e5l)","nativeName":"Norsk (Bokm\u00e5l)","flag":"NO"},
    {"lcid":1043,"culture":"nl-NL","nameEn":"Dutch","namePl":"Holenderski","nativeName":"Nederlands","flag":"NL"},
    {"lcid":1045,"culture":"pl-PL","nameEn":"Polish","namePl":"Polski","nativeName":"Polski","flag":"PL"},
    {"lcid":1164,"culture":"prs-AF","nameEn":"Dari","namePl":"Dari","nativeName":"\u062f\u0631\u06cc","flag":"AF"},
    {"lcid":1046,"culture":"pt-BR","nameEn":"Portuguese (Brazil)","namePl":"Portugalski (Brazylia)","nativeName":"Portugu\u00eas (Brasil)","flag":"BR"},
    {"lcid":2070,"culture":"pt-PT","nameEn":"Portuguese (Portugal)","namePl":"Portugalski (Portugalia)","nativeName":"Portugu\u00eas (Portugal)","flag":"PT"},
    {"lcid":1048,"culture":"ro-RO","nameEn":"Romanian","namePl":"Rumu\u0144ski","nativeName":"Rom\u00e2n\u0103","flag":"RO"},
    {"lcid":1049,"culture":"ru-RU","nameEn":"Russian","namePl":"Rosyjski","nativeName":"\u0420\u0443\u0441\u0441\u043a\u0438\u0439","flag":"RU"},
    {"lcid":1051,"culture":"sk-SK","nameEn":"Slovak","namePl":"S\u0142owacki","nativeName":"Sloven\u010dina","flag":"SK"},
    {"lcid":1060,"culture":"sl-SI","nameEn":"Slovenian","namePl":"S\u0142owe\u0144ski","nativeName":"Sloven\u0161\u010dina","flag":"SI"},
    {"lcid":10266,"culture":"sr-Cyrl-CS","nameEn":"Serbian (Cyrillic)","namePl":"Serbski (cyrylica)","nativeName":"\u0421\u0440\u043f\u0441\u043a\u0438 (\u045b\u0438\u0440\u0438\u043b\u0438\u0446\u0430)","flag":"RS"},
    {"lcid":9242,"culture":"sr-Latn-CS","nameEn":"Serbian (Latin)","namePl":"Serbski (\u0142aci\u0144ski)","nativeName":"Srpski (latinica)","flag":"RS"},
    {"lcid":1053,"culture":"sv-SE","nameEn":"Swedish","namePl":"Szwedzki","nativeName":"Svenska","flag":"SE"},
    {"lcid":1054,"culture":"th-TH","nameEn":"Thai","namePl":"Tajski","nativeName":"\u0e44\u0e17\u0e22","flag":"TH"},
    {"lcid":1055,"culture":"tr-TR","nameEn":"Turkish","namePl":"Turecki","nativeName":"T\u00fcrk\u00e7e","flag":"TR"},
    {"lcid":1058,"culture":"uk-UA","nameEn":"Ukrainian","namePl":"Ukrai\u0144ski","nativeName":"\u0423\u043a\u0440\u0430\u0457\u043d\u0441\u044c\u043a\u0430","flag":"UA"},
    {"lcid":1066,"culture":"vi-VN","nameEn":"Vietnamese","namePl":"Wietnamski","nativeName":"Ti\u1ebfng Vi\u1ec7t","flag":"VN"},
    {"lcid":2052,"culture":"zh-CN","nameEn":"Chinese (Simplified)","namePl":"Chi\u0144ski (uproszczony)","nativeName":"\u7b80\u4f53\u4e2d\u6587","flag":"CN"},
    {"lcid":1028,"culture":"zh-TW","nameEn":"Chinese (Traditional)","namePl":"Chi\u0144ski (tradycyjny)","nativeName":"\u7e41\u9ad4\u4e2d\u6587","flag":"TW"}
]
'@

# ==============================================================================
# 1. CONSOLE, PRIVILEGES & INTERACTIVE USER HELPERS
# ==============================================================================
function Disable-SPConsoleQuickEdit {
    [CmdletBinding()]
    param()
    try {
        $consoleModeSource = @"
using System;
using System.Runtime.InteropServices;
public static class ConsoleQuickEditHelper {
    private const int STD_INPUT_HANDLE = -10;
    private const uint ENABLE_INSERT_MODE = 0x0020;
    private const uint ENABLE_QUICK_EDIT_MODE = 0x0040;
    private const uint ENABLE_EXTENDED_FLAGS = 0x0080;

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GetStdHandle(int nStdHandle);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);

    public static void DisableQuickEdit() {
        try {
            IntPtr hIn = GetStdHandle(STD_INPUT_HANDLE);
            if (hIn == IntPtr.Zero || hIn == new IntPtr(-1)) return;
            uint mode;
            if (GetConsoleMode(hIn, out mode)) {
                uint newMode = (mode & ~(ENABLE_QUICK_EDIT_MODE | ENABLE_INSERT_MODE)) | ENABLE_EXTENDED_FLAGS;
                if (newMode != mode) {
                    SetConsoleMode(hIn, newMode);
                }
            }
        } catch {}
    }
}
"@
        if (-not ('ConsoleQuickEditHelper' -as [type])) {
            Add-Type -TypeDefinition $consoleModeSource -ErrorAction SilentlyContinue
        }
        if ('ConsoleQuickEditHelper' -as [type]) {
            [ConsoleQuickEditHelper]::DisableQuickEdit()
        }
    } catch { $null = $_ }
}

function Set-SPConsoleWindowLayout {
    [CmdletBinding()]
    param(
        [int]$Width = 175,
        [int]$Height = 45,
        [int]$BufferHeight = 3000
    )
    try {
        if (-not $Host -or $Host.Name -ne 'ConsoleHost') { return }
        if (-not $Host.UI -or -not $Host.UI.RawUI) { return }
        if ($env:OS -ne 'Windows_NT') { return }
        try {
            $redirProp = [Console].GetProperty('IsOutputRedirected')
            if ($redirProp -and [Console]::IsOutputRedirected) { return }
        } catch { $null = $_ }

        $rawUi = $Host.UI.RawUI
        $maxSize = $null
        try { $maxSize = $rawUi.MaxPhysicalWindowSize } catch { $null = $_ }
        if (-not $maxSize -or $maxSize.Width -le 0 -or $maxSize.Height -le 0) {
            try { $maxSize = $rawUi.MaxWindowSize } catch { $null = $_ }
        }
        if (-not $maxSize -or $maxSize.Width -le 0 -or $maxSize.Height -le 0) { return }

        $curWin = $rawUi.WindowSize
        $curBuf = $rawUi.BufferSize
        $curPos = $rawUi.WindowPosition
        if (-not $curWin -or -not $curBuf) { return }

        $maxUsableW = if ([int]$maxSize.Width -gt 84) { [int]$maxSize.Width - 4 } else { [int]$maxSize.Width }
        $maxUsableH = if ([int]$maxSize.Height -gt 29) { [int]$maxSize.Height - 4 } else { [int]$maxSize.Height }

        $targetW = [Math]::Min($Width, $maxUsableW)
        $targetH = [Math]::Min($Height, $maxUsableH)
        if ($targetW -lt 80) { $targetW = [int]$curWin.Width }
        if ($targetH -lt 25) { $targetH = [int]$curWin.Height }

        $newWinW = [Math]::Max([int]$curWin.Width, $targetW)
        $newWinH = [Math]::Max([int]$curWin.Height, $targetH)
        $posX = if ($curPos) { [Math]::Max(0, [int]$curPos.X) } else { 0 }
        $posY = if ($curPos) { [Math]::Max(0, [int]$curPos.Y) } else { 0 }
        $newBufW = [Math]::Max([int]$curBuf.Width, ($posX + $newWinW))
        $newBufH = [Math]::Max([int]$curBuf.Height, [Math]::Max($BufferHeight, ($posY + $newWinH)))

        # Windows Console API requires BufferSize >= WindowPosition + WindowSize before enlarging WindowSize
        if ($newBufW -ne [int]$curBuf.Width -or $newBufH -ne [int]$curBuf.Height) {
            $rawUi.BufferSize = New-Object System.Management.Automation.Host.Size($newBufW, $newBufH)
        }
        if ($newWinW -ne [int]$curWin.Width -or $newWinH -ne [int]$curWin.Height) {
            $rawUi.WindowSize = New-Object System.Management.Automation.Host.Size($newWinW, $newWinH)
        }

        if ([string]::IsNullOrEmpty($env:WT_SESSION)) {
            $consolePosSource = @"
using System;
using System.Runtime.InteropServices;
public static class ConsoleWindowPositionHelper {
    private const uint MONITOR_DEFAULTTONEAREST = 2;
    private const uint SWP_NOSIZE = 0x0001;
    private const uint SWP_NOZORDER = 0x0004;
    private const uint SWP_NOACTIVATE = 0x0010;

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MONITORINFO {
        public int cbSize;
        public RECT rcMonitor;
        public RECT rcWork;
        public uint dwFlags;
    }

    [DllImport("kernel32.dll")]
    private static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

    [DllImport("user32.dll")]
    private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

    public static void KeepOnScreen() {
        try {
            IntPtr hWnd = GetConsoleWindow();
            if (hWnd == IntPtr.Zero) return;
            RECT wr;
            if (!GetWindowRect(hWnd, out wr)) return;
            IntPtr hMon = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
            if (hMon == IntPtr.Zero) return;
            MONITORINFO mi = new MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
            if (!GetMonitorInfo(hMon, ref mi)) return;

            int winW = wr.Right - wr.Left;
            int winH = wr.Bottom - wr.Top;
            int newX = wr.Left;
            int newY = wr.Top;
            if (wr.Right > mi.rcWork.Right) {
                newX = mi.rcWork.Right - winW;
            }
            if (newX < mi.rcWork.Left) {
                newX = mi.rcWork.Left;
            }
            if (wr.Bottom > mi.rcWork.Bottom) {
                newY = mi.rcWork.Bottom - winH;
            }
            if (newY < mi.rcWork.Top) {
                newY = mi.rcWork.Top;
            }
            if (newX != wr.Left || newY != wr.Top) {
                SetWindowPos(hWnd, IntPtr.Zero, newX, newY, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
            }
        } catch {}
    }
}
"@
            if (-not ('ConsoleWindowPositionHelper' -as [type])) {
                Add-Type -TypeDefinition $consolePosSource -ErrorAction SilentlyContinue
            }
            if ('ConsoleWindowPositionHelper' -as [type]) {
                [ConsoleWindowPositionHelper]::KeepOnScreen()
            }
        }
    } catch { $null = $_ }
}

function Get-SPNativePowerShellExe {
    [CmdletBinding()]
    param()
    $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } elseif ($env:windir) { $env:windir } else { "C:\Windows" }
    try {
        $is64Os = $false
        if ([Environment].GetProperty("Is64BitOperatingSystem")) {
            $is64Os = [Environment]::Is64BitOperatingSystem
        } elseif ($env:PROCESSOR_ARCHITEW6432 -or $env:PROCESSOR_ARCHITECTURE -eq "AMD64") {
            $is64Os = $true
        }
        $is64Proc = ([IntPtr]::Size -eq 8)
        if ($is64Os -and (-not $is64Proc)) {
            $sysnativePs = Join-Path $sysRoot "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
            if (Test-Path -LiteralPath $sysnativePs -ErrorAction SilentlyContinue) {
                return $sysnativePs
            }
        }
    } catch { $null = $_ }
    $nativePs = Join-Path $sysRoot "System32\WindowsPowerShell\v1.0\powershell.exe"
    if (Test-Path -LiteralPath $nativePs -ErrorAction SilentlyContinue) {
        return $nativePs
    }
    return "powershell.exe"
}

function ConvertTo-SPWindowsArgument {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Value = ""
    )
    if ($null -eq $Value -or $Value.Length -eq 0) { return '""' }
    if ($Value -notmatch '[\s"]') { return $Value }
    # Windows CommandLineToArgvW escaping: double backslashes before quotes and before closing quote
    $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"')
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
    return "`"$escaped`""
}

function Test-SPGlobalInstallerMutexOwned {
    [CmdletBinding()]
    param(
        [string]$MutexName = "Global\SP_Install_SharePoint2013_Unified"
    )
    $existing = $null
    try {
        $tryOpen = [System.Threading.Mutex].GetMethod("TryOpenExisting", [type[]]@([string], [System.Threading.Mutex].MakeByRefType()))
        if ($null -ne $tryOpen) {
            if ([System.Threading.Mutex]::TryOpenExisting($MutexName, [ref]$existing)) {
                if ($null -ne $existing) { try { $existing.Dispose() } catch { $null = $_ } }
                return $true
            }
            return $false
        }
        $opened = [System.Threading.Mutex]::OpenExisting($MutexName)
        if ($null -ne $opened) { try { $opened.Dispose() } catch { $null = $_ } }
        return $true
    } catch [System.UnauthorizedAccessException] {
        return $true
    } catch {
        return $false
    }
}

function Set-SPDirectoryAdminOnlyAcl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath
    )
    if ([string]::IsNullOrEmpty(([string]($DirectoryPath)).Trim())) { return }
    try {
        if (-not (Test-Path -LiteralPath $DirectoryPath -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $DirectoryPath -Force -ErrorAction SilentlyContinue | Out-Null
        }
        if (-not (Test-SPIsAdministrator)) { return }
        $acl = New-Object System.Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)
        $inheritFlags = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit
        $propFlags = [System.Security.AccessControl.PropagationFlags]::None
        foreach ($sidStr in @("S-1-5-18", "S-1-5-32-544")) {
            $sid = New-Object System.Security.Principal.SecurityIdentifier($sidStr)
            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                $sid,
                [System.Security.AccessControl.FileSystemRights]::FullControl,
                $inheritFlags,
                $propFlags,
                [System.Security.AccessControl.AccessControlType]::Allow
            )
            $acl.AddAccessRule($rule)
        }
        Set-Acl -LiteralPath $DirectoryPath -AclObject $acl -ErrorAction SilentlyContinue
    } catch { $null = $_ }
}

function Set-SPFileAdminOnlyAcl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias("Path")]
        [string]$FilePath
    )
    if ([string]::IsNullOrEmpty(([string]($FilePath)).Trim()) -or (-not (Test-Path -LiteralPath $FilePath -ErrorAction SilentlyContinue))) { return }
    try {
        if (-not (Test-SPIsAdministrator)) { return }
        $acl = New-Object System.Security.AccessControl.FileSecurity
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($sidStr in @("S-1-5-18", "S-1-5-32-544")) {
            $sid = New-Object System.Security.Principal.SecurityIdentifier($sidStr)
            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                $sid,
                [System.Security.AccessControl.FileSystemRights]::FullControl,
                [System.Security.AccessControl.AccessControlType]::Allow
            )
            $acl.AddAccessRule($rule)
        }
        Set-Acl -LiteralPath $FilePath -AclObject $acl -ErrorAction SilentlyContinue
    } catch { $null = $_ }
}

function Set-SPInstallRootSafeAcl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallRoot
    )
    if ([string]::IsNullOrEmpty(([string]($InstallRoot)).Trim()) -or (-not (Test-Path -LiteralPath $InstallRoot -ErrorAction SilentlyContinue))) { return }
    if (-not (Test-SPIsAdministrator)) { return }
    if (Test-SPIsNetworkPath -PathToCheck $InstallRoot) { return }
    try {
        $rootClean = (Remove-SPProviderPrefix -InputPath $InstallRoot).TrimEnd('\')
        if ($rootClean -notmatch '^([A-Za-z]):\\') { return }
        $drvInfo = New-Object System.IO.DriveInfo($matches[1])
        if ($drvInfo.DriveType -ne [System.IO.DriveType]::Fixed -or $drvInfo.DriveFormat -ine "NTFS") { return }

        # Grant SYSTEM & Administrators FullControl FIRST before stripping inheritance so Admins can never lose access
        $null = & icacls.exe $rootClean /grant "*S-1-5-18:(OI)(CI)F" /grant "*S-1-5-32-544:(OI)(CI)F" /grant "*S-1-5-32-545:(OI)(CI)RX" /C /Q 2>$null
        $null = & icacls.exe $rootClean /inheritance:r /grant "*S-1-5-18:(OI)(CI)F" /grant "*S-1-5-32-544:(OI)(CI)F" /grant "*S-1-5-32-545:(OI)(CI)RX" /C /Q 2>$null

        # Reset ACLs only on code/config directories (never recurse over DL, InstallersUnpacked, or SharePoint*)
        foreach ($codeSub in @("scripts", "config")) {
            $codeDir = Join-Path $rootClean $codeSub
            if (Test-Path -LiteralPath $codeDir -ErrorAction SilentlyContinue) {
                $null = & icacls.exe $codeDir /reset /T /C /Q 2>$null
            }
        }
        foreach ($rootFile in @("install-sp.ps1", "install-sp.cmd", "clean-local.ps1")) {
            $rfPath = Join-Path $rootClean $rootFile
            if (Test-Path -LiteralPath $rfPath -ErrorAction SilentlyContinue) {
                $null = & icacls.exe $rfPath /reset /C /Q 2>$null
            }
        }

        # Sensitive state and runtime directories: strictly SYSTEM + Administrators only
        foreach ($privSub in @("config\state", "runtime")) {
            $privDir = Join-Path $rootClean $privSub
            if (Test-Path -LiteralPath $privDir -ErrorAction SilentlyContinue) {
                $null = & icacls.exe $privDir /grant "*S-1-5-18:(OI)(CI)F" /grant "*S-1-5-32-544:(OI)(CI)F" /C /Q 2>$null
                Set-SPDirectoryAdminOnlyAcl -DirectoryPath $privDir
                $null = & icacls.exe $privDir /inheritance:r /grant "*S-1-5-18:(OI)(CI)F" /grant "*S-1-5-32-544:(OI)(CI)F" /C /Q 2>$null
                $privChildren = Join-Path $privDir "*"
                $null = & icacls.exe $privChildren /reset /T /C /Q 2>$null
            }
        }
    } catch { $null = $_ }
}

function Get-SPRuntimeDirectory {
    [CmdletBinding()]
    param(
        [string]$StateDir = "",
        [string]$InstallRoot = ""
    )
    $workRoot = ""
    if (-not [string]::IsNullOrEmpty(([string]($InstallRoot)).Trim())) {
        $cleanRoot = (Remove-SPProviderPrefix -InputPath $InstallRoot).TrimEnd('\')
        if ($cleanRoot -match '^[A-Za-z]:\\' -and (-not (Test-SPIsNetworkPath -PathToCheck $cleanRoot))) {
            $workRoot = $cleanRoot
        }
    }
    if ([string]::IsNullOrEmpty($workRoot) -and (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim()))) {
        $parent1 = Split-Path -Parent $StateDir
        if ($parent1 -and ((Split-Path -Leaf $parent1) -ieq "config")) {
            $workRoot = Split-Path -Parent $parent1
        }
    }
    if ([string]::IsNullOrEmpty($workRoot)) {
        if (-not [string]::IsNullOrEmpty(([string]($env:SP_INSTALL_DIR)).Trim()) -and $env:SP_INSTALL_DIR -match '^[A-Za-z]:\\' -and $env:SP_INSTALL_DIR -notmatch '(?i)\\Desktop(\\|$)') {
            $workRoot = $env:SP_INSTALL_DIR.TrimEnd('\')
        } else {
            $workRoot = Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install"
        }
    }
    $rtDir = Join-Path $workRoot "runtime"
    Set-SPDirectoryAdminOnlyAcl -DirectoryPath $rtDir
    return $rtDir
}

function Test-SPIsAdministrator {
    [CmdletBinding()]
    param()
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $pr = New-Object Security.Principal.WindowsPrincipal($id)
        return [bool]$pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        return $false
    }
}

function Get-SPDefaultLocalAdminAccount {
    [CmdletBinding()]
    param()
    $comp = if (-not [string]::IsNullOrEmpty(([string]$env:COMPUTERNAME).Trim())) { $env:COMPUTERNAME.Trim() } else { "." }
    try {
        $localUsers = if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
            @(Get-CimInstance -ClassName Win32_UserAccount -Filter "LocalAccount = True" -ErrorAction SilentlyContinue)
        } elseif (Get-Command Get-WmiObject -ErrorAction SilentlyContinue) {
            @(Get-WmiObject -Class Win32_UserAccount -Filter "LocalAccount = True" -ErrorAction SilentlyContinue)
        } else {
            @()
        }
        $rid500 = $localUsers | Where-Object { $_.SID -match '^S-1-5-21-[0-9-]+-500$' } | Select-Object -First 1
        if ($rid500 -and (-not $rid500.Disabled) -and (-not [string]::IsNullOrEmpty(([string]$rid500.Name).Trim()))) {
            return "$comp\$($rid500.Name)"
        }
        foreach ($lu in $localUsers) {
            if ($lu -and (-not $lu.Disabled) -and (-not [string]::IsNullOrEmpty(([string]$lu.Name).Trim()))) {
                if (Test-SPUserIsLocalAdmin -AccountName "$comp\$($lu.Name)") {
                    return "$comp\$($lu.Name)"
                }
            }
        }
        if ($rid500 -and (-not [string]::IsNullOrEmpty(([string]$rid500.Name).Trim()))) {
            return "$comp\$($rid500.Name)"
        }
    } catch { $null = $_ }
    return "$comp\Administrator"
}

function Test-SPUacConsentBrokerFailure {
    [CmdletBinding()]
    param(
        $ErrorRecordOrException
    )
    $ex = if ($ErrorRecordOrException -is [System.Management.Automation.ErrorRecord]) {
        $ErrorRecordOrException.Exception
    } elseif ($ErrorRecordOrException -is [System.Exception]) {
        $ErrorRecordOrException
    } else {
        $null
    }
    $msgCombined = ""
    $curEx = $ex
    $nativeCodes = New-Object System.Collections.Generic.List[int]
    while ($null -ne $curEx) {
        $msgCombined += " " + [string]$curEx.Message
        if ($curEx.PSObject.Properties['NativeErrorCode']) {
            try { $nativeCodes.Add([int]$curEx.NativeErrorCode) } catch { $null = $_ }
        }
        if ($curEx.PSObject.Properties['HResult']) {
            try { $nativeCodes.Add([int]$curEx.HResult) } catch { $null = $_ }
        }
        $curEx = $curEx.InnerException
    }

    # Normal user cancellation on a working UAC dialog is ERROR_CANCELLED (1223 / 0x800704C7 = -2147023673)
    $isUserCancelCode = ($nativeCodes.Contains(1223) -or $nativeCodes.Contains(-2147023673)) -and ($msgCombined -notmatch '(?i)0xc0000409|-1073740791')

    if ($msgCombined -match '(?i)0xc0000409|-1073740791|0xc0000005|0xc000027b|0xc0000142|file system error') {
        return $true
    }
    foreach ($badCode in @(-1073740791, -1073741819, -1073741189, -1073741502, 1067, 1285)) {
        if ($nativeCodes.Contains($badCode)) {
            return $true
        }
    }
    if (-not $isUserCancelCode) {
        try {
            if (Get-Command Get-WinEvent -ErrorAction SilentlyContinue) {
                $recentCrash = Get-WinEvent -FilterHashtable @{ LogName = "Application"; Id = 1000; StartTime = (Get-Date).AddSeconds(-12) } -MaxEvents 5 -ErrorAction SilentlyContinue |
                    Where-Object { $_.Message -match '(?i)consent\.exe|XamlHost\.dll|CredDialogHost' } | Select-Object -First 1
                if ($recentCrash) { return $true }
            }
        } catch { $null = $_ }
    }
    return $false
}

function Invoke-SPSecondaryLogonElevation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$ArgumentList,
        [string]$WorkingDirectory = "",
        [string]$ReasonDetail = "",
        [switch]$TriggeredByUacCrash
    )
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop

    if (-not ('SPSecondaryLogonValidator' -as [type])) {
        $valSrc = @"
using System;
using System.Runtime.InteropServices;
public static class SPSecondaryLogonValidator {
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool LogonUserW(
        string lpszUsername,
        string lpszDomain,
        string lpszPassword,
        int dwLogonType,
        int dwLogonProvider,
        out IntPtr phToken);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr hObject);
}
"@
        Add-Type -TypeDefinition $valSrc -ErrorAction SilentlyContinue
    }

    $sharedSt = Get-SPCoreSharedState
    $activeLang = if ($sharedSt -and $sharedSt.ActiveLanguage) { [string]$sharedSt.ActiveLanguage } else { "" }
    if ([string]::IsNullOrEmpty($activeLang.Trim())) {
        $activeLang = try { [System.Globalization.CultureInfo]::CurrentUICulture.Name } catch { "en-US" }
    }
    $isPl = ($activeLang -match '^(?i)pl')

    $txtTitle = if ($isPl) { "SharePoint Installer — Poświadczenia Administratora" } else { "SharePoint Installer — Administrator Credentials" }
    $txtHeader = if ($isPl) { "Uruchomienie z uprawnieniami Administratora" } else { "Run with Administrator Privileges" }
    $txtDesc = if ($TriggeredByUacCrash) {
        if ($isPl) {
            "Systemowy monit UAC (consent.exe / XAML) uległ awarii (0xC0000409). Podaj poświadczenia konta Administratora, aby uruchomić instalator bezpośrednio przez usługę Secondary Logon:"
        } else {
            "Windows UAC prompt (consent.exe / XAML) failed (0xC0000409). Enter Administrator account credentials to launch the installer via Secondary Logon:"
        }
    } else {
        if ($isPl) {
            "Podaj nazwę użytkownika i hasło konta należącego do lokalnej grupy Administratorzy:"
        } else {
            "Enter the username and password of an account in the local Administrators group:"
        }
    }
    $txtUserLbl = if ($isPl) { "Konto administratora (KOMPUTER\użytkownik lub DOMENA\użytkownik):" } else { "Administrator account (COMPUTER\user or DOMAIN\user):" }
    $txtPassLbl = if ($isPl) { "Hasło:" } else { "Password:" }
    $txtShowPass = if ($isPl) { "Pokaż hasło" } else { "Show password" }
    $txtOkBtn = if ($isPl) { "Uruchom instalator" } else { "Launch Installer" }
    $txtCancelBtn = if ($isPl) { "Anuluj" } else { "Cancel" }

    $defaultAdmin = Get-SPDefaultLocalAdminAccount
    $workDirUse = if (-not [string]::IsNullOrEmpty(([string]$WorkingDirectory).Trim()) -and (Test-Path -LiteralPath $WorkingDirectory -ErrorAction SilentlyContinue)) {
        $WorkingDirectory
    } else {
        "$env:windir\System32"
    }

    $script:spSecLogonLaunched = $false

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $txtTitle
    $form.ClientSize = New-Object System.Drawing.Size(500, 310)
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.TopMost = $true
    $form.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 52
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(0, 103, 184)

    $lblHeader = New-Object System.Windows.Forms.Label
    $lblHeader.Text = $txtHeader
    $lblHeader.ForeColor = [System.Drawing.Color]::White
    $lblHeader.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 12.0, [System.Drawing.FontStyle]::Bold)
    $lblHeader.Location = New-Object System.Drawing.Point(18, 13)
    $lblHeader.AutoSize = $true
    $pnlHeader.Controls.Add($lblHeader)
    $form.Controls.Add($pnlHeader)

    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = $txtDesc
    $lblDesc.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $lblDesc.Location = New-Object System.Drawing.Point(18, 64)
    $lblDesc.Size = New-Object System.Drawing.Size(464, 42)
    $form.Controls.Add($lblDesc)

    $lblUser = New-Object System.Windows.Forms.Label
    $lblUser.Text = $txtUserLbl
    $lblUser.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $lblUser.Location = New-Object System.Drawing.Point(18, 112)
    $lblUser.Size = New-Object System.Drawing.Size(464, 20)
    $form.Controls.Add($lblUser)

    $tbUser = New-Object System.Windows.Forms.TextBox
    $tbUser.Location = New-Object System.Drawing.Point(18, 134)
    $tbUser.Size = New-Object System.Drawing.Size(464, 26)
    $tbUser.Text = $defaultAdmin
    $form.Controls.Add($tbUser)

    $lblPass = New-Object System.Windows.Forms.Label
    $lblPass.Text = $txtPassLbl
    $lblPass.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $lblPass.Location = New-Object System.Drawing.Point(18, 168)
    $lblPass.Size = New-Object System.Drawing.Size(260, 20)
    $form.Controls.Add($lblPass)

    $chkShow = New-Object System.Windows.Forms.CheckBox
    $chkShow.Text = $txtShowPass
    $chkShow.Location = New-Object System.Drawing.Point(350, 166)
    $chkShow.Size = New-Object System.Drawing.Size(132, 22)
    $chkShow.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $form.Controls.Add($chkShow)

    $tbPass = New-Object System.Windows.Forms.TextBox
    $tbPass.Location = New-Object System.Drawing.Point(18, 190)
    $tbPass.Size = New-Object System.Drawing.Size(464, 26)
    $tbPass.UseSystemPasswordChar = $true
    $form.Controls.Add($tbPass)

    $chkShow.Add_CheckedChanged({
        $tbPass.UseSystemPasswordChar = (-not $chkShow.Checked)
    })

    if (Get-Command New-SPFieldToolTip -ErrorAction SilentlyContinue) {
        $elevTip = New-SPFieldToolTip
        Set-SPFieldToolTip -ToolTip $elevTip -Controls @($tbUser, $lblUser) -Key "ElevAdminUser" -Language $activeLang
        Set-SPFieldToolTip -ToolTip $elevTip -Controls @($tbPass, $lblPass) -Key "ElevAdminPass" -Language $activeLang
        Set-SPFieldToolTip -ToolTip $elevTip -Controls @($chkShow)          -Key "ShowPasswords" -Language $activeLang
    }

    $lblError = New-Object System.Windows.Forms.Label
    $lblError.Text = ""
    $lblError.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $lblError.Location = New-Object System.Drawing.Point(18, 222)
    $lblError.Size = New-Object System.Drawing.Size(464, 36)
    $form.Controls.Add($lblError)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = $txtOkBtn
    $btnOk.Location = New-Object System.Drawing.Point(228, 264)
    $btnOk.Size = New-Object System.Drawing.Size(150, 34)
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(0, 103, 184)
    $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.FlatAppearance.BorderSize = 0
    $form.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = $txtCancelBtn
    $btnCancel.Location = New-Object System.Drawing.Point(386, 264)
    $btnCancel.Size = New-Object System.Drawing.Size(96, 34)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.Controls.Add($btnCancel)

    $form.AcceptButton = $btnOk
    $form.CancelButton = $btnCancel

    $form.Add_Shown({
        $form.Activate()
        if (-not [string]::IsNullOrEmpty($tbUser.Text.Trim())) {
            $tbPass.Focus()
        } else {
            $tbUser.Focus()
        }
    })

    $btnOk.Add_Click({
        $lblError.Text = ""
        $rawAccount = $tbUser.Text.Trim()
        $rawPass = $tbPass.Text
        if ([string]::IsNullOrEmpty($rawAccount)) {
            $lblError.Text = if ($isPl) { "Podaj nazwę konta administratora." } else { "Please enter an Administrator account name." }
            $tbUser.Focus()
            return
        }

        $compLocal = if (-not [string]::IsNullOrEmpty(([string]$env:COMPUTERNAME).Trim())) { $env:COMPUTERNAME.Trim() } else { "." }
        $parsedDomain = ""
        $parsedUser = $rawAccount
        if ($rawAccount -match '^([^\\]+)\\(.+)$') {
            $parsedDomain = $matches[1].Trim()
            $parsedUser = $matches[2].Trim()
            if ($parsedDomain -eq ".") { $parsedDomain = $compLocal }
        } elseif ($rawAccount -match '^([^@]+)@(.+)$') {
            $parsedUser = $rawAccount
            $parsedDomain = ""
        } else {
            $parsedDomain = $compLocal
            $parsedUser = $rawAccount
        }

        $logonDomainArg = if ([string]::IsNullOrEmpty($parsedDomain)) { $null } else { $parsedDomain }
        $isConfirmedAdmin = $false
        $isRid500Account = $false
        if ('SPSecondaryLogonValidator' -as [type]) {
            [IntPtr]$hTok = [IntPtr]::Zero
            $okLogon = [SPSecondaryLogonValidator]::LogonUserW($parsedUser, $logonDomainArg, $rawPass, 2, 0, [ref]$hTok)
            $lastErr = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
            if (-not $okLogon -or $hTok -eq [IntPtr]::Zero) {
                if (@(1331, 1909) -contains $lastErr) {
                    $lblError.Text = if ($isPl) { "Konto '$rawAccount' jest wyłączone lub zablokowane (kod Win32: $lastErr)." } else { "Account '$rawAccount' is disabled or locked out (Win32 code: $lastErr)." }
                } else {
                    $lblError.Text = if ($isPl) { "Nieprawidłowa nazwa użytkownika lub hasło (kod Win32: $lastErr)." } else { "Invalid username or password (Win32 code: $lastErr)." }
                }
                $tbPass.SelectAll()
                $tbPass.Focus()
                return
            }
            try {
                $winId = New-Object System.Security.Principal.WindowsIdentity($hTok)
                try {
                    if ($winId.User -and $winId.User.Value -match '^S-1-5-21-[0-9-]+-500$') {
                        $isConfirmedAdmin = $true
                        $isRid500Account = $true
                    } elseif ($null -ne ($winId.Groups | Where-Object { $_.Value -eq "S-1-5-32-544" })) {
                        $isConfirmedAdmin = $true
                    }
                } finally {
                    $winId.Dispose()
                }
            } finally {
                $null = [SPSecondaryLogonValidator]::CloseHandle($hTok)
            }
            if (-not $isConfirmedAdmin) {
                $fullCheckName = if ($parsedDomain) { "$parsedDomain\$parsedUser" } else { $parsedUser }
                $isConfirmedAdmin = Test-SPUserIsLocalAdmin -AccountName $fullCheckName
            }
            if (-not $isConfirmedAdmin) {
                $lblError.Text = if ($isPl) { "Konto '$rawAccount' nie należy do lokalnej grupy Administratorzy. Podaj konto Administratora." } else { "Account '$rawAccount' is not in the local Administrators group. Enter an Administrator account." }
                $tbUser.SelectAll()
                $tbUser.Focus()
                return
            }
        }

        $secPwd = $null
        $startedProc = $null
        try {
            $secPwd = New-Object System.Security.SecureString
            foreach ($ch in $rawPass.ToCharArray()) {
                $secPwd.AppendChar($ch)
            }
            $secPwd.MakeReadOnly()

            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $FilePath
            $psi.Arguments = $ArgumentList
            $psi.WorkingDirectory = $workDirUse
            $psi.UseShellExecute = $false
            $psi.LoadUserProfile = $true
            $psi.UserName = $parsedUser
            if (-not [string]::IsNullOrEmpty($parsedDomain)) {
                $psi.Domain = $parsedDomain
            }
            $psi.Password = $secPwd
            try { $psi.EnvironmentVariables["SP_SEC_LOGON_ATTEMPT"] = "1" } catch { $null = $_ }
            if (-not $isRid500Account) {
                try { $psi.EnvironmentVariables["SP_SEC_LOGON_NON_RID500"] = "1" } catch { $null = $_ }
            }

            $startedProc = [System.Diagnostics.Process]::Start($psi)
            if ($null -ne $startedProc) {
                $script:spSecLogonLaunched = $true
                $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                $form.Close()
            } else {
                $lblError.Text = if ($isPl) { "Nie udało się uruchomić procesu przez Secondary Logon." } else { "Failed to start process via Secondary Logon." }
            }
        } catch {
            $eMsg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
            $lblError.Text = $eMsg
        } finally {
            if ($null -ne $startedProc) { try { $startedProc.Dispose() } catch { $null = $_ } }
            if ($null -ne $secPwd)      { try { $secPwd.Dispose() }      catch { $null = $_ } }
        }
    })

    try {
        $null = $form.ShowDialog()
    } finally {
        try { if ($elevTip) { $elevTip.Dispose() } } catch { $null = $_ }
        try { if ($lblHeader -and $lblHeader.Font) { $lblHeader.Font.Dispose() } } catch { $null = $_ }
        try { if ($form -and $form.Font) { $form.Font.Dispose() } } catch { $null = $_ }
        try { $form.Dispose() } catch { $null = $_ }
    }

    return [bool]$script:spSecLogonLaunched
}

function Invoke-SPElevatedRelaunchWithFallback {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$PsLaunchArgs,
        [string]$WorkingDirectory = "",
        [scriptblock]$WaitReadyCheck = $null,
        [switch]$Wait
    )
    $psExePath = Get-SPNativePowerShellExe
    $workDirUse = if (-not [string]::IsNullOrEmpty(([string]$WorkingDirectory).Trim()) -and (Test-Path -LiteralPath $WorkingDirectory -ErrorAction SilentlyContinue)) {
        $WorkingDirectory
    } else {
        "$env:windir\System32"
    }

    $sharedSt = Get-SPCoreSharedState
    $activeLang = if ($sharedSt -and $sharedSt.ActiveLanguage) { [string]$sharedSt.ActiveLanguage } else { "" }
    if ([string]::IsNullOrEmpty($activeLang.Trim())) {
        $activeLang = try { [System.Globalization.CultureInfo]::CurrentUICulture.Name } catch { "en-US" }
    }
    $isPl = ($activeLang -match '^(?i)pl')

    while ($true) {
        try {
            $spParams = @{
                FilePath         = $psExePath
                WorkingDirectory = $workDirUse
                ArgumentList     = $PsLaunchArgs
                Verb             = "RunAs"
                ErrorAction      = "Stop"
            }
            if ($Wait) { $spParams["Wait"] = $true }
            Start-Process @spParams | Out-Null
            if ((-not $Wait) -and $WaitReadyCheck) {
                for ($w = 0; $w -lt 16; $w++) {
                    Start-Sleep -Milliseconds 250
                    if (& $WaitReadyCheck) { break }
                }
            }
            return $true
        } catch {
            $caughtErr = $_
            $errMsg = [string]$caughtErr.Exception.Message
            $isUacCrash = Test-SPUacConsentBrokerFailure -ErrorRecordOrException $caughtErr
            if ($isUacCrash -and $env:SP_SEC_LOGON_ATTEMPT -eq "1") {
                # Prevent infinite elevation loop when UAC split-token prevents non-RID-500 Secondary Logon elevation
                try {
                    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
                    $loopMsg = if ($isPl) {
                        "System Windows UAC uruchomił konto bez pełnego tokena Administratora (split token). Uruchom PowerShell jako Administrator (wbudowane konto Administrator lub wyłącz UAC dla konta instalacyjnego)."
                    } else {
                        "Windows UAC launched the account with a filtered non-elevated split token. Please launch PowerShell as Administrator (using built-in Administrator or an elevated console)."
                    }
                    [System.Windows.Forms.MessageBox]::Show($loopMsg, "SharePoint Installer - UAC", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                } catch { $null = $_ }
                return $false
            }

            if ($isUacCrash) {
                $secOk = Invoke-SPSecondaryLogonElevation -FilePath $psExePath -ArgumentList $PsLaunchArgs -WorkingDirectory $workDirUse -ReasonDetail $errMsg -TriggeredByUacCrash
                if ($secOk) {
                    if ($WaitReadyCheck) {
                        for ($w = 0; $w -lt 24; $w++) {
                            Start-Sleep -Milliseconds 250
                            if (& $WaitReadyCheck) { break }
                        }
                    }
                    return $true
                }
                return $false
            }

            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $promptBody = if ($isPl) {
                "Instalator SharePoint wymaga uprawnień Administratora.`n`n• Kliknij 'Tak' (Yes), aby ponowić systemowy monit UAC.`n• Kliknij 'Nie' (No), aby wpisać poświadczenia Administratora w oknie instalatora (Secondary Logon).`n• Kliknij 'Anuluj' (Cancel), aby zakończyć.`n`nSzczegóły: $errMsg"
            } else {
                "SharePoint Installer requires Administrator privileges.`n`n• Click 'Yes' to retry the system UAC prompt.`n• Click 'No' to enter Administrator credentials directly (Secondary Logon fallback).`n• Click 'Cancel' to exit.`n`nDetails: $errMsg"
            }
            $promptTitle = if ($isPl) { "Wymagane uprawnienia Administratora" } else { "Administrator Privileges Required" }
            $topOwner = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false }
            $dlgRes = [System.Windows.Forms.DialogResult]::Cancel
            try {
                $dlgRes = [System.Windows.Forms.MessageBox]::Show(
                    $topOwner,
                    $promptBody,
                    $promptTitle,
                    [System.Windows.Forms.MessageBoxButtons]::YesNoCancel,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                )
            } finally {
                try { $topOwner.Dispose() } catch { $null = $_ }
            }

            if ($dlgRes -eq [System.Windows.Forms.DialogResult]::Yes) {
                continue
            } elseif ($dlgRes -eq [System.Windows.Forms.DialogResult]::No) {
                $secManualOk = Invoke-SPSecondaryLogonElevation -FilePath $psExePath -ArgumentList $PsLaunchArgs -WorkingDirectory $workDirUse -ReasonDetail $errMsg
                if ($secManualOk) {
                    if ($WaitReadyCheck) {
                        for ($w = 0; $w -lt 24; $w++) {
                            Start-Sleep -Milliseconds 250
                            if (& $WaitReadyCheck) { break }
                        }
                    }
                    return $true
                }
                return $false
            } else {
                return $false
            }
        }
    }
}

function Assert-SPAdministrator {
    [CmdletBinding()]
    param(
        [string]$Tag = "SP-ADMIN",
        [string]$RelaunchScript = "",
        [string[]]$RelaunchArgs = @()
    )
    if (-not (Test-SPIsAdministrator)) {
        if (-not [string]::IsNullOrEmpty(([string]($RelaunchScript)).Trim()) -and (Test-Path -LiteralPath $RelaunchScript -ErrorAction SilentlyContinue)) {
            $warnMsg = Get-SPText -Key "ConsoleAdminRequired" -Default "Administrator privileges are required. Restarting script as Administrator..."
            Write-SPConsole -Message $warnMsg -Level "Warning" -Tag $Tag
            $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$RelaunchScript`"")
            if ($RelaunchArgs -and $RelaunchArgs.Count -gt 0) {
                $argList += $RelaunchArgs
            }
            $elevOk = Invoke-SPElevatedRelaunchWithFallback -PsLaunchArgs ($argList -join " ")
            exit $(if ($elevOk) { 0 } else { 1 })
        }
        $msg = Get-SPText -Key "ConsoleAdminRequired" -Default "Administrator privileges are required. Run PowerShell as Administrator and try again."
        Write-SPConsole -Message $msg -Level "Error" -Tag $Tag
        throw $msg
    }
}

function Test-SPUserIsLocalAdmin {
    [CmdletBinding()]
    param(
        [Alias("Account", "User", "UserName")]
        [string]$AccountName = ""
    )
    if ([string]::IsNullOrEmpty(([string]($AccountName)).Trim())) { return $false }
    $targetAcc = $AccountName.Trim()
    try {
        $curId = [Security.Principal.WindowsIdentity]::GetCurrent()
        if ($curId -and $curId.Name -ieq $targetAcc) {
            if ($null -ne ($curId.Groups | Where-Object { $_.Value -eq "S-1-5-32-544" })) {
                return $true
            }
            if ($curId.User -and $curId.User.Value -match '^S-1-5-21-[0-9-]+-500$') {
                return $true
            }
            return $false
        }
    } catch { $null = $_ }

    # Resolve target account SID first so we never confuse PC\user with DOMAIN\user and properly evaluate nested AD groups
    $targetSid = $null
    try {
        $ntAcc = New-Object System.Security.Principal.NTAccount($targetAcc)
        $targetSid = $ntAcc.Translate([System.Security.Principal.SecurityIdentifier]).Value
        if ($targetSid -match '^S-1-5-21-[0-9-]+-500$') { return $true }
    } catch { $null = $_ }

    # Recursive nested-group check via System.DirectoryServices.AccountManagement (works on domain & local)
    try {
        Add-Type -AssemblyName System.DirectoryServices.AccountManagement -ErrorAction Stop
        $machCtx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext([System.DirectoryServices.AccountManagement.ContextType]::Machine)
        $domCtx = $null
        try {
            $admGrp = [System.DirectoryServices.AccountManagement.GroupPrincipal]::FindByIdentity($machCtx, [System.DirectoryServices.AccountManagement.IdentityType]::Sid, "S-1-5-32-544")
            if ($admGrp) {
                $userSids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                if ($targetSid) { $null = $userSids.Add($targetSid) }
                $usrPrinc = $null
                if ($targetSid) {
                    $usrPrinc = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($machCtx, [System.DirectoryServices.AccountManagement.IdentityType]::Sid, $targetSid)
                }
                if (-not $usrPrinc) {
                    try {
                        $domCtx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext([System.DirectoryServices.AccountManagement.ContextType]::Domain)
                        if ($targetSid) {
                            $usrPrinc = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($domCtx, [System.DirectoryServices.AccountManagement.IdentityType]::Sid, $targetSid)
                        } else {
                            $usrPrinc = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($domCtx, $targetAcc)
                        }
                    } catch { $null = $_ }
                }
                if ($usrPrinc) {
                    try {
                        if ($usrPrinc.Sid) { $null = $userSids.Add($usrPrinc.Sid.Value) }
                        foreach ($ag in $usrPrinc.GetAuthorizationGroups()) {
                            try {
                                if ($ag -and $ag.Sid) { $null = $userSids.Add($ag.Sid.Value) }
                            } finally {
                                if ($ag) { try { $ag.Dispose() } catch { $null = $_ } }
                            }
                        }
                    } finally {
                        try { $usrPrinc.Dispose() } catch { $null = $_ }
                    }
                }
                foreach ($mem in $admGrp.Members) {
                    try {
                        if ($mem -and $mem.Sid -and $userSids.Contains($mem.Sid.Value)) {
                            return $true
                        }
                    } finally {
                        if ($mem) { try { $mem.Dispose() } catch { $null = $_ } }
                    }
                }
                return $false
            }
        } finally {
            if ($admGrp)  { try { $admGrp.Dispose() }  catch { $null = $_ } }
            if ($domCtx)  { try { $domCtx.Dispose() }  catch { $null = $_ } }
            if ($machCtx) { try { $machCtx.Dispose() } catch { $null = $_ } }
        }
    } catch { $null = $_ }

    # Fallback: direct ADSI Administrators membership comparing full DOMAIN/user or SID (releasing every DirectoryEntry)
    $grpObj = $null
    try {
        $admGrpName = ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1]
        $normTargetSlash = ($targetAcc -replace '^\.\\', "$env:COMPUTERNAME\") -replace '\\', '/'
        $grpObj = [ADSI]"WinNT://$env:COMPUTERNAME/$admGrpName,group"
        foreach ($m in @($grpObj.psbase.Invoke("Members"))) {
            $de = New-Object System.DirectoryServices.DirectoryEntry($m)
            try {
                if ($targetSid -and $de.Properties["objectSid"] -and $de.Properties["objectSid"].Value) {
                    $mSid = (New-Object System.Security.Principal.SecurityIdentifier([byte[]]$de.Properties["objectSid"].Value, 0)).Value
                    if ($mSid -ieq $targetSid) { return $true }
                }
                $mPath = [string]$de.Path
                if ($normTargetSlash -match '/' -and $mPath -match ("(?i)/" + [regex]::Escape($normTargetSlash) + "$")) {
                    return $true
                }
            } finally {
                try { $de.Dispose() } catch { $null = $_ }
            }
        }
    } catch { $null = $_ } finally {
        if ($grpObj) { try { $grpObj.Dispose() } catch { $null = $_ } }
    }
    return $false
}

function Resolve-SPOriginalInteractiveUser {
    [CmdletBinding()]
    param(
        [string]$ExplicitUser = "",
        [string]$StateDir = "",
        [switch]$Persist
    )
    $resolvedUser = ""
    if (-not [string]::IsNullOrEmpty(([string]($ExplicitUser)).Trim()) -and $ExplicitUser -notlike "-*") {
        $resolvedUser = $ExplicitUser.Trim()
    }

    if ([string]::IsNullOrEmpty(([string]($resolvedUser)).Trim())) {
        $consoleUser = ""
        try {
            $cs = if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
                Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue
            } elseif (Get-Command Get-WmiObject -ErrorAction SilentlyContinue) {
                Get-WmiObject -Class Win32_ComputerSystem -ErrorAction SilentlyContinue
            } else {
                $null
            }
            if ($cs -and $cs.UserName) { $consoleUser = [string]$cs.UserName }
        } catch { $null = $_ }

        if ([string]::IsNullOrEmpty(([string]($consoleUser)).Trim())) {
            try {
                $curSessId = (Get-Process -Id $PID).SessionId
                if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
                    $expProc = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'explorer.exe' AND SessionId = $curSessId" -ErrorAction SilentlyContinue | Select-Object -First 1
                    if (-not $expProc) {
                        $expProc = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'explorer.exe'" -ErrorAction SilentlyContinue | Select-Object -First 1
                    }
                    if ($expProc) {
                        $expOwner = Invoke-CimMethod -InputObject $expProc -MethodName GetOwner -ErrorAction SilentlyContinue
                        if ($expOwner -and $expOwner.User) {
                            $consoleUser = if ($expOwner.Domain) { "$($expOwner.Domain)\$($expOwner.User)" } else { [string]$expOwner.User }
                        }
                    }
                } elseif (Get-Command Get-WmiObject -ErrorAction SilentlyContinue) {
                    $expProc = Get-WmiObject -Class Win32_Process -Filter "Name = 'explorer.exe' AND SessionId = $curSessId" -ErrorAction SilentlyContinue | Select-Object -First 1
                    if (-not $expProc) {
                        $expProc = Get-WmiObject -Class Win32_Process -Filter "Name = 'explorer.exe'" -ErrorAction SilentlyContinue | Select-Object -First 1
                    }
                    if ($expProc) {
                        $expOwner = $expProc.GetOwner()
                        if ($expOwner -and $expOwner.User) {
                            $consoleUser = if ($expOwner.Domain) { "$($expOwner.Domain)\$($expOwner.User)" } else { [string]$expOwner.User }
                        }
                    }
                }
            } catch { $null = $_ }
        }
        if (-not [string]::IsNullOrEmpty(([string]($consoleUser)).Trim())) {
            $resolvedUser = $consoleUser.Trim()
        }
    }

    if ([string]::IsNullOrEmpty(([string]($resolvedUser)).Trim())) {
        $candidateFiles = New-Object System.Collections.Generic.List[string]
        if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
            $candidateFiles.Add((Join-Path $StateDir "original_user.txt"))
        }
        if (-not [string]::IsNullOrEmpty(([string]($env:TEMP)).Trim())) {
            $candidateFiles.Add((Join-Path $env:TEMP "sp_original_user.txt"))
        }
        foreach ($uf in $candidateFiles) {
            if (Test-Path -LiteralPath $uf -ErrorAction SilentlyContinue) {
                try {
                    $val = (Get-Content -LiteralPath $uf -ErrorAction SilentlyContinue | Select-Object -First 1)
                    if ($val -and -not [string]::IsNullOrEmpty(([string]([string]$val)).Trim()) -and ([string]$val) -notlike "-*") {
                        $resolvedUser = ([string]$val).Trim()
                        break
                    }
                } catch { $null = $_ }
            }
        }
    }

    if ([string]::IsNullOrEmpty(([string]($resolvedUser)).Trim())) {
        try {
            $idName = [Security.Principal.WindowsIdentity]::GetCurrent().Name
            if (-not [string]::IsNullOrEmpty(([string]($idName)).Trim())) { $resolvedUser = $idName.Trim() }
        } catch { $null = $_ }
    }
    if ([string]::IsNullOrEmpty(([string]($resolvedUser)).Trim())) {
        $resolvedUser = "$env:USERDOMAIN\$env:USERNAME"
    }

    if ($Persist -and -not [string]::IsNullOrEmpty(([string]($resolvedUser)).Trim())) {
        if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
            try {
                if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
                    New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
                }
                [System.IO.File]::WriteAllText((Join-Path $StateDir "original_user.txt"), $resolvedUser, [System.Text.Encoding]::UTF8)
            } catch { $null = $_ }
        }
    }

    return $resolvedUser
}

# ==============================================================================
# 2. NETWORK PATHS & SMB TRUST INITIALIZATION
# ==============================================================================
function Remove-SPProviderPrefix {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    [CmdletBinding()]
    param([string]$InputPath)
    if ([string]::IsNullOrEmpty(([string]($InputPath)).Trim())) { return "" }
    $clean = $InputPath.Trim()
    if ($clean -match '^[^\\/:]+::(.*)$') {
        $clean = $matches[1]
    }
    return $clean
}

function Test-SPIsNetworkPath {
    [CmdletBinding()]
    param([string]$PathToCheck)
    $clean = Remove-SPProviderPrefix -InputPath $PathToCheck
    if ([string]::IsNullOrEmpty(([string]($clean)).Trim())) { return $false }
    if ($clean -like "\\*") { return $true }
    if ($clean -match '^([a-zA-Z]):') {
        $drv = $matches[1].ToUpper()
        try {
            $di = New-Object System.IO.DriveInfo($drv)
            if ($di.DriveType -eq [System.IO.DriveType]::Network) { return $true }
            if ($di.DriveType -eq [System.IO.DriveType]::Fixed -or $di.DriveType -eq [System.IO.DriveType]::Removable -or $di.DriveType -eq [System.IO.DriveType]::CDRom) {
                return $false
            }
        } catch { $null = $_ }
        try {
            $curNet = Get-ItemProperty -Path "HKCU:\Network\$drv" -ErrorAction SilentlyContinue
            if ($curNet -and $curNet.RemotePath) { return $true }
        } catch { $null = $_ }
        try {
            $hkuProps = @(Get-ItemProperty -Path "Registry::HKEY_USERS\*\Network\$drv" -ErrorAction SilentlyContinue)
            foreach ($hp in $hkuProps) {
                if ($hp -and $hp.RemotePath) { return $true }
            }
        } catch { $null = $_ }
    }
    return $false
}

function Resolve-SPCanonicalNetworkPath {
    [CmdletBinding()]
    param([string]$PathToResolve)
    $clean = Remove-SPProviderPrefix -InputPath $PathToResolve
    if ([string]::IsNullOrEmpty(([string]($clean)).Trim())) { return "" }
    if ($clean.Length -gt 3) { $clean = $clean.TrimEnd('\') }
    if ($clean -like "\\*") { return $clean }
    if ($clean -match '^([A-Za-z]):(\\.*)?$') {
        $drvLetter = $matches[1].ToUpper()
        $relRest = if ($matches[2]) { $matches[2].TrimStart('\') } else { "" }
        # Never corrupt an existing local physical drive into another user's HKU mapped share
        try {
            $di = New-Object System.IO.DriveInfo($drvLetter)
            if ($di.DriveType -eq [System.IO.DriveType]::Fixed -or $di.DriveType -eq [System.IO.DriveType]::Removable -or $di.DriveType -eq [System.IO.DriveType]::CDRom) {
                return $clean
            }
        } catch { $null = $_ }
        try {
            $netKey = Get-ItemProperty -Path "HKCU:\Network\$drvLetter" -ErrorAction SilentlyContinue
            if ($netKey -and $netKey.RemotePath) {
                $unc = if ([string]::IsNullOrEmpty(([string]($relRest)).Trim())) { $netKey.RemotePath } else { Join-Path $netKey.RemotePath $relRest }
                return $unc.TrimEnd('\')
            }
        } catch { $null = $_ }
        try {
            $hkuKeys = @(Get-ItemProperty -Path "Registry::HKEY_USERS\*\Network\$drvLetter" -ErrorAction SilentlyContinue)
            foreach ($hk in $hkuKeys) {
                if ($hk -and $hk.RemotePath) {
                    $unc = if ([string]::IsNullOrEmpty(([string]($relRest)).Trim())) { $hk.RemotePath } else { Join-Path $hk.RemotePath $relRest }
                    return $unc.TrimEnd('\')
                }
            }
        } catch { $null = $_ }
    }
    return $clean
}

function Initialize-SPNetworkShareTrust {
    [CmdletBinding()]
    param(
        [string]$SourcePath = "",
        [string]$CommandPath = "",
        [switch]$IncludeMachineScope
    )
    $env:SEE_MASK_NOZONECHECKS = "1"
    $isAdmin = Test-SPIsAdministrator

    if ($isAdmin -and $IncludeMachineScope) {
        try {
            $sysPolKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
            if (Test-Path -LiteralPath $sysPolKey -ErrorAction SilentlyContinue) {
                New-ItemProperty -Path $sysPolKey -Name "EnableLinkedConnections" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
            }
        } catch { $null = $_ }
    }

    $uncServers = New-Object System.Collections.Generic.List[string]
    foreach ($cand in @($SourcePath, $CommandPath)) {
        if ($cand -match '^\\\\([^\\]+)\\') {
            $srv = $matches[1].Trim()
            if ($srv -and -not $uncServers.Contains($srv)) { $uncServers.Add($srv) }
        }
    }
    try {
        foreach ($nk in @(Get-ChildItem "Registry::HKEY_USERS\*\Network\*" -ErrorAction SilentlyContinue)) {
            $rem = (Get-ItemProperty -Path $nk.PSPath -ErrorAction SilentlyContinue).RemotePath
            if ($rem -match '^\\\\([^\\]+)\\') {
                $srv = $matches[1].Trim()
                if ($srv -and -not $uncServers.Contains($srv)) { $uncServers.Add($srv) }
            }
        }
    } catch { $null = $_ }

    if ($uncServers.Count -eq 0) { return }

    $regBases = New-Object System.Collections.Generic.List[string]
    $regBases.Add("HKCU:\Software")
    if ($isAdmin -and $IncludeMachineScope) {
        $regBases.Add("HKLM:\SOFTWARE")
        try {
            foreach ($uKey in @(Get-ChildItem "Registry::HKEY_USERS" -ErrorAction SilentlyContinue)) {
                if ($uKey.PSChildName -match '^S-1-5-21-' -and $uKey.PSChildName -notmatch '_Classes$') {
                    $regBases.Add("Registry::HKEY_USERS\$($uKey.PSChildName)\Software")
                }
            }
        } catch { $null = $_ }
    }

    # Trust only the specific SMB repository host(s) in Local Intranet ZoneMap (do NOT globally disable MOTW or rewrite .ps1 shell handler)
    foreach ($base in $regBases) {
        try {
            $idx = 1
            foreach ($srv in $uncServers) {
                $zmRange = "$base\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Ranges\SPInstallerUNC$idx"
                New-Item -Path $zmRange -Force -ErrorAction SilentlyContinue | Out-Null
                New-ItemProperty -Path $zmRange -Name ":Range" -Value $srv -PropertyType String -Force -ErrorAction SilentlyContinue | Out-Null
                New-ItemProperty -Path $zmRange -Name "*" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
                New-ItemProperty -Path $zmRange -Name "file" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
                if ($srv -notmatch '^\d+\.\d+\.\d+\.\d+$') {
                    $zmDom = "$base\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\$srv"
                    New-Item -Path $zmDom -Force -ErrorAction SilentlyContinue | Out-Null
                    New-ItemProperty -Path $zmDom -Name "*" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
                    New-ItemProperty -Path $zmDom -Name "file" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $idx++
            }
        } catch { $null = $_ }
    }
}

# ==============================================================================
# 3. UNIFIED REBOOT AUTO-RESUME & ONE-TIME AUTOLOGON LIFECYCLE (JIT)
# ==============================================================================
function Set-SPPrivateStateFileAcl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath
    )
    if ([string]::IsNullOrEmpty(([string]($FilePath)).Trim()) -or (-not (Test-Path -LiteralPath $FilePath -ErrorAction SilentlyContinue))) {
        return
    }
    try {
        $acl = New-Object System.Security.AccessControl.FileSecurity
        $acl.SetAccessRuleProtection($true, $false)
        $sidSystem = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")
        $sidAdmins = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")
        $ruleSystem = New-Object System.Security.AccessControl.FileSystemAccessRule(
            $sidSystem,
            [System.Security.AccessControl.FileSystemRights]::FullControl,
            [System.Security.AccessControl.AccessControlType]::Allow
        )
        $ruleAdmins = New-Object System.Security.AccessControl.FileSystemAccessRule(
            $sidAdmins,
            [System.Security.AccessControl.FileSystemRights]::FullControl,
            [System.Security.AccessControl.AccessControlType]::Allow
        )
        $acl.AddAccessRule($ruleSystem)
        $acl.AddAccessRule($ruleAdmins)
        Set-Acl -LiteralPath $FilePath -AclObject $acl -ErrorAction SilentlyContinue
    } catch { $null = $_ }
}

function Protect-SPAutoLogonSecret {
    [CmdletBinding()]
    param(
        [string]$PlainText = ""
    )
    if ([string]::IsNullOrEmpty($PlainText)) { return "" }
    try {
        try { Add-Type -AssemblyName "System.Security" -ErrorAction SilentlyContinue } catch { [void][System.Reflection.Assembly]::LoadWithPartialName("System.Security") }
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($PlainText)
        $entropy = [System.Text.Encoding]::UTF8.GetBytes("SPInstaller-AutoLogon-DPAPI-v1")
        $enc = [System.Security.Cryptography.ProtectedData]::Protect(
            $bytes,
            $entropy,
            [System.Security.Cryptography.DataProtectionScope]::LocalMachine
        )
        return ("dpapi:" + [System.Convert]::ToBase64String($enc))
    } catch {
        return ""
    }
}

function Unprotect-SPAutoLogonSecret {
    [CmdletBinding()]
    param(
        [Alias("ProtectedBase64")]
        [string]$ProtectedText = ""
    )
    if ([string]::IsNullOrEmpty(([string]($ProtectedText)).Trim())) { return "" }
    $raw = ([string]$ProtectedText).Trim()
    if (-not $raw.StartsWith("dpapi:", [System.StringComparison]::OrdinalIgnoreCase)) {
        return ""
    }
    try {
        try { Add-Type -AssemblyName "System.Security" -ErrorAction SilentlyContinue } catch { [void][System.Reflection.Assembly]::LoadWithPartialName("System.Security") }
        $b64 = $raw.Substring(6)
        $enc = [System.Convert]::FromBase64String($b64)
        $entropy = [System.Text.Encoding]::UTF8.GetBytes("SPInstaller-AutoLogon-DPAPI-v1")
        $bytes = [System.Security.Cryptography.ProtectedData]::Unprotect(
            $enc,
            $entropy,
            [System.Security.Cryptography.DataProtectionScope]::LocalMachine
        )
        return [System.Text.Encoding]::UTF8.GetString($bytes)
    } catch {
        return ""
    }
}

function Enable-SPWinlogonAutoLogonOnce {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Domain,
        [Parameter(Mandatory = $true)]
        [string]$UserName,
        [Parameter(Mandatory = $true)]
        [string]$Password,
        [string]$StateDir = "",
        [switch]$ForLogoff
    )
    if ([string]::IsNullOrEmpty(([string]($UserName)).Trim()) -or [string]::IsNullOrEmpty($Password)) {
        return $false
    }
    $effDom = if ([string]::IsNullOrEmpty(([string]($Domain)).Trim()) -or $Domain -eq ".") { $env:COMPUTERNAME } else { $Domain.Trim() }
    $effUsr = $UserName.Trim()
    $wlPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
    try {
        if (-not (Test-Path -LiteralPath $wlPath -ErrorAction SilentlyContinue)) {
            return $false
        }
        $forceVal = if ($ForLogoff) { "1" } else { "0" }
        New-ItemProperty -Path $wlPath -Name "AutoAdminLogon" -Value "1" -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $wlPath -Name "AutoLogonCount" -Value 1 -PropertyType DWord -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $wlPath -Name "ForceAutoLogon" -Value $forceVal -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $wlPath -Name "DefaultDomainName" -Value $effDom -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $wlPath -Name "DefaultUserName" -Value $effUsr -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $wlPath -Name "DefaultPassword" -Value $Password -PropertyType String -Force -ErrorAction Stop | Out-Null
        Remove-ItemProperty -Path $wlPath -Name "AutoLogonSID" -Force -ErrorAction SilentlyContinue
    } catch {
        return $false
    }

    $flagPayload = "$effDom\$effUsr"
    $effStateDir = if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        $StateDir
    } else {
        Join-Path (Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install") "config\state"
    }
    try {
        Set-SPDirectoryAdminOnlyAcl -DirectoryPath $effStateDir
        $flagPath = Join-Path $effStateDir "autologon_once.flag"
        [System.IO.File]::WriteAllText($flagPath, $flagPayload, [System.Text.Encoding]::UTF8)
        Set-SPPrivateStateFileAcl -FilePath $flagPath
    } catch { $null = $_ }
    return $true
}

function Disable-SPWinlogonAutoLogon {
    [CmdletBinding()]
    param(
        [string]$StateDir = "",
        [Alias("Account", "User")]
        [string]$AccountName = "",
        [switch]$ClearStateFile,
        [switch]$OnlyIfArmedByInstaller
    )
    $effStateDir = if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        $StateDir
    } else {
        Join-Path (Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install") "config\state"
    }
    $flagCandidates = New-Object System.Collections.Generic.List[string]
    $flagCandidates.Add((Join-Path $effStateDir "autologon_once.flag"))
    $flagCandidates.Add((Join-Path $effStateDir "bootstrap_autologon_once.flag"))
    # Legacy flags in Public (clean up if present from older versions)
    $flagCandidates.Add("C:\Users\Public\sp_autologon_once.flag")
    $flagCandidates.Add("C:\Users\Public\sp_bootstrap_autologon_once.flag")

    $hasAnyFlag = $false
    foreach ($fc in $flagCandidates) {
        if (Test-Path -LiteralPath $fc -ErrorAction SilentlyContinue) {
            $hasAnyFlag = $true
            break
        }
    }

    if ($OnlyIfArmedByInstaller -and (-not $hasAnyFlag)) {
        return $false
    }

    $hklmDisarmed = $false
    try {
        $wlPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
        if (Test-Path -LiteralPath $wlPath -ErrorAction SilentlyContinue) {
            New-ItemProperty -Path $wlPath -Name "AutoAdminLogon" -Value "0" -PropertyType String -Force -ErrorAction Stop | Out-Null
            New-ItemProperty -Path $wlPath -Name "ForceAutoLogon" -Value "0" -PropertyType String -Force -ErrorAction Stop | Out-Null
            Remove-ItemProperty -Path $wlPath -Name "DefaultPassword" -Force -ErrorAction SilentlyContinue
            Remove-ItemProperty -Path $wlPath -Name "AutoLogonCount" -Force -ErrorAction SilentlyContinue
            Remove-ItemProperty -Path $wlPath -Name "AutoLogonSID" -Force -ErrorAction SilentlyContinue
            $hklmDisarmed = $true
        }
    } catch {
        $hklmDisarmed = $false
    }

    try {
        if (Get-Command Unregister-ScheduledTask -ErrorAction SilentlyContinue) {
            Unregister-ScheduledTask -TaskName "SP_InteractiveLogoffOnce" -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
        } else {
            $null = & schtasks.exe /Delete /TN "SP_InteractiveLogoffOnce" /F 2>$null
        }
    } catch {
        try { $null = & schtasks.exe /Delete /TN "SP_InteractiveLogoffOnce" /F 2>$null } catch { $null = $_ }
    }

    if ($ClearStateFile -and (-not [string]::IsNullOrEmpty(([string]($effStateDir)).Trim()))) {
        try {
            Set-SPDirectoryAdminOnlyAcl -DirectoryPath $effStateDir
            $alFilePath = Join-Path $effStateDir "autologon.json"
            $escAcc = ([string]$AccountName) -replace '\\', '\\' -replace '"', '\"'
            $alJson = "{`r`n    `"enabled`": false,`r`n    `"account`": `"$escAcc`",`r`n    `"passwordUpdatedAtUtc`": `"`",`r`n    `"protectedPassword`": `"`"`r`n}"
            [System.IO.File]::WriteAllText($alFilePath, $alJson, [System.Text.Encoding]::UTF8)
            Set-SPPrivateStateFileAcl -FilePath $alFilePath
        } catch { $null = $_ }
    }

    # Only delete disarm flag files once HKLM Winlogon was actually cleared (prevents non-admin logon from erasing flag before elevated cleanup)
    if ($hklmDisarmed) {
        foreach ($fl in $flagCandidates) {
            if (Test-Path -LiteralPath $fl -ErrorAction SilentlyContinue) {
                try { Remove-Item -LiteralPath $fl -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
            }
        }
    }
    return $hklmDisarmed
}

function Unregister-SPAutoResume {
    [CmdletBinding()]
    param(
        [switch]$KeepScheduledTask,
        [string]$StateDir = "",
        [string]$InstallRoot = ""
    )
    if (-not $KeepScheduledTask) {
        foreach ($tn in @("SP2013_AutoResumeTask", "SP_InteractiveLogoffOnce")) {
            try {
                if (Get-Command Unregister-ScheduledTask -ErrorAction SilentlyContinue) {
                    Unregister-ScheduledTask -TaskName $tn -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                } else {
                    $null = & schtasks.exe /Delete /TN $tn /F 2>$null
                }
            } catch {
                try { $null = & schtasks.exe /Delete /TN $tn /F 2>$null } catch { $null = $_ }
            }
        }
    }

    $regKeys = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run",
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce",
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run",
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce"
    )
    foreach ($rk in $regKeys) {
        try {
            if (Test-Path -LiteralPath $rk -ErrorAction SilentlyContinue) {
                foreach ($valName in @("SP2013_ResumeInstall", "SP2013_Installer", "*ResumeSPInstall")) {
                    Remove-ItemProperty -Path $rk -Name $valName -Force -ErrorAction SilentlyContinue
                }
            }
        } catch { $null = $_ }
    }

    $commonStartup = Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "Microsoft\Windows\Start Menu\Programs\StartUp"
    $rtDir = Get-SPRuntimeDirectory -StateDir $StateDir -InstallRoot $InstallRoot
    $resumeFiles = New-Object System.Collections.Generic.List[string]
    if (-not $KeepScheduledTask) {
        $resumeFiles.Add((Join-Path $rtDir "SPInstaller_AutoResume.ps1"))
        $resumeFiles.Add("C:\Users\Public\SP2013_AutoResume.ps1")
        $resumeFiles.Add("C:\Users\Public\SP2013_NetworkResume.ps1")
    }
    $resumeFiles.Add((Join-Path $commonStartup "SP2013_AutoResume.cmd"))
    foreach ($rf in $resumeFiles) {
        try {
            if (Test-Path -LiteralPath $rf -ErrorAction SilentlyContinue) {
                Remove-Item -LiteralPath $rf -Force -ErrorAction SilentlyContinue
            }
        } catch { $null = $_ }
    }
}

function Disable-SPBootstrapAutoLogonOnce {
    [CmdletBinding()]
    param(
        [string]$StateDir = "",
        [Alias("Account", "User")]
        [string]$AccountName = "",
        [switch]$Force
    )
    $effStateDir = if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        $StateDir
    } else {
        Join-Path (Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install") "config\state"
    }
    $pubFlag = "C:\Users\Public\sp_bootstrap_autologon_once.flag"
    $locFlag = Join-Path $effStateDir "bootstrap_autologon_once.flag"
    $hasBootFlag = (Test-Path -LiteralPath $pubFlag -ErrorAction SilentlyContinue) -or (Test-Path -LiteralPath $locFlag -ErrorAction SilentlyContinue)

    if (-not $Force -and -not $hasBootFlag) {
        return $false
    }

    return (Disable-SPWinlogonAutoLogon -StateDir $effStateDir -AccountName $AccountName -ClearStateFile)
}

function Register-SPAutoResume {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias("ScriptPath")]
        [string]$TargetScriptPath,
        [Alias("AccountName", "Account", "User")]
        [string]$TaskUser = "",
        [string]$StateDir = "",
        [string]$InstallRoot = "",
        [string]$NetworkSourceRoot = "",
        [string]$Language = "",
        [string]$Phase = "",
        [switch]$ClearWinlogonOnResume
    )
    $null = $NetworkSourceRoot
    $null = $ClearWinlogonOnResume
    $effUser = if (-not [string]::IsNullOrEmpty(([string]($TaskUser)).Trim()) -and $TaskUser -notlike "-*") {
        $TaskUser.Trim()
    } else {
        Resolve-SPOriginalInteractiveUser -StateDir $StateDir
    }
    $effStateDir = if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        $StateDir
    } elseif (-not [string]::IsNullOrEmpty(([string]($InstallRoot)).Trim())) {
        Join-Path ($InstallRoot.TrimEnd('\')) "config\state"
    } else {
        Join-Path (Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install") "config\state"
    }
    try {
        Set-SPDirectoryAdminOnlyAcl -DirectoryPath $effStateDir
        [System.IO.File]::WriteAllText((Join-Path $effStateDir "original_user.txt"), $effUser, [System.Text.Encoding]::UTF8)
    } catch { $null = $_ }

    # Remove any legacy world-writable resume files from C:\Users\Public
    Unregister-SPAutoResume -StateDir $effStateDir -InstallRoot $InstallRoot

    $runtimeDir = Get-SPRuntimeDirectory -StateDir $effStateDir -InstallRoot $InstallRoot
    $localResumeScript = Join-Path $runtimeDir "SPInstaller_AutoResume.ps1"
    $escapedMain = (Resolve-SPCanonicalNetworkPath -PathToResolve $TargetScriptPath) -replace "'", "''"
    $escapedUser = $effUser -replace "'", "''"
    $escapedLang = $Language -replace "'", "''"
    $escapedPhase = $Phase -replace "'", "''"
    $escapedStateDir = ([string]$effStateDir) -replace "'", "''"

    $resumeLines = New-Object System.Collections.Generic.List[string]
    $resumeLines.Add("`$env:SEE_MASK_NOZONECHECKS = '1'")
    # Immediately disarm one-shot Winlogon AutoAdminLogon ONLY if HKLM write succeeds; keep flags otherwise so elevated install-sp.ps1 disarms it
    $resumeLines.Add("try {")
    $resumeLines.Add("    `$alFlags = @((Join-Path '$escapedStateDir' 'autologon_once.flag'), (Join-Path '$escapedStateDir' 'bootstrap_autologon_once.flag'), 'C:\Users\Public\sp_autologon_once.flag', 'C:\Users\Public\sp_bootstrap_autologon_once.flag')")
    $resumeLines.Add("    `$hasAlFlag = `$false")
    $resumeLines.Add("    foreach (`$af in `$alFlags) { if (Test-Path -LiteralPath `$af -ErrorAction SilentlyContinue) { `$hasAlFlag = `$true; break } }")
    $resumeLines.Add("    if (`$hasAlFlag) {")
    $resumeLines.Add("        `$wlKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'")
    $resumeLines.Add("        `$clearedWl = `$false")
    $resumeLines.Add("        if (Test-Path -LiteralPath `$wlKey -ErrorAction SilentlyContinue) {")
    $resumeLines.Add("            try {")
    $resumeLines.Add("                New-ItemProperty -Path `$wlKey -Name 'AutoAdminLogon' -Value '0' -PropertyType String -Force -ErrorAction Stop | Out-Null")
    $resumeLines.Add("                New-ItemProperty -Path `$wlKey -Name 'ForceAutoLogon' -Value '0' -PropertyType String -Force -ErrorAction Stop | Out-Null")
    $resumeLines.Add("                Remove-ItemProperty -Path `$wlKey -Name 'DefaultPassword' -Force -ErrorAction SilentlyContinue")
    $resumeLines.Add("                Remove-ItemProperty -Path `$wlKey -Name 'AutoLogonCount' -Force -ErrorAction SilentlyContinue")
    $resumeLines.Add("                Remove-ItemProperty -Path `$wlKey -Name 'AutoLogonSID' -Force -ErrorAction SilentlyContinue")
    $resumeLines.Add("                `$clearedWl = `$true")
    $resumeLines.Add("            } catch { `$clearedWl = `$false }")
    $resumeLines.Add("        }")
    $resumeLines.Add("        if (`$clearedWl) {")
    $resumeLines.Add("            foreach (`$af in `$alFlags) { if (Test-Path -LiteralPath `$af -ErrorAction SilentlyContinue) { Remove-Item -LiteralPath `$af -Force -ErrorAction SilentlyContinue } }")
    $resumeLines.Add("        }")
    $resumeLines.Add("    }")
    $resumeLines.Add("    try { `$null = & schtasks.exe /Delete /TN 'SP_InteractiveLogoffOnce' /F 2>`$null } catch { `$null = `$_ }")
    $resumeLines.Add("} catch { `$null = `$_ }")
    foreach ($ln in @(
        "`$resumeMutexCreated = `$false",
        "`$resumeMutex = `$null",
        "try {",
        "    `$resumeMutex = New-Object System.Threading.Mutex(`$true, 'Global\SP2013_AutoResume_Launcher_Mutex', [ref]`$resumeMutexCreated)",
        "    if (-not `$resumeMutexCreated) { exit 0 }",
        "} catch { `$resumeMutex = `$null }",
        "# Probe main installer mutex without creating it transiently",
        "`$mainAlreadyRunning = `$false",
        "try {",
        "    `$exM = `$null",
        "    if ([System.Threading.Mutex]::TryOpenExisting('Global\SP_Install_SharePoint2013_Unified', [ref]`$exM)) {",
        "        if (`$exM) { try { `$exM.Dispose() } catch { `$null = `$_ } }",
        "        `$mainAlreadyRunning = `$true",
        "    }",
        "} catch [System.UnauthorizedAccessException] { `$mainAlreadyRunning = `$true } catch { `$null = `$_ }",
        "if (`$mainAlreadyRunning) { if (`$resumeMutex) { try { `$resumeMutex.ReleaseMutex(); `$resumeMutex.Dispose() } catch { `$null = `$_ } }; exit 0 }",
        "# One-shot: remove scheduled task now so future logons never re-launch indefinitely on failure",
        "try { `$null = & schtasks.exe /Delete /TN 'SP2013_AutoResumeTask' /F 2>`$null } catch { `$null = `$_ }",
        "`$targetScript = '$escapedMain'",
        "`$isNetTarget = (`$targetScript -like '\\*' -or `$targetScript -notmatch '^[A-Za-z]:\\')",
        "`$maxWait = if (`$isNetTarget) { 90 } else { 10 }",
        "for (`$retry = 0; `$retry -lt `$maxWait; `$retry++) {",
        "    if (Test-Path -LiteralPath `$targetScript -ErrorAction SilentlyContinue) { break }",
        "    Start-Sleep -Milliseconds 500",
        "}",
        "`$argParams = @{ AutoStart = `$true }",
        "if ('$escapedUser' -ne '') { `$argParams['OriginalUser'] = '$escapedUser' }",
        "if ('$escapedLang' -ne '') { `$argParams['Language'] = '$escapedLang' }",
        "if ('$escapedPhase' -ne '') { `$argParams['Phase'] = '$escapedPhase' }",
        "try {",
        "    & `$targetScript @argParams",
        "} catch {",
        "    Write-Host `"`n[AUTO-RESUME ERROR] `$(`$_.Exception.Message)`" -ForegroundColor Red",
        "    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue",
        "    [System.Windows.Forms.MessageBox]::Show(`"Failed to resume SharePoint Installer:`n`n`$(`$_.Exception.Message)`", `"SharePoint Installer - Auto-Resume Error`", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null",
        "    exit 1",
        "} finally {",
        "    if (`$resumeMutex) { try { `$resumeMutex.ReleaseMutex(); `$resumeMutex.Dispose() } catch { `$null = `$_ } }",
        "}"
    )) {
        $resumeLines.Add($ln)
    }

    try {
        [System.IO.File]::WriteAllLines($localResumeScript, $resumeLines.ToArray(), [System.Text.Encoding]::UTF8)
        Set-SPPrivateStateFileAcl -FilePath $localResumeScript
    } catch { $null = $_ }

    $psExeFull = Get-SPNativePowerShellExe
    $psArgs = "-NoProfile -ExecutionPolicy Bypass -File " + (ConvertTo-SPWindowsArgument -Value $localResumeScript)
    $resumeCmd = (ConvertTo-SPWindowsArgument -Value $psExeFull) + " $psArgs"
    $isTaskUserAdmin = Test-SPUserIsLocalAdmin -AccountName $effUser

    $taskRegistered = $false
    try {
        $taskRunLevel = if ($isTaskUserAdmin) { "Highest" } else { "Limited" }
        $action = New-ScheduledTaskAction -Execute $psExeFull -Argument $psArgs -WorkingDirectory "$env:windir\System32"
        $trigger = try { New-ScheduledTaskTrigger -AtLogOn -User $effUser } catch { New-ScheduledTaskTrigger -AtLogOn }
        $principal = New-ScheduledTaskPrincipal -UserId $effUser -LogonType Interactive -RunLevel $taskRunLevel
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 12)
        Register-ScheduledTask -TaskName "SP2013_AutoResumeTask" -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force -ErrorAction Stop | Out-Null
        $taskRegistered = $true
    } catch {
        if ($isTaskUserAdmin) {
            try {
                $actionGrp = New-ScheduledTaskAction -Execute $psExeFull -Argument $psArgs -WorkingDirectory "$env:windir\System32"
                $triggerGrp = New-ScheduledTaskTrigger -AtLogOn
                $principalGrp = New-ScheduledTaskPrincipal -GroupId "S-1-5-32-544" -RunLevel Highest
                $settingsGrp = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 12)
                Register-ScheduledTask -TaskName "SP2013_AutoResumeTask" -Action $actionGrp -Trigger $triggerGrp -Principal $principalGrp -Settings $settingsGrp -Force -ErrorAction Stop | Out-Null
                $taskRegistered = $true
            } catch { $null = $_ }
        }
        if (-not $taskRegistered) {
            # Fallback via Task Scheduler 2.0 COM API (Schedule.Service) for Windows 7 SP1 / PowerShell 2.0
            $tsSvc = $null; $tsDef = $null; $tsTrig = $null; $tsAct = $null; $tsFolder = $null
            try {
                $tsSvc = New-Object -ComObject "Schedule.Service"
                $tsSvc.Connect()
                $tsDef = $tsSvc.NewTask(0)
                $tsDef.Principal.UserId = $effUser
                $tsDef.Principal.LogonType = 3
                $tsDef.Principal.RunLevel = $(if ($isTaskUserAdmin) { 1 } else { 0 })
                $tsTrig = $tsDef.Triggers.Create(9)
                $tsTrig.UserId = $effUser
                $tsAct = $tsDef.Actions.Create(0)
                $tsAct.Path = $psExeFull
                $tsAct.Arguments = $psArgs
                $tsAct.WorkingDirectory = "$env:windir\System32"
                $tsDef.Settings.DisallowStartIfOnBatteries = $false
                $tsDef.Settings.StopIfGoingOnBatteries = $false
                $tsDef.Settings.ExecutionTimeLimit = "PT12H"
                $tsFolder = $tsSvc.GetFolder("\")
                $null = $tsFolder.RegisterTaskDefinition("SP2013_AutoResumeTask", $tsDef, 6, $effUser, $null, 3)
                $taskRegistered = $true
            } catch { $null = $_ } finally {
                foreach ($comObj in @($tsAct, $tsTrig, $tsDef, $tsFolder, $tsSvc)) {
                    if ($null -ne $comObj) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($comObj) } catch { $null = $_ } }
                }
            }
        }
    }

    # Only register a single RunOnce fallback if Scheduled Task registration failed (avoid 5 competing triggers & permanent HKLM\Run)
    $regKeysWritten = $false
    if (-not $taskRegistered) {
        $rkFallback = if ($isTaskUserAdmin) { "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce" } else { "HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce" }
        try {
            if (-not (Test-Path -LiteralPath $rkFallback -ErrorAction SilentlyContinue)) {
                New-Item -Path $rkFallback -Force -ErrorAction SilentlyContinue | Out-Null
            }
            Set-ItemProperty -Path $rkFallback -Name "SP2013_ResumeInstall" -Value $resumeCmd -Force -ErrorAction Stop
            $regKeysWritten = $true
        } catch { $null = $_ }
    }

    return (New-SPCustomObject @{
        TaskUser       = $effUser
        IsLocalAdmin   = $isTaskUserAdmin
        TaskRegistered = $taskRegistered
        ScheduledTask  = $taskRegistered
        RegistryKeys   = $regKeysWritten
        StartupCmd     = $false
        ResumeScript   = $localResumeScript
        RunOnceCommand = $resumeCmd
    })
}

# ==============================================================================
# 4. ZERO-OVERHEAD LAZY LOCALIZATION ENGINE (CONSOLE + GUI)
# ==============================================================================
function Clear-SPInstallerCache {
    [CmdletBinding()]
    param()
    $store = Get-SPCoreSharedState
    $store.LangObjCache.Clear()
    $store.StaticCatalogByDir.Clear()
    $store.ActiveConsoleMap = $null

    $script:CachedSPLanguagesCatalog = $null
    if ($null -ne $script:CachedWindowsSystemsCatalog -and $script:CachedWindowsSystemsCatalog -is [hashtable]) {
        $script:CachedWindowsSystemsCatalog.Clear()
    } else {
        $script:CachedWindowsSystemsCatalog = $null
    }
    if ($null -ne $script:CachedInstallationStepsSchema -and $script:CachedInstallationStepsSchema -is [hashtable]) {
        $script:CachedInstallationStepsSchema.Clear()
    } else {
        $script:CachedInstallationStepsSchema = $null
    }
    if ($null -ne $script:CachedLinksJsonByFile -and $script:CachedLinksJsonByFile -is [hashtable]) {
        $script:CachedLinksJsonByFile.Clear()
    }
    if ($null -ne $script:CachedSettingsByStateDir -and $script:CachedSettingsByStateDir -is [hashtable]) {
        $script:CachedSettingsByStateDir.Clear()
    }
    if ($null -ne $script:CachedPipelineExceptionMatrix -and $script:CachedPipelineExceptionMatrix -is [hashtable]) {
        $script:CachedPipelineExceptionMatrix.Clear()
    }
    if ($null -ne $script:CachedInstallationSteps -and $script:CachedInstallationSteps -is [hashtable]) {
        $script:CachedInstallationSteps.Clear()
    }
    if ($null -ne $script:CachedFormattedSPTooltips -and $script:CachedFormattedSPTooltips -is [hashtable]) {
        $script:CachedFormattedSPTooltips.Clear()
    }
}

function Get-SPStaticLanguagesCatalog {
    [CmdletBinding()]
    param(
        [string]$LanguagesDir = "",
        [string]$ProjectRoot = ""
    )
    $store = Get-SPCoreSharedState
    $dir = if (-not [string]::IsNullOrEmpty(([string]($LanguagesDir)).Trim())) {
        (Remove-SPProviderPrefix -InputPath $LanguagesDir).TrimEnd('\')
    } elseif (-not [string]::IsNullOrEmpty(([string]($ProjectRoot)).Trim())) {
        Join-Path (Remove-SPProviderPrefix -InputPath $ProjectRoot).TrimEnd('\') "config\languages"
    } else {
        $script:SPInstallerDefaultLanguagesDir
    }
    $cacheKey = if ([string]::IsNullOrEmpty(([string]($dir)).Trim())) { "__default__" } else { $dir }
    if ($store.StaticCatalogByDir.ContainsKey($cacheKey)) {
        return $store.StaticCatalogByDir[$cacheKey]
    }

    $list = New-Object System.Collections.Generic.List[object]
    $map = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()

    $parsedStatic = ConvertFrom-Json -InputObject $script:SPStaticLanguagesJson
    $staticItems = if ($parsedStatic -is [System.Array]) { $parsedStatic } elseif ($null -ne $parsedStatic) { @($parsedStatic) } else { @() }
    foreach ($it in $staticItems) {
        if ($it -and $it.culture) {
            $list.Add($it)
            $map[[string]$it.culture] = $it
        }
    }

    # Discover any user-added custom locale JSON files without reading the built-in 49 files
    if (-not [string]::IsNullOrEmpty(([string]($dir)).Trim()) -and (Test-Path -LiteralPath $dir -ErrorAction SilentlyContinue)) {
        try {
            $diskFiles = @(Get-ChildItem -LiteralPath $dir -Filter "*.json" -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer })
            foreach ($df in $diskFiles) {
                $baseCult = [System.IO.Path]::GetFileNameWithoutExtension($df.Name)
                if (-not [string]::IsNullOrEmpty(([string]($baseCult)).Trim()) -and -not $map.ContainsKey($baseCult)) {
                    try {
                        $rawExtra = [System.IO.File]::ReadAllText($df.FullName, [System.Text.Encoding]::UTF8)
                        $extraObj = ConvertFrom-Json -InputObject $rawExtra -ErrorAction Stop
                        if ($extraObj -and $extraObj.culture -and -not $map.ContainsKey([string]$extraObj.culture)) {
                            $metaObj = New-SPCustomObject @{
                                lcid       = if ($extraObj.PSObject.Properties['lcid']) { [int]$extraObj.lcid } else { 0 }
                                culture    = [string]$extraObj.culture
                                nameEn     = if ($extraObj.PSObject.Properties['nameEn'] -and $extraObj.nameEn) { [string]$extraObj.nameEn } else { [string]$extraObj.culture }
                                namePl     = if ($extraObj.PSObject.Properties['namePl'] -and $extraObj.namePl) { [string]$extraObj.namePl } else { [string]$extraObj.culture }
                                nativeName = if ($extraObj.PSObject.Properties['nativeName'] -and $extraObj.nativeName) { [string]$extraObj.nativeName } else { [string]$extraObj.culture }
                                flag       = if ($extraObj.PSObject.Properties['flag'] -and $extraObj.flag) { [string]$extraObj.flag } else { "UN" }
                            }
                            $list.Add($metaObj)
                            $map[[string]$metaObj.culture] = $metaObj
                        }
                    } catch { $null = $_ }
                }
            }
        } catch { $null = $_ }
    }

    $sortedArr = @($list.ToArray() | Sort-Object culture)
    $catResult = @{
        List            = $sortedArr
        AllLanguages    = $sortedArr
        SortedLanguages = $sortedArr
        Map             = $map
        LanguagesDir    = $dir
    }
    $store.StaticCatalogByDir[$cacheKey] = $catResult
    return $catResult
}

function Resolve-SPCultureCode {
    [CmdletBinding()]
    param(
        [Alias("Language", "Culture", "UiCulture")]
        [string]$Code = "",
        [string]$DefaultCulture = "en-US",
        [string]$LanguagesDir = ""
    )
    $cat = Get-SPStaticLanguagesCatalog -LanguagesDir $LanguagesDir
    $map = $cat.Map
    if ([string]::IsNullOrEmpty(([string]($Code)).Trim())) { return $DefaultCulture }
    $c = $Code.Trim().Replace('_', '-')
    if ($c -ieq "auto" -or $c -ieq "os" -or $c -ieq "system") {
        try {
            $osCult = [System.Globalization.CultureInfo]::InstalledUICulture.Name
            if (-not [string]::IsNullOrEmpty(([string]($osCult)).Trim())) {
                return (Resolve-SPCultureCode -Code $osCult -DefaultCulture $DefaultCulture -LanguagesDir $LanguagesDir)
            }
        } catch { $null = $_ }
        return $DefaultCulture
    }
    if ($c -ieq "PL") { return "pl-PL" }
    if ($c -ieq "EN") { return "en-US" }
    if ($map.ContainsKey($c)) {
        return [string]$map[$c].culture
    }
    $prefix = ($c -split '-')[0].ToLower()
    foreach ($lo in $cat.List) {
        if ((([string]$lo.culture -split '-')[0].ToLower()) -eq $prefix) {
            return [string]$lo.culture
        }
    }
    return $DefaultCulture
}

function Get-SPLazyLanguageObject {
    [CmdletBinding()]
    param(
        [Alias("Language", "Code", "UiCulture")]
        [string]$Culture = "en-US",
        [string]$LanguagesDir = ""
    )
    $store = Get-SPCoreSharedState
    $cat = Get-SPStaticLanguagesCatalog -LanguagesDir $LanguagesDir
    $dir = $cat.LanguagesDir
    $norm = Resolve-SPCultureCode -Code $Culture -DefaultCulture "en-US" -LanguagesDir $dir
    $cacheKey = "$dir|$($norm.ToLower())"

    if ($store.LangObjCache.ContainsKey($cacheKey)) {
        return $store.LangObjCache[$cacheKey]
    }

    # Ensure English baseline is loaded first when loading any non-English culture
    $enObj = $null
    if ($norm -ine "en-US") {
        $enObj = Get-SPLazyLanguageObject -Culture "en-US" -LanguagesDir $dir
    }

    $meta = if ($cat.Map.ContainsKey($norm)) { $cat.Map[$norm] } else { $cat.Map["en-US"] }
    $rawObj = $null
    if (-not [string]::IsNullOrEmpty(([string]($dir)).Trim())) {
        $langFile = Join-Path $dir "$norm.json"
        if (-not (Test-Path -LiteralPath $langFile -ErrorAction SilentlyContinue)) {
            $ciMatch = @(Get-ChildItem -LiteralPath $dir -Filter "*.json" -ErrorAction SilentlyContinue | Where-Object { (-not $_.PSIsContainer) -and ([System.IO.Path]::GetFileNameWithoutExtension($_.Name) -ieq $norm) } | Select-Object -First 1)
            if ($ciMatch.Count -gt 0) { $langFile = $ciMatch[0].FullName }
        }
        if (Test-Path -LiteralPath $langFile -ErrorAction SilentlyContinue) {
            try {
                $rawJson = [System.IO.File]::ReadAllText($langFile, [System.Text.Encoding]::UTF8)
                $rawObj = ConvertFrom-Json -InputObject $rawJson -ErrorAction Stop
            } catch { $null = $_ }
        }
    }

    $mergedStringsMap = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
    $mergedOrdered = New-Object System.Collections.Specialized.OrderedDictionary

    if ($enObj -and $enObj.PSObject.Properties['strings'] -and $enObj.strings) {
        foreach ($p in $enObj.strings.PSObject.Properties) {
            $mergedOrdered[$p.Name] = $p.Value
            if ($p.Value -is [string]) {
                $mergedStringsMap[$p.Name] = $p.Value
            }
        }
    }

    if ($rawObj -and $rawObj.PSObject.Properties['strings'] -and $rawObj.strings) {
        foreach ($p in $rawObj.strings.PSObject.Properties) {
            if ($p.Name -eq "Steps" -and $p.Value -and $mergedOrdered.Contains("Steps") -and $mergedOrdered["Steps"]) {
                $stepsOrdered = New-Object System.Collections.Specialized.OrderedDictionary
                foreach ($spEn in $mergedOrdered["Steps"].PSObject.Properties) {
                    $stepsOrdered[$spEn.Name] = $spEn.Value
                }
                foreach ($spLoc in $p.Value.PSObject.Properties) {
                    if ($null -ne $spLoc.Value) {
                        if ($stepsOrdered.Contains($spLoc.Name) -and $stepsOrdered[$spLoc.Name]) {
                            $stepItemOrdered = New-Object System.Collections.Specialized.OrderedDictionary
                            foreach ($fEn in $stepsOrdered[$spLoc.Name].PSObject.Properties) {
                                $stepItemOrdered[$fEn.Name] = $fEn.Value
                            }
                            foreach ($fLoc in $spLoc.Value.PSObject.Properties) {
                                if ($null -ne $fLoc.Value -and -not [string]::IsNullOrEmpty(([string]([string]$fLoc.Value)).Trim())) {
                                    $stepItemOrdered[$fLoc.Name] = $fLoc.Value
                                }
                            }
                            $stepsOrdered[$spLoc.Name] = New-SPCustomObject $stepItemOrdered
                        } else {
                            $stepsOrdered[$spLoc.Name] = $spLoc.Value
                        }
                    }
                }
                $mergedOrdered["Steps"] = New-SPCustomObject $stepsOrdered
            } elseif ((@("Categories", "Tooltips", "StepDescriptions") -contains $p.Name) -and $p.Value -and $mergedOrdered.Contains($p.Name) -and $mergedOrdered[$p.Name]) {
                $dictOrdered = New-Object System.Collections.Specialized.OrderedDictionary
                foreach ($dEn in $mergedOrdered[$p.Name].PSObject.Properties) {
                    $dictOrdered[$dEn.Name] = $dEn.Value
                }
                foreach ($dLoc in $p.Value.PSObject.Properties) {
                    if ($null -ne $dLoc.Value -and -not [string]::IsNullOrEmpty(([string]($dLoc.Value)).Trim())) {
                        $dictOrdered[$dLoc.Name] = $dLoc.Value
                    }
                }
                $mergedOrdered[$p.Name] = New-SPCustomObject $dictOrdered
            } elseif ($null -ne $p.Value) {
                if ($p.Value -is [string]) {
                    if (-not [string]::IsNullOrEmpty(([string]($p.Value)).Trim())) {
                        $mergedOrdered[$p.Name] = $p.Value
                        $mergedStringsMap[$p.Name] = $p.Value
                    }
                } else {
                    $mergedOrdered[$p.Name] = $p.Value
                }
            }
        }
    }

    $stringsPsObj = New-SPCustomObject $mergedOrdered
    $finalLangObj = New-SPCustomObject @{
        lcid        = if ($rawObj -and $rawObj.PSObject.Properties['lcid']) { [int]$rawObj.lcid } elseif ($meta) { [int]$meta.lcid } else { 1033 }
        culture     = if ($rawObj -and $rawObj.PSObject.Properties['culture'] -and $rawObj.culture) { [string]$rawObj.culture } elseif ($meta) { [string]$meta.culture } else { $norm }
        nameEn      = if ($rawObj -and $rawObj.PSObject.Properties['nameEn'] -and $rawObj.nameEn) { [string]$rawObj.nameEn } elseif ($meta) { [string]$meta.nameEn } else { "English" }
        namePl      = if ($rawObj -and $rawObj.PSObject.Properties['namePl'] -and $rawObj.namePl) { [string]$rawObj.namePl } elseif ($meta) { [string]$meta.namePl } else { "Angielski" }
        nativeName  = if ($rawObj -and $rawObj.PSObject.Properties['nativeName'] -and $rawObj.nativeName) { [string]$rawObj.nativeName } elseif ($meta) { [string]$meta.nativeName } else { "English" }
        flag        = if ($rawObj -and $rawObj.PSObject.Properties['flag'] -and $rawObj.flag) { [string]$rawObj.flag } elseif ($meta) { [string]$meta.flag } else { "US" }
        strings     = $stringsPsObj
        _stringsMap = $mergedStringsMap
    }

    $store.LangObjCache[$cacheKey] = $finalLangObj
    return $finalLangObj
}

function Resolve-SPUiLanguage {
    [CmdletBinding()]
    param(
        [Alias("Language", "Lang", "UiLanguage", "Culture", "Code")]
        [string]$ExplicitLanguage = "",
        [string]$StateDir = "",
        [string]$LanguagesDir = "",
        [string]$ProjectRoot = "",
        [Alias("DefaultCulture")]
        [string]$DefaultLanguage = "en-US"
    )
    if ([string]::IsNullOrEmpty(([string]($LanguagesDir)).Trim()) -and -not [string]::IsNullOrEmpty(([string]($ProjectRoot)).Trim())) {
        $LanguagesDir = Join-Path $ProjectRoot "config\languages"
    }
    if (-not [string]::IsNullOrEmpty(([string]($ExplicitLanguage)).Trim())) {
        return (Resolve-SPCultureCode -Code $ExplicitLanguage -DefaultCulture $DefaultLanguage -LanguagesDir $LanguagesDir)
    }
    if (-not [string]::IsNullOrEmpty(([string]($env:SP_INSTALL_LANG)).Trim())) {
        return (Resolve-SPCultureCode -Code $env:SP_INSTALL_LANG -DefaultCulture $DefaultLanguage -LanguagesDir $LanguagesDir)
    }
    if (-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        $settingsFile = Join-Path $StateDir "settings.json"
        if (Test-Path -LiteralPath $settingsFile -ErrorAction SilentlyContinue) {
            try {
                $raw = [System.IO.File]::ReadAllText($settingsFile, [System.Text.Encoding]::UTF8)
                if ($raw -match '"UiLanguage"\s*:\s*"([^"]+)"') {
                    $savedJsonLang = $matches[1].Trim()
                    if (-not [string]::IsNullOrEmpty(([string]($savedJsonLang)).Trim())) {
                        return (Resolve-SPCultureCode -Code $savedJsonLang -DefaultCulture $DefaultLanguage -LanguagesDir $LanguagesDir)
                    }
                }
            } catch { $null = $_ }
        }
        $langTxt = Join-Path $StateDir "install_language.txt"
        if (Test-Path -LiteralPath $langTxt -ErrorAction SilentlyContinue) {
            try {
                $savedTxtLang = [System.IO.File]::ReadAllText($langTxt, [System.Text.Encoding]::UTF8).Trim()
                if (-not [string]::IsNullOrEmpty(([string]($savedTxtLang)).Trim())) {
                    return (Resolve-SPCultureCode -Code $savedTxtLang -DefaultCulture $DefaultLanguage -LanguagesDir $LanguagesDir)
                }
            } catch { $null = $_ }
        }
    }
    return (Resolve-SPCultureCode -Code $DefaultLanguage -DefaultCulture "en-US" -LanguagesDir $LanguagesDir)
}

function Set-SPConsoleLanguage {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [Alias("Lang", "Culture", "Code", "UiLanguage")]
        [string]$Language,
        [string]$LanguagesDir = "",
        [string]$ProjectRoot = "",
        [string]$StateDir = "",
        [switch]$Persist,
        [switch]$NoPersist
    )
    $store = Get-SPCoreSharedState
    $effDir = if (-not [string]::IsNullOrEmpty(([string]($LanguagesDir)).Trim())) {
        $LanguagesDir
    } elseif (-not [string]::IsNullOrEmpty(([string]($ProjectRoot)).Trim())) {
        Join-Path $ProjectRoot "config\languages"
    } elseif (-not [string]::IsNullOrEmpty(([string]($store.ActiveLanguagesDir)).Trim())) {
        $store.ActiveLanguagesDir
    } else {
        $script:SPInstallerDefaultLanguagesDir
    }
    $resolved = Resolve-SPCultureCode -Code $Language -DefaultCulture "en-US" -LanguagesDir $effDir
    $langObj = Get-SPLazyLanguageObject -Culture $resolved -LanguagesDir $effDir
    $store.ActiveLanguage = [string]$langObj.culture
    $store.ActiveLanguagesDir = $effDir
    $store.ActiveConsoleMap = $langObj._stringsMap
    $env:SP_INSTALL_LANG = $store.ActiveLanguage

    if ($Persist -and (-not $NoPersist) -and -not [string]::IsNullOrEmpty(([string]($StateDir)).Trim())) {
        try {
            if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            [System.IO.File]::WriteAllText((Join-Path $StateDir "install_language.txt"), $store.ActiveLanguage, [System.Text.Encoding]::UTF8)
            if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{ UiLanguage = $store.ActiveLanguage }
            }
        } catch { $null = $_ }
    }
    return $store.ActiveLanguage
}

function Get-SPConsoleLanguage {
    [CmdletBinding()]
    param()
    $store = Get-SPCoreSharedState
    if (-not [string]::IsNullOrEmpty(([string]($store.ActiveLanguage)).Trim())) {
        return [string]$store.ActiveLanguage
    }
    return "en-US"
}

function Initialize-SPLocalization {
    [CmdletBinding()]
    param(
        [Alias("Lang", "UiLanguage", "Culture", "Code", "RequestedLanguage")]
        [string]$Language = "",
        [string]$StateDir = "",
        [string]$LanguagesDir = "",
        [string]$ProjectRoot = "",
        [Alias("DefaultCulture")]
        [string]$DefaultLanguage = "en-US",
        [switch]$PersistExplicit
    )
    $effDir = if (-not [string]::IsNullOrEmpty(([string]($LanguagesDir)).Trim())) {
        $LanguagesDir
    } elseif (-not [string]::IsNullOrEmpty(([string]($ProjectRoot)).Trim())) {
        Join-Path $ProjectRoot "config\languages"
    } else {
        $script:SPInstallerDefaultLanguagesDir
    }
    $resolved = Resolve-SPUiLanguage -ExplicitLanguage $Language -StateDir $StateDir -LanguagesDir $effDir -DefaultLanguage $DefaultLanguage
    $shouldPersist = ($PersistExplicit -and -not [string]::IsNullOrEmpty(([string]($Language)).Trim()))
    return (Set-SPConsoleLanguage -Language $resolved -LanguagesDir $effDir -StateDir $StateDir -Persist:$shouldPersist)
}

function Get-SPText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Key,
        [string]$Default = "",
        [Alias("Args")]
        [object[]]$FormatArgs = $null,
        [string]$Culture = ""
    )
    $store = Get-SPCoreSharedState
    $map = $null
    if (-not [string]::IsNullOrEmpty(([string]($Culture)).Trim()) -and $Culture -ine $store.ActiveLanguage) {
        $lo = Get-SPLazyLanguageObject -Culture $Culture -LanguagesDir $store.ActiveLanguagesDir
        if ($lo) { $map = $lo._stringsMap }
    } else {
        if ($null -eq $store.ActiveConsoleMap) {
            $null = Set-SPConsoleLanguage -Language $store.ActiveLanguage
        }
        $map = $store.ActiveConsoleMap
    }

    $template = if ($map -and $map.ContainsKey($Key) -and -not [string]::IsNullOrEmpty(([string]([string]$map[$Key])).Trim())) {
        [string]$map[$Key]
    } elseif (-not [string]::IsNullOrEmpty(([string]($Default)).Trim())) {
        $Default
    } else {
        $Key
    }

    if ($null -ne $FormatArgs -and $FormatArgs.Count -gt 0) {
        try {
            return ([string]::Format([System.Globalization.CultureInfo]::InvariantCulture, $template, $FormatArgs))
        } catch {
            return $template
        }
    }
    return $template
}

function Get-SPLocalizedText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Key,
        [string]$Default = "",
        [Alias("Args")]
        [object[]]$FormatArgs = $null,
        [string]$Culture = ""
    )
    return (Get-SPText -Key $Key -Default $Default -FormatArgs $FormatArgs -Culture $Culture)
}

function Write-SPConsole {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '')]
    [CmdletBinding()]
    param(
        [Parameter(Position = 0)]
        [Alias("Text")]
        [string]$Message = "",
        [string]$Key = "",
        [string]$Default = "",
        [object[]]$FormatArgs = $null,
        [ValidateSet("Info", "Success", "Warning", "Error", "Accent", "Muted", "Plain")]
        [string]$Level = "Info",
        [Nullable[ConsoleColor]]$Color = $null,
        [string]$Tag = "SP-INSTALLER",
        [switch]$NoTimestamp
    )
    $text = if (-not [string]::IsNullOrEmpty(([string]($Key)).Trim())) {
        Get-SPText -Key $Key -Default $(if ($Default) { $Default } else { $Message }) -FormatArgs $FormatArgs
    } else {
        $Message
    }

    if ($null -ne $Color) {
        Write-Host $text -ForegroundColor $Color
        return
    }

    if ($Level -eq "Plain") {
        Write-Host $text
        return
    }

    $tsPrefix = if ($NoTimestamp) { "" } else { "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] " }
    $tagPart = if ([string]::IsNullOrEmpty(([string]($Tag)).Trim())) { "" } else { "[$Tag] " }

    switch ($Level) {
        "Success" { Write-Host "$tsPrefix$tagPart[OK] $text" -ForegroundColor Green }
        "Warning" { Write-Host "$tsPrefix$tagPart[WARN] $text" -ForegroundColor Yellow }
        "Error"   { Write-Host "$tsPrefix$tagPart[ERROR] $text" -ForegroundColor Red }
        "Accent"  { Write-Host "$tsPrefix$tagPart$text" -ForegroundColor Cyan }
        "Muted"   { Write-Host "$tsPrefix$tagPart$text" -ForegroundColor Gray }
        default   { Write-Host "$tsPrefix$tagPart$text" -ForegroundColor White }
    }
}

function Read-SPConsoleConfirmation {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '')]
    [CmdletBinding()]
    param(
        [string]$PromptKey = "ConsoleConfirmProceed",
        [string]$DefaultPrompt = "Proceed? [Y/N, or L to switch language]",
        [string]$StateDir = ""
    )
    while ($true) {
        $promptText = Get-SPText -Key $PromptKey -Default $DefaultPrompt
        $ans = Read-Host $promptText
        if ([string]::IsNullOrEmpty(([string]($ans)).Trim())) {
            return $false
        }
        $trimmed = $ans.Trim()
        if ($trimmed -match '^(?i)l(?:ang)?(?:\s+([a-zA-Z]{2,3}(?:[-_][a-zA-Z0-9]{2,8}){0,2}))?$') {
            $nextLang = if ($matches[1]) {
                $matches[1]
            } elseif ((Get-SPConsoleLanguage) -like "pl*") {
                "en-US"
            } else {
                "pl-PL"
            }
            $newCult = Set-SPConsoleLanguage -Language $nextLang -StateDir $StateDir -Persist:(-not [string]::IsNullOrEmpty(([string]($StateDir)).Trim()))
            $lo = Get-SPLazyLanguageObject -Culture $newCult
            $natName = if ($lo -and $lo.nativeName) { [string]$lo.nativeName } else { $newCult }
            $switchedMsg = Get-SPText -Key "ConsoleLanguageSwitchedFmt" -Default "[LANG] Console language switched to: {0} ({1})" -FormatArgs @($natName, $newCult)
            Write-Host $switchedMsg -ForegroundColor Cyan
            continue
        }
        return ($trimmed -match '^(?i)(?:y(?:es)?|t(?:ak)?|j(?:a)?|o(?:ui)?|s(?:i)?)$')
    }
}

# ==============================================================================
# 5. SHAREPOINT HIVE (14 / 15 / 16) & POWERSHELL SNAP-IN DISCOVERY
# ==============================================================================
function Get-SPInstalledHiveInfo {
    [CmdletBinding()]
    param(
        [int]$PreferredHive = 0
    )
    $commonFiles = if (${env:CommonProgramFiles}) { ${env:CommonProgramFiles} } else { "C:\Program Files\Common Files" }
    $extBase = Join-Path $commonFiles "Microsoft Shared\Web Server Extensions"
    $candidateHives = if (@(14, 15, 16) -contains $PreferredHive) {
        @($PreferredHive, 16, 15, 14) | Select-Object -Unique
    } else {
        @(16, 15, 14)
    }

    foreach ($hv in $candidateHives) {
        $regKey = "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$hv.0"
        $hiveRoot = Join-Path $extBase "$hv"
        if (Test-Path -LiteralPath $regKey -ErrorAction SilentlyContinue) {
            try {
                $locProp = (Get-ItemProperty -LiteralPath $regKey -Name "Location" -ErrorAction SilentlyContinue).Location
                if (-not [string]::IsNullOrEmpty(([string]($locProp)).Trim())) {
                    $hiveRoot = ([string]$locProp).TrimEnd('\')
                }
            } catch { $null = $_ }
        }
        $binDir = Join-Path $hiveRoot "BIN"
        $logsDir = Join-Path $hiveRoot "LOGS"
        $psConfigExe = Join-Path $binDir "PSConfig.exe"
        $psConfigUiExe = Join-Path $binDir "psconfigui.exe"
        if (Test-Path -LiteralPath $psConfigExe -ErrorAction SilentlyContinue) {
            $isFoundation = $false
            try {
                # SharePoint Server installs Microsoft.Office.Server.dll in ISAPI; SharePoint Foundation does not
                $osrvDll = Join-Path (Join-Path $hiveRoot "ISAPI") "Microsoft.Office.Server.dll"
                $isFoundation = (-not (Test-Path -LiteralPath $osrvDll -ErrorAction SilentlyContinue))
            } catch { $null = $_ }

            return (New-SPCustomObject @{
                HiveVersion   = $hv
                Hive          = [string]$hv
                Version       = [string]$hv
                HiveRoot      = $hiveRoot
                BinDir        = $binDir
                LogsDir       = $logsDir
                PsConfigExe   = $psConfigExe
                PsConfigUiExe = $psConfigUiExe
                IsFoundation  = $isFoundation
            })
        }
    }
    return $null
}

function Import-SPPowerShellSnapIn {
    [CmdletBinding()]
    param()
    if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
        $regSnap = Get-PSSnapin -Registered -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue
        if (-not $regSnap) {
            $msg = Get-SPText -Key "ConsoleSpSnapInMissing" -Default "Microsoft.SharePoint.PowerShell snap-in is not registered on this server."
            throw $msg
        }
        Add-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
    }
}

function Invoke-LocalInstallerRelaunch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$TargetScriptPath,
        [string]$NetSourcePath = "",
        [switch]$SkipUpdate
    )
    $psExe = Get-SPNativePowerShellExe
    $argList = New-Object System.Collections.Generic.List[string]
    $argList.Add("-NoProfile")
    $argList.Add("-ExecutionPolicy")
    $argList.Add("Bypass")
    $argList.Add("-File")
    $argList.Add($TargetScriptPath)
    if ($SkipUpdate) { $argList.Add("-SkipUpdateCheck") }
    if (-not [string]::IsNullOrEmpty(([string]($OriginalUser)).Trim())) {
        $argList.Add("-OriginalUser")
        $argList.Add([string]$OriginalUser)
    }
    if ($AutoStart) { $argList.Add("-AutoStart") }
    if (-not [string]::IsNullOrEmpty(([string]($Phase)).Trim())) {
        $argList.Add("-Phase")
        $argList.Add([string]$Phase)
    }
    if ($Force) { $argList.Add("-Force") }
    if ($SkipNetBootstrap) { $argList.Add("-SkipNetBootstrap") }
    if ($AcceptBinaryCompatPatch) { $argList.Add("-AcceptBinaryCompatPatch") }
    if (-not [string]::IsNullOrEmpty(([string]($NetSourcePath)).Trim())) {
        $argList.Add("-NetworkSource")
        $argList.Add($NetSourcePath)
    }
    if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) {
        $argList.Add("-Language")
        $argList.Add([string]$Language)
    }

    $targetDir = Split-Path -Parent $TargetScriptPath
    Set-Location -LiteralPath $targetDir -ErrorAction SilentlyContinue
    & $psExe @argList
    exit $LASTEXITCODE
}

function Repair-SPNet20MachineConfigForPs2 {
    <#
    .SYNOPSIS
        Ensures .NET 2.0 machine.config declares <section name="uri"> on Windows Server 2019+/Win10+.
    .DESCRIPTION
        Windows Server 2019/2022/2025 ships C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe.config
        with a <uri><schemeSettings> block that is declared in .NET 4.x machine.config but omitted from
        .NET 2.0 (v2.0.50727) machine.config. Without that section declaration, `powershell.exe -Version 2.0`
        (required by SharePoint 2010 Management Shell and Hive 14 snap-in cmdlets) fails with
        ConfigurationErrorsException ("Configuration system failed to initialize").
    #>
    [CmdletBinding()]
    param()
    $repairedAny = $false
    try {
        $psCfgPath = Join-Path $env:windir "System32\WindowsPowerShell\v1.0\powershell.exe.config"
        if (-not (Test-Path -LiteralPath $psCfgPath -ErrorAction SilentlyContinue)) {
            return $false
        }
        $psCfgRaw = [System.IO.File]::ReadAllText($psCfgPath, [System.Text.Encoding]::UTF8)
        if (-not ($psCfgRaw -match '(?i)<\s*uri\b')) {
            return $false
        }
        $uriSectionLine = '        <section name="uri" type="System.Configuration.UriSection, System, Version=2.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089" />'
        foreach ($fwRel in @("Microsoft.NET\Framework64\v2.0.50727\CONFIG\machine.config", "Microsoft.NET\Framework\v2.0.50727\CONFIG\machine.config")) {
            $mcPath = Join-Path $env:windir $fwRel
            if (-not (Test-Path -LiteralPath $mcPath -ErrorAction SilentlyContinue)) { continue }
            $raw = [System.IO.File]::ReadAllText($mcPath, [System.Text.Encoding]::UTF8)
            if ($raw -match '(?i)<\s*section\b[^>]*\bname\s*=\s*["'']uri["'']') { continue }
            $endIdx = $raw.IndexOf("</configSections>", [System.StringComparison]::OrdinalIgnoreCase)
            if ($endIdx -lt 0) { continue }
            $nl = if ($raw.Contains("`r`n")) { "`r`n" } else { "`n" }
            $patched = $raw.Substring(0, $endIdx) + $uriSectionLine + $nl + "    " + $raw.Substring($endIdx)
            $testXml = New-Object System.Xml.XmlDocument
            $testXml.LoadXml($patched)
            # Note: Do NOT use [System.IO.File]::Replace() here — machine.config is owned by NT AUTHORITY\SYSTEM,
            # so Win32 ReplaceFileW fails with UnauthorizedAccessException for BUILTIN\Administrators when copying owner.
            # BUILTIN\Administrators has FullControl directly on machine.config, so writing in place after XML validation works cleanly.
            $bakPath = "$mcPath.sp_pre_uri_bak"
            if (-not (Test-Path -LiteralPath $bakPath -ErrorAction SilentlyContinue)) {
                try { [System.IO.File]::Copy($mcPath, $bakPath, $false) } catch { $null = $_ }
            }
            [System.IO.File]::WriteAllText($mcPath, $patched, (New-Object System.Text.UTF8Encoding($false)))
            $repairedAny = $true
        }
    } catch {
        $null = $_
    }
    return $repairedAny
}

function Get-SPPowerShell20Exe {
    <#
    .SYNOPSIS
        Resolves a PowerShell executable capable of running CLR 2.0 (v2.0.50727) for SharePoint 2010 (Hive 14).
    .DESCRIPTION
        Windows Server 2025 / Windows 11 24H2+ cumulative updates (Build >= 26100.33xxx) stripped
        PowerShell 2.0 engine launch support from System32\WindowsPowerShell\v1.0\powershell.exe,
        causing `-Version 2.0` to silently execute PowerShell 5.1 under CLR 4.0 (which SharePoint 2010 rejects).
        This helper returns native powershell.exe on Build < 26100 or when `-Version 2.0` still starts CLR 2.0;
        otherwise it resolves (and caches to Hive 14 BIN\powershell20.exe when available) a CLR 2.0-capable
        host such as the RTM WinSxS 10.0.26100.1 powershell.exe.
    #>
    [CmdletBinding()]
    param(
        [switch]$ForceRefresh
    )
    if ((-not $ForceRefresh) -and $script:SPPs20ExeCache -and (Test-Path -LiteralPath $script:SPPs20ExeCache -ErrorAction SilentlyContinue)) {
        return $script:SPPs20ExeCache
    }

    $nativePs = Get-SPNativePowerShellExe
    $osBld = try { [System.Environment]::OSVersion.Version.Build } catch { 0 }
    if ($osBld -lt 26100) {
        $script:SPPs20ExeCache = $nativePs
        return $nativePs
    }

    $testClr2Exe = {
        param([string]$ExePath)
        if ([string]::IsNullOrEmpty($ExePath) -or (-not (Test-Path -LiteralPath $ExePath -ErrorAction SilentlyContinue))) {
            return $false
        }
        try {
            $outLines = @(& $ExePath -Version 2.0 -NoProfile -NonInteractive -Command "[Environment]::Version.Major" 2>$null)
            foreach ($ol in $outLines) {
                if (([string]$ol).Trim() -eq "2") { return $true }
            }
        } catch { $null = $_ }
        return $false
    }

    if (& $testClr2Exe $nativePs) {
        $script:SPPs20ExeCache = $nativePs
        return $nativePs
    }

    $hive14Bin = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\14\BIN"
    $hive14Ps20 = Join-Path $hive14Bin "powershell20.exe"
    if (& $testClr2Exe $hive14Ps20) {
        $script:SPPs20ExeCache = $hive14Ps20
        return $hive14Ps20
    }

    $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } elseif ($env:windir) { $env:windir } else { "C:\Windows" }
    $sxsRoot = Join-Path $sysRoot "WinSxS"
    if (Test-Path -LiteralPath $sxsRoot -ErrorAction SilentlyContinue) {
        try {
            $sxsDirs = @(Get-ChildItem -Path (Join-Path $sxsRoot "amd64_microsoft-windows-powershell-exe_*") -ErrorAction SilentlyContinue | Sort-Object Name)
            foreach ($d in $sxsDirs) {
                $candExe = Join-Path $d.FullName "powershell.exe"
                if (-not (Test-Path -LiteralPath $candExe -ErrorAction SilentlyContinue)) { continue }
                $isMz = $false
                try {
                    $hdr = New-Object byte[] 2
                    $fs = [System.IO.File]::OpenRead($candExe)
                    try { $nRead = $fs.Read($hdr, 0, 2) } finally { $fs.Close() }
                    $isMz = ($nRead -ge 2 -and $hdr[0] -eq 0x4D -and $hdr[1] -eq 0x5A)
                } catch { $isMz = $false }
                if (-not $isMz) { continue }
                if (& $testClr2Exe $candExe) {
                    if (Test-Path -LiteralPath $hive14Bin -ErrorAction SilentlyContinue) {
                        try {
                            Copy-Item -LiteralPath $candExe -Destination $hive14Ps20 -Force -ErrorAction Stop
                            if (& $testClr2Exe $hive14Ps20) {
                                $script:SPPs20ExeCache = $hive14Ps20
                                return $hive14Ps20
                            }
                        } catch { $null = $_ }
                    }
                    $script:SPPs20ExeCache = $candExe
                    return $candExe
                }
            }
        } catch { $null = $_ }
    }

    return $nativePs
}

# Auto-load shared WinForms field-tooltip helpers if present
if ($PSScriptRoot) {
    $spTooltipsModPath = Join-Path $PSScriptRoot "SPInstaller.Tooltips.ps1"
    if (Test-Path -LiteralPath $spTooltipsModPath -ErrorAction SilentlyContinue) {
        try { . $spTooltipsModPath } catch { $null = $_ }
    }
}
