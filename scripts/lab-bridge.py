#!/usr/bin/env python3
r"""
KVM <-> Windows Lab Bridge (sp-installer)
High-speed controller for KVM Windows VMs (domain lab & standalone OS/SharePoint matrix).

Configuration:
  Copy lab.local.example.json to lab.local.json (git-ignored) or set SP_LAB_CONFIG / SP_LAB_* env vars
  to define VM roles (dc/sql/sp), snapshots, domain/SMB settings, and credentials.
  Any libvirt VM name can also be passed directly via --vm or positional target.

Usage:
  ./lab status [--all]                       - check VMs, live IPs, QGA/WinRM, and desktop/login-screen state
  ./lab start [--with-sql] [--vm <vm>]       - start VMs and verify readiness
  ./lab wait-ready [--vm <vm>] [--auto-login]- wait across boot/reboot until desktop is ready (auto-signs-in if needed)
  ./lab login [--vm <vm>] [--persist]        - unlock / sign through Windows login screen (tscon / validated sendKey)
  ./lab autologon [--vm <vm>] [--status|--disable] - configure or inspect Winlogon AutoAdminLogon
  ./lab ui [--vm <vm>] <action> [<action>...] - ultra-fast (~30 ms) batch GUI automation via persistent in-session daemon:
        inspect[:<win>] | wait-window:<title>[:<s>] | wait:<sel>[:<s>]
        click:<sel|@x,y> | double-click:<sel> | right-click:<sel>
        check:<sel> | uncheck:<sel> | toggle:<sel>
        set:<sel>=<text> | select:<sel>=<item|#idx>
        keys:<sendkeys> | text:<literal> | focus:<sel> | close:<win> | sleep:<ms>
  ./lab inspect-gui [--vm <vm>] [--window W] - fast (~30 ms) dump of open windows, modal dialogs, controls, IDs & values
  ./lab gui "<PS>" [--vm <vm>] [--wait]      - launch or run PowerShell in active interactive desktop session
  ./lab exec <role|vm> "<PS>" [--ga]         - execute PowerShell on any VM (WinRM / fast libvirt QGA)
  ./lab sync [--vm <vm>] [--with-dl] [--clean]- fast incremental robocopy sync to C:\sp-installer
  ./lab screenshot [out.png] [--vm <vm>]     - fast (~25 ms) in-RAM libvirt screenshot to PNG
  ./lab watch [vm] [--fps 5]                 - live scalable Picture-in-Picture preview window
  ./lab suspend | stop | reset [sp|sql|all] | logs [--vm <vm>]
"""
import argparse
import atexit
import base64
import io
import json
import os
from pathlib import Path
import re
import socket
import subprocess
import sys
import tempfile
import time

try:
    import libvirt
    import libvirt_qemu

    libvirt.registerErrorHandler(lambda _ctx, _err: None, None)
    HAS_LIBVIRT_PY = True
except Exception:
    libvirt = None
    libvirt_qemu = None
    HAS_LIBVIRT_PY = False

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _load_lab_config() -> dict:
    cfg_path_raw = os.environ.get("SP_LAB_CONFIG", "").strip()
    cfg_path = Path(cfg_path_raw) if cfg_path_raw else (PROJECT_ROOT / "lab.local.json")
    if cfg_path.is_file():
        try:
            data = json.loads(cfg_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception as exc:
            print(f"Warning: failed to load lab config {cfg_path}: {exc}", file=sys.stderr)
    return {}


_LAB_CFG = _load_lab_config()
_CFG_VMS = _LAB_CFG.get("vms") if isinstance(_LAB_CFG.get("vms"), dict) else {}
_CFG_CREDS = _LAB_CFG.get("credentials") if isinstance(_LAB_CFG.get("credentials"), dict) else {}
_CFG_SQL_ACCTS = _LAB_CFG.get("sql_service_accounts") if isinstance(_LAB_CFG.get("sql_service_accounts"), dict) else {}


def _vm_entry(role: str, default_name: str, default_snap: str) -> dict:
    raw = _CFG_VMS.get(role) if isinstance(_CFG_VMS.get(role), dict) else {}
    return {
        "name": str(raw.get("name") or default_name),
        "ip": str(raw.get("ip") or ""),
        "base_snap": str(raw.get("base_snap") or default_snap),
    }


DEFAULT_SP_VM = os.environ.get("SP_LAB_VM", "").strip() or _vm_entry("sp", "lab-sp", "start_tests")["name"]

VMS = {
    "dc": _vm_entry("dc", "lab-dc", "ad_start_tests"),
    "sql": _vm_entry("sql", "lab-sql", "start_tests"),
    "sp": {
        "name": DEFAULT_SP_VM,
        "ip": "" if os.environ.get("SP_LAB_VM", "").strip() else _vm_entry("sp", "lab-sp", "start_tests")["ip"],
        "base_snap": _vm_entry("sp", "lab-sp", "start_tests")["base_snap"],
    },
}

PREFERRED_SUBNET_PREFIX = os.environ.get(
    "SP_LAB_SUBNET_PREFIX",
    str(_LAB_CFG.get("preferred_subnet_prefix") or ""),
).strip()

ADMIN_USER = os.environ.get("SP_LAB_ADMIN_USER", str(_CFG_CREDS.get("admin_user") or "")).strip()
ADMIN_PASS = os.environ.get("SP_LAB_ADMIN_PASS", str(_CFG_CREDS.get("admin_pass") or ""))
GUI_USER = os.environ.get("SP_LAB_GUI_USER", str(_CFG_CREDS.get("gui_user") or "")).strip()
GUI_PASS = os.environ.get("SP_LAB_GUI_PASS", str(_CFG_CREDS.get("gui_pass") or "") or ADMIN_PASS)
SMB_HOST = os.environ.get("SP_LAB_SMB_HOST", str(_CFG_CREDS.get("smb_host") or "")).strip()
SMB_SHARE = os.environ.get("SP_LAB_SMB_SHARE", str(_CFG_CREDS.get("smb_share") or r"Projekty-magazyn\sp-installer")).strip()
SMB_USER = os.environ.get("SP_LAB_SMB_USER", str(_CFG_CREDS.get("smb_user") or "")).strip()
SMB_PASS = os.environ.get("SP_LAB_SMB_PASS", str(_CFG_CREDS.get("smb_pass") or "") or ADMIN_PASS)

SQL_ENGINE_ACCOUNT = os.environ.get("SP_LAB_SQL_ENGINE_ACCOUNT", str(_CFG_SQL_ACCTS.get("engine") or "")).strip()
SQL_AGENT_ACCOUNT = os.environ.get("SP_LAB_SQL_AGENT_ACCOUNT", str(_CFG_SQL_ACCTS.get("agent") or "")).strip()
RESET_DROP_LOGINS = [str(x).strip() for x in (_LAB_CFG.get("reset_drop_logins") or []) if str(x).strip()]
RESET_DEMOTE_SYSADMIN = [str(x).strip() for x in (_LAB_CFG.get("reset_demote_sysadmin") or []) if str(x).strip()]

DAEMON_DIR_GUEST = r"C:\ProgramData\SpInstallerLabDaemon"
DAEMON_SCRIPT_GUEST = DAEMON_DIR_GUEST + r"\daemon.ps1"
FRAME_MARKER = "\n<<END>>\n"
REQ_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}$")

_LIBVIRT_CONN = None

# Linux input-event-codes (US / Polish Programmers QWERTY physical scancodes)
KEY_ESC = 1
KEY_BACKSPACE = 14
KEY_TAB = 15
KEY_ENTER = 28
KEY_LEFTCTRL = 29
KEY_LEFTSHIFT = 42
KEY_LEFTALT = 56
KEY_DELETE = 111

LINUX_CHAR_KEYMAP = {
    "1": (2, False), "!": (2, True),
    "2": (3, False), "@": (3, True),
    "3": (4, False), "#": (4, True),
    "4": (5, False), "$": (5, True),
    "5": (6, False), "%": (6, True),
    "6": (7, False), "^": (7, True),
    "7": (8, False), "&": (8, True),
    "8": (9, False), "*": (9, True),
    "9": (10, False), "(": (10, True),
    "0": (11, False), ")": (11, True),
    "-": (12, False), "_": (12, True),
    "=": (13, False), "+": (13, True),
    "\t": (15, False),
    "q": (16, False), "Q": (16, True),
    "w": (17, False), "W": (17, True),
    "e": (18, False), "E": (18, True),
    "r": (19, False), "R": (19, True),
    "t": (20, False), "T": (20, True),
    "y": (21, False), "Y": (21, True),
    "u": (22, False), "U": (22, True),
    "i": (23, False), "I": (23, True),
    "o": (24, False), "O": (24, True),
    "p": (25, False), "P": (25, True),
    "[": (26, False), "{": (26, True),
    "]": (27, False), "}": (27, True),
    "\n": (28, False),
    "a": (30, False), "A": (30, True),
    "s": (31, False), "S": (31, True),
    "d": (32, False), "D": (32, True),
    "f": (33, False), "F": (33, True),
    "g": (34, False), "G": (34, True),
    "h": (35, False), "H": (35, True),
    "j": (36, False), "J": (36, True),
    "k": (37, False), "K": (37, True),
    "l": (38, False), "L": (38, True),
    ";": (39, False), ":": (39, True),
    "'": (40, False), '"': (40, True),
    "`": (41, False), "~": (41, True),
    "\\": (43, False), "|": (43, True),
    "z": (44, False), "Z": (44, True),
    "x": (45, False), "X": (45, True),
    "c": (46, False), "C": (46, True),
    "v": (47, False), "V": (47, True),
    "b": (48, False), "B": (48, True),
    "n": (49, False), "N": (49, True),
    "m": (50, False), "M": (50, True),
    ",": (51, False), "<": (51, True),
    ".": (52, False), ">": (52, True),
    "/": (53, False), "?": (53, True),
    " ": (57, False),
}

# Self-contained PowerShell 2.0-5.1 STA daemon running inside the active interactive desktop session.
GUI_DAEMON_PS1 = r"""
$ErrorActionPreference = "Continue"
$daemonDir = "C:\ProgramData\SpInstallerLabDaemon"
$frameMarker = "`n<<END>>`n"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$createdNew = $false
$mutex = New-Object System.Threading.Mutex($true, "Local\SpInstallerLabGuiDaemonMutex", [ref]$createdNew)
if (-not $createdNew) { exit 0 }

Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing, System.Web.Extensions

$win32Code = @"
using System;
using System.Runtime.InteropServices;
using System.Threading;

public static class LabWin32 {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int X, int Y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint dwFlags, int dx, int dy, uint dwData, UIntPtr dwExtraInfo);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll", EntryPoint = "SendMessageW", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessageText(IntPtr hWnd, uint Msg, IntPtr wParam, string lParam);

    public const uint MOUSEEVENTF_LEFTDOWN  = 0x0002;
    public const uint MOUSEEVENTF_LEFTUP    = 0x0004;
    public const uint MOUSEEVENTF_RIGHTDOWN = 0x0008;
    public const uint MOUSEEVENTF_RIGHTUP   = 0x0010;
    public const uint BM_CLICK    = 0x00F5;
    public const uint WM_SETTEXT  = 0x000C;
    public const uint WM_CLOSE    = 0x0010;
    public const uint WM_COMMAND  = 0x0111;
    public const uint CB_GETCURSEL = 0x0147;
    public const uint CB_SETCURSEL = 0x014E;
    public const uint CB_FINDSTRING = 0x014C;
    public const uint CB_FINDSTRINGEXACT = 0x0158;

    public static void ForceForeground(IntPtr hWnd) {
        if (hWnd == IntPtr.Zero) return;
        if (IsIconic(hWnd)) { ShowWindow(hWnd, 9); }
        IntPtr fg = GetForegroundWindow();
        if (fg == hWnd) return;
        uint dummy;
        uint fgThread = (fg != IntPtr.Zero) ? GetWindowThreadProcessId(fg, out dummy) : 0;
        uint curThread = GetCurrentThreadId();
        bool attached = false;
        if (fgThread != 0 && fgThread != curThread) {
            attached = AttachThreadInput(curThread, fgThread, true);
        }
        BringWindowToTop(hWnd);
        SetForegroundWindow(hWnd);
        if (attached) {
            AttachThreadInput(curThread, fgThread, false);
        }
    }

    public static void ClickScreen(int x, int y, bool rightBtn, bool doubleClick) {
        SetCursorPos(x, y);
        uint down = rightBtn ? MOUSEEVENTF_RIGHTDOWN : MOUSEEVENTF_LEFTDOWN;
        uint up   = rightBtn ? MOUSEEVENTF_RIGHTUP   : MOUSEEVENTF_LEFTUP;
        mouse_event(down, 0, 0, 0, UIntPtr.Zero);
        mouse_event(up,   0, 0, 0, UIntPtr.Zero);
        if (doubleClick) {
            Thread.Sleep(35);
            mouse_event(down, 0, 0, 0, UIntPtr.Zero);
            mouse_event(up,   0, 0, 0, UIntPtr.Zero);
        }
    }

    public static void NotifyCommand(IntPtr ctrlHwnd, int notifyCode) {
        if (ctrlHwnd == IntPtr.Zero) return;
        IntPtr parent = GetParent(ctrlHwnd);
        if (parent == IntPtr.Zero) return;
        int ctrlId = GetDlgCtrlID(ctrlHwnd) & 0xFFFF;
        IntPtr wParam = (IntPtr)((notifyCode << 16) | ctrlId);
        PostMessage(parent, WM_COMMAND, wParam, ctrlHwnd);
    }
}
"@
Add-Type -TypeDefinition $win32Code -Language CSharp

$jsonSer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$jsonSer.MaxJsonLength = 67108864

$cacheReq = New-Object System.Windows.Automation.CacheRequest
$cacheReq.Add([System.Windows.Automation.AutomationElement]::ControlTypeProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::NameProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::AutomationIdProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::BoundingRectangleProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::IsEnabledProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::IsOffscreenProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::IsPasswordProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::ProcessIdProperty)
$cacheReq.Add([System.Windows.Automation.AutomationElement]::NativeWindowHandleProperty)
$cacheReq.TreeScope = [System.Windows.Automation.TreeScope]::Element -bor [System.Windows.Automation.TreeScope]::Descendants

$winCond = New-Object System.Windows.Automation.PropertyCondition(
    [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
    [System.Windows.Automation.ControlType]::Window
)
$trueCond = [System.Windows.Automation.Condition]::TrueCondition

$inspectTypes = @{
    "Button" = $true; "Text" = $true; "Edit" = $true; "ComboBox" = $true;
    "CheckBox" = $true; "RadioButton" = $true; "TabItem" = $true; "ListItem" = $true;
    "DataItem" = $true; "MenuItem" = $true; "Hyperlink" = $true; "ProgressBar" = $true;
    "Group" = $true; "DataGrid" = $true
}

$typeAliases = @{
    "button" = "Button"; "text" = "Text"; "label" = "Text";
    "edit" = "Edit"; "textbox" = "Edit"; "input" = "Edit";
    "combobox" = "ComboBox"; "combo" = "ComboBox"; "dropdown" = "ComboBox";
    "checkbox" = "CheckBox"; "check" = "CheckBox";
    "radiobutton" = "RadioButton"; "radio" = "RadioButton";
    "tabitem" = "TabItem"; "tab" = "TabItem";
    "listitem" = "ListItem"; "menuitem" = "MenuItem";
    "hyperlink" = "Hyperlink"; "link" = "Hyperlink";
    "datagrid" = "DataGrid"; "group" = "Group"; "window" = "Window"
}

function Escape-LabSendKeys([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return "" }
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) {
        if ("+^%~(){}[]" -match [regex]::Escape([string]$ch)) {
            [void]$sb.Append("{" + $ch + "}")
        } else {
            [void]$sb.Append($ch)
        }
    }
    return $sb.ToString()
}

function Get-RuntimeKey($el) {
    try {
        $rid = $el.GetRuntimeId()
        if ($rid) { return ($rid -join ".") }
    } catch {}
    return ""
}

function Get-ElementExtraState($el, [string]$ct, [bool]$isPwd) {
    try {
        if ($ct -eq "CheckBox") {
            $pat = $null
            if ($el.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$pat)) {
                $ts = $pat.Current.ToggleState
                if ($ts -eq [System.Windows.Automation.ToggleState]::On) { return "State=Checked" }
                if ($ts -eq [System.Windows.Automation.ToggleState]::Off) { return "State=Unchecked" }
                return "State=$ts"
            }
        } elseif ($ct -eq "RadioButton" -or $ct -eq "TabItem" -or $ct -eq "ListItem") {
            $pat = $null
            if ($el.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$pat)) {
                return ("Selected=" + $pat.Current.IsSelected)
            }
        } elseif ($ct -eq "Edit" -or $ct -eq "ComboBox" -or $ct -eq "ProgressBar") {
            if ($isPwd) { return "Value='<password>'" }
            $pat = $null
            if ($el.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$pat)) {
                $v = [string]$pat.Current.Value
                if ($v.Length -gt 80) { $v = $v.Substring(0, 77) + "..." }
                $v = $v -replace "[\r\n]+", " "
                return ("Value='" + $v + "'")
            }
            if ($ct -eq "ComboBox") {
                $sp = $null
                if ($el.TryGetCurrentPattern([System.Windows.Automation.SelectionPattern]::Pattern, [ref]$sp)) {
                    $sel = $sp.Current.GetSelection()
                    if ($sel -and $sel.Length -gt 0) {
                        return ("Value='" + $sel[0].Current.Name + "'")
                    }
                }
            }
        }
    } catch {}
    return ""
}

function Get-LabWindows([string]$winFilter) {
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $result = New-Object System.Collections.ArrayList
    $seenKeys = @{}
    $topWins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $winCond)
    $modals = New-Object System.Collections.ArrayList
    $normals = New-Object System.Collections.ArrayList

    foreach ($tw in $topWins) {
        try {
            $r = $tw.Current.BoundingRectangle
            $nm = [string]$tw.Current.Name
            $aid = [string]$tw.Current.AutomationId
            if ($r.Width -le 30 -or $r.Height -le 20 -or $tw.Current.IsOffscreen) { continue }
            $childWins = $tw.FindAll([System.Windows.Automation.TreeScope]::Children, $winCond)
            $childKeys = @{}
            foreach ($cw in $childWins) {
                try {
                    $cr = $cw.Current.BoundingRectangle
                    if ($cr.Width -gt 30 -and $cr.Height -gt 20 -and (-not $cw.Current.IsOffscreen)) {
                        $ck = Get-RuntimeKey $cw
                        if ($ck -and (-not $seenKeys.ContainsKey($ck))) {
                            $seenKeys[$ck] = $true
                            $childKeys[$ck] = $true
                            [void]$modals.Add(@{ El = $cw; IsModal = $true; ChildWinKeys = @{} })
                        }
                    }
                } catch {}
            }
            $tk = Get-RuntimeKey $tw
            if ((-not $tk) -or (-not $seenKeys.ContainsKey($tk))) {
                if ($tk) { $seenKeys[$tk] = $true }
                if ($nm -or $aid) {
                    [void]$normals.Add(@{ El = $tw; IsModal = $false; ChildWinKeys = $childKeys })
                }
            }
        } catch {}
    }

    foreach ($m in $modals)  { [void]$result.Add($m) }
    foreach ($n in $normals) { [void]$result.Add($n) }

    if (-not [string]::IsNullOrEmpty($winFilter) -and $winFilter -ne "*") {
        $filtered = New-Object System.Collections.ArrayList
        foreach ($entry in $result) {
            $w = $entry.El
            $wn = [string]$w.Current.Name
            $wi = [string]$w.Current.AutomationId
            if (($wn.IndexOf($winFilter, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) -or
                ($wi.IndexOf($winFilter, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)) {
                [void]$filtered.Add($entry)
            }
        }
        return $filtered
    }
    return $result
}

function Get-LabFastControls($winEl) {
    # Fast BFS via TreeWalker that skips descending into DataGrid / Table (WinForms DataGridView with 240+ cells causes 15s+ UIA stalls)
    $list = New-Object System.Collections.ArrayList
    $q = New-Object System.Collections.Queue
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $q.Enqueue($winEl)
    $visited = 0
    while ($q.Count -gt 0 -and $visited -lt 600) {
        $cur = $q.Dequeue()
        $child = $null
        try { $child = $walker.GetFirstChild($cur) } catch { $child = $null }
        while ($null -ne $child -and $visited -lt 600) {
            $visited++
            $ct = ""
            try { $ct = $child.Current.ControlType.ProgrammaticName -replace '^ControlType\.', '' } catch {}
            [void]$list.Add($child)
            if ($ct -ne "DataGrid" -and $ct -ne "Table" -and $ct -ne "DataItem" -and $ct -ne "ScrollBar" -and $ct -ne "Header") {
                $q.Enqueue($child)
            }
            try { $child = $walker.GetNextSibling($child) } catch { $child = $null }
        }
    }
    return $list
}

function Invoke-LabInspect([string]$winFilter) {
    $wins = Get-LabWindows $winFilter
    $lines = New-Object System.Collections.ArrayList
    $modalElemKeys = @{}

    foreach ($entry in $wins) {
        $w = $entry.El
        $isModal = [bool]$entry.IsModal
        $wName = [string]$w.Current.Name
        $wId = [string]$w.Current.AutomationId
        $wRect = $w.Current.BoundingRectangle
        $wEn = $w.Current.IsEnabled
        $wPid = $w.Current.ProcessId
        $kind = if ($isModal) { "MODAL WINDOW" } else { "WINDOW" }
        $idTag = if ($wId) { " Id='$wId'" } else { "" }
        [void]$lines.Add("=== ${kind}: '$wName' [X=$([int]$wRect.X), Y=$([int]$wRect.Y), W=$([int]$wRect.Width), H=$([int]$wRect.Height)] Enabled=$wEn Pid=$wPid$idTag ===")

        $sub = Get-LabFastControls $w

        foreach ($el in $sub) {
            try {
                $ek = Get-RuntimeKey $el
                if ($isModal -and $ek) { $modalElemKeys[$ek] = $true }
                elseif ((-not $isModal) -and $ek -and $modalElemKeys.ContainsKey($ek)) { continue }

                $ct = $el.Current.ControlType.ProgrammaticName -replace '^ControlType\.', ''
                if (-not $inspectTypes.ContainsKey($ct)) { continue }
                $en = [string]$el.Current.Name
                $aid = [string]$el.Current.AutomationId
                $er = $el.Current.BoundingRectangle
                if ([double]::IsInfinity($er.X) -or [double]::IsNaN($er.X) -or ($er.Width -le 0 -and $er.Height -le 0)) { continue }
                if ((-not $en) -and (-not $aid) -and (@("Edit", "ComboBox", "CheckBox", "RadioButton") -notcontains $ct)) { continue }

                $cx = [int]($er.X + ($er.Width / 2.0))
                $cy = [int]($er.Y + ($er.Height / 2.0))
                $extra = Get-ElementExtraState $el $ct ([bool]$el.Current.IsPassword)
                $extraSuffix = if ($extra) { " $extra" } else { "" }
                [void]$lines.Add(("  [{0,-11}] ({1,4},{2,4} {3,4}x{4,-3}) Center=({5,4},{6,4}) Enabled={7,-5} Id='{8}' Name='{9}'{10}" -f $ct, [int]$er.X, [int]$er.Y, [int]$er.Width, [int]$er.Height, $cx, $cy, $el.Current.IsEnabled, $aid, $en, $extraSuffix))
            } catch {}
        }
    }

    if ($lines.Count -eq 0) {
        [void]$lines.Add("No open application windows on desktop.")
    }
    return ($lines -join "`r`n")
}

function Find-LabControl([string]$selector, [string]$winFilter, [bool]$requireEnabled) {
    $wantType = ""
    $query = $selector
    if ($selector -match '^([A-Za-z]+):(.+)$') {
        $candType = $matches[1].ToLowerInvariant()
        if ($typeAliases.ContainsKey($candType)) {
            $wantType = $typeAliases[$candType]
            $query = $matches[2]
        }
    }
    $idOnly = $false
    if ($query.StartsWith("#") -and $query.Length -gt 1) {
        $idOnly = $true
        $query = $query.Substring(1)
    }

    $fgHwnd = [LabWin32]::GetForegroundWindow()
    $wins = Get-LabWindows $winFilter
    $bestMatch = $null
    $bestWin = $null
    $bestScore = -1

    foreach ($pass in @(1, 2)) {
        foreach ($entry in $wins) {
            $w = $entry.El
            $wEn = [bool]$w.Current.IsEnabled
            if ($pass -eq 1 -and (-not $wEn)) { continue }
            if ($pass -eq 2 -and $wEn) { continue }

            $wBonus = 0
            if ($entry.IsModal) { $wBonus += 8 }
            if (([IntPtr]$w.Current.NativeWindowHandle) -eq $fgHwnd) { $wBonus += 4 }

            $sub = Get-LabFastControls $w

            foreach ($el in $sub) {
                try {
                    if ($requireEnabled -and (-not $el.Current.IsEnabled)) { continue }
                    $ct = $el.Current.ControlType.ProgrammaticName -replace '^ControlType\.', ''
                    if ($wantType -and ($ct -ne $wantType)) { continue }
                    $er = $el.Current.BoundingRectangle
                    if ([double]::IsInfinity($er.X) -or [double]::IsNaN($er.X)) { continue }

                    $aid = [string]$el.Current.AutomationId
                    $nm = [string]$el.Current.Name
                    $score = -1

                    if ($idOnly) {
                        if ($aid -and [string]::Equals($aid, $query, [System.StringComparison]::OrdinalIgnoreCase)) { $score = 100 }
                        elseif ($aid -and ($aid.IndexOf($query, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)) { $score = 75 }
                    } else {
                        if ($aid -and [string]::Equals($aid, $query, [System.StringComparison]::OrdinalIgnoreCase)) { $score = 100 }
                        elseif ($nm -and [string]::Equals($nm, $query, [System.StringComparison]::OrdinalIgnoreCase)) { $score = 96 }
                        elseif ($aid -and ($aid.IndexOf($query, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)) { $score = 80 }
                        elseif ($nm -and ($nm.IndexOf($query, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)) {
                            $score = if ($ct -eq "Text") { 55 } else { 72 }
                        }
                    }

                    if ($score -ge 0) {
                        $total = $score + $wBonus + $(if ($el.Current.IsEnabled) { 2 } else { 0 })
                        if ($total -gt $bestScore) {
                            $bestScore = $total
                            $bestMatch = $el
                            $bestWin = $w
                        }
                    }
                } catch {}
            }
        }
        if ($bestMatch) { break }
    }

    if ($bestMatch) {
        return @{ El = $bestMatch; Win = $bestWin }
    }
    return $null
}

function Focus-LabWindow($winEl) {
    if (-not $winEl) { return }
    try {
        $hwnd = [IntPtr]$winEl.Current.NativeWindowHandle
        if ($hwnd -ne [IntPtr]::Zero) {
            [LabWin32]::ForceForeground($hwnd)
            Start-Sleep -Milliseconds 15
        } else {
            $winEl.SetFocus()
        }
    } catch {}
}

function Click-LabElement($found, [bool]$rightBtn, [bool]$doubleClick) {
    $el = $found.El
    $win = $found.Win
    Focus-LabWindow $win
    $ct = $el.Current.ControlType.ProgrammaticName -replace '^ControlType\.', ''
    if ((-not $rightBtn) -and (-not $doubleClick) -and (@("TabItem", "ListItem") -contains $ct)) {
        $sp = $null
        if ($el.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$sp)) {
            try {
                $sp.Select()
                return "Selected $ct '$($el.Current.Name)'"
            } catch {}
        }
    }
    $er = $el.Current.BoundingRectangle
    if ((-not [double]::IsInfinity($er.X)) -and $er.Width -gt 0 -and $er.Height -gt 0) {
        $cx = [int]($er.X + ($er.Width / 2.0))
        $cy = [int]($er.Y + ($er.Height / 2.0))
        [LabWin32]::ClickScreen($cx, $cy, $rightBtn, $doubleClick)
        return ("Clicked $ct id='$($el.Current.AutomationId)' name='$($el.Current.Name)' at ($cx,$cy)")
    }
    $eh = [IntPtr]$el.Current.NativeWindowHandle
    if ($eh -ne [IntPtr]::Zero) {
        [void][LabWin32]::PostMessage($eh, [LabWin32]::BM_CLICK, [IntPtr]::Zero, [IntPtr]::Zero)
        return ("Posted BM_CLICK to $ct id='$($el.Current.AutomationId)'")
    }
    throw "Control has no screen bounds or HWND to click."
}

function Select-LabItem($found, [string]$targetVal) {
    $el = $found.El
    $win = $found.Win
    Focus-LabWindow $win
    $ct = $el.Current.ControlType.ProgrammaticName -replace '^ControlType\.', ''
    if (@("RadioButton", "TabItem", "ListItem") -contains $ct) {
        $sp = $null
        if ($el.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$sp)) {
            $sp.Select()
            return "Selected $ct '$($el.Current.Name)'"
        }
        return (Click-LabElement $found $false $false)
    }

    $ec = $null
    $hasEc = $el.TryGetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern, [ref]$ec)
    if ($hasEc) {
        try { $ec.Expand(); Start-Sleep -Milliseconds 30 } catch {}
    }

    $itemCond = New-Object System.Windows.Automation.PropertyCondition(
        [System.Windows.Automation.AutomationElement]::ControlTypeProperty,
        [System.Windows.Automation.ControlType]::ListItem
    )
    $items = $el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $itemCond)
    if ((-not $items) -or $items.Count -eq 0) {
        $listCond = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::ClassNameProperty,
            "ComboLBox"
        )
        $popup = [System.Windows.Automation.AutomationElement]::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children, $listCond)
        if ($popup) {
            $items = $popup.FindAll([System.Windows.Automation.TreeScope]::Children, $itemCond)
        }
    }

    $wantIdx = -1
    if ($targetVal -match '^#(\d+)$') {
        $wantIdx = [int]$matches[1]
    }

    $matchedItem = $null
    $matchedIdx = -1
    if ($items -and $items.Count -gt 0) {
        if ($wantIdx -ge 0 -and $wantIdx -lt $items.Count) {
            $matchedItem = $items[$wantIdx]
            $matchedIdx = $wantIdx
        } else {
            for ($i = 0; $i -lt $items.Count; $i++) {
                $inm = [string]$items[$i].Current.Name
                if ([string]::Equals($inm, $targetVal, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $matchedItem = $items[$i]; $matchedIdx = $i; break
                }
            }
            if (-not $matchedItem) {
                for ($i = 0; $i -lt $items.Count; $i++) {
                    $inm = [string]$items[$i].Current.Name
                    if ($inm.IndexOf($targetVal, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                        $matchedItem = $items[$i]; $matchedIdx = $i; break
                    }
                }
            }
        }
    }

    $hwnd = [IntPtr]$el.Current.NativeWindowHandle
    if ($matchedItem) {
        $matchedName = [string]$matchedItem.Current.Name
        $sp = $null
        if ($matchedItem.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$sp)) {
            try { $sp.Select() } catch {}
        }
        if ($hasEc) {
            try { $ec.Collapse() } catch {}
        }
        if ($hwnd -ne [IntPtr]::Zero -and $matchedIdx -ge 0) {
            $curSel = [int][LabWin32]::SendMessage($hwnd, [LabWin32]::CB_GETCURSEL, [IntPtr]::Zero, [IntPtr]::Zero)
            if ($curSel -ne $matchedIdx) {
                [void][LabWin32]::SendMessage($hwnd, [LabWin32]::CB_SETCURSEL, [IntPtr]$matchedIdx, [IntPtr]::Zero)
            }
            [LabWin32]::NotifyCommand($hwnd, 9) # CBN_SELENDOK
            [LabWin32]::NotifyCommand($hwnd, 1) # CBN_SELCHANGE
        }
        return "Selected [$matchedIdx] '$matchedName' in '$($el.Current.AutomationId)'"
    }

    if ($hasEc) { try { $ec.Collapse() } catch {} }

    if ($hwnd -ne [IntPtr]::Zero) {
        $idx = if ($wantIdx -ge 0) {
            $wantIdx
        } else {
            $exact = [int][LabWin32]::SendMessageText($hwnd, [LabWin32]::CB_FINDSTRINGEXACT, [IntPtr](-1), $targetVal)
            if ($exact -ge 0) { $exact } else { [int][LabWin32]::SendMessageText($hwnd, [LabWin32]::CB_FINDSTRING, [IntPtr](-1), $targetVal) }
        }
        if ($idx -ge 0) {
            [void][LabWin32]::SendMessage($hwnd, [LabWin32]::CB_SETCURSEL, [IntPtr]$idx, [IntPtr]::Zero)
            [LabWin32]::NotifyCommand($hwnd, 9)
            [LabWin32]::NotifyCommand($hwnd, 1)
            return "Selected index $idx via Win32 CB_SETCURSEL in '$($el.Current.AutomationId)'"
        }
    }
    throw "Item '$targetVal' not found in '$($el.Current.AutomationId)$($el.Current.Name)'"
}

function Invoke-LabBatch($actions, [string]$initialWinFilter) {
    $winFilter = $initialWinFilter
    $logs = New-Object System.Collections.ArrayList

    foreach ($rawAct in $actions) {
        $act = [string]$rawAct
        if ((-not $act) -or ($act.Trim().Length -eq 0)) { continue }

        if ($act -eq "inspect") {
            [void]$logs.Add((Invoke-LabInspect $winFilter))
            continue
        }
        $colonIdx = $act.IndexOf(":")
        $verb = if ($colonIdx -gt 0) { $act.Substring(0, $colonIdx).Trim().ToLowerInvariant() } else { $act.Trim().ToLowerInvariant() }
        $rest = if ($colonIdx -gt 0) { $act.Substring($colonIdx + 1) } else { "" }

        switch ($verb) {
            "inspect" {
                [void]$logs.Add((Invoke-LabInspect $rest))
            }
            "window" {
                $winFilter = if ($rest -eq "*") { "" } else { $rest }
                [void]$logs.Add("[OK] Window filter = '$winFilter'")
            }
            "sleep" {
                $ms = [int]$rest
                Start-Sleep -Milliseconds $ms
                [void]$logs.Add("[OK] Slept ${ms} ms")
            }
            "wait-window" {
                $timeoutSec = 15.0
                $wQuery = $rest
                if ($rest -match '^(.+):(\d+(?:\.\d+)?)$') {
                    $wQuery = $matches[1]
                    $timeoutSec = [double]$matches[2]
                }
                $deadline = [DateTime]::UtcNow.AddSeconds($timeoutSec)
                $matchedWin = $null
                while ([DateTime]::UtcNow -lt $deadline) {
                    $ws = Get-LabWindows $wQuery
                    if ($ws.Count -gt 0) { $matchedWin = $ws[0].El; break }
                    Start-Sleep -Milliseconds 50
                }
                if (-not $matchedWin) { throw "Timeout (${timeoutSec}s) waiting for window '$wQuery'" }
                Focus-LabWindow $matchedWin
                [void]$logs.Add("[OK] Window ready: '$($matchedWin.Current.Name)'")
            }
            "wait" {
                $timeoutSec = 15.0
                $cQuery = $rest
                if ($rest -match '^(.+):(\d+(?:\.\d+)?)$') {
                    $cQuery = $matches[1]
                    $timeoutSec = [double]$matches[2]
                }
                $deadline = [DateTime]::UtcNow.AddSeconds($timeoutSec)
                $found = $null
                while ([DateTime]::UtcNow -lt $deadline) {
                    $found = Find-LabControl $cQuery $winFilter $true
                    if ($found) { break }
                    Start-Sleep -Milliseconds 50
                }
                if (-not $found) { throw "Timeout (${timeoutSec}s) waiting for enabled control '$cQuery'" }
                [void]$logs.Add("[OK] Control ready: id='$($found.El.Current.AutomationId)' name='$($found.El.Current.Name)'")
            }
            { @("click", "double-click", "right-click") -contains $_ } {
                $rightBtn = ($verb -eq "right-click")
                $dbl = ($verb -eq "double-click")
                if ($rest -match '^@(-?\d+),(-?\d+)$') {
                    $cx = [int]$matches[1]; $cy = [int]$matches[2]
                    [LabWin32]::ClickScreen($cx, $cy, $rightBtn, $dbl)
                    [void]$logs.Add("[OK] $verb at ($cx,$cy)")
                } else {
                    $found = Find-LabControl $rest $winFilter $true
                    if (-not $found) { throw "Control not found or disabled for ${verb}: '$rest'" }
                    $msg = Click-LabElement $found $rightBtn $dbl
                    [void]$logs.Add("[OK] $msg")
                }
                Start-Sleep -Milliseconds 25
            }
            { @("check", "uncheck", "toggle") -contains $_ } {
                $sel = $rest
                $desired = if ($verb -eq "check") { $true } elseif ($verb -eq "uncheck") { $false } else { $null }
                if ($rest -match '^(.+)=(true|false|1|0)$') {
                    $sel = $matches[1]
                    $desired = (@("true", "1") -contains $matches[2])
                }
                $found = Find-LabControl $sel $winFilter $true
                if (-not $found) { throw "Control not found or disabled for ${verb}: '$sel'" }
                $el = $found.El
                $tp = $null
                $sp = $null
                if ($el.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$tp)) {
                    $isOn = ($tp.Current.ToggleState -eq [System.Windows.Automation.ToggleState]::On)
                    if ($null -eq $desired -or ($isOn -ne $desired)) {
                        $toggledOk = $false
                        try {
                            $tp.Toggle()
                            Start-Sleep -Milliseconds 50
                            $nowOn = ($tp.Current.ToggleState -eq [System.Windows.Automation.ToggleState]::On)
                            if ($nowOn -ne $isOn) { $toggledOk = $true }
                        } catch {}
                        if (-not $toggledOk) {
                            [void](Click-LabElement $found $false $false)
                        }
                        [void]$logs.Add("[OK] Set '$sel' checked=$(if ($null -eq $desired) { -not $isOn } else { $desired })")
                    } else {
                        [void]$logs.Add("[OK] '$sel' already checked=$isOn")
                    }
                } elseif ($el.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$sp)) {
                    if ($desired -ne $false -and (-not $sp.Current.IsSelected)) {
                        [void](Click-LabElement $found $false $false)
                    }
                    [void]$logs.Add("[OK] Selected '$sel'")
                } else {
                    [void](Click-LabElement $found $false $false)
                    [void]$logs.Add("[OK] Clicked '$sel'")
                }
                Start-Sleep -Milliseconds 20
            }
            "set" {
                $eqIdx = $rest.IndexOf("=")
                if ($eqIdx -lt 1) { throw "Invalid set syntax '$act' (expected set:<selector>=<value>)" }
                $sel = $rest.Substring(0, $eqIdx)
                $val = $rest.Substring($eqIdx + 1)
                $found = Find-LabControl $sel $winFilter $true
                if (-not $found) { throw "Edit control not found or disabled: '$sel'" }
                $el = $found.El
                Focus-LabWindow $found.Win
                try { $el.SetFocus() } catch {}
                $hwnd = [IntPtr]$el.Current.NativeWindowHandle
                $doneSet = $false
                if ($hwnd -ne [IntPtr]::Zero) {
                    [void][LabWin32]::SendMessageText($hwnd, [LabWin32]::WM_SETTEXT, [IntPtr]::Zero, $val)
                    [LabWin32]::NotifyCommand($hwnd, 0x0300) # EN_CHANGE
                    $doneSet = $true
                }
                if (-not $doneSet) {
                    $vp = $null
                    if ($el.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$vp)) {
                        $vp.SetValue($val)
                        $doneSet = $true
                    }
                }
                if (-not $doneSet) {
                    [System.Windows.Forms.SendKeys]::SendWait("^a{BACKSPACE}" + (Escape-LabSendKeys $val))
                }
                $shownVal = if ($el.Current.IsPassword) { "<password len=$($val.Length)>" } else { "'$val'" }
                [void]$logs.Add("[OK] Set '$($el.Current.AutomationId)$($el.Current.Name)' = $shownVal")
                Start-Sleep -Milliseconds 15
            }
            "select" {
                $eqIdx = $rest.IndexOf("=")
                if ($eqIdx -lt 1) { throw "Invalid select syntax '$act' (expected select:<selector>=<item|#idx>)" }
                $sel = $rest.Substring(0, $eqIdx)
                $val = $rest.Substring($eqIdx + 1)
                $found = Find-LabControl $sel $winFilter $true
                if (-not $found) { throw "Control not found or disabled for select: '$sel'" }
                $msg = Select-LabItem $found $val
                [void]$logs.Add("[OK] $msg")
                Start-Sleep -Milliseconds 25
            }
            "focus" {
                $found = Find-LabControl $rest $winFilter $false
                if (-not $found) { throw "Control not found for focus: '$rest'" }
                Focus-LabWindow $found.Win
                try { $found.El.SetFocus() } catch {}
                [void]$logs.Add("[OK] Focused '$rest'")
            }
            "keys" {
                [System.Windows.Forms.SendKeys]::SendWait($rest)
                [void]$logs.Add("[OK] Sent keys '$rest'")
                Start-Sleep -Milliseconds 20
            }
            "text" {
                [System.Windows.Forms.SendKeys]::SendWait((Escape-LabSendKeys $rest))
                [void]$logs.Add("[OK] Typed text ($($rest.Length) chars)")
                Start-Sleep -Milliseconds 20
            }
            "close" {
                $ws = Get-LabWindows $rest
                if ($ws.Count -eq 0) { throw "Window not found for close: '$rest'" }
                $wh = [IntPtr]$ws[0].El.Current.NativeWindowHandle
                if ($wh -ne [IntPtr]::Zero) {
                    [void][LabWin32]::PostMessage($wh, [LabWin32]::WM_CLOSE, [IntPtr]::Zero, [IntPtr]::Zero)
                }
                [void]$logs.Add("[OK] Sent WM_CLOSE to '$($ws[0].El.Current.Name)'")
            }
            default {
                throw "Unknown UI action '$act'"
            }
        }
    }
    return ($logs -join "`r`n")
}

function Resolve-LabWorkDir() {
    if (Test-Path "C:\sp-installer") { return "C:\sp-installer" }
    if (Test-Path "C:\ProgramData\sp-install") { return "C:\ProgramData\sp-install" }
    return "$env:SystemDrive\"
}

function Process-LabRequest([string]$reqPath) {
    $raw = $null
    for ($attempt = 0; $attempt -lt 25; $attempt++) {
        try {
            $txt = [System.IO.File]::ReadAllText($reqPath, $utf8NoBom)
            if ($txt.EndsWith($frameMarker)) {
                $raw = $txt.Substring(0, $txt.Length - $frameMarker.Length)
                break
            }
        } catch {}
        Start-Sleep -Milliseconds 4
    }
    Remove-Item -LiteralPath $reqPath -Force -ErrorAction SilentlyContinue
    if ($null -eq $raw) { return }

    $req = $jsonSer.DeserializeObject($raw)
    $reqId = [string]$req["id"]
    if (-not ($reqId -match '^[A-Za-z0-9_-]{1,64}$')) { return }
    $cmd = [string]$req["cmd"]
    $res = @{ id = $reqId; ok = $true; output = ""; error = "" }

    try {
        switch ($cmd) {
            "ping" {
                $res["output"] = "pong pid=$PID user=$env:USERDOMAIN\$env:USERNAME"
            }
            "inspect" {
                $wf = if ($req.ContainsKey("window")) { [string]$req["window"] } else { "" }
                $res["output"] = Invoke-LabInspect $wf
            }
            "batch" {
                $wf = if ($req.ContainsKey("window")) { [string]$req["window"] } else { "" }
                $acts = $req["actions"]
                $res["output"] = Invoke-LabBatch $acts $wf
            }
            "spawn" {
                $psCode = [string]$req["command"]
                $workDir = Resolve-LabWorkDir
                $runScript = Join-Path $daemonDir ("spawn_" + $reqId + ".ps1")
                $outLog = Join-Path $daemonDir "gui_exec_out.txt"
                Remove-Item -LiteralPath $outLog -Force -ErrorAction SilentlyContinue
                $safeWorkDir = $workDir.Replace("'", "''")
                $safeOutLog = $outLog.Replace("'", "''")
                $body = "Set-Location -LiteralPath '$safeWorkDir'`r`n& {`r`n" + $psCode + "`r`n} 2>&1 | Tee-Object -FilePath '$safeOutLog'`r`n"
                [System.IO.File]::WriteAllBytes($runScript, $utf8NoBom.GetBytes($body))
                $p = Start-Process -FilePath "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" `
                    -ArgumentList @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$runScript`"") `
                    -WorkingDirectory $workDir -PassThru
                $res["output"] = "Started PID=$($p.Id) from $workDir in active interactive GUI session ($env:USERDOMAIN\$env:USERNAME)."
            }
            "eval" {
                $psCode = [string]$req["command"]
                $workDir = Resolve-LabWorkDir
                Push-Location $workDir
                try {
                    $sb = [scriptblock]::Create($psCode)
                    $out = & $sb 2>&1 | Out-String -Width 240
                    $res["output"] = $out.TrimEnd()
                } finally {
                    Pop-Location
                }
            }
            default {
                throw "Unsupported daemon cmd: $cmd"
            }
        }
    } catch {
        $res["ok"] = $false
        $res["error"] = $_.Exception.Message
    }

    $resPath = Join-Path $daemonDir ("res_" + $reqId + ".txt")
    $jsonOut = $jsonSer.Serialize($res) + $frameMarker
    [System.IO.File]::WriteAllBytes($resPath, $utf8NoBom.GetBytes($jsonOut))
}

New-Item -ItemType Directory -Path $daemonDir -Force | Out-Null
try {
    $acl = New-Object System.Security.AccessControl.DirectorySecurity
    $acl.SetAccessRuleProtection($true, $false)
    $flags = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit
    $prop = [System.Security.AccessControl.PropagationFlags]::None
    $allow = [System.Security.AccessControl.AccessControlType]::Allow
    foreach ($sidStr in @("S-1-5-18", "S-1-5-32-544")) {
        $sid = New-Object System.Security.Principal.SecurityIdentifier($sidStr)
        $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($sid, [System.Security.AccessControl.FileSystemRights]::FullControl, $flags, $prop, $allow)
        $acl.AddAccessRule($rule)
    }
    [System.IO.Directory]::SetAccessControl($daemonDir, $acl)
} catch {}
$watcher = New-Object System.IO.FileSystemWatcher($daemonDir, "req_*.txt")
$watcher.NotifyFilter = [System.IO.NotifyFilters]::FileName -bor [System.IO.NotifyFilters]::LastWrite
$watcher.EnableRaisingEvents = $true

$lastCleanup = [DateTime]::UtcNow

while ($true) {
    $pending = @(Get-ChildItem -Path $daemonDir -Filter "req_*.txt" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
    if ($pending.Count -gt 0) {
        foreach ($f in $pending) {
            Process-LabRequest $f.FullName
        }
    } else {
        $null = $watcher.WaitForChanged([System.IO.WatcherChangeTypes]::Created -bor [System.IO.WatcherChangeTypes]::Changed, 60)
    }

    if (([DateTime]::UtcNow - $lastCleanup).TotalSeconds -gt 30) {
        $cutoff = [DateTime]::UtcNow.AddSeconds(-45)
        Get-ChildItem -Path "$daemonDir\*" -Include "res_*.txt","spawn_*.ps1" -ErrorAction SilentlyContinue |
            Where-Object { (-not $_.PSIsContainer) -and ($_.LastWriteTimeUtc -lt $cutoff) } |
            Remove-Item -Force -ErrorAction SilentlyContinue
        $lastCleanup = [DateTime]::UtcNow
    }
}
"""


def _ps_single_quote(value: str) -> str:
    return value.replace("'", "''")


def _sql_bracket_escape(value: str) -> str:
    return value.replace("]", "]]")


def _ps_harden_admin_dir_snippet(dir_var_expr: str) -> str:
    return rf"""
New-Item -ItemType Directory -Path {dir_var_expr} -Force | Out-Null
try {{
    $labAcl = New-Object System.Security.AccessControl.DirectorySecurity
    $labAcl.SetAccessRuleProtection($true, $false)
    $labFlags = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit
    $labProp = [System.Security.AccessControl.PropagationFlags]::None
    $labAllow = [System.Security.AccessControl.AccessControlType]::Allow
    foreach ($labSidStr in @("S-1-5-18", "S-1-5-32-544")) {{
        $labSid = New-Object System.Security.Principal.SecurityIdentifier($labSidStr)
        $labRule = New-Object System.Security.AccessControl.FileSystemAccessRule($labSid, [System.Security.AccessControl.FileSystemRights]::FullControl, $labFlags, $labProp, $labAllow)
        $labAcl.AddAccessRule($labRule)
    }}
    [System.IO.Directory]::SetAccessControl({dir_var_expr}, $labAcl)
}} catch {{}}
"""


def _ps_smb_mount_snippet(unc_path: str) -> str:
    if not unc_path:
        return ""
    u_unc = _ps_single_quote(unc_path)
    u_usr = _ps_single_quote(SMB_USER)
    u_pwd = _ps_single_quote(SMB_PASS)
    return rf"""
if (-not ('LabMprNative' -as [type])) {{
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
public struct LabNetResource {{
    public int dwScope;
    public int dwType;
    public int dwDisplayType;
    public int dwUsage;
    public string lpLocalName;
    public string lpRemoteName;
    public string lpComment;
    public string lpProvider;
}}
public static class LabMprNative {{
    [DllImport("mpr.dll", CharSet = CharSet.Unicode)]
    public static extern int WNetAddConnection2(ref LabNetResource lpNetResource, string lpPassword, string lpUsername, int dwFlags);
    public static int Connect(string unc, string user, string pass) {{
        LabNetResource nr = new LabNetResource();
        nr.dwType = 1; // RESOURCETYPE_DISK
        nr.lpRemoteName = unc;
        string u = string.IsNullOrEmpty(user) ? null : user;
        string p = string.IsNullOrEmpty(pass) ? null : pass;
        return WNetAddConnection2(ref nr, p, u, 0);
    }}
}}
"@ -Language CSharp
}}
$null = [LabMprNative]::Connect('{u_unc}', '{u_usr}', '{u_pwd}')
"""


def _close_libvirt_conn():
    global _LIBVIRT_CONN
    if _LIBVIRT_CONN is not None:
        try:
            _LIBVIRT_CONN.close()
        except Exception:
            pass
        _LIBVIRT_CONN = None


atexit.register(_close_libvirt_conn)


def _get_libvirt_conn():
    global _LIBVIRT_CONN
    if not HAS_LIBVIRT_PY:
        return None
    if _LIBVIRT_CONN is not None:
        try:
            if _LIBVIRT_CONN.isAlive():
                return _LIBVIRT_CONN
        except Exception:
            pass
        _close_libvirt_conn()
    try:
        _LIBVIRT_CONN = libvirt.open("qemu:///system")
    except Exception:
        _LIBVIRT_CONN = None
    return _LIBVIRT_CONN


def _get_dom(vm_name: str):
    conn = _get_libvirt_conn()
    if conn is None:
        return None
    try:
        return conn.lookupByName(vm_name)
    except Exception:
        return None


def virsh(*args, check=True, timeout=60):
    cmd = ["virsh", "--connect", "qemu:///system"] + list(args)
    env = os.environ.copy()
    env["LC_ALL"] = "C"
    return subprocess.run(cmd, capture_output=True, text=True, check=check, env=env, timeout=timeout)


def vm_state(vm_name: str) -> str:
    dom = _get_dom(vm_name)
    if dom is not None:
        try:
            st, _ = dom.state()
            mapping = {
                libvirt.VIR_DOMAIN_RUNNING: "running",
                libvirt.VIR_DOMAIN_BLOCKED: "idle",
                libvirt.VIR_DOMAIN_PAUSED: "paused",
                libvirt.VIR_DOMAIN_SHUTDOWN: "in shutdown",
                libvirt.VIR_DOMAIN_SHUTOFF: "shut off",
                libvirt.VIR_DOMAIN_CRASHED: "crashed",
                libvirt.VIR_DOMAIN_PMSUSPENDED: "pmsuspended",
            }
            return mapping.get(st, "unknown")
        except Exception:
            pass
    res = virsh("domstate", "--", vm_name, check=False, timeout=15)
    st_txt = res.stdout.strip()
    return st_txt if (res.returncode == 0 and st_txt) else "not defined"


def list_all_vms(only_running=False) -> list[str]:
    conn = _get_libvirt_conn()
    if conn is not None:
        try:
            names = []
            for d in conn.listAllDomains(0):
                st, _ = d.state()
                if (not only_running) or st == libvirt.VIR_DOMAIN_RUNNING:
                    names.append(d.name())
            return sorted(names)
        except Exception:
            pass
    flag = "--state-running" if only_running else "--all"
    res = virsh("list", flag, "--name", check=False, timeout=15)
    return sorted(line.strip() for line in res.stdout.splitlines() if line.strip())


def current_snap(vm_name: str) -> str:
    dom = _get_dom(vm_name)
    if dom is not None:
        try:
            if dom.hasCurrentSnapshot(0):
                return dom.snapshotCurrent(0).getName()
            return "-"
        except Exception:
            pass
    res = virsh("snapshot-current", "--name", "--", vm_name, check=False, timeout=15)
    return res.stdout.strip() if res.returncode == 0 else "-"


def tcp_open(ip: str, port: int, timeout: float = 0.6) -> bool:
    if not ip:
        return False
    try:
        with socket.create_connection((ip, port), timeout=timeout):
            return True
    except OSError:
        return False


def qga_cmd(vm_name: str, payload: dict, timeout: int = 5) -> dict:
    dom = _get_dom(vm_name)
    raw_json = json.dumps(payload)
    if dom is not None and libvirt_qemu is not None:
        out = libvirt_qemu.qemuAgentCommand(dom, raw_json, timeout, 0)
        parsed = json.loads(out)
    else:
        res = virsh("qemu-agent-command", "--", vm_name, raw_json, check=True, timeout=max(10, timeout + 5))
        parsed = json.loads(res.stdout)
    if not isinstance(parsed, dict):
        raise RuntimeError(f"Invalid QGA response from '{vm_name}': expected JSON object")
    if "error" in parsed:
        err_obj = parsed["error"]
        desc = err_obj.get("desc", str(err_obj)) if isinstance(err_obj, dict) else str(err_obj)
        raise RuntimeError(f"QGA error on '{vm_name}': {desc}")
    if "return" not in parsed:
        raise RuntimeError(f"Malformed QGA response on '{vm_name}': missing 'return' key")
    return parsed


def ga_ping(vm_name: str) -> bool:
    try:
        qga_cmd(vm_name, {"execute": "guest-ping"}, timeout=2)
        return True
    except Exception:
        return False


def ga_get_users(vm_name: str) -> list[dict]:
    try:
        res = qga_cmd(vm_name, {"execute": "guest-get-users"}, timeout=3)
        return res.get("return", []) or []
    except Exception:
        return []


def ga_get_ips(vm_name: str) -> list[str]:
    try:
        res = qga_cmd(vm_name, {"execute": "guest-network-get-interfaces"}, timeout=3)
        ips = []
        for iface in res.get("return", []) or []:
            for addr in iface.get("ip-addresses", []) or []:
                ip = addr.get("ip-address", "")
                if addr.get("ip-address-type") == "ipv4" and ip and not ip.startswith("127.") and not ip.startswith("169.254."):
                    ips.append(ip)
        if PREFERRED_SUBNET_PREFIX:
            ips.sort(key=lambda x: (0 if x.startswith(PREFERRED_SUBNET_PREFIX) else 1, x))
        else:
            ips.sort()
        return ips
    except Exception:
        return []


def ga_write_file(vm_name: str, guest_path: str, data: bytes) -> None:
    res = qga_cmd(vm_name, {"execute": "guest-file-open", "arguments": {"path": guest_path, "mode": "wb"}}, timeout=5)
    handle = res["return"]
    try:
        offset = 0
        chunk_size = 49152
        while offset < len(data) or (len(data) == 0 and offset == 0):
            chunk = data[offset:offset + chunk_size]
            b64 = base64.b64encode(chunk).decode("ascii")
            wres = qga_cmd(
                vm_name,
                {"execute": "guest-file-write", "arguments": {"handle": handle, "buf-b64": b64}},
                timeout=5,
            )
            ret = wres.get("return") or {}
            written = int(ret.get("count", 0))
            if len(chunk) > 0 and written <= 0:
                raise RuntimeError(f"QGA guest-file-write wrote 0 bytes to '{guest_path}' on '{vm_name}'")
            offset += written
            if len(data) == 0:
                break
        qga_cmd(vm_name, {"execute": "guest-file-flush", "arguments": {"handle": handle}}, timeout=5)
    finally:
        try:
            qga_cmd(vm_name, {"execute": "guest-file-close", "arguments": {"handle": handle}}, timeout=5)
        except Exception:
            pass


def ga_read_file(vm_name: str, guest_path: str) -> bytes | None:
    try:
        res = qga_cmd(vm_name, {"execute": "guest-file-open", "arguments": {"path": guest_path, "mode": "rb"}}, timeout=3)
    except Exception:
        return None
    handle = res["return"]
    chunks = []
    try:
        while True:
            r = qga_cmd(vm_name, {"execute": "guest-file-read", "arguments": {"handle": handle, "count": 65536}}, timeout=5)["return"]
            b64 = r.get("buf-b64", "")
            if b64:
                chunks.append(base64.b64decode(b64))
            if r.get("eof") or r.get("count", 0) == 0:
                break
    finally:
        try:
            qga_cmd(vm_name, {"execute": "guest-file-close", "arguments": {"handle": handle}}, timeout=3)
        except Exception:
            pass
    return b"".join(chunks)


def resolve_vm(target_or_role: str | None = None) -> dict:
    key = (target_or_role or "sp").strip()
    if key in VMS:
        cfg = dict(VMS[key])
        cfg["role"] = key
        if not cfg.get("ip") and vm_state(cfg["name"]) == "running":
            ips = ga_get_ips(cfg["name"])
            if ips:
                cfg["ip"] = ips[0]
        return cfg
    ips = ga_get_ips(key) if vm_state(key) == "running" else []
    return {
        "role": key,
        "name": key,
        "ip": ips[0] if ips else "",
        "base_snap": "start_tests",
    }


def _ga_exec_win7_schtasks_fallback(vm_name: str, wrapped_ps: str, timeout: int = 60):
    """Fallback for Windows 7 SP1 (PowerShell 2.0): Session-0 guest-exec has no console, causing
    Microsoft.PowerShell.ConsoleControl static init to fail fast with 0x80131623 (-2146232797).
    Running the script through a short-lived SYSTEM Scheduled Task gives PS 2.0 a valid console."""
    import uuid
    tag = uuid.uuid4().hex[:10]
    ps_path = rf"C:\Windows\Temp\_lg_{tag}.ps1"
    bat_path = rf"C:\Windows\Temp\_lg_{tag}.bat"
    out_path = rf"C:\Windows\Temp\_lg_{tag}.out"
    err_path = rf"C:\Windows\Temp\_lg_{tag}.err"
    rc_path = rf"C:\Windows\Temp\_lg_{tag}.rc"
    task_name = f"_LabBridgePs2_{tag}"

    ps_body = (
        "try { $raw = $Host.UI.RawUI; $bs = $raw.BufferSize; if ($bs.Width -lt 500) { $bs.Width = 500; $raw.BufferSize = $bs } } catch {}\n"
        + wrapped_ps
    )
    ga_write_file(vm_name, ps_path, b"\xef\xbb\xbf" + ps_body.encode("utf-8"))
    bat_body = (
        "@echo off\r\n"
        f"powershell.exe -InputFormat None -NoProfile -NonInteractive -ExecutionPolicy Bypass -File \"{ps_path}\" > \"{out_path}\" 2> \"{err_path}\"\r\n"
        f"echo %ERRORLEVEL% > \"{rc_path}\"\r\n"
    )
    ga_write_file(vm_name, bat_path, bat_body.encode("ascii"))

    def _run_exe(exe_path: str, arg_list: list[str], wait_s: int = 15):
        res = qga_cmd(
            vm_name,
            {
                "execute": "guest-exec",
                "arguments": {
                    "path": exe_path,
                    "arg": arg_list,
                    "capture-output": True,
                },
            },
            timeout=10,
        )
        pid = res["return"]["pid"]
        dl = time.time() + wait_s
        while time.time() < dl:
            st = qga_cmd(vm_name, {"execute": "guest-exec-status", "arguments": {"pid": pid}}, timeout=10)["return"]
            if st.get("exited"):
                return st.get("exitcode", 0)
            time.sleep(0.08)
        return 124

    schtasks_exe = r"C:\Windows\System32\schtasks.exe"
    cmd_exe = r"C:\Windows\System32\cmd.exe"
    try:
        cr_rc = _run_exe(schtasks_exe, ["/Create", "/TN", task_name, "/TR", bat_path, "/SC", "ONCE", "/ST", "00:00", "/RU", "SYSTEM", "/F"], wait_s=15)
        if cr_rc != 0:
            raise RuntimeError(f"Win7 schtasks /Create failed (rc={cr_rc}) on {vm_name}")
        _run_exe(schtasks_exe, ["/Run", "/TN", task_name], wait_s=15)
        deadline = time.time() + timeout
        rc_bytes = None
        while time.time() < deadline:
            rc_bytes = ga_read_file(vm_name, rc_path)
            if rc_bytes is not None and rc_bytes.strip():
                break
            time.sleep(0.20)
        if rc_bytes is None:
            raise TimeoutError(f"Timeout waiting for Win7 schtasks guest-exec on {vm_name}")
        try:
            rc_val = int(rc_bytes.decode("ascii", errors="ignore").strip().splitlines()[0])
        except Exception:
            rc_val = 0
        out_raw = ga_read_file(vm_name, out_path) or b""
        err_raw = ga_read_file(vm_name, err_path) or b""
        return rc_val, out_raw.decode("utf-8-sig", errors="replace"), err_raw.decode("utf-8-sig", errors="replace")
    finally:
        try:
            _run_exe(schtasks_exe, ["/Delete", "/TN", task_name, "/F"], wait_s=10)
            _run_exe(cmd_exe, ["/c", "del", "/f", "/q", ps_path, bat_path, out_path, err_path, rc_path], wait_s=10)
        except Exception:
            pass


def ga_exec(vm_name: str, ps_script: str, timeout: int = 60):
    wrapped = (
        "try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}\n"
        "$ProgressPreference = 'SilentlyContinue'\n"
        + ps_script
    )
    enc = base64.b64encode(wrapped.encode("utf-16-le")).decode("ascii")
    payload = {
        "execute": "guest-exec",
        "arguments": {
            "path": "powershell.exe",
            "arg": ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc],
            "capture-output": True,
        },
    }
    res = qga_cmd(vm_name, payload, timeout=10)
    pid = res["return"]["pid"]
    start_t = time.time()
    deadline = start_t + timeout
    while time.time() < deadline:
        st = qga_cmd(vm_name, {"execute": "guest-exec-status", "arguments": {"pid": pid}}, timeout=10)
        ret = st["return"]
        if ret.get("exited"):
            exitcode = ret.get("exitcode", 0)
            out = base64.b64decode(ret.get("out-data", "")).decode("utf-8", errors="replace")
            err = base64.b64decode(ret.get("err-data", "")).decode("utf-8", errors="replace")
            if (exitcode in (-2146232797, 255, -1) or (exitcode & 0xFFFFFFFF) in (0x80131623, 0xE0434352)) and not out and not err:
                return _ga_exec_win7_schtasks_fallback(vm_name, wrapped, timeout=timeout)
            return exitcode, out, err
        elapsed = time.time() - start_t
        time.sleep(0.04 if elapsed < 1.0 else (0.10 if elapsed < 5.0 else 0.22))
    raise TimeoutError(f"Timeout waiting for guest-exec on {vm_name}")


def winrm_exec(ip: str, ps_script: str, user: str = ADMIN_USER, password: str = ADMIN_PASS):
    if not user or not password:
        raise RuntimeError(
            "WinRM credentials are not configured. Set SP_LAB_ADMIN_USER/SP_LAB_ADMIN_PASS or create lab.local.json from lab.local.example.json."
        )
    try:
        import winrm
    except ImportError as exc:
        raise RuntimeError("pywinrm is not installed (pip install -r requirements-lab.txt) — use --ga for QGA execution.") from exc
    s = winrm.Session(f"http://{ip}:5985/wsman", auth=(user, password), transport="ntlm")
    full_script = "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n" + ps_script
    r = s.run_ps(full_script)
    out = r.std_out.decode("utf-8", errors="replace")
    err = r.std_err.decode("utf-8", errors="replace")
    return r.status_code, out, err


def run_ps(target_or_role: str, ps_script: str, prefer_ga: bool = False, timeout: int = 90):
    cfg = resolve_vm(target_or_role)
    # On standalone/custom VMs or when domain WinRM credentials are not configured, prefer QGA
    configured_domain_vms = {VMS[r]["name"] for r in ("dc", "sql", "sp") if VMS[r].get("name")}
    is_classic_domain_vm = cfg["name"] in configured_domain_vms
    if (not prefer_ga) and is_classic_domain_vm and ADMIN_USER and ADMIN_PASS and cfg.get("ip") and tcp_open(cfg["ip"], 5985):
        try:
            return winrm_exec(cfg["ip"], ps_script)
        except Exception:
            pass
    return ga_exec(cfg["name"], ps_script, timeout=timeout)


def format_users_summary(vm_name: str, qga_ok: bool) -> str:
    if not qga_ok:
        return "-"
    users = ga_get_users(vm_name)
    if not users:
        return "LOGIN_SCREEN (idle)"
    formatted = []
    for u in users:
        dom = u.get("domain", "")
        usr = u.get("user", "")
        formatted.append(f"{dom}\\{usr}" if dom else usr)
    return ", ".join(formatted)


def send_console_keys(vm_name: str, key_combos: list[list[int]], hold_ms: int = 35, delay_s: float = 0.035) -> None:
    dom = _get_dom(vm_name)
    for combo in key_combos:
        if dom is not None:
            dom.sendKey(libvirt.VIR_KEYCODE_SET_LINUX, hold_ms, combo, len(combo), 0)
        else:
            virsh("send-key", "--codeset", "linux", "--holdtime", str(hold_ms), "--", vm_name, *[str(k) for k in combo], timeout=15)
        time.sleep(delay_s)


def send_console_text(vm_name: str, text: str) -> None:
    combos = []
    for ch in text:
        if ch not in LINUX_CHAR_KEYMAP:
            raise ValueError(f"Unsupported character {ch!r} for raw console keycode injection")
        kc, shift = LINUX_CHAR_KEYMAP[ch]
        combos.append([KEY_LEFTSHIFT, kc] if shift else [kc])
    send_console_keys(vm_name, combos, hold_ms=30, delay_s=0.03)


def perform_login(vm_name: str, user: str = "", password: str = "", domain: str = "", persist: bool = False) -> tuple[bool, str]:
    """
    Unlocks or signs into the Windows interactive console session:
      1. If an interactive session already exists (disconnected or locked), attaches it via SYSTEM `tscon /dest:console`.
      2. If sitting at boot LogonUI with no session, validates credentials via Win32 LogonUser (never typing an invalid
         password), configures LastLoggedOnUser/DefaultUserName, and injects Ctrl+Alt+Del + password + Enter.
    """
    if vm_state(vm_name) != "running" or not ga_ping(vm_name):
        return False, f"VM '{vm_name}' is not running or QEMU Guest Agent is not ready yet."

    req_u = _ps_single_quote(user or "")
    req_d = _ps_single_quote(domain or "")
    req_p = _ps_single_quote(password if password != "" else GUI_PASS)
    persist_flag = "$true" if persist else "$false"

    ps_prep = rf"""
$ErrorActionPreference = "SilentlyContinue"
# 1. Check if an interactive user session already exists and reconnect/unlock it onto console if needed
$qw = qwinsta.exe 2>$null
$consoleActiveUser = ""
$discSessionId = -1
foreach ($line in $qw) {{
    if ($line -match '^\s*>?console\s+(\S+)\s+(\d+)\s+Active') {{
        $consoleActiveUser = $matches[1]
    }} elseif ($line -match '^\s*(\S*)\s+(\S+)\s+(\d+)\s+Disc' -and (@('services','console','65536') -notcontains $matches[2])) {{
        if ($matches[2] -notmatch '^\d+$') {{
            $discSessionId = [int]$matches[3]
        }}
    }}
}}
$logonUi = Get-Process -Name "LogonUI" -ErrorAction SilentlyContinue
$explorer = Get-Process -Name "explorer" -ErrorAction SilentlyContinue

if ($consoleActiveUser -and $explorer -and (-not $logonUi)) {{
    Write-Output "ALREADY_UNLOCKED:$consoleActiveUser"
    exit 0
}}

if ($discSessionId -ge 0) {{
    tscon.exe $discSessionId /dest:console >$null 2>&1
    Start-Sleep -Milliseconds 400
    $logonUi2 = Get-Process -Name "LogonUI" -ErrorAction SilentlyContinue
    if (-not $logonUi2) {{
        Write-Output "TSCON_UNLOCKED:Session $discSessionId"
        exit 0
    }}
}}

# 2. Determine target domain\user and validate password via Win32 LogonUser BEFORE any console typing
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class LabAuthCheck {{
    [DllImport("advapi32.dll", SetLastError=true, CharSet=CharSet.Unicode)]
    public static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword,
        int dwLogonType, int dwLogonProvider, out IntPtr phToken);
    [DllImport("kernel32.dll")] public static extern bool CloseHandle(IntPtr hObject);
    public static bool Verify(string domain, string user, string pass) {{
        IntPtr tok = IntPtr.Zero;
        bool ok = LogonUser(user, domain, pass, 2, 0, out tok);
        if (tok != IntPtr.Zero) CloseHandle(tok);
        return ok;
    }}
}}
"@ -Language CSharp

$wlPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
$luPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication\LogonUI"
$wl = Get-ItemProperty -Path $wlPath -ErrorAction SilentlyContinue
$lu = Get-ItemProperty -Path $luPath -ErrorAction SilentlyContinue

$candUser = '{req_u}'
$candDom  = '{req_d}'
$candPass = '{req_p}'

if ($candUser -match '^([^\\]+)\\(.+)$') {{
    if (-not $candDom) {{ $candDom = $matches[1] }}
    $candUser = $matches[2]
}}

if (-not $candUser) {{
    if ($wl -and $wl.DefaultUserName) {{
        $candUser = [string]$wl.DefaultUserName
        if (-not $candDom -and $wl.DefaultDomainName) {{ $candDom = [string]$wl.DefaultDomainName }}
    }} elseif ($lu -and $lu.LastLoggedOnUser) {{
        $llu = [string]$lu.LastLoggedOnUser
        if ($llu -match '^([^\\]+)\\(.+)$') {{
            $candDom = $matches[1]; $candUser = $matches[2]
        }} else {{
            $candUser = $llu
        }}
    }}
}}
if (-not $candUser) {{
    foreach ($localCand in @('sp-installer', 'sp-install', 'sp_install', 'Administrator')) {{
        $uObj = Get-WmiObject Win32_UserAccount -Filter "LocalAccount=True AND Name='$localCand'" -ErrorAction SilentlyContinue
        if ($uObj) {{ $candUser = $localCand; $candDom = $env:COMPUTERNAME; break }}
    }}
}}
if (-not $candDom) {{
    $cs = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue
    $candDom = if ($cs -and $cs.PartOfDomain -and $cs.Domain -match '^([^.]+)') {{ $matches[1] }} else {{ $env:COMPUTERNAME }}
}}
if ($wl -and $wl.DefaultPassword -and (-not '{_ps_single_quote(password)}')) {{
    $candPass = [string]$wl.DefaultPassword
}}

if (-not $candUser) {{
    Write-Output "ERR:Could not determine target username for console login."
    exit 1
}}

$valid = [LabAuthCheck]::Verify($candDom, $candUser, $candPass)
if (-not $valid -and $candDom -ne ".") {{
    if ([LabAuthCheck]::Verify(".", $candUser, $candPass)) {{
        $candDom = $env:COMPUTERNAME
        $valid = $true
    }}
}}
if (-not $valid) {{
    Write-Output "ERR:Credential validation failed for $candDom\$candUser (refusing to type wrong password on LogonUI)."
    exit 2
}}

New-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System" -Name "DisableCAD" -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $wlPath -Name "DefaultDomainName" -Value $candDom -PropertyType String -Force | Out-Null
New-ItemProperty -Path $wlPath -Name "DefaultUserName" -Value $candUser -PropertyType String -Force | Out-Null
if ({persist_flag}) {{
    New-ItemProperty -Path $wlPath -Name "AutoAdminLogon" -Value "1" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "ForceAutoLogon" -Value "1" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "DefaultPassword" -Value $candPass -PropertyType String -Force | Out-Null
    Remove-ItemProperty -Path $wlPath -Name "AutoLogonCount" -Force -ErrorAction SilentlyContinue
}}
$sameTile = "Empty"
$lastTileUser = ""
if ($lu -and $lu.LastLoggedOnUser) {{
    $llu2 = [string]$lu.LastLoggedOnUser
    $lastTileUser = $llu2
    if ($llu2 -ieq "$candDom\$candUser" -or $llu2 -ieq ".\$candUser" -or $llu2 -ieq $candUser) {{
        $sameTile = "True"
    }} else {{
        $sameTile = "False"
    }}
}}
$passB64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($candPass))
Write-Output "READY:$candDom\$candUser|SAME_TILE=$sameTile|LAST_TILE=$lastTileUser|PASS_B64=$passB64"
"""
    code, out, err = ga_exec(vm_name, ps_prep, timeout=20)
    line = (out or "").strip().splitlines()[-1] if (out or "").strip() else ""
    if line.startswith("ALREADY_UNLOCKED:") or line.startswith("TSCON_UNLOCKED:"):
        return True, f"[{vm_name}] Interactive desktop active ({line})."
    if not line.startswith("READY:"):
        return False, f"[{vm_name}] {line or err.strip() or f'Login prep failed (exit {code})'}"

    meta = line[len("READY:"):]
    acct, _, rest = meta.partition("|")
    kv = dict(part.split("=", 1) for part in rest.split("|") if "=" in part)
    same_tile = kv.get("SAME_TILE", "Empty")
    last_tile = kv.get("LAST_TILE", "")
    resolved_pass = base64.b64decode(kv.get("PASS_B64", "")).decode("utf-8")

    if same_tile == "False":
        hint = " (AutoAdminLogon persisted; reboot the VM to sign in as that user)" if persist else " (re-run with --persist and reboot, or pass matching --user)"
        return False, (
            f"[{vm_name}] LogonUI last tile is '{last_tile}', which does not match target '{acct}'. "
            f"Refusing to type password into a different user tile{hint}."
        )

    # Dismiss CAD / Windows 8.1/10/11/Server lock curtain, clear password field, inject validated password + Enter
    send_console_keys(vm_name, [[KEY_LEFTCTRL, KEY_LEFTALT, KEY_DELETE]], hold_ms=60, delay_s=0.65)
    send_console_keys(vm_name, [[KEY_LEFTCTRL, 30], [KEY_BACKSPACE]], hold_ms=35, delay_s=0.06)
    if resolved_pass:
        send_console_text(vm_name, resolved_pass)
    send_console_keys(vm_name, [[KEY_ENTER]], hold_ms=45, delay_s=0.1)

    deadline = time.time() + 14.0
    while time.time() < deadline:
        users = ga_get_users(vm_name)
        if users:
            return True, f"[{vm_name}] Signed in to interactive desktop as {acct}."
        time.sleep(0.25)

    return False, f"[{vm_name}] Sent credentials for {acct}, but desktop session did not appear within 14s (check './lab screenshot --vm {vm_name}')."


def start_gui_daemon(vm_name: str, hint_user: str = "") -> str:
    """Deploys and starts the persistent STA LabGuiDaemon in the active interactive desktop session."""
    hint_u = _ps_single_quote(hint_user)
    acl_snippet = _ps_harden_admin_dir_snippet("$daemonDir")
    ps_boot = rf"""
$ErrorActionPreference = "Continue"
$daemonDir = "{DAEMON_DIR_GUEST}"
$daemonScript = "{DAEMON_SCRIPT_GUEST}"
{acl_snippet}

# Detect active interactive desktop owner (works across Domain & Standalone/Workgroup VMs, Win7 - WS2025)
$targetUser = ""
$expProcs = @(Get-WmiObject Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue)
foreach ($ep in $expProcs) {{
    $own = $ep.GetOwner()
    if ($own -and $own.User) {{
        $targetUser = if ($own.Domain) {{ "$($own.Domain)\$($own.User)" }} else {{ $own.User }}
        break
    }}
}}
if (-not $targetUser) {{
    $cs = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue
    if ($cs -and $cs.UserName) {{ $targetUser = [string]$cs.UserName }}
}}
if (-not $targetUser) {{
    $targetUser = '{hint_u}'
}}
if (-not $targetUser) {{
    Write-Output "NO_DESKTOP_SESSION"
    exit 3
}}

# Terminate any stale LabGuiDaemon process before starting fresh
Get-WmiObject Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | ForEach-Object {{
    if ($_.CommandLine -and ($_.CommandLine -like "*SpInstallerLabDaemon\daemon.ps1*" -or $_.CommandLine -like "*LabGuiDaemon\daemon.ps1*")) {{
        Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue
    }}
}}

$psExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$psArgs = "-Sta -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$daemonScript`""

try {{
    # Primary: Task Scheduler 2.0 COM API (works on Win7 - WS2025 without ScheduledTasks module)
    $sched = New-Object -ComObject "Schedule.Service"
    $sched.Connect()
    $folder = $sched.GetFolder("\")
    $taskDef = $sched.NewTask(0)
    $taskDef.Settings.Enabled = $true
    $taskDef.Settings.AllowDemandStart = $true
    $taskDef.Settings.DisallowStartIfOnBatteries = $false
    $taskDef.Settings.StopIfGoingOnBatteries = $false
    $taskDef.Settings.ExecutionTimeLimit = "PT0S"
    $taskDef.Settings.MultipleInstances = 2
    $taskDef.Principal.UserId = $targetUser
    $taskDef.Principal.LogonType = 3
    $taskDef.Principal.RunLevel = 1
    $act = $taskDef.Actions.Create(0)
    $act.Path = $psExe
    $act.Arguments = $psArgs
    $act.WorkingDirectory = $daemonDir
    $reg = $folder.RegisterTaskDefinition("LabBridge-GuiDaemon", $taskDef, 6, $targetUser, $null, 3)
    $null = $reg.Run($null)
    Write-Output "STARTED:$targetUser"
}} catch {{
    # Fallback: schtasks.exe /IT (Interactive Only)
    $tr = "`"$psExe`" $psArgs"
    schtasks.exe /Create /TN "LabBridge-GuiDaemon" /TR $tr /SC ONCE /ST 00:00 /RL HIGHEST /IT /RU "$targetUser" /F >$null 2>&1
    if ($LASTEXITCODE -eq 0) {{
        schtasks.exe /Run /TN "LabBridge-GuiDaemon" >$null 2>&1
        Write-Output "STARTED:$targetUser"
    }} else {{
        Write-Output "ERR:$($_.Exception.Message)"
        exit 1
    }}
}}
"""
    # Ensure hardened daemon directory exists before writing daemon.ps1 via fast QGA file write
    ga_exec(vm_name, f'$daemonDir = "{DAEMON_DIR_GUEST}"\n' + _ps_harden_admin_dir_snippet("$daemonDir"), timeout=15)
    ga_write_file(vm_name, DAEMON_SCRIPT_GUEST, GUI_DAEMON_PS1.encode("utf-8"))

    _, out, err = ga_exec(vm_name, ps_boot, timeout=15)
    status_line = (out or "").strip().splitlines()[-1] if (out or "").strip() else ""
    if status_line == "NO_DESKTOP_SESSION":
        raise RuntimeError(
            f"VM '{vm_name}' has no logged-in desktop session (likely sitting on the Windows login screen). "
            f"Run './lab login --vm \"{vm_name}\"' or pass --auto-login."
        )
    if not status_line.startswith("STARTED:"):
        raise RuntimeError(f"Failed to start LabGuiDaemon on '{vm_name}': {status_line or err.strip()}")
    return status_line[len("STARTED:"):]


def gui_daemon_rpc(vm_name: str, payload: dict, timeout: float = 30.0, auto_login: bool = False) -> dict:
    if vm_state(vm_name) != "running":
        raise RuntimeError(f"VM '{vm_name}' is not running.")
    if not ga_ping(vm_name):
        raise RuntimeError(f"QEMU Guest Agent is not responding on VM '{vm_name}'.")

    users = ga_get_users(vm_name)
    if not users:
        if auto_login:
            ok, msg = perform_login(vm_name)
            if not ok:
                raise RuntimeError(msg)
            users = ga_get_users(vm_name)
        else:
            raise RuntimeError(
                f"VM '{vm_name}' is at the Windows login screen (no active user session). "
                f"Run './lab login --vm \"{vm_name}\"' or pass --auto-login."
            )

    hint_user = f"{users[0].get('domain', '')}\\{users[0].get('user', '')}".strip("\\") if users else ""

    req_id = f"{int(time.time() * 1000)}_{os.getpid()}"
    req_obj = dict(payload)
    req_obj["id"] = req_id
    req_bytes = (json.dumps(req_obj, ensure_ascii=False) + FRAME_MARKER).encode("utf-8")
    req_path = rf"{DAEMON_DIR_GUEST}\req_{req_id}.txt"
    res_path = rf"{DAEMON_DIR_GUEST}\res_{req_id}.txt"

    daemon_started = False
    try:
        ga_write_file(vm_name, req_path, req_bytes)
    except Exception:
        start_gui_daemon(vm_name, hint_user=hint_user)
        daemon_started = True
        ga_write_file(vm_name, req_path, req_bytes)

    start_t = time.time()
    deadline = start_t + timeout
    checked_pickup = daemon_started

    while time.time() < deadline:
        raw_res = ga_read_file(vm_name, res_path)
        if raw_res is not None:
            txt = raw_res.decode("utf-8-sig", errors="replace")
            if txt.endswith(FRAME_MARKER):
                body = txt[:-len(FRAME_MARKER)]
                return json.loads(body)

        elapsed = time.time() - start_t
        if (not checked_pickup) and elapsed >= 0.35:
            checked_pickup = True
            still_unclaimed = ga_read_file(vm_name, req_path)
            if still_unclaimed is not None:
                start_gui_daemon(vm_name, hint_user=hint_user)
                # Re-ensure request file is present in case startup cleaned anything
                if ga_read_file(vm_name, req_path) is None and ga_read_file(vm_name, res_path) is None:
                    ga_write_file(vm_name, req_path, req_bytes)

        time.sleep(0.02 if elapsed < 0.5 else 0.06)

    raise TimeoutError(f"Timeout ({timeout}s) waiting for LabGuiDaemon response on '{vm_name}'.")


def cmd_status(args):
    show_all = getattr(args, "all", False)
    rows = []
    seen = set()

    for role, cfg in VMS.items():
        seen.add(cfg["name"])
        rows.append((role, cfg["name"], cfg.get("ip", "")))

    extra_vms = list_all_vms(only_running=not show_all)
    for name in extra_vms:
        if name not in seen:
            seen.add(name)
            rows.append(("-", name, ""))

    print(f"{'Role':<5} | {'VM Name':<26} | {'State':<10} | {'IP':<15} | {'Snapshot':<15} | {'WinRM':<5} | {'QGA':<3} | {'Desktop Session'}")
    print("-" * 120)
    for role, name, static_ip in rows:
        st = vm_state(name)
        if st == "not defined" and role in ("dc", "sql", "sp") and len(rows) > 3:
            continue
        snap = current_snap(name) if st not in ("unknown", "not defined") else "-"
        qga_ok = (st == "running") and ga_ping(name)
        live_ips = ga_get_ips(name) if qga_ok else []
        ip = live_ips[0] if live_ips else (static_ip or "-")
        wrm = "OK" if (st == "running" and ip != "-" and tcp_open(ip, 5985, timeout=0.15)) else "-"
        qga = "OK" if qga_ok else "-"
        sess = format_users_summary(name, qga_ok)
        print(f"{role:<5} | {name:<26} | {st:<10} | {ip:<15} | {snap:<15} | {wrm:<5} | {qga:<3} | {sess}")

    if vm_state(VMS["sql"]["name"]) == "running" and ga_ping(VMS["sql"]["name"]):
        _, out, _ = run_ps("sql", """
        $sc = Test-ComputerSecureChannel -ErrorAction SilentlyContinue
        $svcs = (Get-Service MSSQLSERVER,SQLSERVERAGENT,SQLBrowser -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name)=$($_.Status)" }) -join ', '
        Write-Output "$($env:COMPUTERNAME) -> AD Trust: $sc | Services: $svcs"
        """)
        print("\n" + out.strip())

    if vm_state(VMS["sp"]["name"]) == "running" and ga_ping(VMS["sp"]["name"]):
        smb_unc = rf"\\{SMB_HOST}\{SMB_SHARE}" if (SMB_HOST and SMB_SHARE) else ""
        mount_snippet = _ps_smb_mount_snippet(smb_unc) if smb_unc else ""
        smb_check_ps = (
            f"$z = Test-Path -LiteralPath '{_ps_single_quote(smb_unc)}\\install-sp.ps1'"
            if smb_unc
            else "$z = 'N/A (no SMB config)'"
        )
        _, out, _ = run_ps("sp", rf"""
        {mount_snippet}
        $sc = Test-ComputerSecureChannel -ErrorAction SilentlyContinue
        $exp = Get-WmiObject Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue | ForEach-Object {{ $o = $_.GetOwner(); "$($o.Domain)\$($o.User) (Session $($_.SessionId))" }}
        {smb_check_ps}
        $loc = (Test-Path 'C:\sp-installer\install-sp.ps1') -or (Test-Path 'C:\ProgramData\sp-install\install-sp.ps1')
        $cs = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue
        $ramGb = if ($cs) {{ [math]::Round($cs.TotalPhysicalMemory / 1GB, 1) }} else {{ 0 }}
        $cpus = if ($cs) {{ $cs.NumberOfLogicalProcessors }} else {{ 0 }}
        Write-Output "$($env:COMPUTERNAME) -> Resources: ${{cpus}} vCPU / ${{ramGb}} GB RAM | AD Trust: $sc | Desktop GUI: $exp | SMB Share: $z | Local Copy: $loc"
        """, prefer_ga=True)
        print("\n" + out.strip())


def ensure_ready(include_sql=False):
    print("Synchronizing guest clocks and verifying Active Directory secure channels...")
    host_epoch = int(time.time())
    # Compatible with .NET 2.0-4.8 (DateTimeOffset.FromUnixTimeSeconds requires .NET 4.6+)
    sync_time_ps = f"""
    $targetUtc = ([DateTime]'1970-01-01T00:00:00Z').AddSeconds({host_epoch})
    Set-Date -Date $targetUtc.ToLocalTime() | Out-Null
    w32tm /resync /force >$null 2>&1
    """
    if vm_state(VMS["dc"]["name"]) == "running" and ga_ping(VMS["dc"]["name"]):
        ga_exec(VMS["dc"]["name"], sync_time_ps)

    admin_u = _ps_single_quote(ADMIN_USER)
    admin_p = _ps_single_quote(ADMIN_PASS)
    has_admin_creds = bool(ADMIN_USER and ADMIN_PASS)
    ad_repair_ps = (
        f"""
        if (-not (Test-ComputerSecureChannel -ErrorAction SilentlyContinue)) {{
            $sec = ConvertTo-SecureString '{admin_p}' -AsPlainText -Force
            $cred = New-Object System.Management.Automation.PSCredential('{admin_u}', $sec)
            Test-ComputerSecureChannel -Repair -Credential $cred | Out-Null
        }}
        """
        if has_admin_creds
        else ""
    )

    if include_sql and vm_state(VMS["sql"]["name"]) == "running":
        eng_cfg = (
            f"sc.exe config MSSQLSERVER obj= '{_ps_single_quote(SQL_ENGINE_ACCOUNT)}' start= auto | Out-Null"
            if SQL_ENGINE_ACCOUNT
            else ""
        )
        agt_cfg = (
            f"sc.exe config SQLSERVERAGENT obj= '{_ps_single_quote(SQL_AGENT_ACCOUNT)}' start= auto | Out-Null"
            if SQL_AGENT_ACCOUNT
            else ""
        )
        run_ps("sql", sync_time_ps + f"""
        {ad_repair_ps}
        $svcSql = Get-Service MSSQLSERVER -ErrorAction SilentlyContinue
        if ($svcSql -and $svcSql.Status -ne 'Running') {{
            {eng_cfg}
            Start-Service MSSQLSERVER
        }}
        $svcAgt = Get-Service SQLSERVERAGENT -ErrorAction SilentlyContinue
        if ($svcAgt -and $svcAgt.Status -ne 'Running') {{
            {agt_cfg}
            Start-Service SQLSERVERAGENT
        }}
        $svcBr = Get-Service SQLBrowser -ErrorAction SilentlyContinue
        if ($svcBr -and $svcBr.Status -ne 'Running') {{
            Start-Service SQLBrowser
        }}
        """, prefer_ga=True)

    if vm_state(VMS["sp"]["name"]) == "running":
        smb_unc = rf"\\{SMB_HOST}\{SMB_SHARE}" if (SMB_HOST and SMB_SHARE) else ""
        mount_snippet = _ps_smb_mount_snippet(smb_unc) if smb_unc else ""
        sp_ad_repair = (
            f"""
            $cs = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue
            if ($cs -and $cs.PartOfDomain -and (-not (Test-ComputerSecureChannel -ErrorAction SilentlyContinue))) {{
                $sec = ConvertTo-SecureString '{admin_p}' -AsPlainText -Force
                $cred = New-Object System.Management.Automation.PSCredential('{admin_u}', $sec)
                Test-ComputerSecureChannel -Repair -Credential $cred | Out-Null
            }}
            """
            if has_admin_creds
            else ""
        )
        run_ps("sp", sync_time_ps + mount_snippet + sp_ad_repair, prefer_ga=True)


def cmd_start(args):
    custom_vm = getattr(args, "vm", None)
    auto_login = getattr(args, "auto_login", False)
    if custom_vm and custom_vm not in VMS:
        if vm_state(custom_vm) != "running":
            print(f"Starting / resuming {custom_vm}...")
            virsh("start", "--", custom_vm, timeout=90)
        args.target = custom_vm
        args.timeout = 120
        cmd_wait_ready(args)
        return

    with_sql = getattr(args, "with_sql", False)
    roles = ["dc", "sql", "sp"] if with_sql else ["dc", "sp"]
    for role in roles:
        cfg = VMS[role]
        if vm_state(cfg["name"]) != "running":
            print(f"Starting / resuming {cfg['name']}...")
            virsh("start", "--", cfg["name"], timeout=90)
            if role == "dc":
                for _ in range(40):
                    if ga_ping(cfg["name"]) or tcp_open(cfg["ip"], 5985, timeout=0.4):
                        break
                    time.sleep(0.5)

    for role in roles:
        cfg = VMS[role]
        print(f"Waiting for {cfg['name']} to become ready...")
        for _ in range(90):
            if ga_ping(cfg["name"]):
                break
            time.sleep(0.5)

    ensure_ready(include_sql=with_sql)
    if auto_login and vm_state(VMS["sp"]["name"]) == "running" and not ga_get_users(VMS["sp"]["name"]):
        ok, msg = perform_login(VMS["sp"]["name"])
        print(msg)
    cmd_status(args)


def cmd_wait_ready(args):
    cfg = resolve_vm(getattr(args, "vm", None) or getattr(args, "target", None) or "sp")
    vm_name = cfg["name"]
    timeout = float(getattr(args, "timeout", 180))
    auto_login = getattr(args, "auto_login", False)
    user = getattr(args, "user", "")
    password = getattr(args, "password", "")
    deadline = time.time() + timeout
    login_attempted = False

    print(f"Waiting up to {int(timeout)}s for '{vm_name}' desktop readiness...")
    while time.time() < deadline:
        st = vm_state(vm_name)
        if st == "running" and ga_ping(vm_name):
            users = ga_get_users(vm_name)
            if users:
                u = users[0]
                acct = f"{u.get('domain', '')}\\{u.get('user', '')}".strip("\\")
                print(f"[OK] '{vm_name}' is ready with active desktop session ({acct}).")
                return
            if auto_login and not login_attempted:
                login_attempted = True
                print(f"Detected Windows login screen on '{vm_name}' — signing in automatically...")
                ok, msg = perform_login(vm_name, user=user, password=password)
                print(msg)
                if ok:
                    return
        time.sleep(0.5)

    sess = format_users_summary(vm_name, ga_ping(vm_name))
    print(f"[TIMEOUT] '{vm_name}' did not reach an interactive desktop within {int(timeout)}s (session={sess}).", file=sys.stderr)
    sys.exit(1)


def cmd_login(args):
    cfg = resolve_vm(getattr(args, "vm", None) or getattr(args, "target", None) or "sp")
    ok, msg = perform_login(
        cfg["name"],
        user=args.user or "",
        password=args.password or "",
        domain=args.domain or "",
        persist=args.persist,
    )
    print(msg)
    if not ok:
        sys.exit(1)


def cmd_autologon(args):
    cfg = resolve_vm(getattr(args, "vm", None) or getattr(args, "target", None) or "sp")
    vm_name = cfg["name"]
    if args.status:
        _, out, _ = ga_exec(vm_name, r"""
        $wl = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon" -ErrorAction SilentlyContinue
        $hasPwd = [bool]($wl -and $wl.DefaultPassword)
        Write-Output ("AutoAdminLogon={0} | ForceAutoLogon={1} | Account={2}\{3} | PasswordSet={4}" -f $wl.AutoAdminLogon, $wl.ForceAutoLogon, $wl.DefaultDomainName, $wl.DefaultUserName, $hasPwd)
        """)
        print(f"[{vm_name}] {out.strip()}")
        return

    if args.disable:
        _, out, _ = ga_exec(vm_name, r"""
        $wlPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
        New-ItemProperty -Path $wlPath -Name "AutoAdminLogon" -Value "0" -PropertyType String -Force | Out-Null
        Remove-ItemProperty -Path $wlPath -Name "DefaultPassword" -Force -ErrorAction SilentlyContinue
        Write-Output "Disabled Winlogon AutoAdminLogon and cleared DefaultPassword."
        """)
        print(f"[{vm_name}] {out.strip()}")
        return

    users = ga_get_users(vm_name)
    def_dom = args.domain or (users[0].get("domain", "") if users else "")
    def_usr = args.user or (users[0].get("user", "") if users else "")
    pwd = args.password if args.password is not None else GUI_PASS

    if "\\" in def_usr and not args.domain:
        def_dom, def_usr = def_usr.split("\\", 1)

    ps_set = rf"""
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class LabAlVerify {{
    [DllImport("advapi32.dll", SetLastError=true, CharSet=CharSet.Unicode)]
    public static extern bool LogonUser(string u, string d, string p, int t, int prov, out IntPtr tok);
    [DllImport("kernel32.dll")] public static extern bool CloseHandle(IntPtr h);
    public static bool Check(string d, string u, string p) {{
        IntPtr tok = IntPtr.Zero;
        bool ok = LogonUser(u, d, p, 2, 0, out tok);
        if (tok != IntPtr.Zero) CloseHandle(tok);
        return ok;
    }}
}}
"@ -Language CSharp
    $u = '{_ps_single_quote(def_usr)}'
    $d = '{_ps_single_quote(def_dom)}'
    $p = '{_ps_single_quote(pwd)}'
    if (-not $u) {{ Write-Output "ERR:Specify --user (no active user session detected)."; exit 1 }}
    if (-not $d) {{ $d = $env:COMPUTERNAME }}
    if (-not [LabAlVerify]::Check($d, $u, $p)) {{
        Write-Output "ERR:Password verification failed for $d\$u — Winlogon was NOT modified."
        exit 2
    }}
    $wlPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
    New-ItemProperty -Path $wlPath -Name "AutoAdminLogon" -Value "1" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "ForceAutoLogon" -Value "1" -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "DefaultDomainName" -Value $d -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "DefaultUserName" -Value $u -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $wlPath -Name "DefaultPassword" -Value $p -PropertyType String -Force | Out-Null
    New-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System" -Name "DisableCAD" -Value 1 -PropertyType DWord -Force | Out-Null
    Remove-ItemProperty -Path $wlPath -Name "AutoLogonCount" -Force -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path $wlPath -Name "AutoLogonSID" -Force -ErrorAction SilentlyContinue
    Write-Output "Configured verified Winlogon AutoAdminLogon for $d\$u."
    """
    code, out, err = ga_exec(vm_name, ps_set, timeout=15)
    print(f"[{vm_name}] {(out or err).strip()}")
    if code != 0:
        sys.exit(code)


def cmd_suspend(_args):
    for role in ["sp", "sql", "dc"]:
        cfg = VMS[role]
        if vm_state(cfg["name"]) == "running":
            print(f"Saving RAM state to disk (managedsave): {cfg['name']}...")
            virsh("managedsave", "--", cfg["name"], timeout=180)
            print(f"  [OK] {cfg['name']} suspended and stopped.")


def cmd_stop(_args):
    for role in ["sp", "sql", "dc"]:
        cfg = VMS[role]
        if vm_state(cfg["name"]) == "running":
            print(f"Shutting down {cfg['name']}...")
            virsh("shutdown", "--", cfg["name"], check=False, timeout=30)
    for role in ["sp", "sql", "dc"]:
        cfg = VMS[role]
        for _ in range(30):
            if vm_state(cfg["name"]) == "shut off":
                print(f"  [OK] {cfg['name']} powered off.")
                break
            time.sleep(2)


def cmd_reset(args):
    target = args.target
    roles = ["sp"] if target == "sp" else (["sql"] if target == "sql" else ["dc", "sql", "sp"])
    for r in roles:
        cfg = VMS[r]
        print(f"Reverting snapshot '{cfg['base_snap']}' on VM '{cfg['name']}'...")
        virsh("snapshot-revert", "--force", "--", cfg["name"], cfg["base_snap"], timeout=180)

    args.with_sql = (target in ("sql", "all")) or (vm_state(VMS["sql"]["name"]) == "running")
    cmd_start(args)

    if args.with_sql and vm_state(VMS["sql"]["name"]) == "running":
        print(f"Cleaning up residual SharePoint databases and logins on {VMS['sql']['name']}...")
        login_cleanup_lines = []
        for login_name in RESET_DROP_LOGINS:
            sq = _ps_single_quote(login_name)
            br = _sql_bracket_escape(login_name)
            login_cleanup_lines.append(
                f"IF EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'{sq}') DROP LOGIN [{br}];"
            )
        for login_name in RESET_DEMOTE_SYSADMIN:
            sq = _ps_single_quote(login_name)
            br = _sql_bracket_escape(login_name)
            login_cleanup_lines.append(
                f"IF ISNULL(IS_SRVROLEMEMBER('sysadmin', N'{sq}'), 0) = 1 ALTER SERVER ROLE [sysadmin] DROP MEMBER [{br}];"
            )
        login_sql_block = "\n".join(login_cleanup_lines)
        tsql_body = (
            "USE [master];\n"
            "DECLARE @db NVARCHAR(255);\n"
            "DECLARE cur CURSOR FOR SELECT name FROM sys.databases WHERE database_id > 4;\n"
            "OPEN cur;\n"
            "FETCH NEXT FROM cur INTO @db;\n"
            "WHILE @@FETCH_STATUS = 0\n"
            "BEGIN\n"
            "    DECLARE @safeDb NVARCHAR(512) = REPLACE(@db, N']', N']]');\n"
            "    EXEC(N'ALTER DATABASE [' + @safeDb + N'] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [' + @safeDb + N'];');\n"
            "    FETCH NEXT FROM cur INTO @db;\n"
            "END\n"
            "CLOSE cur;\n"
            "DEALLOCATE cur;\n"
            + login_sql_block
            + "\n"
        )
        tsql_b64 = base64.b64encode(tsql_body.encode("utf-8")).decode("ascii")
        run_ps("sql", rf"""
        $sqlPath = Join-Path $env:SystemRoot "Temp\clean_sp_dbs_$PID.sql"
        try {{
            $bytes = [Convert]::FromBase64String('{tsql_b64}')
            [System.IO.File]::WriteAllBytes($sqlPath, $bytes)
            sqlcmd -S localhost -E -i $sqlPath
        }} finally {{
            Remove-Item -LiteralPath $sqlPath -Force -ErrorAction SilentlyContinue
        }}
        """)


def cmd_exec(args):
    code, out, err = run_ps(args.role, args.command, prefer_ga=args.ga, timeout=240)
    if out:
        print(out, end="")
    if err and "#< CLIXML" not in err:
        print(err, file=sys.stderr, end="")
    sys.exit(code)


def sync_sp_local(target="sp", with_dl=False, clean=False):
    if not SMB_HOST or not SMB_SHARE:
        raise RuntimeError(
            "SMB host/share is not configured. Copy lab.local.example.json to lab.local.json "
            "or set SP_LAB_SMB_HOST and SP_LAB_SMB_SHARE."
        )
    smb_unc = rf"\\{SMB_HOST}\{SMB_SHARE}"
    mount_snippet = _ps_smb_mount_snippet(smb_unc)
    ps_sync = rf"""
    $ErrorActionPreference = 'Stop'
    {mount_snippet}
    $src = '{_ps_single_quote(smb_unc)}'
    $dst = 'C:\sp-installer'
    if (-not (Test-Path -LiteralPath $src)) {{
        throw "SMB source share '$src' is not reachable."
    }}
    if (${'true' if clean else 'false'} -and (Test-Path -LiteralPath $dst)) {{
        Remove-Item -LiteralPath $dst -Recurse -Force -ErrorAction SilentlyContinue
    }}
    New-Item -ItemType Directory -Path "$dst\config","$dst\scripts","$dst\logs","$dst\DL" -Force | Out-Null
    & robocopy.exe $src $dst install-sp.ps1 install-sp.cmd clean-local.ps1 /XO /FFT /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
    if ($LASTEXITCODE -ge 8) {{ throw "robocopy root failed with exit code $LASTEXITCODE" }}
    & robocopy.exe "$src\config" "$dst\config" /E /XO /FFT /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
    if ($LASTEXITCODE -ge 8) {{ throw "robocopy config failed with exit code $LASTEXITCODE" }}
    & robocopy.exe "$src\scripts" "$dst\scripts" *.ps1 *.json *.xml *.cmd *.bat *.sql /E /XO /FFT /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
    if ($LASTEXITCODE -ge 8) {{ throw "robocopy scripts failed with exit code $LASTEXITCODE" }}
    if (${'true' if with_dl else 'false'}) {{
        Write-Output "Synchronizing DL/ binaries to C:\sp-installer\DL (robocopy)..."
        & robocopy.exe "$src\DL" "$dst\DL" /E /XO /FFT /NFL /NDL /NJH /NJS /NP /R:1 /W:1 | Out-Null
        if ($LASTEXITCODE -ge 8) {{ throw "robocopy DL failed with exit code $LASTEXITCODE" }}
    }}
    if (-not (Test-Path -LiteralPath "C:\Users\Public\Desktop\Install SharePoint.lnk")) {{
        Remove-Item -LiteralPath "C:\Users\Public\Desktop\Install SharePoint 2013.lnk" -Force -ErrorAction SilentlyContinue
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut("C:\Users\Public\Desktop\Install SharePoint.lnk")
        $lnk.TargetPath = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
        $lnk.Arguments = "-NoExit -ExecutionPolicy Bypass -File `"C:\sp-installer\install-sp.ps1`""
        $lnk.WorkingDirectory = "C:\sp-installer"
        $lnk.IconLocation = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe,0"
        $lnk.Description = "SharePoint Unified Installer"
        $lnk.Save()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($lnk)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh)
    }}
    $dlCount = @(Get-ChildItem -Path "$dst\DL" -Recurse -ErrorAction SilentlyContinue | Where-Object {{ -not $_.PSIsContainer }}).Count
    Write-Output "Synchronized project to C:\sp-installer (files in DL: $dlCount)."
    """
    code, out, err = run_ps(target, ps_sync, prefer_ga=True)
    if out:
        print(out.strip())
    if err and "#< CLIXML" not in err:
        print(err, file=sys.stderr)
    if code != 0:
        raise RuntimeError(f"Project sync to '{target}' failed with exit code {code}")


def cmd_sync(args):
    try:
        sync_sp_local(target=args.vm or "sp", with_dl=args.with_dl, clean=args.clean)
    except Exception as exc:
        print(f"Sync Error: {exc}", file=sys.stderr)
        sys.exit(1)


def cmd_gui(args):
    target = args.vm or "sp"
    cfg = resolve_vm(target)
    vm_name = cfg["name"]

    # Preserve auto-sync default on classic 'sp' VM when SMB is configured and --no-sync is not passed
    should_sync = args.sync or args.with_dl or (bool(SMB_HOST) and target == "sp" and vm_name == VMS["sp"]["name"] and not args.no_sync)
    if should_sync and not args.no_sync:
        sync_sp_local(target=target, with_dl=args.with_dl, clean=False)

    if not args.legacy:
        try:
            rpc_cmd = "eval" if args.wait else "spawn"
            res = gui_daemon_rpc(
                vm_name,
                {"cmd": rpc_cmd, "command": args.command},
                timeout=125.0 if args.wait else 15.0,
                auto_login=args.auto_login,
            )
            if res.get("output"):
                print(res["output"].strip())
            if not res.get("ok", True):
                print(f"Error: {res.get('error', 'unknown GUI error')}", file=sys.stderr)
                sys.exit(1)
            return
        except Exception as exc:
            if args.auto_login or "login screen" in str(exc):
                print(str(exc), file=sys.stderr)
                sys.exit(1)

    # Fallback via Task Scheduler 2.0 COM API (Win7 - WS2025 compatible, hardened dir, Base64-safe payload)
    ps_cmd_b64 = base64.b64encode(args.command.encode("utf-8")).decode("ascii")
    acl_snippet = _ps_harden_admin_dir_snippet("$daemonDir")
    wrapper = rf"""
    $daemonDir = "{DAEMON_DIR_GUEST}"
    {acl_snippet}
    $outFile = Join-Path $daemonDir "gui_exec_out.txt"
    $scriptFile = Join-Path $daemonDir "gui_exec_run.ps1"
    Remove-Item -LiteralPath $outFile,$scriptFile -Force -ErrorAction SilentlyContinue
    $workDir = if (Test-Path "C:\sp-installer") {{ "C:\sp-installer" }} elseif (Test-Path "C:\ProgramData\sp-install") {{ "C:\ProgramData\sp-install" }} else {{ "C:\" }}
    $userCode = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{ps_cmd_b64}'))
    $safeWorkDir = $workDir.Replace("'", "''")
    $safeOutFile = $outFile.Replace("'", "''")
    $code = "Set-Location -LiteralPath '$safeWorkDir'`r`n& {{`r`n" + $userCode + "`r`n}} 2>&1 | Tee-Object -FilePath '$safeOutFile'`r`n"
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllBytes($scriptFile, $utf8NoBom.GetBytes($code))
    $targetUser = ""
    $exp = @(Get-WmiObject Win32_Process -Filter "Name='explorer.exe'" -ErrorAction SilentlyContinue)
    if ($exp.Count -gt 0) {{
        $o = $exp[0].GetOwner()
        if ($o -and $o.User) {{ $targetUser = "$($o.Domain)\$($o.User)" }}
    }}
    if (-not $targetUser) {{ $targetUser = '{_ps_single_quote(GUI_USER)}' }}
    if (-not $targetUser) {{ Write-Output "ERR:No active desktop user and SP_LAB_GUI_USER is unset."; exit 3 }}
    $sched = New-Object -ComObject "Schedule.Service"
    $sched.Connect()
    $folder = $sched.GetFolder("\")
    $td = $sched.NewTask(0)
    $td.Settings.Enabled = $true
    $td.Settings.AllowDemandStart = $true
    $td.Settings.DisallowStartIfOnBatteries = $false
    $td.Settings.StopIfGoingOnBatteries = $false
    $td.Settings.ExecutionTimeLimit = "PT0S"
    $td.Principal.UserId = $targetUser
    $td.Principal.LogonType = 3
    $td.Principal.RunLevel = 1
    $act = $td.Actions.Create(0)
    $act.Path = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $act.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$scriptFile`""
    $reg = $folder.RegisterTaskDefinition("LabBridge-GuiExec", $td, 6, $targetUser, $null, 3)
    $run = $reg.Run($null)
    """
    if args.wait:
        wrapper += r"""
        for ($i=0; $i -lt 240; $i++) {
            $st = $folder.GetTask("LabBridge-GuiExec").State
            if ($st -ne 4) { break }
            Start-Sleep -Milliseconds 500
        }
        if (Test-Path -LiteralPath $outFile) { Get-Content -LiteralPath $outFile }
        """
    else:
        wrapper += '\nWrite-Output "Started task in active interactive GUI session ($targetUser)."\n'

    code, out, err = run_ps(target, wrapper, prefer_ga=True)
    print(out.strip())
    if err and "#< CLIXML" not in err:
        print(err, file=sys.stderr)
    if code != 0:
        sys.exit(code)


def cmd_ui(args):
    cfg = resolve_vm(args.vm or "sp")
    vm_name = cfg["name"]
    actions = list(args.actions) if args.actions else ["inspect"]
    try:
        res = gui_daemon_rpc(
            vm_name,
            {
                "cmd": "batch",
                "window": args.window or "",
                "actions": actions,
            },
            timeout=args.timeout,
            auto_login=args.auto_login,
        )
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(1)

    if res.get("output"):
        print(res["output"])
    if not res.get("ok", True):
        print(f"UI Action Error: {res.get('error', 'unknown error')}", file=sys.stderr)
        sys.exit(1)


def cmd_inspect_gui(args):
    target = getattr(args, "vm", None) or getattr(args, "target", None) or "sp"
    cfg = resolve_vm(target)
    vm_name = cfg["name"]
    try:
        res = gui_daemon_rpc(
            vm_name,
            {"cmd": "inspect", "window": getattr(args, "window", "") or ""},
            timeout=35.0,
            auto_login=getattr(args, "auto_login", False),
        )
        if res.get("output"):
            print(res["output"])
        if not res.get("ok", True):
            print(f"Inspect Error: {res.get('error')}", file=sys.stderr)
            sys.exit(1)
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(1)


def cmd_screenshot(args):
    from PIL import Image

    target = args.vm or args.role
    cfg = resolve_vm(target)
    vm_name = cfg["name"]
    if args.output:
        out_path = os.path.abspath(args.output)
    else:
        with tempfile.NamedTemporaryFile(prefix="lab_screen_", suffix=".png", delete=False) as tf:
            out_path = tf.name

    dom = _get_dom(vm_name)
    conn = _get_libvirt_conn()
    if dom is not None and conn is not None:
        st = None
        try:
            st = conn.newStream(0)
            dom.screenshot(st, 0, 0)
            chunks = []
            st.recvAll(lambda _s, buf, op: op.append(buf), chunks)
            st.finish()
            st = None
            with Image.open(io.BytesIO(b"".join(chunks))) as im:
                im.save(out_path)
                size = im.size
            print(f"Screenshot saved: {out_path} ({size[0]}x{size[1]})")
            return
        except Exception:
            if st is not None:
                try:
                    st.abort()
                except Exception:
                    pass

    fd, ppm_path = tempfile.mkstemp(prefix="lab_screen_", suffix=".ppm")
    os.close(fd)
    try:
        virsh("screenshot", "--", vm_name, ppm_path, check=True, timeout=30)
        with Image.open(ppm_path) as im:
            im.save(out_path)
            size = im.size
        print(f"Screenshot saved: {out_path} ({size[0]}x{size[1]})")
    finally:
        if os.path.exists(ppm_path):
            os.remove(ppm_path)


def cmd_logs(args):
    target = getattr(args, "vm", None) or "sp"
    cfg = resolve_vm(target)
    logs_dir = PROJECT_ROOT / "logs"
    print("=== Host project logs (logs/) ===")
    if logs_dir.is_dir():
        files = sorted(p for p in logs_dir.iterdir() if p.is_file())
        for p in files[-10:]:
            print(f"  {p.name:<55} ({p.stat().st_size} B)")
    if vm_state(cfg["name"]) == "running":
        print(f"\n=== Guest logs in C:\\sp-installer\\logs, C:\\ProgramData\\sp-install\\logs and %TEMP% on {cfg['name']} ===")
        _, out, _ = run_ps(target, r"""
        Get-ChildItem -Path "C:\sp-installer\logs","C:\ProgramData\sp-install\logs","C:\Users\*\AppData\Local\Temp","C:\Windows\Temp" -Include "*.log","*.txt","*SharePoint*","*Prerequisite*","*psconfig*" -ErrorAction SilentlyContinue |
          Where-Object { -not $_.PSIsContainer } |
          Sort-Object LastWriteTime -Descending | Select-Object -First 15 FullName,Length,LastWriteTime | Format-Table -AutoSize | Out-String -Width 200
        """, prefer_ga=True)
        print(out.strip())


def cmd_watch(args):
    watch_script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "lab-watch.py")
    target = args.vm or args.target or args.role
    vm_name = resolve_vm(target)["name"]
    subprocess.Popen(
        [sys.executable, watch_script, vm_name, str(args.fps)],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        close_fds=True,
        start_new_session=True,
    )
    print(f"Launched live preview window for '{vm_name}' ({args.fps} FPS).")


def main():
    parser = argparse.ArgumentParser(description="KVM <-> Windows Lab bridge for sp-installer")
    sub = parser.add_subparsers(dest="subcmd", required=True)

    p_status = sub.add_parser("status", help="Show VM, AD/SQL, QGA, and interactive desktop / login-screen status")
    p_status.add_argument("--all", action="store_true", help="List all defined KVM VMs (not only running ones)")

    p_start = sub.add_parser("start", help="Start lab VMs (DC + SP by default; or --vm <name>)")
    p_start.add_argument("--with-sql", action="store_true", help="Also start the configured SQL VM")
    p_start.add_argument("--vm", help="Start a specific KVM VM by name")
    p_start.add_argument("--auto-login", action="store_true", help="Automatically sign in if sitting on login screen")

    p_wait = sub.add_parser("wait-ready", help="Wait across boot/reboots until interactive desktop is ready")
    p_wait.add_argument("target", nargs="?", default=None, help="Target role or VM name (default: sp)")
    p_wait.add_argument("--vm", help="Target VM name or role")
    p_wait.add_argument("--timeout", type=float, default=180.0, help="Max seconds to wait (default: 180)")
    p_wait.add_argument("--auto-login", action="store_true", help="Automatically sign in if Windows stops on login screen")
    p_wait.add_argument("--user", default="", help="Username for auto-login override")
    p_wait.add_argument("--password", default="", help="Password for auto-login override")

    p_login = sub.add_parser("login", help="Unlock or sign through Windows login screen (tscon / validated sendKey)")
    p_login.add_argument("target", nargs="?", default=None, help="Target role or VM name (default: sp)")
    p_login.add_argument("--vm", help="Target VM name or role")
    p_login.add_argument("--user", default="", help="Username (auto-detected from Winlogon/local accounts if omitted)")
    p_login.add_argument("--domain", default="", help="Domain or computer name")
    p_login.add_argument("--password", default="", help="Password (defaults to Winlogon DefaultPassword or SP_LAB_GUI_PASS)")
    p_login.add_argument("--persist", action="store_true", help="Also persist verified Winlogon AutoAdminLogon for reboots")

    p_al = sub.add_parser("autologon", help="Configure, check, or disable Windows Winlogon AutoAdminLogon")
    p_al.add_argument("target", nargs="?", default=None, help="Target role or VM name (default: sp)")
    p_al.add_argument("--vm", help="Target VM name or role")
    p_al.add_argument("--user", default="", help="Username (defaults to currently logged-in user)")
    p_al.add_argument("--domain", default="", help="Domain or computer name")
    p_al.add_argument("--password", default=None, help="Password to validate and save")
    p_al.add_argument("--status", action="store_true", help="Show current Winlogon AutoAdminLogon settings")
    p_al.add_argument("--disable", action="store_true", help="Disable AutoAdminLogon and clear DefaultPassword")

    sub.add_parser("suspend", help="Save VM RAM state to disk (managedsave)")
    sub.add_parser("stop", help="Gracefully shut down classic lab VMs")

    p_reset = sub.add_parser("reset", help="Revert VM(s) to clean base snapshot")
    p_reset.add_argument("target", nargs="?", default="sp", choices=["sp", "sql", "all"])

    p_sync = sub.add_parser("sync", help="Fast incremental sync of project files to C:\\sp-installer on VM")
    p_sync.add_argument("--vm", default="sp", help="Target VM name or role (default: sp)")
    p_sync.add_argument("--with-dl", action="store_true", help="Also sync downloaded binaries from DL/")
    p_sync.add_argument("--clean", action="store_true", help="Remove C:\\sp-installer before copying")

    p_exec = sub.add_parser("exec", help="Execute a PowerShell command on any VM (dc, sql, sp, or VM name)")
    p_exec.add_argument("role", help="Target role (dc|sql|sp) or any libvirt VM name")
    p_exec.add_argument("command", help="PowerShell command string")
    p_exec.add_argument("--ga", action="store_true", help="Force QEMU Guest Agent instead of WinRM")

    p_gui = sub.add_parser("gui", help="Run/launch PowerShell in the active interactive desktop session")
    p_gui.add_argument("command", help="PowerShell command or script path")
    p_gui.add_argument("--vm", default=None, help="Target VM name or role (default: sp)")
    p_gui.add_argument("--wait", action="store_true", help="Evaluate synchronously in warm session and print output")
    p_gui.add_argument("--no-sync", action="store_true", help="Skip automatic project file sync before execution")
    p_gui.add_argument("--sync", action="store_true", help="Force incremental project sync before execution")
    p_gui.add_argument("--with-dl", action="store_true", help="Also sync DL/ directory before execution")
    p_gui.add_argument("--auto-login", action="store_true", help="Sign in automatically if VM is on login screen")
    p_gui.add_argument("--legacy", action="store_true", help="Use one-off Scheduled Task instead of persistent daemon")

    p_ui = sub.add_parser("ui", help="Execute fast (~30 ms) batched GUI actions via persistent in-session UIA daemon")
    p_ui.add_argument("actions", nargs="*", help="Actions: inspect, wait:<sel>, click:<sel|@x,y>, check:<sel>, set:<sel>=<txt>, select:<sel>=<item>, keys:<k>, sleep:<ms>")
    p_ui.add_argument("--vm", default=None, help="Target VM name or role (default: sp)")
    p_ui.add_argument("--window", default="", help="Restrict control lookup to matching window title/AutomationId")
    p_ui.add_argument("--timeout", type=float, default=45.0, help="RPC timeout in seconds (default: 45)")
    p_ui.add_argument("--auto-login", action="store_true", help="Sign in automatically if VM is on login screen")

    p_shot = sub.add_parser("screenshot", help="Capture VM display to a PNG file (~25 ms in-RAM stream)")
    p_shot.add_argument("output", nargs="?", default=None, help="Output PNG file path (default: secure temporary file)")
    p_shot.add_argument("--role", default="sp", help="Target role or VM name")
    p_shot.add_argument("--vm", default=None, help="Target VM name or role")

    p_watch = sub.add_parser("watch", help="Open scalable live preview window (Picture-in-Picture)")
    p_watch.add_argument("target", nargs="?", default=None, help="Optional VM name or role")
    p_watch.add_argument("--role", default="sp", help="Target role or VM name")
    p_watch.add_argument("--vm", default=None, help="Target VM name or role")
    p_watch.add_argument("--fps", type=int, default=5, help="Frames per second (1-10, default: 5)")

    p_insp = sub.add_parser("inspect-gui", help="Fast (~30 ms) dump of open GUI windows, modal dialogs & controls")
    p_insp.add_argument("target", nargs="?", default=None, help="Optional VM name or role (default: sp)")
    p_insp.add_argument("--vm", default=None, help="Target VM name or role")
    p_insp.add_argument("--window", default="", help="Optional window title / AutomationId filter")
    p_insp.add_argument("--auto-login", action="store_true", help="Sign in automatically if VM is on login screen")

    p_logs = sub.add_parser("logs", help="Show latest installer logs from host and guest")
    p_logs.add_argument("--vm", default="sp", help="Target VM name or role (default: sp)")

    args = parser.parse_args()
    dispatch = {
        "status": cmd_status,
        "start": cmd_start,
        "wait-ready": cmd_wait_ready,
        "login": cmd_login,
        "autologon": cmd_autologon,
        "suspend": cmd_suspend,
        "stop": cmd_stop,
        "reset": cmd_reset,
        "sync": cmd_sync,
        "exec": cmd_exec,
        "gui": cmd_gui,
        "ui": cmd_ui,
        "screenshot": cmd_screenshot,
        "watch": cmd_watch,
        "inspect-gui": cmd_inspect_gui,
        "logs": cmd_logs,
    }
    dispatch[args.subcmd](args)


if __name__ == "__main__":
    main()
