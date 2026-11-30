using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Threading;

[assembly: AssemblyTitle("SP2013.ReOpenFileShim")]
[assembly: AssemblyDescription("Zero-DLL-modification Win32 ReOpenFile compatibility shim for SharePoint 2013 on Windows Build 17763+ (WS 2019/2022/2025, Win 10/11).")]
[assembly: AssemblyCompany("sp-installer")]
[assembly: AssemblyProduct("SharePoint 2013 ReOpenFile Compatibility Shim")]
[assembly: AssemblyVersion("1.0.1.0")]
[assembly: AssemblyFileVersion("1.0.1.0")]
[assembly: ComVisible(false)]

namespace SP2013.ReOpenFileShim
{
    /// <summary>
    /// Installs a minimal, process-local IAT pointer redirect on kernel32.dll!ReOpenFile
    /// to clear the invalid SECURITY_SQOS_PRESENT (0x00100000) flag rejected by Windows Build 17763+.
    ///
    /// Security &amp; integrity properties:
    ///   - Zero bytes modified in Microsoft.SharePoint.dll (on disk or in memory).
    ///   - Zero StrongName\Verification bypasses required.
    ///   - Zero code bytes modified in kernel32.dll or kernelbase.dll (data-only IAT slot update).
    ///   - Zero RWX memory allocations or raw shellcode (uses standard CLR Marshal.GetFunctionPointerForDelegate).
    ///   - Installed exclusively from the immortal Default AppDomain so child AppDomain recycles in IIS are 100% safe.
    /// </summary>
    public static class ReOpenFileShimInstaller
    {
        private const uint SECURITY_SQOS_PRESENT = 0x00100000u;
        private const uint PAGE_READWRITE = 0x04u;
        private const int MIN_AFFECTED_BUILD = 17763;

        [UnmanagedFunctionPointer(CallingConvention.Winapi, SetLastError = true)]
        private delegate IntPtr ReOpenFileDelegate(
            IntPtr hOriginalFile,
            uint dwDesiredAccess,
            uint dwShareMode,
            uint dwFlagsAndAttributes);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi)]
        private static extern IntPtr GetProcAddress(IntPtr hModule, string lpProcName);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool VirtualProtect(
            IntPtr lpAddress,
            UIntPtr dwSize,
            uint flNewProtect,
            out uint lpflOldProtect);

        [DllImport("kernel32.dll")]
        private static extern void SetLastError(uint dwErrCode);

        [DllImport("kernelbase.dll", EntryPoint = "ReOpenFile", SetLastError = true)]
        private static extern IntPtr KernelBaseReOpenFile(
            IntPtr hOriginalFile,
            uint dwDesiredAccess,
            uint dwShareMode,
            uint dwFlagsAndAttributes);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct RTL_OSVERSIONINFOW
        {
            public uint dwOSVersionInfoSize;
            public uint dwMajorVersion;
            public uint dwMinorVersion;
            public uint dwBuildNumber;
            public uint dwPlatformId;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)]
            public string szCSDVersion;
        }

        [DllImport("ntdll.dll")]
        private static extern int RtlGetVersion(ref RTL_OSVERSIONINFOW versionInformation);

        private static int GetTrueOsBuildNumber()
        {
            try
            {
                RTL_OSVERSIONINFOW info = new RTL_OSVERSIONINFOW();
                info.dwOSVersionInfoSize = (uint)Marshal.SizeOf(typeof(RTL_OSVERSIONINFOW));
                if (RtlGetVersion(ref info) == 0 && info.dwBuildNumber > 0)
                {
                    return (int)info.dwBuildNumber;
                }
            }
            catch
            {
            }
            return Environment.OSVersion.Version.Build;
        }

        private static int _installAttempted = 0;
        private static volatile bool _installed = false;
        private static volatile string _lastStatus = "NotAttempted";
        private static ReOpenFileDelegate _pinnedDelegate;
        private static GCHandle _delegatePin;

        public static bool IsInstalled
        {
            get { return _installed; }
        }

        public static string LastStatus
        {
            get { return _lastStatus; }
        }

        [SecuritySafeCritical]
        public static bool EnsureInstalled()
        {
            if (_installed) return true;
            if (Interlocked.Exchange(ref _installAttempted, 1) != 0)
            {
                return _installed;
            }

            try
            {
                if (!Environment.Is64BitProcess) { _lastStatus = "Skipped:Not64Bit"; return false; }
                // Unmanifested SP2013 hosts (psconfig.exe, OWSTIMER.EXE, STSADM.EXE) get version-lied to 6.2.9200 by
                // Environment.OSVersion; query ntdll!RtlGetVersion for the true kernel build number.
                if (GetTrueOsBuildNumber() < MIN_AFFECTED_BUILD) { _lastStatus = "Skipped:BuildBelow17763"; return false; }
                if (!AppDomain.CurrentDomain.IsDefaultAppDomain()) { _lastStatus = "Skipped:NonDefaultAppDomain"; return false; }

                IntPtr hKernel32 = GetModuleHandle("kernel32.dll");
                IntPtr hKernelBase = GetModuleHandle("kernelbase.dll");
                if (hKernel32 == IntPtr.Zero || hKernelBase == IntPtr.Zero) { _lastStatus = "Error:ModuleHandleNull"; return false; }

                IntPtr pK32ReOpen = GetProcAddress(hKernel32, "ReOpenFile");
                IntPtr pKbReOpen = GetProcAddress(hKernelBase, "ReOpenFile");
                if (pK32ReOpen == IntPtr.Zero || pKbReOpen == IntPtr.Zero) { _lastStatus = "Error:ProcAddressNull"; return false; }

                // kernel32.dll!ReOpenFile on Windows x64 is a 6- or 7-byte IAT jump stub:
                //   48 FF 25 <rel32>   (jmp qword ptr [rip + rel32])
                //   or FF 25 <rel32>   (jmp qword ptr [rip + rel32])
                byte[] stub = new byte[7];
                Marshal.Copy(pK32ReOpen, stub, 0, stub.Length);

                IntPtr iatSlot = IntPtr.Zero;
                if (stub[0] == 0x48 && stub[1] == 0xFF && stub[2] == 0x25)
                {
                    int disp = BitConverter.ToInt32(stub, 3);
                    iatSlot = new IntPtr(pK32ReOpen.ToInt64() + 7L + (long)disp);
                }
                else if (stub[0] == 0xFF && stub[1] == 0x25)
                {
                    int disp = BitConverter.ToInt32(stub, 2);
                    iatSlot = new IntPtr(pK32ReOpen.ToInt64() + 6L + (long)disp);
                }

                if (iatSlot == IntPtr.Zero) { _lastStatus = "Error:UnexpectedStubBytes"; return false; }

                // Verify the IAT data slot currently points to kernelbase!ReOpenFile before updating
                IntPtr currentTarget = Marshal.ReadIntPtr(iatSlot);
                if (currentTarget != pKbReOpen) { _lastStatus = "Skipped:IatTargetMismatch"; return false; }

                _pinnedDelegate = new ReOpenFileDelegate(ReOpenFileFilter);
                _delegatePin = GCHandle.Alloc(_pinnedDelegate);
                IntPtr shimPtr = Marshal.GetFunctionPointerForDelegate(_pinnedDelegate);

                uint oldProt;
                if (!VirtualProtect(iatSlot, (UIntPtr)IntPtr.Size, PAGE_READWRITE, out oldProt))
                {
                    _lastStatus = "Error:VirtualProtectFailed";
                    return false;
                }

                try
                {
                    Marshal.WriteIntPtr(iatSlot, shimPtr);
                    _installed = true;
                    _lastStatus = "Installed";
                }
                finally
                {
                    uint ignored;
                    VirtualProtect(iatSlot, (UIntPtr)IntPtr.Size, oldProt, out ignored);
                }

                return _installed;
            }
            catch (Exception ex)
            {
                _lastStatus = "Exception:" + ex.GetType().Name;
                return false;
            }
        }

        [SecuritySafeCritical]
        private static IntPtr ReOpenFileFilter(
            IntPtr hOriginalFile,
            uint dwDesiredAccess,
            uint dwShareMode,
            uint dwFlagsAndAttributes)
        {
            uint cleanFlags = dwFlagsAndAttributes & (~SECURITY_SQOS_PRESENT);
            IntPtr result = KernelBaseReOpenFile(hOriginalFile, dwDesiredAccess, dwShareMode, cleanFlags);
            if (result == new IntPtr(-1) || result == IntPtr.Zero)
            {
                int lastErr = Marshal.GetLastWin32Error();
                SetLastError((uint)lastErr);
            }
            return result;
        }
    }

    /// <summary>
    /// Standard AppDomainManager for psconfig.exe, psconfigui.exe, stsadm.exe,
    /// powershell.exe, and IIS w3wp.exe (via aspnet.config).
    /// </summary>
    public class ReOpenFileAppDomainManager : AppDomainManager
    {
        public ReOpenFileAppDomainManager()
        {
            ReOpenFileShimInstaller.EnsureInstalled();
        }

        public override void InitializeNewDomain(AppDomainSetup appDomainInfo)
        {
            ReOpenFileShimInstaller.EnsureInstalled();
            base.InitializeNewDomain(appDomainInfo);
        }
    }

    /// <summary>
    /// SharePoint Timer Service (OWSTIMER.EXE) AppDomainManager wrapper that preserves
    /// Microsoft.SharePoint.SPAppDomainManager's SPHostSecurityManager while installing
    /// the kernel32!ReOpenFile IAT filter.
    /// </summary>
    public sealed class OwsTimerReOpenFileAppDomainManager : AppDomainManager
    {
        private AppDomainManager _innerSpManager;
        private bool _innerAttempted;

        public OwsTimerReOpenFileAppDomainManager()
        {
            ReOpenFileShimInstaller.EnsureInstalled();
        }

        public override void InitializeNewDomain(AppDomainSetup appDomainInfo)
        {
            ReOpenFileShimInstaller.EnsureInstalled();
            AppDomainManager inner = GetInnerSharePointManager();
            if (inner != null)
            {
                inner.InitializeNewDomain(appDomainInfo);
            }
            else
            {
                base.InitializeNewDomain(appDomainInfo);
            }
        }

        public override HostSecurityManager HostSecurityManager
        {
            get
            {
                AppDomainManager inner = GetInnerSharePointManager();
                if (inner != null)
                {
                    return inner.HostSecurityManager;
                }
                return base.HostSecurityManager;
            }
        }

        private AppDomainManager GetInnerSharePointManager()
        {
            if (!_innerAttempted)
            {
                _innerAttempted = true;
                try
                {
                    Type spAdmType = Type.GetType(
                        "Microsoft.SharePoint.SPAppDomainManager, Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c",
                        false);
                    if (spAdmType != null)
                    {
                        _innerSpManager = Activator.CreateInstance(spAdmType, true) as AppDomainManager;
                    }
                }
                catch
                {
                    _innerSpManager = null;
                }
            }
            return _innerSpManager;
        }
    }
}
