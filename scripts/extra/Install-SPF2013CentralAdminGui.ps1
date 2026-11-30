<#
.SYNOPSIS
    Builds, deploys, inspects, or uninstalls the SharePoint Foundation 2013 Central Administration GUI Farm Solution (WSP).

.DESCRIPTION
    Compiles and packages the clean, non-invasive SharePoint 2013 Farm Solution (SPF2013.CentralAdminGui.wsp)
    directly from source on the SharePoint server using the local .NET Framework 4.x csc.exe compiler,
    local SharePoint 15 GAC assemblies, and Windows makecab.exe (zero Microsoft DLL patching and zero
    redistributed Microsoft binaries).

    When installed on SharePoint Foundation 2013 Central Administration, the solution unlocks GUI management for:
      - Search Service Application creation (with Proxy and native single-server 6-component default topology)
      - Usage and Health Data Collection creation via GUI
      - Subscription Settings Service Application & Proxy creation via GUI
      - Foundation Service Applications Hub (status overview, local service instance controls, Search links)
      - Service Applications Ribbon dropdown ("New (Foundation)") on /_admin/ServiceApplications.aspx
      - Monitor Apps (/_layouts/15/MonitoredApps.aspx) via built-in MonitoredApps feature + Ribbon.MonApps UI tab
      - Optional hiding of broken OsrvLinks entries (cloudconfiguration.aspx / yammerconfiguration.aspx)

.PARAMETER Action
    Operation to perform: Install (default), Uninstall, BuildOnly, or Status.

.PARAMETER EnableMonitoredApps
    When $true (default), activates the built-in SPF 2013 MonitoredApps Site Feature and the
    SPF2013CAMonitoredAppsUI Web Feature on Central Administration so /_layouts/15/MonitoredApps.aspx
    renders with its native Ribbon.

.PARAMETER HideBrokenO365Links
    When specified, activates the optional SPF2013CAHideBrokenO365Links Web Feature on Central Administration
    to hide the OsrvLinks Cloud Storage and Yammer links that throw NullReferenceException on SPF 2013.

.PARAMETER OutputWspPath
    Optional output path for the built SPF2013.CentralAdminGui.wsp package.

.PARAMETER Force
    Allows reinstalling/upgrading an already deployed WSP or bypassing the SPF 2013 SKU guard.

.EXAMPLE
    .\scripts\extra\Install-SPF2013CentralAdminGui.ps1 -Action Install -HideBrokenO365Links

.EXAMPLE
    .\scripts\extra\Install-SPF2013CentralAdminGui.ps1 -Action Status

.EXAMPLE
    .\scripts\extra\Install-SPF2013CentralAdminGui.ps1 -Action Uninstall

.NOTES
    File Name: Install-SPF2013CentralAdminGui.ps1
    Requires:  Windows PowerShell 3.0+ (Administrator), SharePoint 2013 (Hive 15), .NET Framework 4.x
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [ValidateSet("Install", "Uninstall", "BuildOnly", "Status")]
    [string]$Action = "Install",

    [bool]$EnableMonitoredApps = $true,

    [switch]$HideBrokenO365Links,

    [string]$OutputWspPath = "",

    [switch]$Force
)

$ErrorActionPreference = "Stop"

$script:SolutionName = "SPF2013.CentralAdminGui.wsp"
$script:FeatGuiLinksName = "SPF2013CAGuiLinks"
$script:FeatMonAppsUiName = "SPF2013CAMonitoredAppsUI"
$script:FeatHideO365Name = "SPF2013CAHideBrokenO365Links"
$script:BuiltInMonAppsSiteFeatId = "345ff4f9-f706-41e1-92bc-3f0ec2d9f6ea"
$script:AcidWss = "9ff54ebc-8c12-47d7-854f-3865d4be8118"
$script:AcidSpsStd = "3fdfbcc8-b3e4-4482-91fa-122c6432805c"
$script:AcidSpsEnt = "d5595f62-449b-4061-b0b2-0cbada410bb6"

function Get-SPF2013CaGuiSourceRoot {
    $here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
    $srcRoot = Join-Path $here "spf2013-ca-gui"
    if (-not (Test-Path -LiteralPath $srcRoot)) {
        throw "WSP source directory not found: $srcRoot"
    }
    return $srcRoot
}

function Find-SPF2013CaGuiRefDll {
    param([Parameter(Mandatory = $true)][string]$FileName)

    $searchRoots = @(
        "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI",
        "C:\Windows\Microsoft.NET\assembly\GAC_MSIL"
    )
    foreach ($root in $searchRoots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $direct = Join-Path $root $FileName
        if (Test-Path -LiteralPath $direct) { return $direct }
        $hit = Get-ChildItem -Path $root -Filter $FileName -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    throw "Required SharePoint 15 reference assembly not found: $FileName"
}

function Build-SPF2013CaGuiWspPackage {
    param(
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)][string]$DestinationWspPath
    )

    $cscExe = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    if (-not (Test-Path -LiteralPath $cscExe)) {
        throw ".NET Framework 4.x C# compiler not found: $cscExe"
    }
    $makecabExe = Join-Path $env:WINDIR "System32\makecab.exe"
    if (-not (Test-Path -LiteralPath $makecabExe)) {
        throw "Windows makecab.exe not found: $makecabExe"
    }

    $spDll = Find-SPF2013CaGuiRefDll -FileName "Microsoft.SharePoint.dll"
    $osrvDll = Find-SPF2013CaGuiRefDll -FileName "Microsoft.Office.Server.dll"
    $srchDll = Find-SPF2013CaGuiRefDll -FileName "Microsoft.Office.Server.Search.dll"

    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("spf2013_cagui_build_" + [guid]::NewGuid().ToString("N"))
    $stageDir = Join-Path $workDir "stage"
    New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

    try {
        # 1. Generate 1024-bit RSA strong-name key pair (.snk) for GAC deployment
        $snkPath = Join-Path $workDir "SPF2013.CentralAdminGui.snk"
        $csp = New-Object System.Security.Cryptography.CspParameters
        $csp.KeyNumber = 2 # AT_SIGNATURE
        $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider(1024, $csp)
        try {
            $rsa.PersistKeyInCsp = $false
            [System.IO.File]::WriteAllBytes($snkPath, $rsa.ExportCspBlob($true))
        } finally {
            $rsa.Clear()
        }

        # 2. Compile C# codebehind + provisioner assembly against local SharePoint 15 GAC DLLs
        $dllOut = Join-Path $stageDir "SPF2013.CentralAdminGui.dll"
        $csFiles = @(Get-ChildItem -Path (Join-Path $SourceRoot "src") -Filter "*.cs" -File | Sort-Object Name | Select-Object -ExpandProperty FullName)
        if ($csFiles.Count -eq 0) {
            throw "No C# source files found under $(Join-Path $SourceRoot 'src')"
        }

        Write-Host "[BUILD] Compiling SPF2013.CentralAdminGui.dll ($($csFiles.Count) C# files)..." -ForegroundColor Cyan
        $provider = New-Object Microsoft.CSharp.CSharpCodeProvider
        try {
            $cp = New-Object System.CodeDom.Compiler.CompilerParameters
            $cp.GenerateExecutable = $false
            $cp.GenerateInMemory = $false
            $cp.IncludeDebugInformation = $false
            $cp.OutputAssembly = $dllOut
            $cp.CompilerOptions = "/optimize+ /keyfile:`"$snkPath`""
            $cp.ReferencedAssemblies.AddRange([string[]]@(
                "System.dll",
                "System.Core.dll",
                "System.Data.dll",
                "System.Web.dll",
                "System.Xml.dll",
                $spDll,
                $osrvDll,
                $srchDll
            ))
            $compRes = $provider.CompileAssemblyFromFile($cp, [string[]]$csFiles)
            if ($compRes.Errors.HasErrors -or (-not (Test-Path -LiteralPath $dllOut))) {
                $errLines = @($compRes.Errors | Where-Object { -not $_.IsWarning } | ForEach-Object { $_.ToString() })
                throw ("C# compilation failed:`n" + ($errLines -join "`n"))
            }
        } finally {
            $provider.Dispose()
        }

        $asmFullName = [System.Reflection.AssemblyName]::GetAssemblyName($dllOut).FullName
        Write-Host "[BUILD] Compiled strong-named assembly: $asmFullName" -ForegroundColor Green

        # 3. Stage manifest, Features, and stamped ASPX pages
        Copy-Item -LiteralPath (Join-Path $SourceRoot "manifest.xml") -Destination (Join-Path $stageDir "manifest.xml") -Force

        $stageAdminDir = Join-Path $stageDir "ADMIN\SPF2013CA"
        New-Item -ItemType Directory -Path $stageAdminDir -Force | Out-Null
        $aspxFiles = @(Get-ChildItem -Path (Join-Path $SourceRoot "TEMPLATE\ADMIN\SPF2013CA") -Filter "*.aspx" -File | Sort-Object Name)
        foreach ($af in $aspxFiles) {
            $content = [System.IO.File]::ReadAllText($af.FullName, [System.Text.Encoding]::UTF8)
            $stamped = $content.Replace("__SPF2013CA_ASSEMBLY__", $asmFullName)
            [System.IO.File]::WriteAllText((Join-Path $stageAdminDir $af.Name), $stamped, (New-Object System.Text.UTF8Encoding($false)))
        }

        $featureDirs = @($script:FeatGuiLinksName, $script:FeatMonAppsUiName, $script:FeatHideO365Name)
        foreach ($fd in $featureDirs) {
            $srcFeatDir = Join-Path (Join-Path $SourceRoot "Features") $fd
            $dstFeatDir = Join-Path $stageDir $fd
            New-Item -ItemType Directory -Path $dstFeatDir -Force | Out-Null
            Copy-Item -Path (Join-Path $srcFeatDir "*") -Destination $dstFeatDir -Force
        }

        # 4. Generate makecab.exe DDF and package WSP
        $outDir = Split-Path -Parent $DestinationWspPath
        $outName = Split-Path -Leaf $DestinationWspPath
        if (-not (Test-Path -LiteralPath $outDir)) {
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
        }
        if (Test-Path -LiteralPath $DestinationWspPath) {
            Remove-Item -LiteralPath $DestinationWspPath -Force
        }

        $ddfLines = New-Object System.Collections.Generic.List[string]
        $ddfLines.Add(".OPTION EXPLICIT")
        $ddfLines.Add(".Set CabinetNameTemplate=$outName")
        $ddfLines.Add(".Set DiskDirectoryTemplate=$outDir")
        $ddfLines.Add(".Set CompressionType=MSZIP")
        $ddfLines.Add(".Set Cabinet=on")
        $ddfLines.Add(".Set Compress=on")
        $ddfLines.Add(".Set MaxDiskSize=0")
        $ddfLines.Add(".Set UniqueFiles=OFF")
        $ddfLines.Add("`"$(Join-Path $stageDir 'manifest.xml')`" `"manifest.xml`"")
        $ddfLines.Add("`"$dllOut`" `"SPF2013.CentralAdminGui.dll`"")

        $ddfLines.Add(".Set DestinationDir=ADMIN\SPF2013CA")
        foreach ($af in $aspxFiles) {
            $stagedAspx = Join-Path $stageAdminDir $af.Name
            $ddfLines.Add("`"$stagedAspx`" `"$($af.Name)`"")
        }

        foreach ($fd in $featureDirs) {
            $ddfLines.Add(".Set DestinationDir=$fd")
            foreach ($fItem in @(Get-ChildItem -Path (Join-Path $stageDir $fd) -File | Sort-Object Name)) {
                $ddfLines.Add("`"$($fItem.FullName)`" `"$($fItem.Name)`"")
            }
        }

        $ddfPath = Join-Path $workDir "package.ddf"
        [System.IO.File]::WriteAllLines($ddfPath, $ddfLines.ToArray(), [System.Text.Encoding]::ASCII)

        Write-Host "[BUILD] Packaging $DestinationWspPath via makecab.exe..." -ForegroundColor Cyan
        $cabOut = & $makecabExe /V1 /F $ddfPath 2>&1
        if ($LASTEXITCODE -ne 0 -or (-not (Test-Path -LiteralPath $DestinationWspPath))) {
            throw ("makecab.exe failed (exit $LASTEXITCODE):`n" + ($cabOut -join "`n"))
        }

        $wspInfo = Get-Item -LiteralPath $DestinationWspPath
        Write-Host "[OK] Built WSP package: $($wspInfo.FullName) ($($wspInfo.Length) bytes)" -ForegroundColor Green
        return [PSCustomObject]@{
            WspPath          = $wspInfo.FullName
            SizeBytes        = $wspInfo.Length
            AssemblyFullName = $asmFullName
        }
    } finally {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Wait-SPF2013CaGuiSolutionJob {
    param(
        [Parameter(Mandatory = $true)][string]$SolutionIdentity,
        [bool]$ExpectedDeployed = $true,
        [int]$TimeoutSeconds = 180
    )

    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
    while ([DateTime]::UtcNow -lt $deadline) {
        $sol = Get-SPSolution -Identity $SolutionIdentity -ErrorAction SilentlyContinue
        if (-not $sol) { return $null }
        if ((-not $sol.JobExists) -and ($sol.Deployed -eq $ExpectedDeployed)) {
            return $sol
        }
        Start-Sleep -Seconds 2
    }
    $finalSol = Get-SPSolution -Identity $SolutionIdentity -ErrorAction SilentlyContinue
    if ($finalSol -and $finalSol.LastOperationDetails) {
        throw "Timed out waiting for solution '$SolutionIdentity' (Deployed=$($finalSol.Deployed), JobExists=$($finalSol.JobExists)): $($finalSol.LastOperationDetails)"
    }
    throw "Timed out waiting for solution '$SolutionIdentity' deployment job to complete."
}

function Get-SPF2013CaGuiCentralAdminUrl {
    $ca = Get-SPWebApplication -IncludeCentralAdministration | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
    if (-not $ca) {
        throw "Central Administration Web Application was not found in this farm."
    }
    return $ca.Url.TrimEnd("/")
}

function Test-SPF2013CaGuiIsFoundationFarm {
    $farm = Get-SPFarm
    $products = @($farm.Products | ForEach-Object { ([string]$_).ToLowerInvariant() })
    $hasWss = $products -contains $script:AcidWss
    $hasServer = ($products -contains $script:AcidSpsStd) -or ($products -contains $script:AcidSpsEnt)
    return ($hasWss -and (-not $hasServer))
}

# ==============================================================================
# MAIN EXECUTION
# ==============================================================================
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    throw "Administrator privileges are required to run this script."
}

$srcRoot = Get-SPF2013CaGuiSourceRoot
$targetWsp = if (-not [string]::IsNullOrWhiteSpace($OutputWspPath)) {
    $OutputWspPath
} elseif ($Action -eq "BuildOnly") {
    Join-Path $srcRoot $script:SolutionName
} else {
    Join-Path ([System.IO.Path]::GetTempPath()) $script:SolutionName
}

if ($Action -eq "BuildOnly") {
    $buildRes = Build-SPF2013CaGuiWspPackage -SourceRoot $srcRoot -DestinationWspPath $targetWsp
    Write-Output $buildRes
    exit 0
}

if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue)) {
    Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
}

$farm = Get-SPFarm
$caUrl = Get-SPF2013CaGuiCentralAdminUrl
$isSpf = Test-SPF2013CaGuiIsFoundationFarm

if ($Action -eq "Status") {
    $sol = Get-SPSolution -Identity $script:SolutionName -ErrorAction SilentlyContinue
    $siteFeats = @(Get-SPFeature -Site $caUrl -ErrorAction SilentlyContinue | Select-Object -ExpandProperty DisplayName)
    $webFeats = @(Get-SPFeature -Web $caUrl -ErrorAction SilentlyContinue | Select-Object -ExpandProperty DisplayName)

    Write-Host "==========================================================" -ForegroundColor Cyan
    Write-Host " SPF 2013 CENTRAL ADMINISTRATION GUI EXTENSION - STATUS" -ForegroundColor Cyan
    Write-Host "==========================================================" -ForegroundColor Cyan
    Write-Host "Farm:                $($farm.Name) (Build $($farm.BuildVersion))"
    Write-Host "Detected Foundation: $isSpf"
    Write-Host "Central Admin URL:   $caUrl"
    Write-Host "WSP Solution:        $(if ($sol) { "Installed (Deployed=$($sol.Deployed), Result=$($sol.LastOperationResult))" } else { 'Not Installed' })"
    Write-Host "Features on CA Web:"
    Write-Host "  - $($script:FeatGuiLinksName): $(if ($webFeats -contains $script:FeatGuiLinksName) { 'Active' } else { 'Inactive' })"
    Write-Host "  - $($script:FeatMonAppsUiName): $(if ($webFeats -contains $script:FeatMonAppsUiName) { 'Active' } else { 'Inactive' })"
    Write-Host "  - $($script:FeatHideO365Name): $(if ($webFeats -contains $script:FeatHideO365Name) { 'Active' } else { 'Inactive' })"
    Write-Host "Built-in CA Site Feature:"
    Write-Host "  - MonitoredApps: $(if ($siteFeats -contains 'MonitoredApps') { 'Active' } else { 'Inactive' })"

    $ssa = Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue | Select-Object -First 1
    $usage = Get-SPUsageApplication -ErrorAction SilentlyContinue | Select-Object -First 1
    $sub = Get-SPServiceApplication -ErrorAction SilentlyContinue | Where-Object { $_.GetType().FullName -eq "Microsoft.SharePoint.SPSubscriptionSettingsServiceApplication" } | Select-Object -First 1
    Write-Host "Service Applications:"
    Write-Host "  - Search:                $(if ($ssa) { "$($ssa.DisplayName) ($($ssa.Status))" } else { 'Not Provisioned' })"
    Write-Host "  - Usage and Health:      $(if ($usage) { "$($usage.DisplayName) ($($usage.Status))" } else { 'Not Provisioned' })"
    Write-Host "  - Subscription Settings: $(if ($sub) { "$($sub.DisplayName) ($($sub.Status))" } else { 'Not Provisioned' })"
    exit 0
}

if ($Action -eq "Uninstall") {
    Write-Host "[UNINSTALL] Removing SPF 2013 Central Administration GUI Extension..." -ForegroundColor Cyan
    foreach ($fn in @($script:FeatHideO365Name, $script:FeatMonAppsUiName, $script:FeatGuiLinksName)) {
        $active = Get-SPFeature -Web $caUrl -Identity $fn -ErrorAction SilentlyContinue
        if ($active) {
            Disable-SPFeature -Identity $fn -Url $caUrl -Confirm:$false -ErrorAction Stop
            Write-Host "  [OK] Disabled feature '$fn' on $caUrl" -ForegroundColor Green
        }
    }

    $sol = Get-SPSolution -Identity $script:SolutionName -ErrorAction SilentlyContinue
    if ($sol) {
        if ($sol.Deployed) {
            Write-Host "  Retracting solution '$($script:SolutionName)'..." -ForegroundColor Gray
            Uninstall-SPSolution -Identity $script:SolutionName -Confirm:$false -ErrorAction Stop
            $null = Wait-SPF2013CaGuiSolutionJob -SolutionIdentity $script:SolutionName -ExpectedDeployed $false -TimeoutSeconds 180
            Write-Host "  [OK] Retracted solution '$($script:SolutionName)'" -ForegroundColor Green
        }
        Remove-SPSolution -Identity $script:SolutionName -Confirm:$false -ErrorAction Stop
        Write-Host "  [OK] Removed solution '$($script:SolutionName)' from farm store." -ForegroundColor Green
    } else {
        Write-Host "  [INFO] Solution '$($script:SolutionName)' is not installed." -ForegroundColor Yellow
    }
    exit 0
}

# Action == Install
if (-not $isSpf -and (-not $Force)) {
    throw "This farm is SharePoint Server 2013 (not SharePoint Foundation 2013). Native Central Administration GUI already exists. Pass -Force to override."
}

$existingSol = Get-SPSolution -Identity $script:SolutionName -ErrorAction SilentlyContinue
if ($existingSol -and (-not $Force)) {
    throw "Solution '$($script:SolutionName)' is already installed. Use -Force to cleanly rebuild and reinstall, or -Action Uninstall."
}

if ($existingSol -and $Force) {
    Write-Host "[INSTALL] -Force specified; removing previous '$($script:SolutionName)' deployment first..." -ForegroundColor Yellow
    foreach ($fn in @($script:FeatHideO365Name, $script:FeatMonAppsUiName, $script:FeatGuiLinksName)) {
        if (Get-SPFeature -Web $caUrl -Identity $fn -ErrorAction SilentlyContinue) {
            Disable-SPFeature -Identity $fn -Url $caUrl -Confirm:$false -ErrorAction SilentlyContinue
        }
    }
    if ($existingSol.Deployed) {
        Uninstall-SPSolution -Identity $script:SolutionName -Confirm:$false -ErrorAction Stop
        $null = Wait-SPF2013CaGuiSolutionJob -SolutionIdentity $script:SolutionName -ExpectedDeployed $false -TimeoutSeconds 180
    }
    Remove-SPSolution -Identity $script:SolutionName -Confirm:$false -ErrorAction Stop
}

$buildResult = Build-SPF2013CaGuiWspPackage -SourceRoot $srcRoot -DestinationWspPath $targetWsp

Write-Host "[INSTALL] Adding and deploying '$($script:SolutionName)' to farm (Hive 15)..." -ForegroundColor Cyan
$null = Add-SPSolution -LiteralPath $buildResult.WspPath -ErrorAction Stop
Install-SPSolution -Identity $script:SolutionName -GACDeployment -CompatibilityLevel 15 -Force -ErrorAction Stop
$deployedSol = Wait-SPF2013CaGuiSolutionJob -SolutionIdentity $script:SolutionName -ExpectedDeployed $true -TimeoutSeconds 180
Write-Host "[OK] Solution deployed: $($deployedSol.Name) (Result=$($deployedSol.LastOperationResult))" -ForegroundColor Green

# Ensure SPTimer/IIS recycle settled and activate CA Features
Start-Sleep -Seconds 3

if (-not (Get-SPFeature -Web $caUrl -Identity $script:FeatGuiLinksName -ErrorAction SilentlyContinue)) {
    Enable-SPFeature -Identity $script:FeatGuiLinksName -Url $caUrl -ErrorAction Stop
    Write-Host "[OK] Activated feature '$($script:FeatGuiLinksName)' on $caUrl" -ForegroundColor Green
}

if ($EnableMonitoredApps) {
    if (-not (Get-SPFeature -Site $caUrl -Identity $script:BuiltInMonAppsSiteFeatId -ErrorAction SilentlyContinue)) {
        Enable-SPFeature -Identity $script:BuiltInMonAppsSiteFeatId -Url $caUrl -ErrorAction Stop
        Write-Host "[OK] Activated built-in Site Feature 'MonitoredApps' ($($script:BuiltInMonAppsSiteFeatId)) on $caUrl" -ForegroundColor Green
    }
    if (-not (Get-SPFeature -Web $caUrl -Identity $script:FeatMonAppsUiName -ErrorAction SilentlyContinue)) {
        Enable-SPFeature -Identity $script:FeatMonAppsUiName -Url $caUrl -ErrorAction Stop
        Write-Host "[OK] Activated feature '$($script:FeatMonAppsUiName)' on $caUrl" -ForegroundColor Green
    }
}

if ($HideBrokenO365Links) {
    if (-not (Get-SPFeature -Web $caUrl -Identity $script:FeatHideO365Name -ErrorAction SilentlyContinue)) {
        Enable-SPFeature -Identity $script:FeatHideO365Name -Url $caUrl -ErrorAction Stop
        Write-Host "[OK] Activated feature '$($script:FeatHideO365Name)' on $caUrl" -ForegroundColor Green
    }
}

Write-Host ""
Write-Host "==========================================================" -ForegroundColor Green
Write-Host " SPF 2013 Central Administration GUI Extension Installed!" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "  Hub:               $caUrl/_admin/SPF2013CA/FoundationServicesHub.aspx"
Write-Host "  New Search SSA:    $caUrl/_admin/SPF2013CA/NewSearchServiceApp.aspx"
Write-Host "  New Usage Service: $caUrl/_admin/SPF2013CA/NewUsageServiceApp.aspx"
Write-Host "  New Subscription:  $caUrl/_admin/SPF2013CA/NewSubscriptionSettingsApp.aspx"
if ($EnableMonitoredApps) {
    Write-Host "  Monitor Apps:      $caUrl/_layouts/15/MonitoredApps.aspx"
}
exit 0
