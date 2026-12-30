<#
.SYNOPSIS
    Builds and deploys SPAdminExtensions.wsp to the local SharePoint 2013/2016/2019/SE Farm
    and activates its Central Administration feature on the Central Administration web.

.DESCRIPTION
    Idempotent deployment script invoked automatically during Stage-2 Farm Configuration
    (when enabled in Farm Configuration Wizard -> Extra Options) or manually from
    Wizard Tab 3 (Maintenance & Repair).

.NOTES
    File Name: Deploy-SPAdminExtensionsWsp.ps1
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [string]$StateDir = "",
    [switch]$ForceRebuild,
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"

$solRoot     = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$buildScript = Join-Path $solRoot "Build-SPAdminExtensionsWsp.ps1"
$solName     = "SPAdminExtensions.wsp"
$featureId   = "8B5D9A32-1F4C-4E26-B9D3-7C2F6A41AE22"

function Write-SpAdmExtDeployLog {
    param([string]$Message, [string]$Level = "Info")
    if (Get-Command Write-InstallLog -ErrorAction SilentlyContinue) {
        Write-InstallLog "[SPAdminExt] $Message" $Level
    } else {
        $color = switch ($Level) {
            "Success" { "Green" }
            "Warning" { "Yellow" }
            "Error"   { "Red" }
            default   { "Gray" }
        }
        Write-Host "[SPAdminExt] $Message" -ForegroundColor $color
    }
}

function Wait-SpAdmExtSolutionJob {
    param(
        [Parameter(Mandatory = $true)][string]$SolutionIdentity,
        [int]$TimeoutSeconds = 180
    )
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $s = Get-SPSolution -Identity $SolutionIdentity -ErrorAction SilentlyContinue
        if (-not $s) { return $true }
        if (-not $s.JobExists) { return $true }
        Start-Sleep -Seconds 2
    }
    return $false
}

if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
    Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
}

$farm = Get-SPFarm -ErrorAction SilentlyContinue
if (-not $farm) {
    Write-SpAdmExtDeployLog "SharePoint Farm is not connected. Skipping SPAdminExtensions.wsp deployment." "Warning"
    return $false
}

$farmMajor = if ($farm.BuildVersion) { [int]$farm.BuildVersion.Major } else { 15 }
if ($farmMajor -lt 15) {
    Write-SpAdmExtDeployLog "Detected SharePoint 2010 (Hive 14). SPAdminExtensions.wsp requires SharePoint 2013+ (Hive 15/16). Skipping." "Info"
    return $true
}

$caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue |
    Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
$caUrl = if ($caWebApp) { $caWebApp.Url.TrimEnd('/') + "/" } else { "" }

# Ensure SPAdminV4 & SPTimerV4 are running so solution deployment timer jobs complete promptly
foreach ($sn in @("SPAdminV4", "SPTimerV4")) {
    $svc = Get-Service -Name $sn -ErrorAction SilentlyContinue
    if ($svc -and $svc.Status -ne "Running") {
        try { Start-Service -Name $sn -ErrorAction SilentlyContinue } catch { $null = $_ }
    }
}

$existingSol = Get-SPSolution -Identity $solName -ErrorAction SilentlyContinue

if ($Uninstall) {
    if (-not [string]::IsNullOrWhiteSpace($caUrl)) {
        try {
            $featCur = Get-SPFeature -Identity $featureId -Web $caUrl -ErrorAction SilentlyContinue
            if ($featCur) {
                Disable-SPFeature -Identity $featureId -Url $caUrl -Confirm:$false -ErrorAction SilentlyContinue
                Write-SpAdmExtDeployLog "Disabled Central Admin feature on $caUrl." "Info"
            }
        } catch { $null = $_ }
    }
    if ($existingSol) {
        if ($existingSol.Deployed) {
            if ($existingSol.ContainsWebApplicationResource) {
                Uninstall-SPSolution -Identity $solName -AllWebApplications -Confirm:$false -ErrorAction Stop
            } else {
                Uninstall-SPSolution -Identity $solName -Confirm:$false -ErrorAction Stop
            }
            $null = Wait-SpAdmExtSolutionJob -SolutionIdentity $solName -TimeoutSeconds 180
        }
        Remove-SPSolution -Identity $solName -Confirm:$false -ErrorAction Stop
        Write-SpAdmExtDeployLog "Uninstalled and removed $solName from farm." "Success"
    } else {
        Write-SpAdmExtDeployLog "$solName is not installed in this farm." "Info"
    }
    return $true
}

# Build .wsp dynamically against the installed SharePoint GAC
$progData = if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }
$effStateDir = if (-not [string]::IsNullOrWhiteSpace($StateDir)) { $StateDir } else { Join-Path $progData "sp-install\config\state" }
$snkPath = Join-Path $effStateDir "SPAdminExtensions.snk"
$wspOut  = Join-Path $progData "sp-install\Temp\$solName"

$builtWsp = & $buildScript -OutputWspPath $wspOut -KeyFilePath $snkPath -HiveVersion ([string]$farmMajor)
if ([string]::IsNullOrWhiteSpace($builtWsp) -or (-not (Test-Path -LiteralPath $builtWsp -PathType Leaf))) {
    throw "Failed to build $solName."
}

# Clean retract/re-add if already installed and ForceRebuild requested (or if previously undeployed)
if ($existingSol) {
    if ($existingSol.Deployed -and (-not $ForceRebuild)) {
        Write-SpAdmExtDeployLog "$solName is already deployed in farm — verifying Central Admin feature activation..." "Info"
    } else {
        Write-SpAdmExtDeployLog "Replacing existing $solName in farm..." "Info"
        if (-not [string]::IsNullOrWhiteSpace($caUrl)) {
            try {
                if (Get-SPFeature -Identity $featureId -Web $caUrl -ErrorAction SilentlyContinue) {
                    Disable-SPFeature -Identity $featureId -Url $caUrl -Confirm:$false -ErrorAction SilentlyContinue
                }
            } catch { $null = $_ }
        }
        if ($existingSol.Deployed) {
            if ($existingSol.ContainsWebApplicationResource) {
                Uninstall-SPSolution -Identity $solName -AllWebApplications -Confirm:$false -ErrorAction Stop
            } else {
                Uninstall-SPSolution -Identity $solName -Confirm:$false -ErrorAction Stop
            }
            $null = Wait-SpAdmExtSolutionJob -SolutionIdentity $solName -TimeoutSeconds 180
        }
        Remove-SPSolution -Identity $solName -Confirm:$false -ErrorAction Stop
        $existingSol = $null
    }
}

if (-not $existingSol) {
    Write-SpAdmExtDeployLog "Adding solution $solName to SharePoint farm..." "Info"
    $null = Add-SPSolution -LiteralPath $builtWsp -ErrorAction Stop
    Write-SpAdmExtDeployLog "Installing solution $solName (GACDeployment, waiting for timer job)..." "Info"
    Install-SPSolution -Identity $solName -GACDeployment -Force -ErrorAction Stop
    $jobOk = Wait-SpAdmExtSolutionJob -SolutionIdentity $solName -TimeoutSeconds 180
    $solPost = Get-SPSolution -Identity $solName -ErrorAction SilentlyContinue
    if ((-not $jobOk) -or (-not $solPost) -or (-not $solPost.Deployed)) {
        $lastDet = if ($solPost) { [string]$solPost.LastOperationDetails } else { "Unknown" }
        throw "Solution $solName deployment did not reach Deployed=True ($lastDet)."
    }
    Write-SpAdmExtDeployLog "Solution $solName deployed to GAC and Hive $farmMajor TEMPLATE\ADMIN." "Success"
}

# Activate Central Admin Web-scoped Feature on Central Administration
if (-not [string]::IsNullOrWhiteSpace($caUrl)) {
    $featActive = Get-SPFeature -Identity $featureId -Web $caUrl -ErrorAction SilentlyContinue
    if (-not $featActive) {
        Write-SpAdmExtDeployLog "Activating Central Administration feature on $caUrl..." "Info"
        Enable-SPFeature -Identity $featureId -Url $caUrl -Force -ErrorAction Stop
        Write-SpAdmExtDeployLog "Activated SPAdminExtensions Central Administration feature on $caUrl." "Success"
    } else {
        Write-SpAdmExtDeployLog "Central Administration feature already active on $caUrl." "Info"
    }

    # Enable Central Administration MUI (Multilingual User Interface) for all installed SharePoint Language Packs
    try {
        $caSite = Get-SPSite -Identity $caUrl -ErrorAction SilentlyContinue
        if ($caSite) {
            try {
                $caWeb = $caSite.RootWeb
                if ($caWeb) {
                    try {
                        $installedLangs = @([Microsoft.SharePoint.SPLanguageSettings]::GetGlobalInstalledLanguages($farmMajor))
                        $muiChanged = $false
                        if ($installedLangs.Count -gt 1 -and (-not $caWeb.IsMultilingual)) {
                            $caWeb.IsMultilingual = $true
                            $muiChanged = $true
                        }
                        $existingLcids = @([int]$caWeb.Language)
                        foreach ($sc in @($caWeb.SupportedUICultures)) {
                            if ($sc -and $sc.LCID) { $existingLcids += [int]$sc.LCID }
                        }
                        $addedCultures = @()
                        foreach ($lp in $installedLangs) {
                            if ($lp -and $lp.LCID -and ($existingLcids -notcontains [int]$lp.LCID)) {
                                try {
                                    $ci = [System.Globalization.CultureInfo]::GetCultureInfo([int]$lp.LCID)
                                    $caWeb.AddSupportedUICulture($ci)
                                    $addedCultures += $ci.Name
                                    $muiChanged = $true
                                } catch { $null = $_ }
                            }
                        }
                        if ($muiChanged) {
                            $caWeb.Update()
                            $addedStr = if ($addedCultures.Count -gt 0) { " (added UI cultures: $($addedCultures -join ', '))" } else { "" }
                            Write-SpAdmExtDeployLog "Enabled Central Administration MUI on $caUrl$addedStr." "Success"
                        } elseif ($caWeb.IsMultilingual) {
                            $curCults = @($caWeb.SupportedUICultures | ForEach-Object { $_.Name }) -join ", "
                            Write-SpAdmExtDeployLog "Central Administration MUI already enabled (alternate UI cultures: $curCults)." "Info"
                        }
                    } finally {
                        $caWeb.Dispose()
                    }
                }
            } finally {
                $caSite.Dispose()
            }
        }
    } catch {
        Write-SpAdmExtDeployLog "Note enabling Central Administration MUI: $($_.Exception.Message)" "Warning"
    }
} else {
    Write-SpAdmExtDeployLog "Central Administration Web Application URL not found on this server; feature can be enabled via Enable-SPFeature -Identity $featureId -Url <CentralAdminUrl>." "Warning"
}

# Verify deployed ASPX pages and .resx localization files exist on disk
$admExtDir = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\$farmMajor\TEMPLATE\ADMIN\SPAdminExtensions"
foreach ($pg in @("CreateSiteWithDb.aspx", "RenameSiteAndDb.aspx", "CreateFoundationServiceApp.aspx", "KerberosDiagnostics.aspx")) {
    $pgPath = Join-Path $admExtDir $pg
    if (Test-Path -LiteralPath $pgPath -PathType Leaf) {
        Write-SpAdmExtDeployLog "[OK] Verified Central Admin page: /_admin/SPAdminExtensions/$pg" "Success"
    } else {
        Write-SpAdmExtDeployLog "Warning: expected deployed page not found yet at '$pgPath'." "Warning"
    }
}
$hiveResDir = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\$farmMajor\Resources"
$deployedResx = @(Get-ChildItem -LiteralPath $hiveResDir -Filter "SPAdminExtensions*.resx" -File -ErrorAction SilentlyContinue)
if ($deployedResx.Count -gt 0) {
    Write-SpAdmExtDeployLog "[OK] Verified $($deployedResx.Count) localization resource file(s) in Hive $farmMajor\Resources\." "Success"
} else {
    Write-SpAdmExtDeployLog "Warning: SPAdminExtensions*.resx files not found yet under '$hiveResDir'." "Warning"
}

return $true
