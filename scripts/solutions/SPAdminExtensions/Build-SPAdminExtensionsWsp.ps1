<#
.SYNOPSIS
    Compiles SPAdminExtensions C# code-behind against the installed SharePoint GAC
    and packages SPAdminExtensions.wsp using Windows built-in csc.exe and makecab.exe.

.DESCRIPTION
    Zero external SDK or Visual Studio required. Builds a strongly-named SharePoint 2013/2016/2019/SE
    Farm Solution (.wsp) providing Central Administration GUI extensions:
      - Create Site Collection (HNSC or Path-based) with dedicated Content Database
      - Create SharePoint Foundation Service Applications (Search, State, Usage, Subscription)

.NOTES
    File Name: Build-SPAdminExtensionsWsp.ps1
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [string]$OutputWspPath = "",
    [string]$KeyFilePath = "",
    [string]$HiveVersion = ""
)

$ErrorActionPreference = "Stop"

$solRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$srcDir  = Join-Path $solRoot "src"
$pkgDir  = Join-Path $solRoot "pkg"

function Write-SpAdmExtBuildLog {
    param([string]$Message, [string]$Level = "Info")
    if (Get-Command Write-InstallLog -ErrorAction SilentlyContinue) {
        Write-InstallLog "[SPAdminExt-Build] $Message" $Level
    } else {
        $color = switch ($Level) {
            "Success" { "Green" }
            "Warning" { "Yellow" }
            "Error"   { "Red" }
            default   { "Gray" }
        }
        Write-Host "[SPAdminExt-Build] $Message" -ForegroundColor $color
    }
}

function New-SpAdmExtStrongNameKey {
    param([Parameter(Mandatory = $true)][string]$DestinationPath)
    $parent = Split-Path -Parent $DestinationPath
    if (-not [string]::IsNullOrWhiteSpace($parent) -and (-not (Test-Path -LiteralPath $parent))) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    $csp = New-Object System.Security.Cryptography.CspParameters
    $csp.ProviderType = 1  # PROV_RSA_FULL
    $csp.KeyNumber    = 2  # AT_SIGNATURE (required for .NET Strong Name .snk; default AT_KEYEXCHANGE causes CS1548/8013141e)
    $csp.Flags        = [System.Security.Cryptography.CspProviderFlags]::NoPrompt
    $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider(1024, $csp)
    try {
        $blob = $rsa.ExportCspBlob($true)
        [System.IO.File]::WriteAllBytes($DestinationPath, $blob)
    } finally {
        $rsa.PersistKeyInCsp = $false
        $rsa.Dispose()
    }
}

# 1. Locate csc.exe and makecab.exe
$sysRoot = if ($env:SystemRoot) { $env:SystemRoot } else { "C:\Windows" }
$cscExe = Join-Path $sysRoot "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path -LiteralPath $cscExe -PathType Leaf)) {
    $cscExe = Join-Path $sysRoot "Microsoft.NET\Framework\v4.0.30319\csc.exe"
}
if (-not (Test-Path -LiteralPath $cscExe -PathType Leaf)) {
    throw "Required .NET Framework 4.x C# compiler (csc.exe) not found."
}
$makeCabExe = Join-Path $sysRoot "System32\makecab.exe"
if (-not (Test-Path -LiteralPath $makeCabExe -PathType Leaf)) {
    throw "Required Windows CAB packager (makecab.exe) not found."
}

# 2. Detect SharePoint GAC assemblies (Hive 15 or 16)
$gacMsil = Join-Path $sysRoot "Microsoft.NET\assembly\GAC_MSIL"
$spDll = ""
$effHive = $HiveVersion.Trim()
if ([string]::IsNullOrWhiteSpace($effHive)) {
    foreach ($hvCand in @("16", "15")) {
        $probe = Join-Path $gacMsil "Microsoft.SharePoint\v4.0_${hvCand}.0.0.0__71e9bce111e9429c\Microsoft.SharePoint.dll"
        if (Test-Path -LiteralPath $probe -PathType Leaf) {
            $spDll = $probe
            $effHive = $hvCand
            break
        }
    }
} else {
    $probe = Join-Path $gacMsil "Microsoft.SharePoint\v4.0_${effHive}.0.0.0__71e9bce111e9429c\Microsoft.SharePoint.dll"
    if (Test-Path -LiteralPath $probe -PathType Leaf) {
        $spDll = $probe
    }
}
if ([string]::IsNullOrWhiteSpace($spDll)) {
    throw "Microsoft.SharePoint.dll (Hive 15/16) not found in GAC_MSIL. SharePoint 2013+ is required."
}

$spProductVer = "${effHive}.0"
$spAsmVer     = "${effHive}.0.0.0"

# 3. Resolve key file and output .wsp path
$progData = if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }
if ([string]::IsNullOrWhiteSpace($KeyFilePath)) {
    $KeyFilePath = Join-Path $progData "sp-install\config\state\SPAdminExtensions.snk"
}
$needNewKey = (-not (Test-Path -LiteralPath $KeyFilePath -PathType Leaf))
if (-not $needNewKey) {
    try {
        $kBytes = [System.IO.File]::ReadAllBytes($KeyFilePath)
        # Validate PRIVATEKEYBLOB (0x07) with CALG_RSA_SIGN (0x00002400)
        if ($kBytes.Length -lt 20 -or $kBytes[0] -ne 0x07 -or ([BitConverter]::ToInt32($kBytes, 4) -ne 0x00002400)) {
            $needNewKey = $true
        }
    } catch { $needNewKey = $true }
}
if ($needNewKey) {
    New-SpAdmExtStrongNameKey -DestinationPath $KeyFilePath
    Write-SpAdmExtBuildLog "Generated strong-name signing key: $KeyFilePath" "Info"
}

if ([string]::IsNullOrWhiteSpace($OutputWspPath)) {
    $OutputWspPath = Join-Path $progData "sp-install\Temp\SPAdminExtensions.wsp"
}
$outDir = Split-Path -Parent $OutputWspPath
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

# 4. Prepare isolated build staging directory
$stageDir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_admext_build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

try {
    $csFiles = @(Get-ChildItem -LiteralPath $srcDir -Filter "*.cs" -File | Sort-Object Name | Select-Object -ExpandProperty FullName)
    if ($csFiles.Count -eq 0) {
        throw "No C# source files found under '$srcDir'."
    }

    $dllPath = Join-Path $stageDir "SPAdminExtensions.dll"
    $rspPath = Join-Path $stageDir "compile.rsp"
    $rspLines = @(
        "/nologo",
        "/target:library",
        "/optimize+",
        "/platform:anycpu",
        "/keyfile:`"$KeyFilePath`"",
        "/out:`"$dllPath`"",
        "/reference:System.dll",
        "/reference:System.Core.dll",
        "/reference:System.Data.dll",
        "/reference:System.DirectoryServices.dll",
        "/reference:System.Web.dll",
        "/reference:System.Xml.dll",
        "/reference:`"$spDll`""
    )
    foreach ($cf in $csFiles) {
        $rspLines += "`"$cf`""
    }
    [System.IO.File]::WriteAllText($rspPath, ($rspLines -join "`r`n"), (New-Object System.Text.UTF8Encoding($false)))

    Write-SpAdmExtBuildLog "Compiling SPAdminExtensions.dll against SharePoint Hive $effHive ($spAsmVer)..." "Info"
    $cscOut = & $cscExe "@$rspPath" 2>&1
    $cscExit = $LASTEXITCODE
    if ($cscExit -ne 0 -or (-not (Test-Path -LiteralPath $dllPath -PathType Leaf))) {
        $errTxt = ($cscOut | ForEach-Object { [string]$_ }) -join "`n"
        throw "csc.exe failed (exit $cscExit):`n$errTxt"
    }

    $asmFullName = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath).FullName
    Write-SpAdmExtBuildLog "Compiled assembly: $asmFullName" "Success"

    # 5. Generate SharePoint native .resx resource files from i18n/SPAdminExtensions.i18n.json (50 languages + default + Hive 16 Serbian aliases)
    $i18nJsonPath = Join-Path $solRoot "i18n\SPAdminExtensions.i18n.json"
    if (-not (Test-Path -LiteralPath $i18nJsonPath -PathType Leaf)) {
        throw "Localization dictionary not found: $i18nJsonPath"
    }
    $i18nData = [System.IO.File]::ReadAllText($i18nJsonPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if (-not $i18nData -or (-not $i18nData.PSObject.Properties["en-US"])) {
        throw "Invalid SPAdminExtensions.i18n.json (missing 'en-US' base locale)."
    }

    $stageResDir = Join-Path $stageDir "Resources"
    New-Item -ItemType Directory -Path $stageResDir -Force | Out-Null

    $writeResx = {
        param([string]$OutPath, $EntriesObj)
        $sb = New-Object System.Text.StringBuilder
        $null = $sb.AppendLine('<?xml version="1.0" encoding="utf-8"?>')
        $null = $sb.AppendLine('<root>')
        $null = $sb.AppendLine('  <resheader name="resmimetype"><value>text/microsoft-resx</value></resheader>')
        $null = $sb.AppendLine('  <resheader name="version"><value>2.0</value></resheader>')
        $null = $sb.AppendLine('  <resheader name="reader"><value>System.Resources.ResXResourceReader, System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value></resheader>')
        $null = $sb.AppendLine('  <resheader name="writer"><value>System.Resources.ResXResourceWriter, System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089</value></resheader>')
        foreach ($prop in $EntriesObj.PSObject.Properties) {
            $kEsc = [System.Security.SecurityElement]::Escape([string]$prop.Name)
            $vEsc = [System.Security.SecurityElement]::Escape([string]$prop.Value)
            $null = $sb.AppendLine("  <data name=`"$kEsc`" xml:space=`"preserve`"><value>$vEsc</value></data>")
        }
        $null = $sb.AppendLine('</root>')
        [System.IO.File]::WriteAllText($OutPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
    }

    $resxFiles = New-Object System.Collections.Generic.List[string]
    # Default fallback resource (SPAdminExtensions.resx from en-US)
    & $writeResx (Join-Path $stageResDir "SPAdminExtensions.resx") $i18nData.PSObject.Properties["en-US"].Value
    $resxFiles.Add("SPAdminExtensions.resx")

    $emittedCultures = @{}
    foreach ($locProp in ($i18nData.PSObject.Properties | Sort-Object Name)) {
        $locName = [string]$locProp.Name
        if ([string]::IsNullOrWhiteSpace($locName)) { continue }
        $resxFileName = "SPAdminExtensions.$locName.resx"
        & $writeResx (Join-Path $stageResDir $resxFileName) $locProp.Value
        $resxFiles.Add($resxFileName)
        $emittedCultures[$locName] = $true
    }
    # Emit Hive 16+ Serbian (-RS) aliases alongside Hive 14/15 (-CS) codes so Serbian MUI works on all SharePoint builds
    foreach ($aliasPair in @(@("sr-Latn-CS", "sr-Latn-RS"), @("sr-Cyrl-CS", "sr-Cyrl-RS"))) {
        $srcLoc = $aliasPair[0]
        $dstLoc = $aliasPair[1]
        if ($i18nData.PSObject.Properties[$srcLoc] -and (-not $emittedCultures.ContainsKey($dstLoc))) {
            $aliasResx = "SPAdminExtensions.$dstLoc.resx"
            & $writeResx (Join-Path $stageResDir $aliasResx) $i18nData.PSObject.Properties[$srcLoc].Value
            $resxFiles.Add($aliasResx)
            $emittedCultures[$dstLoc] = $true
        }
    }
    Write-SpAdmExtBuildLog "Generated $($resxFiles.Count) SharePoint .resx resource files from SPAdminExtensions.i18n.json." "Info"

    $rootFileLines = @()
    foreach ($rf in $resxFiles) {
        $rootFileLines += "    <RootFile Location=`"Resources\$rf`" />"
    }
    $rootFilesXml = $rootFileLines -join "`r`n"

    # 6. Stage package XMLs and ASPX pages with resolved assembly strong name, Hive version & resource manifest
    $stageFeatDir = Join-Path $stageDir "SPAdminExtensions_CentralAdmin"
    $stageAdmDir  = Join-Path $stageDir "ADMIN\SPAdminExtensions"
    New-Item -ItemType Directory -Path $stageFeatDir -Force | Out-Null
    New-Item -ItemType Directory -Path $stageAdmDir -Force | Out-Null

    $stampTokens = {
        param([string]$SrcPath, [string]$DstPath)
        $txt = [System.IO.File]::ReadAllText($SrcPath, [System.Text.Encoding]::UTF8)
        $txt = $txt.Replace("__ASSEMBLY_FULL_NAME__", $asmFullName)
        $txt = $txt.Replace("__SHAREPOINT_VERSION__", $spProductVer)
        $txt = $txt.Replace("__SP_ASM_VERSION__", $spAsmVer)
        $txt = $txt.Replace("__RESOURCE_ROOTFILES__", $rootFilesXml)
        [System.IO.File]::WriteAllText($DstPath, $txt, (New-Object System.Text.UTF8Encoding($false)))
    }

    & $stampTokens (Join-Path $pkgDir "manifest.xml") (Join-Path $stageDir "manifest.xml")
    & $stampTokens (Join-Path $pkgDir "Feature\Feature.xml") (Join-Path $stageFeatDir "Feature.xml")
    & $stampTokens (Join-Path $pkgDir "Feature\Elements.xml") (Join-Path $stageFeatDir "Elements.xml")
    & $stampTokens (Join-Path $pkgDir "Template\ADMIN\SPAdminExtensions\CreateSiteWithDb.aspx") (Join-Path $stageAdmDir "CreateSiteWithDb.aspx")
    & $stampTokens (Join-Path $pkgDir "Template\ADMIN\SPAdminExtensions\RenameSiteAndDb.aspx") (Join-Path $stageAdmDir "RenameSiteAndDb.aspx")
    & $stampTokens (Join-Path $pkgDir "Template\ADMIN\SPAdminExtensions\CreateFoundationServiceApp.aspx") (Join-Path $stageAdmDir "CreateFoundationServiceApp.aspx")
    & $stampTokens (Join-Path $pkgDir "Template\ADMIN\SPAdminExtensions\KerberosDiagnostics.aspx") (Join-Path $stageAdmDir "KerberosDiagnostics.aspx")

    # 7. Build CAB (.wsp) via makecab.exe
    $wspFileName = Split-Path -Leaf $OutputWspPath
    $ddfPath     = Join-Path $stageDir "SPAdminExtensions.ddf"
    $ddfResLines = New-Object System.Text.StringBuilder
    $null = $ddfResLines.AppendLine(".Set DestinationDir=Resources")
    foreach ($rf in $resxFiles) {
        $null = $ddfResLines.AppendLine("`"$stageResDir\$rf`" `"$rf`"")
    }
    $ddfContent  = @"
.OPTION EXPLICIT
.Set CabinetNameTemplate=$wspFileName
.Set DiskDirectory1=$outDir
.Set CompressionType=MSZIP
.Set Cabinet=on
.Set Compress=on
.Set MaxDiskSize=0
.Set InfFileName=NUL
.Set RptFileName=NUL
"$stageDir\manifest.xml" "manifest.xml"
"$dllPath" "SPAdminExtensions.dll"
.Set DestinationDir=SPAdminExtensions_CentralAdmin
"$stageFeatDir\Feature.xml" "Feature.xml"
"$stageFeatDir\Elements.xml" "Elements.xml"
.Set DestinationDir=ADMIN\SPAdminExtensions
"$stageAdmDir\CreateSiteWithDb.aspx" "CreateSiteWithDb.aspx"
"$stageAdmDir\RenameSiteAndDb.aspx" "RenameSiteAndDb.aspx"
"$stageAdmDir\CreateFoundationServiceApp.aspx" "CreateFoundationServiceApp.aspx"
"$stageAdmDir\KerberosDiagnostics.aspx" "KerberosDiagnostics.aspx"
$($ddfResLines.ToString().TrimEnd())
"@
    [System.IO.File]::WriteAllText($ddfPath, ($ddfContent -replace "`r?`n", "`r`n"), (New-Object System.Text.UTF8Encoding($false)))

    if (Test-Path -LiteralPath $OutputWspPath) {
        Remove-Item -LiteralPath $OutputWspPath -Force -ErrorAction SilentlyContinue
    }
    $cabOut = & $makeCabExe /F "$ddfPath" 2>&1
    $cabExit = $LASTEXITCODE
    if ($cabExit -ne 0 -or (-not (Test-Path -LiteralPath $OutputWspPath -PathType Leaf))) {
        $cabErr = ($cabOut | ForEach-Object { [string]$_ }) -join "`n"
        throw "makecab.exe failed (exit $cabExit):`n$cabErr"
    }

    $wspSizeKb = [Math]::Round(((Get-Item -LiteralPath $OutputWspPath).Length / 1KB), 1)
    Write-SpAdmExtBuildLog "Packaged SharePoint Farm Solution: $OutputWspPath ($wspSizeKb KB)" "Success"
    return $OutputWspPath
} finally {
    Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
}
