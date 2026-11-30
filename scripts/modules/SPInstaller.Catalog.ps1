<#
.SYNOPSIS
    Multi-edition component catalog, OS/Edition compatibility matrix, and step-graph loader for the Unified SharePoint Installer (2010 - Subscription Edition).

.DESCRIPTION
    Provides helper functions for formatting component versions, builds, and KB articles,
    resolving OS/Edition compatibility rules and SQL profiles, building the installation
    step graph per operating system and installation mode, and auto-loading sibling modules
    (SPInstaller.State.ps1, SPInstaller.Shell.ps1, SPInstaller.Drawing.ps1, SPInstaller.Download.ps1).

.NOTES
    Module:   SPInstaller.Catalog.ps1
    Encoding: UTF-8 with BOM
#>


$_spCatModDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
foreach ($_spSubMod in @(
    "SPInstaller.State.ps1",
    "SPInstaller.Shell.ps1",
    "SPInstaller.Drawing.ps1",
    "SPInstaller.Download.ps1"
)) {
    $_spSubPath = Join-Path $_spCatModDir $_spSubMod
    if (Test-Path -LiteralPath $_spSubPath) {
        . $_spSubPath
    }
}

function Format-SPCatalogItemVersion {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        $Item
    )
    if (-not $Item) { return "-" }

    $build = if ($Item.PSObject.Properties['build'] -and -not [string]::IsNullOrWhiteSpace([string]$Item.build)) {
        ([string]$Item.build).Trim()
    } else {
        ""
    }

    $kb = if ($Item.PSObject.Properties['kb'] -and -not [string]::IsNullOrWhiteSpace([string]$Item.kb)) {
        ([string]$Item.kb).Trim()
    } else {
        ""
    }

    if ($build -and $kb) {
        if ($build -match [regex]::Escape($kb)) {
            return $build
        }
        return "$build ($kb)"
    }
    elseif ($build) {
        return $build
    }
    elseif ($kb) {
        return $kb
    }
    return "-"
}

function Get-SPCatalogCategoryBadge {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        $Item,
        [string]$Category = "",
        [string]$Culture = "",
        [string]$FullCategoryName = ""
    )
    $cat = if ($Item -and $Item.category) { [string]$Item.category } else { $Category }
    $cult = if (-not [string]::IsNullOrWhiteSpace($Culture)) {
        $Culture.ToLower()
    } elseif ($Item -and $Item.cultureCodes -and $Item.cultureCodes.Count -gt 0) {
        ([string]$Item.cultureCodes[0]).ToLower()
    } elseif ($Item -and $Item.Culture) {
        ([string]$Item.Culture).ToLower()
    } else {
        ""
    }
    $fullName = if ($FullCategoryName) {
        $FullCategoryName
    } elseif ($Item -and $Item.categoryName) {
        [string]$Item.categoryName
    } else {
        $cat
    }

    switch ($cat) {
        "prep_extract" {
            return @{
                Code      = "PREP"
                IconType  = "wrench"
                BackRgb   = @(254, 243, 199)
                BorderRgb = @(245, 158, 11)
                ForeRgb   = @(180, 83, 9)
                FullName  = $fullName
            }
        }
        { $_ -in @("preliminary_tools", "diagnostic_tools") } {
            return @{
                Code      = "TOOLS"
                IconType  = "wrench"
                BackRgb   = @(241, 245, 249)
                BorderRgb = @(148, 163, 184)
                ForeRgb   = @(51, 65, 85)
                FullName  = $fullName
            }
        }
        "env_config" {
            return @{
                Code      = "CONFIG"
                IconType  = "wrench"
                BackRgb   = @(241, 245, 249)
                BorderRgb = @(148, 163, 184)
                ForeRgb   = @(51, 65, 85)
                FullName  = $fullName
            }
        }
        "os_roles" {
            return @{
                Code      = "OS ROLES"
                IconType  = "windows"
                BackRgb   = @(224, 242, 254)
                BorderRgb = @(56, 189, 248)
                ForeRgb   = @(3, 105, 161)
                FullName  = $fullName
            }
        }
        "prereq-SP_2010" {
            return @{
                Code      = "PREREQ 2010"
                IconType  = "puzzle"
                BackRgb   = @(224, 231, 255)
                BorderRgb = @(129, 140, 248)
                ForeRgb   = @(55, 48, 163)
                FullName  = $fullName
            }
        }
        "prereq-SP_2013" {
            return @{
                Code      = "PREREQ 2013"
                IconType  = "puzzle"
                BackRgb   = @(224, 231, 255)
                BorderRgb = @(129, 140, 248)
                ForeRgb   = @(55, 48, 163)
                FullName  = $fullName
            }
        }
        "prereq-SP_2016" {
            return @{
                Code      = "PREREQ 2016"
                IconType  = "puzzle"
                BackRgb   = @(219, 234, 254)
                BorderRgb = @(96, 165, 250)
                ForeRgb   = @(30, 64, 175)
                FullName  = $fullName
            }
        }
        "prereq-SP_2019" {
            return @{
                Code      = "PREREQ 2019"
                IconType  = "puzzle"
                BackRgb   = @(204, 251, 241)
                BorderRgb = @(45, 212, 191)
                ForeRgb   = @(17, 94, 89)
                FullName  = $fullName
            }
        }
        "prereq-SP_SE" {
            return @{
                Code      = "PREREQ SE"
                IconType  = "puzzle"
                BackRgb   = @(237, 233, 254)
                BorderRgb = @(167, 139, 250)
                ForeRgb   = @(91, 33, 182)
                FullName  = $fullName
            }
        }
        "sharepoint_prerequisites" {
            return @{
                Code      = "PREREQ"
                IconType  = "puzzle"
                BackRgb   = @(224, 231, 255)
                BorderRgb = @(129, 140, 248)
                ForeRgb   = @(55, 48, 163)
                FullName  = $fullName
            }
        }
        "sharepoint_core" {
            return @{
                Code      = "SP CORE"
                IconType  = "sharepoint"
                BackRgb   = @(224, 242, 254)
                BorderRgb = @(56, 189, 248)
                ForeRgb   = @(3, 105, 161)
                FullName  = $fullName
            }
        }
        { $_ -in @("sharepoint_cu", "sharepoint_cumulative_updates") } {
            return @{
                Code      = "SP CU"
                IconType  = "shield"
                BackRgb   = @(204, 251, 241)
                BorderRgb = @(45, 212, 191)
                ForeRgb   = @(15, 118, 110)
                FullName  = $fullName
            }
        }
        "sharepoint_language_packs" {
            $cTag = if ($cult) { "LP $cult" } else { "LP" }
            return @{
                Code      = $cTag
                IconType  = "globe"
                BackRgb   = @(237, 233, 254)
                BorderRgb = @(167, 139, 250)
                ForeRgb   = @(91, 33, 182)
                FullName  = $fullName
            }
        }
        "proofing_tools" {
            $cTag = if ($cult) { "PRF $cult" } else { "PROOF" }
            return @{
                Code      = $cTag
                IconType  = "spellcheck"
                BackRgb   = @(250, 232, 255)
                BorderRgb = @(216, 180, 254)
                ForeRgb   = @(126, 34, 206)
                FullName  = $fullName
            }
        }
        "sql_server" {
            return @{
                Code      = "SQL"
                IconType  = "database"
                BackRgb   = @(254, 243, 199)
                BorderRgb = @(251, 191, 36)
                ForeRgb   = @(180, 83, 9)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_server_2012r2", "windows_updates_2012r2") } {
            return @{
                Code      = "WS12R2"
                IconType  = "windows"
                BackRgb   = @(236, 254, 255)
                BorderRgb = @(103, 232, 249)
                ForeRgb   = @(14, 116, 144)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_server_2016", "windows_updates_2016") } {
            return @{
                Code      = "WS2016"
                IconType  = "windows"
                BackRgb   = @(219, 234, 254)
                BorderRgb = @(96, 165, 250)
                ForeRgb   = @(29, 78, 216)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_server_2019", "windows_updates_2019") } {
            return @{
                Code      = "WS2019"
                IconType  = "windows"
                BackRgb   = @(224, 231, 255)
                BorderRgb = @(99, 102, 241)
                ForeRgb   = @(49, 46, 129)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_server_2022", "windows_updates_2022") } {
            return @{
                Code      = "WS2022"
                IconType  = "windows"
                BackRgb   = @(209, 250, 229)
                BorderRgb = @(52, 211, 153)
                ForeRgb   = @(6, 95, 70)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_server_2025", "windows_updates_2025") } {
            return @{
                Code      = "WS2025"
                IconType  = "windows"
                BackRgb   = @(243, 232, 255)
                BorderRgb = @(168, 85, 247)
                ForeRgb   = @(107, 33, 168)
                FullName  = $fullName
            }
        }
        "windows_client_win7sp1" {
            return @{
                Code      = "WIN7SP1"
                IconType  = "windows"
                BackRgb   = @(254, 249, 195)
                BorderRgb = @(234, 179, 8)
                ForeRgb   = @(133, 77, 14)
                FullName  = $fullName
            }
        }
        "windows_client_win81" {
            return @{
                Code      = "WIN8.1"
                IconType  = "windows"
                BackRgb   = @(254, 243, 199)
                BorderRgb = @(245, 158, 11)
                ForeRgb   = @(146, 64, 14)
                FullName  = $fullName
            }
        }
        "windows_client_win10" {
            return @{
                Code      = "WIN10"
                IconType  = "windows"
                BackRgb   = @(224, 242, 254)
                BorderRgb = @(56, 189, 248)
                ForeRgb   = @(3, 105, 161)
                FullName  = $fullName
            }
        }
        "windows_client_win11" {
            return @{
                Code      = "WIN11"
                IconType  = "windows"
                BackRgb   = @(237, 233, 254)
                BorderRgb = @(139, 92, 246)
                ForeRgb   = @(91, 33, 182)
                FullName  = $fullName
            }
        }
        { $_ -in @("windows_client_sp2010", "windows_updates_client") } {
            return @{
                Code      = "WINCLIENT"
                IconType  = "windows"
                BackRgb   = @(254, 249, 195)
                BorderRgb = @(234, 179, 8)
                ForeRgb   = @(133, 77, 14)
                FullName  = $fullName
            }
        }
        "reboot_check" {
            return @{
                Code      = "REBOOT"
                IconType  = "shield"
                BackRgb   = @(255, 237, 213)
                BorderRgb = @(251, 146, 60)
                ForeRgb   = @(194, 65, 12)
                FullName  = $fullName
            }
        }
        default {
            return @{
                Code      = "OTHER"
                IconType  = "puzzle"
                BackRgb   = @(241, 245, 249)
                BorderRgb = @(203, 213, 225)
                ForeRgb   = @(71, 85, 105)
                FullName  = $fullName
            }
        }
    }
}

$_spCatModDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
$_spCatCoreModule = Join-Path $_spCatModDir "SPInstaller.Core.ps1"
if (-not (Get-Command Get-SPStaticLanguagesCatalog -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $_spCatCoreModule -ErrorAction SilentlyContinue)) {
    . $_spCatCoreModule
}
$_spCatToolsDir = Split-Path -Parent $_spCatModDir
$_spCatRootDir = Split-Path -Parent $_spCatToolsDir
$script:SPInstallerLanguagesDir = Join-Path (Join-Path $_spCatRootDir "config") "languages"

function Get-SPLanguagesCatalog {
    [CmdletBinding()]
    param(
        [string]$LanguagesDir = "",
        [string]$ProjectRoot = ""
    )
    $dir = if (-not [string]::IsNullOrWhiteSpace($LanguagesDir)) {
        $LanguagesDir
    } elseif (-not [string]::IsNullOrWhiteSpace($ProjectRoot)) {
        Join-Path $ProjectRoot "config\languages"
    } else {
        $script:SPInstallerLanguagesDir
    }
    if (Get-Command Get-SPStaticLanguagesCatalog -ErrorAction SilentlyContinue) {
        return (Get-SPStaticLanguagesCatalog -LanguagesDir $dir)
    }
    if ($null -ne $script:CachedSPLanguagesCatalog -and $script:CachedSPLanguagesCatalog.List.Count -gt 0) {
        return $script:CachedSPLanguagesCatalog
    }
    $list = New-Object System.Collections.Generic.List[object]
    $map = @{}
    if ($dir -and (Test-Path -LiteralPath $dir)) {
        $files = @(Get-ChildItem -Path $dir -Filter "*.json" -File -ErrorAction SilentlyContinue | Sort-Object Name)
        foreach ($lf in $files) {
            try {
                $raw = Get-Content -Path $lf.FullName -Raw -Encoding UTF8
                $obj = ConvertFrom-Json -InputObject $raw
                if ($obj -and $obj.culture) {
                    $list.Add($obj)
                    $map[$obj.culture.ToLower()] = $obj
                }
            } catch { $null = $_ }
        }
    }
    $arr = $list.ToArray()
    $script:CachedSPLanguagesCatalog = @{
        List            = $arr
        AllLanguages    = $arr
        SortedLanguages = $arr
        Map             = $map
    }
    return $script:CachedSPLanguagesCatalog
}

function Resolve-SPLanguageCulture {
    [CmdletBinding()]
    param(
        [Alias("Language", "Culture", "UiCulture")]
        [string]$Code = "",
        [string]$DefaultCulture = "en-US",
        [string]$LanguagesDir = ""
    )
    $dir = if (-not [string]::IsNullOrWhiteSpace($LanguagesDir)) { $LanguagesDir } else { $script:SPInstallerLanguagesDir }
    if (Get-Command Resolve-SPCultureCode -ErrorAction SilentlyContinue) {
        return (Resolve-SPCultureCode -Code $Code -DefaultCulture $DefaultCulture -LanguagesDir $dir)
    }
    $cat = Get-SPLanguagesCatalog -LanguagesDir $dir
    $map = $cat.Map
    if ([string]::IsNullOrWhiteSpace($Code)) { return $DefaultCulture }
    $c = $Code.Trim()
    if ($c -ieq "PL") { return "pl-PL" }
    if ($c -ieq "EN") { return "en-US" }
    if ($map.ContainsKey($c.ToLower())) {
        return [string]$map[$c.ToLower()].culture
    }
    $prefix = ($c -split '-')[0].ToLower()
    foreach ($k in $map.Keys) {
        if (($k -split '-')[0] -eq $prefix) {
            return [string]$map[$k].culture
        }
    }
    return $DefaultCulture
}

function Get-SPLanguageObject {
    [CmdletBinding()]
    param(
        [Alias("Language", "Code", "UiCulture")]
        [string]$Culture = "en-US",
        [string]$LanguagesDir = ""
    )
    $dir = if (-not [string]::IsNullOrWhiteSpace($LanguagesDir)) { $LanguagesDir } else { $script:SPInstallerLanguagesDir }
    if (Get-Command Get-SPLazyLanguageObject -ErrorAction SilentlyContinue) {
        return (Get-SPLazyLanguageObject -Culture $Culture -LanguagesDir $dir)
    }
    $cat = Get-SPLanguagesCatalog -LanguagesDir $dir
    $map = $cat.Map
    $norm = Resolve-SPLanguageCulture -Code $Culture -DefaultCulture "en-US" -LanguagesDir $dir
    if ($map.ContainsKey($norm.ToLower())) {
        return $map[$norm.ToLower()]
    }
    if ($map.ContainsKey("en-us")) {
        return $map["en-us"]
    }
    if ($cat.List.Count -gt 0) {
        return $cat.List[0]
    }
    return $null
}

function Get-SPLanguageStrings {
    [CmdletBinding()]
    param(
        [Alias("Language", "Code", "UiCulture")]
        [string]$Culture = "en-US",
        [string]$LanguagesDir = ""
    )
    $obj = Get-SPLanguageObject -Culture $Culture -LanguagesDir $LanguagesDir
    if ($obj -and $obj.PSObject.Properties['strings']) {
        return $obj.strings
    }
    return $null
}

function Test-SP2013CultureHasLpSp1Mark2 {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        [string]$Culture = ""
    )
    if ([string]::IsNullOrWhiteSpace($Culture)) { return $true }
    $edUpper = if ([string]::IsNullOrWhiteSpace($EditionCode)) { "SPF2013" } else { $EditionCode.Trim().ToUpper() }
    $cultLow = $Culture.Trim().ToLower()
    # The 6 SharePoint 2013 LIP (Language Interface Pack) cultures (az-Latn-AZ, bs-Latn-BA, cy-GB, ga-IE, mk-MK, prs-AF)
    # ship as integrated SP1 .img media (SPF2013: 15.0.4569.1506; SPS2013: 15.0.4607.1000) with no standalone KB2880555/KB2880554 update.
    if ($edUpper -in @("SPF2013", "SPS2013") -and $cultLow -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af")) {
        return $false
    }
    return $true
}

function Get-SPEditionCultureLcid {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Culture,
        [string]$EditionCode = "SPF2013",
        [int]$DefaultLcid = 0
    )
    $cNorm = if ($Culture) { $Culture.Trim().ToLower() } else { "" }
    $edUp  = if ([string]::IsNullOrWhiteSpace($EditionCode)) { "SPF2013" } else { $EditionCode.Trim().ToUpper() }
    # SharePoint 2010/2013 (Hive 14-15) MSI ProductCodes & GlobalInstalledLanguages use legacy CS LCIDs (3098/2074);
    # SharePoint 2016/2019/SE (Hive 16) switched Serbian to RS LCIDs (10266/9242).
    if ($edUp -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) {
        if ($cNorm -in @("sr-cyrl-cs", "sr-cyrl-rs")) { return 3098 }
        if ($cNorm -in @("sr-latn-cs", "sr-latn-rs")) { return 2074 }
    } else {
        if ($cNorm -in @("sr-cyrl-cs", "sr-cyrl-rs")) { return 10266 }
        if ($cNorm -in @("sr-latn-cs", "sr-latn-rs")) { return 9242 }
    }
    if ($cNorm -eq "bs-latn-ba") { return 5146 }
    if ($DefaultLcid -gt 0) { return $DefaultLcid }
    try {
        $cat = Get-SPLanguagesCatalog
        if ($cat -and $cat.Map -and $cat.Map.ContainsKey($cNorm) -and $cat.Map[$cNorm].lcid) {
            return [int]$cat.Map[$cNorm].lcid
        }
    } catch { $null = $_ }
    try {
        return [int][System.Globalization.CultureInfo]::GetCultureInfo($cNorm).LCID
    } catch { return 0 }
}

$script:RequiredProofingCulturesCache = @{}
$script:ProofingCompanionMap = @{
    "hi-in"      = @("hi-in", "gu-in", "kn-in", "mr-in", "pa-in", "ta-in", "te-in", "ur-pk")
    "nb-no"      = @("nb-no", "nn-no")
    "ms-my"      = @("ms-my", "ms-bn", "zh-cn")
    "sr-latn-cs" = @("sr-latn-cs", "sr-cyrl-cs", "hr-hr")
    "sr-cyrl-cs" = @("sr-cyrl-cs")
    "sr-latn-rs" = @("sr-latn-cs", "sr-cyrl-cs", "hr-hr")
    "sr-cyrl-rs" = @("sr-cyrl-cs")
    "hr-hr"      = @("hr-hr", "it-it", "sr-latn-cs", "sr-cyrl-cs")
    "es-es"      = @("es-es", "ca-es", "eu-es", "gl-es", "pt-br")
    "cs-cz"      = @("cs-cz", "sk-sk")
    "sk-sk"      = @("sk-sk", "cs-cz", "hu-hu")
    "da-dk"      = @("da-dk", "sv-se")
    "de-de"      = @("de-de", "it-it")
    "et-ee"      = @("et-ee", "fi-fi")
    "fi-fi"      = @("fi-fi", "sv-se")
    "fr-fr"      = @("fr-fr", "nl-nl")
    "lt-lt"      = @("lt-lt", "pl-pl")
    "ru-ru"      = @("ru-ru", "uk-ua")
    "sl-si"      = @("sl-si", "hr-hr", "it-it")
}

function Get-SPRequiredProofingCultures {
    [CmdletBinding()]
    param(
        [string]$BaseLanguage = "en-US",
        [string[]]$SelectedLanguages = @(),
        [string]$EditionCode = "SPF2013"
    )

    $baseCult = if (-not [string]::IsNullOrWhiteSpace($BaseLanguage)) { $BaseLanguage.Trim().ToLower() } else { "en-us" }
    $edUpper  = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }

    $normSelList = New-Object System.Collections.Generic.List[string]
    if ($SelectedLanguages) {
        foreach ($sl in $SelectedLanguages) {
            if (-not [string]::IsNullOrWhiteSpace($sl)) {
                $normSelList.Add($sl.Trim().ToLower())
            }
        }
        if ($normSelList.Count -gt 1) {
            $normSelList.Sort([System.StringComparer]::Ordinal)
        }
    }
    $cacheKey = "$edUpper|$baseCult|$([string]::Join(',', $normSelList))"
    if ($script:RequiredProofingCulturesCache -and $script:RequiredProofingCulturesCache.ContainsKey($cacheKey)) {
        return $script:RequiredProofingCulturesCache[$cacheKey]
    }

    $noKb2920730 = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($exC in @("ja-jp", "zh-tw", "prs-af")) {
        $null = $noKb2920730.Add($exC)
    }

    $companionMap = $script:ProofingCompanionMap
    $result = New-Object System.Collections.Generic.List[string]
    $seen   = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $candidates = New-Object System.Collections.Generic.List[string]
    # 1. Base language + 6 global ("UN") companion svrproof engines always installed by SharePoint 2013
    $candidates.Add($baseCult)
    if ($baseCult -ne "en-us" -and $companionMap.ContainsKey($baseCult)) {
        foreach ($extra in $companionMap[$baseCult]) { $candidates.Add($extra) }
    }
    foreach ($glob in @("en-us", "de-de", "es-es", "fr-fr", "ru-ru", "ar-sa")) {
        $candidates.Add($glob)
    }

    # 2. Selected Language Packs + their bundled regional companion svrproof engines
    foreach ($lc in $normSelList) {
        $candidates.Add($lc)
        if ($companionMap.ContainsKey($lc)) {
            foreach ($extra in $companionMap[$lc]) { $candidates.Add($extra) }
        }
    }

    foreach ($c in $candidates) {
        if ([string]::IsNullOrWhiteSpace($c)) { continue }
        $cl = $c
        if ($cl -eq "sr-latn-rs") { $cl = "sr-latn-cs" }
        elseif ($cl -eq "sr-cyrl-rs") { $cl = "sr-cyrl-cs" }
        if ($noKb2920730.Contains($cl)) { continue }
        if ($seen.Add($cl)) {
            $result.Add($cl)
        }
    }

    $finalArr = $result.ToArray()
    if ($script:RequiredProofingCulturesCache) {
        $script:RequiredProofingCulturesCache[$cacheKey] = $finalArr
    }
    return $finalArr
}

function Resolve-SPOsCode {
    [CmdletBinding()]
    param([string]$OsCode = "WS2012R2")
    $u = if (-not [string]::IsNullOrWhiteSpace($OsCode)) { $OsCode.Trim().ToUpper() } else { "WS2012R2" }
    if ($u -eq "WINCLIENT") { return "WIN10" }
    if ($u -in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")) {
        return $u
    }
    return "WS2012R2"
}

function Get-SPOsCatalog {
    [CmdletBinding()]
    param([string]$ConfigDir = "")
    $winCat = Get-SPWindowsSystemsCatalog -ConfigDir $ConfigDir
    $osExcMap = if ($winCat -and $winCat.PSObject.Properties["pipelineExceptionMatrix"] -and $winCat.pipelineExceptionMatrix.osExceptions) {
        $winCat.pipelineExceptionMatrix.osExceptions
    } else {
        $null
    }

    $orderCodes = @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025", "WIN7SP1", "WIN81", "WIN10", "WIN11")
    $list = New-Object System.Collections.Generic.List[object]

    foreach ($code in $orderCodes) {
        $exc = if ($osExcMap -and $osExcMap.PSObject.Properties[$code]) { $osExcMap.$code } else { $null }
        if ($exc) {
            $titlePl      = if ($exc.titlePl)      { [string]$exc.titlePl }      else { $code }
            $titleEn      = if ($exc.titleEn)      { [string]$exc.titleEn }      else { $titlePl }
            $shortTitlePl = if ($exc.shortTitlePl) { [string]$exc.shortTitlePl } else { $titlePl }
            $shortTitleEn = if ($exc.shortTitleEn) { [string]$exc.shortTitleEn } else { $shortTitlePl }
            $dlFolder     = if ($exc.dlFolder)     { [string]$exc.dlFolder }     else { "windows-2012r2" }
            $fbFolders    = if ($exc.fallbackDlFolders) { @($exc.fallbackDlFolders | ForEach-Object { [string]$_ }) } else { @() }
            $defBuild     = if ($exc.defaultBuild) { [string]$exc.defaultBuild } else { "9600" }
            $catSrv       = if ($exc.categoryServer)  { [string]$exc.categoryServer }  else { "windows_server_2012r2" }
            $catUpd       = if ($exc.categoryUpdates) { [string]$exc.categoryUpdates } else { $catSrv }
            $isCons       = if ($null -ne $exc.isConsumer) { [bool]$exc.isConsumer } else { $false }
            $useDism      = if ($null -ne $exc.useDismFeatures) { [bool]$exc.useDismFeatures } else { $isCons }
            $supEds       = if ($exc.supportedEditions) { @($exc.supportedEditions | ForEach-Object { ([string]$_).ToUpper() }) } else { @("SPF2010", "SPS2010") }
            $sxsProf      = if ($exc.PSObject.Properties["sxsProfile"] -and $exc.sxsProfile) { $exc.sxsProfile } else { $null }
            $rbNet48      = if ($exc.rebootCheckNet48Deps) { @($exc.rebootCheckNet48Deps | ForEach-Object { [string]$_ }) } else { @("enable-netfx35") }
            $rbOsUpd      = if ($exc.rebootCheckOsUpdatesDeps) { @($exc.rebootCheckOsUpdatesDeps | ForEach-Object { [string]$_ }) } else { @("enable-netfx35") }

            $list.Add([PSCustomObject]@{
                Code                     = $code
                Title                    = $titleEn
                ShortTitle               = $shortTitleEn
                TitlePl                  = $titlePl
                TitleEn                  = $titleEn
                ShortTitlePl             = $shortTitlePl
                ShortTitleEn             = $shortTitleEn
                DlFolder                 = $dlFolder
                FallbackDlFolders        = $fbFolders
                DefaultBuild             = $defBuild
                CategoryServer           = $catSrv
                CategoryUpdates          = $catUpd
                IsConsumer               = $isCons
                UseDismFeatures          = $useDism
                SupportedEditions        = $supEds
                SxsProfile               = $sxsProf
                RebootCheckNet48Deps     = $rbNet48
                RebootCheckOsUpdatesDeps = $rbOsUpd
            })
        }
    }
    return $list.ToArray()
}

function Get-SPOsInfo {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$ConfigDir = ""
    )
    $normCode = Resolve-SPOsCode -OsCode $OsCode
    $cat = @(Get-SPOsCatalog -ConfigDir $ConfigDir)
    $m = $cat | Where-Object { $_.Code -ieq $normCode } | Select-Object -First 1
    if ($m) { return $m }
    return $cat[0]
}

function Resolve-SPDetectedOsCode {
    [CmdletBinding()]
    param(
        [string]$OsCaption = "",
        [int]$OsBuild = 0,
        [int]$ProductType = 0
    )
    if ($OsCaption -eq "" -and $OsBuild -le 0) {
        try {
            $wmi = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
            $OsCaption = [string]$wmi.Caption
            $OsBuild = [int]$wmi.BuildNumber
            $ProductType = [int]$wmi.ProductType
        } catch {
            try {
                $wmi = Get-WmiObject Win32_OperatingSystem -ErrorAction SilentlyContinue
                if ($wmi) {
                    $OsCaption = [string]$wmi.Caption
                    $OsBuild = [int]$wmi.BuildNumber
                    $ProductType = [int]$wmi.ProductType
                }
            } catch { $null = $_ }
        }
    }
    $isExplicitServer = ($ProductType -ge 2) -or ($OsCaption -match '(?i)\bServer\b')
    $isClientOnlyBuild = ($OsBuild -ge 22000 -and $OsBuild -lt 25000) -or ($OsBuild -ge 10240 -and $OsBuild -le 19045 -and $OsBuild -notin @(14393, 17763))
    if ((-not $isExplicitServer) -and ($ProductType -eq 1 -or ($OsCaption -match '(?i)Windows\s+(7|8|8\.1|10|11|Vista)') -or $isClientOnlyBuild)) {
        if ($OsBuild -ge 22000 -or $OsCaption -match '(?i)Windows\s+11') { return "WIN11" }
        if ($OsBuild -ge 10240 -or $OsCaption -match '(?i)Windows\s+10') { return "WIN10" }
        if ($OsBuild -ge 9200  -or $OsCaption -match '(?i)Windows\s+8')  { return "WIN81" }
        return "WIN7SP1"
    }
    if ($OsBuild -ge 26000 -or $OsCaption -match '2025') { return "WS2025" }
    if ($OsBuild -ge 20348 -or $OsCaption -match '2022') { return "WS2022" }
    if ($OsBuild -ge 17763 -or $OsCaption -match '2019') { return "WS2019" }
    if ($OsBuild -ge 14393 -or $OsCaption -match '2016') { return "WS2016" }
    return "WS2012R2"
}

function Get-SPOfficialMicrosoftServerOsCodes {
    [CmdletBinding()]
    param([string]$EditionCode = "SPF2013")
    $edUpper = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    switch ($edUpper) {
        "SPF2010" { return @("WS2012R2") }
        "SPS2010" { return @("WS2012R2") }
        "SPF2013" { return @("WS2012R2", "WS2016") }
        "SPS2013" { return @("WS2012R2", "WS2016") }
        "SPS2016" { return @("WS2012R2", "WS2016", "WS2019") }
        "SPS2019" { return @("WS2016", "WS2019", "WS2022") }
        "SPSSE"   { return @("WS2019", "WS2022", "WS2025") }
        default   { return @() }
    }
}

function Get-SPLicenseComplianceAssessment {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$EditionCode = "SPF2013",
        [string]$ModeInput = "",
        [string]$UiCulture = "en-US"
    )
    $isPl = ($UiCulture -like "pl*")
    $osInfo = Get-SPOsInfo -OsCode $OsCode
    $edInfo = Get-SPEditionInfo -EditionCode $EditionCode
    $osUpper = if ($osInfo -and $osInfo.Code) { [string]$osInfo.Code.ToUpper() } elseif (-not [string]::IsNullOrWhiteSpace($OsCode)) { $OsCode.Trim().ToUpper() } else { "WS2012R2" }
    $edUpper = if ($edInfo -and $edInfo.Code) { [string]$edInfo.Code.ToUpper() } elseif (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $edTitle = if ($edInfo -and $edInfo.ShortTitle) { [string]$edInfo.ShortTitle } else { $edUpper }
    $osTitle = if ($osInfo) { if ($isPl) { [string]$osInfo.TitlePl } else { [string]$osInfo.TitleEn } } else { $osUpper }

    $modeNum = ""
    if (-not [string]::IsNullOrWhiteSpace($ModeInput)) {
        $mTrim = $ModeInput.Trim().ToLower()
        if ($mTrim -in @("1", "complete")) { $modeNum = "1" }
        elseif ($mTrim -in @("2", "standalone", "stand-alone")) { $modeNum = "2" }
        elseif ($mTrim -in @("3", "singleserverfarm", "single-server-farm")) { $modeNum = "3" }
    }
    $effScopeMode = if ($modeNum -eq "2") { "MODE2" } else { "FARM" }

    $isConsumer = [bool](($osInfo -and $osInfo.IsConsumer) -or ($osUpper -in @("WIN7SP1", "WIN81", "WIN10", "WIN11", "WINCLIENT")))
    $officialSrvCodes = @(Get-SPOfficialMicrosoftServerOsCodes -EditionCode $edUpper)
    $outsideServerMatrix = ((-not $isConsumer) -and ($officialSrvCodes -notcontains $osUpper))
    $isFoundation = ($edUpper -in @("SPF2010", "SPF2013"))
    $usesDbWrapBypass = (($modeNum -eq "2") -and ($edUpper -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")))

    $reasonsPl = New-Object System.Collections.Generic.List[string]
    $reasonsEn = New-Object System.Collections.Generic.List[string]

    if ($isConsumer) {
        $reasonsPl.Add("Licencja klienckiego systemu $osTitle (EULA Windows Client) zabrania wykorzystywania stacji roboczej jako wielodost$([char]0x0119)pnego lub produkcyjnego serwera aplikacji.")
        $reasonsEn.Add("The client operating system license for $osTitle (Windows Client EULA) prohibits using a workstation as a multi-user or production application server.")
        if ($isFoundation) {
            $reasonsPl.Add("$edTitle NIE jest darmowym oprogramowaniem typu freeware — prawnie stanowi oprogramowanie dodatkowe (Supplemental Software) wymagaj$([char]0x0105)ce posiadania wa$([char]0x017C)nej licencji systemu Windows Server (oraz CAL) lub subskrypcji deweloperskiej MSDN / Visual Studio.")
            $reasonsEn.Add("$edTitle is NOT standalone freeware — Microsoft licenses it strictly as Supplemental Software requiring a valid Windows Server license (and CALs) or an MSDN / Visual Studio developer subscription.")
        }
        if ($edUpper -in @("SPF2013", "SPS2013")) {
            $reasonsPl.Add("W linii SharePoint 2013 instalacja na systemie klienckim wykorzystuje nieudokumentowan$([char]0x0105) flag$([char]0x0119) ALLOWINSTALLONWINDOWSCLIENT=True oraz bezpo$([char]0x015B)rednie wywo$([char]0x0142)anie instalator$([char]0x00F3)w MSI/MSP pakiet$([char]0x00F3)w j$([char]0x0119)zykowych z pomini$([char]0x0119)ciem blokady w setup.exe (klauzula MSLT o zakazie obchodzenia ogranicze$([char]0x0144) technicznych).")
            $reasonsEn.Add("For SharePoint 2013, client OS deployment relies on undocumented ALLOWINSTALLONWINDOWSCLIENT=True and direct MSI/MSP invocation for Language Packs bypassing setup.exe checks (MSLT clause against working around technical limitations).")
        } else {
            $reasonsPl.Add("Prze$([char]0x0142)$([char]0x0105)cznik AllowWindowsClientInstall=True w SharePoint 2010 by$([char]0x0142) udokumentowany przez Microsoft wy$([char]0x0142)$([char]0x0105)cznie dla jednoosobowego $([char]0x015B)rodowiska deweloperskiego na Windows 7 (niewspierany na Windows 8.1/10/11 i zabroniony w produkcji).")
            $reasonsEn.Add("SharePoint 2010's AllowWindowsClientInstall=True switch was documented by Microsoft solely for single-developer evaluation on Windows 7 (unsupported on Windows 8.1/10/11 and prohibited in production).")
        }
    } elseif ($outsideServerMatrix) {
        $offListStr = ($officialSrvCodes -join ", ")
        $reasonsPl.Add("System $osTitle wykracza poza oficjaln$([char]0x0105) macierz wsparcia i certyfikacji Microsoft dla $edTitle (oficjalne systemy Windows Server w katalogu: $offListStr) i wymaga technicznych obej$([char]0x015B)$([char]0x0107) kompatybilno$([char]0x015B)ci (m.in. kontrolera instalatora, shima ReOpenFile lub komponent$([char]0x00F3)w CLR 2.0 / PowerShell 2.0).")
        $reasonsEn.Add("$osTitle is outside Microsoft's official support and certification matrix for $edTitle (official Windows Server releases in catalog: $offListStr) and relies on compatibility workarounds/shims (setup controller, ReOpenFileShim, or CLR 2.0 / PowerShell 2.0 restoration).")
        if ($isFoundation) {
            $reasonsPl.Add("$edTitle wymaga wa$([char]0x017C)nej licencji systemu Windows Server oraz odpowiednich licencji dost$([char]0x0119)powych Windows Server CAL (nie jest samodzielnym oprogramowaniem freeware).")
            $reasonsEn.Add("$edTitle requires a valid Windows Server license and appropriate Windows Server CALs (it is not standalone freeware).")
        }
    }

    if ($usesDbWrapBypass) {
        $reasonsPl.Add("Tryb 2 (Stand-alone) stosuje tymczasowe mapowanie wersji instancji SQL Server Express w rejestrze (Set-SPSqlStandaloneRegistry.ps1 -> 10.50.6000.34), obchodz$([char]0x0105)ce blokad$([char]0x0119) starszej wersji SQL w programie dbwrap.exe.")
        $reasonsEn.Add("Mode 2 (Stand-alone) applies temporary SQL Server Express registry version bridging (Set-SPSqlStandaloneRegistry.ps1 -> 10.50.6000.34) to bypass dbwrap.exe's legacy SQL version check.")
    }

    $requiresOverride = ($isConsumer -or $outsideServerMatrix -or $usesDbWrapBypass)
    $summaryPl = if ($requiresOverride) {
        "[ZASTRZE$([char]0x017B)ENIE LICENCYJNE — WYMAGANE ODBLOKOWANIE] Wariant $edTitle na $osTitle wykracza poza standardow$([char]0x0105) macierz Microsoft (wymaga samodzielnego odkomentowania dyrektywy w config\license-override.ini oraz podania has$([char]0x0142)a odblokowuj$([char]0x0105)cego)."
    } else {
        "Oficjalnie wspierana kombinacja Microsoft ($edTitle na $osTitle)."
    }
    $summaryEn = if ($requiresOverride) {
        "[LICENSING RESTRICTION — UNLOCK REQUIRED] $edTitle on $osTitle falls outside Microsoft's standard support/licensing matrix (requires manually uncommenting the directive in config\license-override.ini and entering the unlock password)."
    } else {
        "Officially supported Microsoft combination ($edTitle on $osTitle)."
    }

    return [PSCustomObject]@{
        RequiresOverride            = [bool]$requiresOverride
        IsConsumerOs                = [bool]$isConsumer
        OutsideOfficialServerMatrix = [bool]$outsideServerMatrix
        UsesStandaloneDbWrapBypass  = [bool]$usesDbWrapBypass
        IsFoundationEdition         = [bool]$isFoundation
        OfficialServerOsCodes       = $officialSrvCodes
        OsCode                      = $osUpper
        EditionCode                 = $edUpper
        ModeNumber                  = $modeNum
        ScopeKey                    = "$osUpper|$edUpper|$effScopeMode"
        SummaryPl                   = $summaryPl
        SummaryEn                   = $summaryEn
        Summary                     = if ($isPl) { $summaryPl } else { $summaryEn }
        ReasonsPl                   = @($reasonsPl)
        ReasonsEn                   = @($reasonsEn)
        Reasons                     = @(if ($isPl) { $reasonsPl } else { $reasonsEn })
    }
}

function Test-SPOsEditionCompatibility {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$EditionCode = "SPF2013",
        [string]$UiCulture = "en-US",
        [string]$HostOsCaption = "",
        [int]$HostOsBuild = 0
    )
    $isPl = ($UiCulture -like "pl*")
    $osInfo = Get-SPOsInfo -OsCode $OsCode
    $edInfo = Get-SPEditionInfo -EditionCode $EditionCode
    $edUpper = if ($edInfo) { $edInfo.Code.ToUpper() } else { "SPF2013" }
    $edTitle = if ($edInfo) { [string]$edInfo.ShortTitle } else { $EditionCode }
    $osTitle = if ($isPl) { [string]$osInfo.TitlePl } else { [string]$osInfo.TitleEn }

    $allOs = @(Get-SPOsCatalog)
    $supportedOsObjs = @($allOs | Where-Object { $_.SupportedEditions -contains $edUpper })
    $supportedOsCodes = @($supportedOsObjs | ForEach-Object { [string]$_.Code })
    $supportedOsNamesList = @($supportedOsObjs | ForEach-Object { if ($isPl) { [string]$_.TitlePl } else { [string]$_.TitleEn } })
    $supportedOsNames = $supportedOsNamesList -join ", "

    $isSupported = ($osInfo.SupportedEditions -contains $edUpper)

    $licAssess = Get-SPLicenseComplianceAssessment -OsCode $OsCode -EditionCode $edUpper -UiCulture $UiCulture

    if ($isSupported) {
        if ($osInfo.IsConsumer -or $licAssess.OutsideOfficialServerMatrix) {
            $statusTxt = if ($isPl) {
                "[ZASTRZE$([char]0x017B)ENIE LICENCYJNE] Wariant $edTitle na $osTitle jest domy$([char]0x015B)lnie zablokowany (poza oficjaln$([char]0x0105) macierz$([char]0x0105) Microsoft MSLT). Odblokowanie na w$([char]0x0142)asn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107) wymaga odkomentowania linii w config\license-override.ini oraz has$([char]0x0142)a."
            } else {
                "[LICENSING RESTRICTION] $edTitle on $osTitle is locked by default (outside Microsoft's official MSLT matrix). Unlocking at your own responsibility requires uncommenting the directive in config\license-override.ini and entering the unlock password."
            }
            $detailTxt = $statusTxt
        } else {
            $fndNotePl = if ($licAssess.IsFoundationEdition) { " Uwaga: SharePoint Foundation wymaga wa$([char]0x017C)nej licencji systemu Windows Server oraz CAL." } else { "" }
            $fndNoteEn = if ($licAssess.IsFoundationEdition) { " Note: SharePoint Foundation requires a valid Windows Server license and CALs." } else { "" }
            $statusTxt = if ($isPl) {
                "Wspierana instalacja $edTitle. Wymagane role systemowe i pakiety prereq zostan$([char]0x0105) dobrane automatycznie.$fndNotePl"
            } else {
                "Supported installation of $edTitle. Required OS roles and prerequisites will be selected automatically.$fndNoteEn"
            }
            $detailTxt = $statusTxt
        }
    } else {
        if ($osInfo.IsConsumer) {
            $statusTxt = if ($isPl) {
                "[BRAK MO$([char]0x017B)LIWO$([char]0x015A)CI INSTALACJI] Brak mo$([char]0x017C)liwo$([char]0x015B)ci instalacji $edTitle na konsumenckim systemie $osTitle. Instalacja na systemach konsumenckich jest dost$([char]0x0119)pna dla SharePoint 2010 oraz SharePoint 2013 (Windows 7 SP1 / 8.1 / 10 / 11). Wymagany system dla ${edTitle}: $supportedOsNames."
            } else {
                "[INSTALLATION NOT POSSIBLE] $edTitle cannot be installed on consumer $osTitle. Consumer Windows installation is supported for SharePoint 2010 and SharePoint 2013 (Windows 7 SP1 / 8.1 / 10 / 11). Required OS for ${edTitle}: $supportedOsNames."
            }
        } else {
            $reasonPl = switch ($edUpper) {
                { $_ -in @("SPF2010", "SPS2010") } {
                    "SharePoint 2010 wymaga $([char]0x015B)rodowiska .NET 3.5 / CLR 2.0 oraz starszego stosu IIS/WCF i nie mo$([char]0x017C)e zosta$([char]0x0107) zainstalowany na $osTitle."
                }
                { $_ -in @("SPF2013", "SPS2013") } {
                    "SharePoint 2013 nie wspiera systemu $osTitle (obs$([char]0x0142)ugiwane wersje to Windows Server 2012 R2, 2016, 2019, 2022 oraz 2025)."
                }
                "SPS2016" {
                    "SharePoint Server 2016 nie wspiera systemu $osTitle (wymagany Windows Server 2012 R2, 2016, 2019, 2022 lub 2025)."
                }
                "SPS2019" {
                    "SharePoint Server 2019 nie wspiera systemu $osTitle (wymagany Windows Server 2016, 2019, 2022 lub 2025)."
                }
                "SPSSE" {
                    "SharePoint Server Subscription Edition nie wspiera systemu $osTitle (wymagany minimum Windows Server 2019, 2022 lub 2025)."
                }
                default {
                    "Wybrana wersja $edTitle jest niekompatybilna z systemem $osTitle."
                }
            }
            $reasonEn = switch ($edUpper) {
                { $_ -in @("SPF2010", "SPS2010") } {
                    "SharePoint 2010 requires .NET 3.5 / CLR 2.0 and legacy IIS/WCF components and cannot be installed on $osTitle."
                }
                { $_ -in @("SPF2013", "SPS2013") } {
                    "SharePoint 2013 is not supported on $osTitle (supported OS versions are Windows Server 2012 R2, 2016, 2019, 2022, and 2025)."
                }
                "SPS2016" {
                    "SharePoint Server 2016 is not supported on $osTitle (requires Windows Server 2012 R2, 2016, 2019, 2022, or 2025)."
                }
                "SPS2019" {
                    "SharePoint Server 2019 is not supported on $osTitle (requires Windows Server 2016, 2019, 2022, or 2025)."
                }
                "SPSSE" {
                    "SharePoint Server Subscription Edition is not supported on $osTitle (requires Windows Server 2019, 2022, or 2025)."
                }
                default {
                    "Selected edition $edTitle is not compatible with $osTitle."
                }
            }
            $statusTxt = if ($isPl) {
                "[BRAK MO$([char]0x017B)LIWO$([char]0x015A)CI INSTALACJI] $reasonPl Wspierane systemy dla ${edTitle}: $supportedOsNames."
            } else {
                "[INSTALLATION NOT POSSIBLE] $reasonEn Supported OS for ${edTitle}: $supportedOsNames."
            }
        }
        $detailTxt = $statusTxt
    }

    return [PSCustomObject]@{
        IsSupported      = $isSupported
        OsCode           = $osInfo.Code
        OsTitle          = $osTitle
        EditionCode      = $edUpper
        EditionTitle     = $edTitle
        SupportedOsCodes = $supportedOsCodes
        SupportedOsNames = $supportedOsNames
        Reason           = $statusTxt
        StatusText       = $statusTxt
        DetailText       = $detailTxt
    }
}

function Test-SPSxsBuildCompatibility {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$OsCode = "WS2012R2",
        [Parameter(Mandatory = $false)]
        [string]$SxsBuild = "",
        [Parameter(Mandatory = $false)]
        [int]$HostOsBuild = 0,
        [Parameter(Mandatory = $false)]
        [switch]$CheckHostBuild,
        [Parameter(Mandatory = $false)]
        [string]$UiCulture = "en-US",
        [Parameter(Mandatory = $false)]
        [string]$ConfigDir = ""
    )
    $isPl = ($UiCulture -like "pl*")
    $osInfo = Get-SPOsInfo -OsCode $OsCode -ConfigDir $ConfigDir
    $osTitle = if ($isPl) { [string]$osInfo.TitlePl } else { [string]$osInfo.TitleEn }
    $sxsProf = $osInfo.SxsProfile

    $sxsMode = if ($sxsProf -and $sxsProf.sxsMode) { [string]$sxsProf.sxsMode } else { "onDemandCab" }
    $sxsRequired = if ($sxsProf -and $null -ne $sxsProf.sxsRequired) { [bool]$sxsProf.sxsRequired } else { ($sxsMode -ne "builtIn") }
    $allowedBuilds = if ($sxsProf -and $sxsProf.allowedBaseBuilds) { @($sxsProf.allowedBaseBuilds | ForEach-Object { [int]$_ }) } else { @([int]$osInfo.DefaultBuild) }
    $rawEquivGroups = if ($sxsProf -and $sxsProf.PSObject.Properties["buildEquivalenceGroups"]) { $sxsProf.buildEquivalenceGroups } else { $null }

    $AreBuildsEquivalent = {
        param([int]$BuildA, [int]$BuildB)
        if ($BuildA -le 0 -or $BuildB -le 0) { return $false }
        if ($BuildA -eq $BuildB) { return $true }
        if ($null -ne $rawEquivGroups) {
            foreach ($grp in $rawEquivGroups) {
                if ($grp -is [System.Collections.IEnumerable] -and -not ($grp -is [string])) {
                    $intGrp = @($grp | ForEach-Object { [int]$_ })
                    if (($intGrp -contains $BuildA) -and ($intGrp -contains $BuildB)) {
                        return $true
                    }
                }
            }
            if ($rawEquivGroups.Count -gt 0 -and -not ($rawEquivGroups[0] -is [System.Collections.IEnumerable] -and -not ($rawEquivGroups[0] -is [string]))) {
                $flatGrp = @($rawEquivGroups | ForEach-Object { [int]$_ })
                if (($flatGrp -contains $BuildA) -and ($flatGrp -contains $BuildB)) {
                    return $true
                }
            }
        }
        return $false
    }

    # Parse base build from SxsBuild string (e.g. "10.0.19041.1", "6.3.9600.16384", "17763.1", "26100")
    $sxsBaseBuild = 0
    $trimmedSxs = if (-not [string]::IsNullOrWhiteSpace($SxsBuild)) { $SxsBuild.Trim() } else { "" }
    if ($trimmedSxs -match '^(?:6\.[123]|10\.0)\.(\d{4,5})(?:\.\d+)?$') {
        $sxsBaseBuild = [int]$matches[1]
    } elseif ($trimmedSxs -match '^(\d{4,5})(?:\.\d+)?$') {
        $cand = [int]$matches[1]
        if ($cand -ge 7600 -and $cand -le 39999) { $sxsBaseBuild = $cand }
    } elseif ($trimmedSxs -match '(?<!\d)(\d{4,5})(?:\.\d+)?') {
        $cand = [int]$matches[1]
        if ($cand -ge 7600 -and $cand -le 39999 -and $trimmedSxs -notmatch '^3\.5\.30729') {
            $sxsBaseBuild = $cand
        }
    }

    $expectedBuildText = if ($allowedBuilds.Count -gt 0) {
        ($allowedBuilds -join " / ")
    } else {
        [string]$osInfo.DefaultBuild
    }

    $isOsBuildMatch = $true
    if ($sxsBaseBuild -gt 0) {
        $matchedAllowed = $false
        foreach ($ab in $allowedBuilds) {
            if ((& $AreBuildsEquivalent $sxsBaseBuild $ab)) {
                $matchedAllowed = $true
                break
            }
        }
        $isOsBuildMatch = $matchedAllowed
    }

    $isHostBuildMatch = $true
    if (($CheckHostBuild -or $HostOsBuild -gt 0) -and $HostOsBuild -ge 7600) {
        # Verify whether HostOsBuild belongs to the target OS's allowed builds (if Checking against running Windows host)
        if ($CheckHostBuild) {
            if ($sxsMode -eq "builtIn") {
                $hostAllowed = $false
                foreach ($ab in $allowedBuilds) {
                    if ((& $AreBuildsEquivalent $HostOsBuild $ab)) { $hostAllowed = $true; break }
                }
                $isHostBuildMatch = $hostAllowed
            } elseif ($sxsBaseBuild -gt 0) {
                $isHostBuildMatch = (& $AreBuildsEquivalent $sxsBaseBuild $HostOsBuild)
            }
        } elseif ($sxsBaseBuild -gt 0) {
            # If HostOsBuild is provided and belongs to this OS's allowed builds, SxS must also be equivalent to HostOsBuild
            $hostBelongsToTargetOs = $false
            foreach ($ab in $allowedBuilds) {
                if ((& $AreBuildsEquivalent $HostOsBuild $ab)) { $hostBelongsToTargetOs = $true; break }
            }
            if ($hostBelongsToTargetOs) {
                $isHostBuildMatch = (& $AreBuildsEquivalent $sxsBaseBuild $HostOsBuild)
            }
        }
    }

    $isCompatible = ($isOsBuildMatch -and $isHostBuildMatch)
    $reason = ""
    if (-not $isOsBuildMatch) {
        $reason = if ($isPl) {
            "[SxS] Niezgodny build pakietu SxS ($sxsBaseBuild) z docelowym systemem $osTitle (wymagany build: $expectedBuildText)."
        } else {
            "[SxS] SxS package build ($sxsBaseBuild) does not match target OS $osTitle (expected build: $expectedBuildText)."
        }
    } elseif (-not $isHostBuildMatch) {
        $reason = if ($isPl) {
            "[SxS] Niezgodny build pakietu SxS ($sxsBaseBuild) z uruchomionym systemem Windows (Build $HostOsBuild)."
        } else {
            "[SxS] SxS package build ($sxsBaseBuild) does not match the running Windows host OS (Build $HostOsBuild)."
        }
    } else {
        $reason = if ($isPl) {
            "[OK] Build pakietu SxS zgodny z $osTitle."
        } else {
            "[OK] SxS package build compatible with $osTitle."
        }
    }

    return [PSCustomObject]@{
        OsCode            = $osInfo.Code
        OsTitle           = $osTitle
        SxsMode           = $sxsMode
        SxsRequired       = $sxsRequired
        IsBuiltIn         = ($sxsMode -eq "builtIn")
        SxsBuildInput     = $SxsBuild
        SxsBaseBuild      = $sxsBaseBuild
        AllowedBaseBuilds = $allowedBuilds
        ExpectedBuild     = [string]$osInfo.DefaultBuild
        ExpectedBuildText = $expectedBuildText
        HostOsBuild       = $HostOsBuild
        IsOsBuildMatch    = $isOsBuildMatch
        IsHostBuildMatch  = $isHostBuildMatch
        IsCompatible      = $isCompatible
        BuildMismatch     = (-not $isCompatible)
        Reason            = $reason
    }
}

function Get-SPOsRolePackageDefinitions {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$EditionCode = "SPF2013"
    )
    $effOs   = Resolve-SPOsCode -OsCode $OsCode
    $edUpper = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $matInfo = Get-SPPipelineExceptionMatrix -EditionCode $edUpper -OsCode $effOs
    $isSp2010 = if ($matInfo -and $matInfo.EditionProfile -and $matInfo.EditionProfile.generation) { ([string]$matInfo.EditionProfile.generation -eq "2010") } else { ($edUpper -in @("SPF2010", "SPS2010")) }
    $isDotNet45Only = if ($matInfo -and $matInfo.EditionProfile -and $null -ne $matInfo.EditionProfile.requiresDotNet35) { (-not [bool]$matInfo.EditionProfile.requiresDotNet35) } else { ($edUpper -eq "SPSSE") }
    $reqWif         = if ($matInfo -and $matInfo.EditionProfile -and $null -ne $matInfo.EditionProfile.requiresWif) { [bool]$matInfo.EditionProfile.requiresWif } else { ($edUpper -ne "SPSSE") }
    $reqIis6Compat  = if ($matInfo -and $matInfo.EditionProfile -and $null -ne $matInfo.EditionProfile.requiresIis6Compat) { [bool]$matInfo.EditionProfile.requiresIis6Compat } else { ($edUpper -ne "SPSSE") }
    $hasLegacyIisSnapIn = if ($matInfo -and $matInfo.OsException -and $null -ne $matInfo.OsException.hasIisLegacyMgmtConsole) { [bool]$matInfo.OsException.hasIisLegacyMgmtConsole } else { ($effOs -notin @("WS2025", "WIN11")) }
    $hasRoleAppServer   = if ($matInfo -and $matInfo.OsException -and $null -ne $matInfo.OsException.hasRoleAppServer) { [bool]$matInfo.OsException.hasRoleAppServer } else { ($effOs -eq "WS2012R2") }
    $hasRoleWif         = if ($matInfo -and $matInfo.OsException -and $null -ne $matInfo.OsException.hasRoleWif) { [bool]$matInfo.OsException.hasRoleWif } else { ($effOs -ne "WIN7SP1") }
    $hasRoleMediaFound  = if ($matInfo -and $matInfo.OsException -and $null -ne $matInfo.OsException.hasRoleMediaFoundation) { [bool]$matInfo.OsException.hasRoleMediaFoundation } else { ($effOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022")) }
    $reqMediaFound      = if ($matInfo -and $matInfo.EditionProfile -and $null -ne $matInfo.EditionProfile.requiresMediaFoundation) { [bool]$matInfo.EditionProfile.requiresMediaFoundation } else { (-not $isSp2010 -and $edUpper -ne "SPSSE") }

    $packages = New-Object System.Collections.Generic.List[hashtable]
    $rawRoleList = if ($matInfo -and $matInfo.RawMatrix -and $matInfo.RawMatrix.PSObject.Properties["osRolePackages"] -and $matInfo.RawMatrix.osRolePackages) {
        @($matInfo.RawMatrix.osRolePackages)
    } else {
        @()
    }

    foreach ($rp in $rawRoleList) {
        if (-not $rp -or -not $rp.key) { continue }
        if ($rp.PSObject.Properties["requiresHasRoleAppServer"] -and [bool]$rp.requiresHasRoleAppServer -and (-not $hasRoleAppServer)) {
            continue
        }
        if (($rp.PSObject.Properties["requiresHasRoleWif"] -and [bool]$rp.requiresHasRoleWif -and (-not $hasRoleWif)) -or ($rp.PSObject.Properties["requiresWif"] -and [bool]$rp.requiresWif -and (-not $reqWif))) {
            continue
        }
        if ($rp.PSObject.Properties["requiresMediaFoundation"] -and [bool]$rp.requiresMediaFoundation -and (-not ($reqMediaFound -and $hasRoleMediaFound))) {
            continue
        }

        $verTpl  = [string]$rp.versionTemplate
        $namePl  = [string]$rp.namePl
        $nameEn  = [string]$rp.nameEn
        $phasePl = if ($rp.phasePl) { [string]$rp.phasePl } else { "Role serwera" }
        $phaseEn = if ($rp.phaseEn) { [string]$rp.phaseEn } else { "Server Roles" }
        $sizeMb  = if ($null -ne $rp.installedSizeMb) { [double]$rp.installedSizeMb } else { 25.0 }
        $winFeat = @($rp.windowsFeatures | ForEach-Object { [string]$_ })
        $chkFeat = @($rp.primaryCheckFeatures | ForEach-Object { [string]$_ })
        $dismFeat= @($rp.dismFeatures | ForEach-Object { [string]$_ })

        # Windows 7 SP1 (NT 6.1 CBS) only exposes .NET 3.5 IIS/WCF DISM feature names (no *45 CBS features;
        # .NET 4.x ASP.NET and WCF handlers are registered via aspnet_regiis.exe / ServiceModelReg.exe).
        if (($isSp2010 -or $effOs -eq "WIN7SP1") -and $rp.PSObject.Properties["sp2010Variant"] -and $rp.sp2010Variant) {
            $v = $rp.sp2010Variant
            if ($isSp2010) {
                if ($v.versionTemplate)      { $verTpl  = [string]$v.versionTemplate }
                if ($v.namePl)               { $namePl  = [string]$v.namePl }
                if ($v.nameEn)               { $nameEn  = [string]$v.nameEn }
                if ($null -ne $v.installedSizeMb) { $sizeMb = [double]$v.installedSizeMb }
            }
            if ($v.windowsFeatures)      { $winFeat = @($v.windowsFeatures | ForEach-Object { [string]$_ }) }
            if ($v.primaryCheckFeatures) { $chkFeat = @($v.primaryCheckFeatures | ForEach-Object { [string]$_ }) }
            if ($v.dismFeatures)         { $dismFeat= @($v.dismFeatures | ForEach-Object { [string]$_ }) }
        }
        elseif ($isDotNet45Only -and $rp.PSObject.Properties["dotNet45OnlyVariant"] -and $rp.dotNet45OnlyVariant) {
            $v45 = $rp.dotNet45OnlyVariant
            if ($v45.versionTemplate)      { $verTpl  = [string]$v45.versionTemplate }
            if ($v45.namePl)               { $namePl  = [string]$v45.namePl }
            if ($v45.nameEn)               { $nameEn  = [string]$v45.nameEn }
            if ($null -ne $v45.installedSizeMb) { $sizeMb = [double]$v45.installedSizeMb }
            if ($v45.windowsFeatures)      { $winFeat = @($v45.windowsFeatures | ForEach-Object { [string]$_ }) }
            if ($v45.primaryCheckFeatures) { $chkFeat = @($v45.primaryCheckFeatures | ForEach-Object { [string]$_ }) }
            if ($v45.dismFeatures)         { $dismFeat= @($v45.dismFeatures | ForEach-Object { [string]$_ }) }
        }
        if ((-not $reqIis6Compat) -and $rp.PSObject.Properties["spseVariant"] -and $rp.spseVariant) {
            $vSe = $rp.spseVariant
            if ($vSe.versionTemplate)      { $verTpl  = [string]$vSe.versionTemplate }
            if ($vSe.namePl)               { $namePl  = [string]$vSe.namePl }
            if ($vSe.nameEn)               { $nameEn  = [string]$vSe.nameEn }
            if ($null -ne $vSe.installedSizeMb) { $sizeMb = [double]$vSe.installedSizeMb }
            if ($vSe.windowsFeatures)      { $winFeat = @($vSe.windowsFeatures | ForEach-Object { [string]$_ }) }
            if ($vSe.primaryCheckFeatures) { $chkFeat = @($vSe.primaryCheckFeatures | ForEach-Object { [string]$_ }) }
            if ($vSe.dismFeatures)         { $dismFeat= @($vSe.dismFeatures | ForEach-Object { [string]$_ }) }
        }
        elseif ((-not $hasLegacyIisSnapIn) -and $rp.PSObject.Properties["noLegacySnapInVariant"] -and $rp.noLegacySnapInVariant) {
            $nv = $rp.noLegacySnapInVariant
            if ($nv.windowsFeatures) { $winFeat  = @($nv.windowsFeatures | ForEach-Object { [string]$_ }) }
            if ($nv.dismFeatures)    { $dismFeat = @($nv.dismFeatures | ForEach-Object { [string]$_ }) }
        }

        $verExpanded = $verTpl.Replace("{os}", $effOs).Replace("{edition}", $edUpper)

        $packages.Add(@{
            Key                  = [string]$rp.key
            Category             = if ($rp.category) { [string]$rp.category } else { "os_roles" }
            Version              = $verExpanded
            NamePl               = $namePl
            NameEn               = $nameEn
            PhasePl              = $phasePl
            PhaseEn              = $phaseEn
            InstalledSizeMb      = $sizeMb
            WindowsFeatures      = $winFeat
            PrimaryCheckFeatures = $chkFeat
            DismFeatures         = $dismFeat
        })
    }

    return $packages.ToArray()
}

if ($null -eq $script:CachedWindowsSystemsCatalog -or $script:CachedWindowsSystemsCatalog -isnot [hashtable]) {
    $script:CachedWindowsSystemsCatalog = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}
if ($null -eq $script:CachedInstallationStepsSchema -or $script:CachedInstallationStepsSchema -isnot [hashtable]) {
    $script:CachedInstallationStepsSchema = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}
if ($null -eq $script:CachedPipelineExceptionMatrix -or $script:CachedPipelineExceptionMatrix -isnot [hashtable]) {
    $script:CachedPipelineExceptionMatrix = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}
if ($null -eq $script:CachedInstallationSteps -or $script:CachedInstallationSteps -isnot [hashtable]) {
    $script:CachedInstallationSteps = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}

function Get-SPWindowsSystemsCatalog {
    [CmdletBinding()]
    param([string]$ConfigDir = "")
    $cfgRoot = if (-not [string]::IsNullOrWhiteSpace($ConfigDir) -and (Test-Path -LiteralPath $ConfigDir)) {
        (Remove-SPProviderPrefix -InputPath $ConfigDir).TrimEnd('\')
    } else {
        Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) "config"
    }
    if ($script:CachedWindowsSystemsCatalog.ContainsKey($cfgRoot)) {
        return $script:CachedWindowsSystemsCatalog[$cfgRoot]
    }
    $winJsonPath = Join-Path $cfgRoot "windows-systems.json"
    if (Test-Path -LiteralPath $winJsonPath -ErrorAction SilentlyContinue) {
        try {
            $raw = [System.IO.File]::ReadAllText($winJsonPath, [System.Text.Encoding]::UTF8)
            $parsed = ConvertFrom-Json -InputObject $raw -ErrorAction Stop
            $script:CachedWindowsSystemsCatalog[$cfgRoot] = $parsed
            return $parsed
        } catch { $null = $_ }
    }
    return $null
}

function Get-SPPipelineExceptionMatrix {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        [string]$OsCode = "WS2012R2",
        [Alias("ModeNumber", "InstallMode", "Mode")]
        [string]$ModeInput = "2",
        [string]$ConfigDir = "",
        [Alias("RootPath")]
        [string]$ProjectRoot = ""
    )
    if ([string]::IsNullOrWhiteSpace($ConfigDir)) {
        if (-not [string]::IsNullOrWhiteSpace($ProjectRoot)) {
            $ConfigDir = Join-Path $ProjectRoot "config"
        } elseif ($PSScriptRoot) {
            $candRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
            $candCfg  = Join-Path $candRoot "config"
            if (Test-Path -LiteralPath $candCfg -ErrorAction SilentlyContinue) {
                $ConfigDir = $candCfg
            }
        }
    }
    $edUpper  = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $effOs    = Resolve-SPOsCode -OsCode $OsCode
    $modeName = ConvertTo-SPInstallModeName -ModeInput $ModeInput
    $effMode  = switch ($modeName) {
        "complete"         { "1" }
        "standalone"       { "2" }
        "singleserverfarm" { "3" }
        default            { "2" }
    }

    $matCacheKey = "$ConfigDir|$edUpper|$effOs|$effMode"
    if ($script:CachedPipelineExceptionMatrix -and $script:CachedPipelineExceptionMatrix.ContainsKey($matCacheKey)) {
        return $script:CachedPipelineExceptionMatrix[$matCacheKey]
    }

    $winCat = Get-SPWindowsSystemsCatalog -ConfigDir $ConfigDir
    $mat = if ($winCat -and $winCat.PSObject.Properties["pipelineExceptionMatrix"]) { $winCat.pipelineExceptionMatrix } else { $null }

    $edProf   = if ($mat -and $mat.editionProfiles -and $mat.editionProfiles.PSObject.Properties[$edUpper]) { $mat.editionProfiles.$edUpper } else { $null }
    $modeProf = if ($mat -and $mat.modeProfiles    -and $mat.modeProfiles.PSObject.Properties[$modeName])   { $mat.modeProfiles.$modeName }   else { $null }
    $osExc    = if ($mat -and $mat.osExceptions    -and $mat.osExceptions.PSObject.Properties[$effOs])      { $mat.osExceptions.$effOs }      else { $null }

    $exclSet = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
    if ($osExc -and $osExc.excludedSteps) {
        foreach ($stId in $osExc.excludedSteps) { if ($stId) { $null = $exclSet.Add([string]$stId) } }
    }
    if ($modeProf -and $modeProf.excludedSteps) {
        foreach ($stId in $modeProf.excludedSteps) { if ($stId) { $null = $exclSet.Add([string]$stId) } }
    }
    # Mode 2 (standalone): dbwrap.exe registry spoof/restore is only used by SP2010 and SP2013
    $usesDbwrap = if ($edProf -and $null -ne $edProf.usesLegacyDbwrapStandalone) { [bool]$edProf.usesLegacyDbwrapStandalone } else { ($edUpper -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) }
    if ($modeName -ne "standalone" -or (-not $usesDbwrap)) {
        $null = $exclSet.Add("sql-standalone-reg-spoof")
        $null = $exclSet.Add("sql-standalone-reg-restore")
    }
    # Server Media Foundation is only required when both Edition and OS require/support it
    $reqMedia = if ($edProf -and $null -ne $edProf.requiresMediaFoundation) { [bool]$edProf.requiresMediaFoundation } else { ($edUpper -notin @("SPF2010", "SPS2010", "SPSSE")) }
    $hasMedia = if ($osExc  -and $null -ne $osExc.hasRoleMediaFoundation)   { [bool]$osExc.hasRoleMediaFoundation }   else { ($effOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022")) }
    if (-not ($reqMedia -and $hasMedia)) {
        $null = $exclSet.Add("role-media-foundation")
    }
    # .NET Framework 3.5 & WIF 3.5 are not required by SharePoint Server Subscription Edition (SPSSE)
    $reqNet35 = if ($edProf -and $null -ne $edProf.requiresDotNet35) { [bool]$edProf.requiresDotNet35 } else { ($edUpper -ne "SPSSE") }
    if (-not $reqNet35) {
        $null = $exclSet.Add("enable-netfx35")
    }
    $reqWifStep = if ($edProf -and $null -ne $edProf.requiresWif) { [bool]$edProf.requiresWif } else { ($edUpper -ne "SPSSE") }
    if (-not $reqWifStep) {
        $null = $exclSet.Add("role-wif")
    }

    # Build SQL Server Target Profile from Edition Profile + OS Exception sqlEngine
    $sqlEng = if ($osExc -and $osExc.PSObject.Properties["sqlEngine"] -and $osExc.sqlEngine) { $osExc.sqlEngine } else { $null }
    $osFamily = if ($osExc -and $osExc.osFamily) { [string]$osExc.osFamily } else {
        switch ($effOs) {
            { $_ -in @("WIN7SP1", "WIN81", "WIN10", "WIN11") } { "winclient" }
            "WS2012R2"                                         { "ws2012r2" }
            "WS2016"                                           { "ws2016" }
            default                                            { "ws2019plus" }
        }
    }
    $sqlTier = if ($edProf -and $edProf.sqlTier) { [string]$edProf.sqlTier } elseif ($edUpper -in @("SPF2010", "SPF2013")) { "Express" } else { "Full" }
    $isFoundation = ($sqlTier -eq "Express")
    $requiresLocalSql = if ($modeProf -and $null -ne $modeProf.requiresLocalSql) { [bool]$modeProf.requiresLocalSql } else { ($modeName -ne "complete") }
    $edReqSqlKey = if ($edProf -and $null -ne $edProf.requiresSqlProductKey) { [bool]$edProf.requiresSqlProductKey } else { (-not $isFoundation) }
    $requiresSqlKey = ($edReqSqlKey -and $requiresLocalSql)
    $defaultSqlKey = if ($edProf -and $edProf.defaultSqlProductKey) { [string]$edProf.defaultSqlProductKey } elseif ($isFoundation) { "11111-00000-00000-00000-00000" } else { "22222-00000-00000-00000-00000" }

    $sqlVersionYear = if ($sqlEng -and $sqlEng.versionYear) { [string]$sqlEng.versionYear } elseif ($osExc -and $osExc.sqlTargetYear) { [string]$osExc.sqlTargetYear } else {
        switch ($effOs) {
            "WIN7SP1"                    { "2014" }
            { $_ -in @("WIN81", "WS2012R2") } { "2017" }
            { $_ -in @("WIN10", "WS2016") }   { "2022" }
            default                           { "2025" }
        }
    }
    $sqlMajorVersion = if ($sqlEng -and $sqlEng.majorVersion) { [int]$sqlEng.majorVersion } else {
        switch ($sqlVersionYear) { "2014" { 12 } "2017" { 14 } "2022" { 16 } default { 17 } }
    }
    $instancePrefix = if ($sqlEng -and $sqlEng.instancePrefix) { [string]$sqlEng.instancePrefix } else { "MSSQL$sqlMajorVersion" }
    $rtmBuild       = if ($sqlEng -and $sqlEng.rtmBuild)       { [string]$sqlEng.rtmBuild }       else { "14.0.1000.169" }
    $cuBuild        = if ($sqlEng -and $sqlEng.cuBuild)        { [string]$sqlEng.cuBuild }        else { "14.0.3570.2" }
    $cuKb           = if ($sqlEng -and $sqlEng.cuKb)           { [string]$sqlEng.cuKb }           else { "KB5132746" }
    $cuCatalogId    = if ($sqlEng -and $sqlEng.cuCatalogId)    { [string]$sqlEng.cuCatalogId }    else { "sql2017-cu31-gdr-kb5132746" }
    $cuFileName     = if ($sqlEng -and $sqlEng.cuFileName)     { [string]$sqlEng.cuFileName }     else { "SQLServer2017-KB5132746-x64.exe" }
    $updLabelPl     = if ($sqlEng -and $sqlEng.cuLabelPl)      { [string]$sqlEng.cuLabelPl }      else { "CU31 + GDR $cuKb" }
    $updLabelEn     = if ($sqlEng -and $sqlEng.cuLabelEn)      { [string]$sqlEng.cuLabelEn }      else { $updLabelPl }

    $sqlDisplayPl = if ($sqlTier -eq "Express") {
        "SQL Server $sqlVersionYear Express with Advanced Services"
    } else {
        "SQL Server $sqlVersionYear (Pe$([char]0x0142)ny: Developer / Standard / Enterprise)"
    }
    $sqlDisplayEn = if ($sqlTier -eq "Express") {
        "SQL Server $sqlVersionYear Express with Advanced Services"
    } else {
        "SQL Server $sqlVersionYear (Full: Developer / Standard / Enterprise)"
    }

    $installerCatalogId = if ($sqlTier -eq "Express") {
        if ($sqlEng -and $sqlEng.expressCatalogId) { [string]$sqlEng.expressCatalogId } else { "sql${sqlVersionYear}-express-adv" }
    } else {
        if ($sqlEng -and $sqlEng.fullCatalogId) { [string]$sqlEng.fullCatalogId } else { "sql${sqlVersionYear}-full-iso" }
    }
    $installerFileName = if ($sqlTier -eq "Express") {
        if ($sqlEng -and $sqlEng.expressFileName) { [string]$sqlEng.expressFileName } else { "SQLEXPRADV_${sqlVersionYear}_x64_ENU.exe" }
    } else {
        if ($sqlEng -and $sqlEng.fullFileName) { [string]$sqlEng.fullFileName } else { "SQLServer${sqlVersionYear}-x64-ENU-Dev.iso" }
    }
    $unpackedFolderName = if ($sqlTier -eq "Express") {
        if ($sqlEng -and $sqlEng.expressUnpackedDir) { [string]$sqlEng.expressUnpackedDir } else { "SQLEXPR_${sqlVersionYear}_x64_ENU" }
    } else {
        if ($sqlEng -and $sqlEng.fullUnpackedDir) { [string]$sqlEng.fullUnpackedDir } else { "SQLFULL_${sqlVersionYear}_x64_ENU" }
    }

    $reqCompatLevel      = if ($edProf -and $edProf.sqlModelCompatLevel)    { [int]$edProf.sqlModelCompatLevel } else { 120 }
    $allowedCompatLevels = if ($edProf -and $edProf.sqlAllowedCompatLevels) { @($edProf.sqlAllowedCompatLevels | ForEach-Object { [int]$_ }) } else { @(110, 120) }
    $minSupportedSqlMajor= if ($edProf -and $edProf.sqlMinSupportedMajor)   { [int]$edProf.sqlMinSupportedMajor } else { 10 }
    $requiresLegacyCe    = if ($edProf -and $null -ne $edProf.sqlRequiresLegacyCe) { [bool]$edProf.sqlRequiresLegacyCe } else { ($edUpper -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) }
    $maxMemoryMb         = if ($edProf -and $edProf.sqlMaxMemoryMb)         { [int]$edProf.sqlMaxMemoryMb } else { 4096 }
    $tempDbFiles         = if ($sqlTier -eq "Express" -and $modeName -eq "standalone") { 2 } elseif ($osExc -and $osExc.isConsumer) { 2 } elseif ($effOs -in @("WIN7SP1", "WIN81", "WIN10", "WIN11")) { 2 } else { 4 }

    $setupCfgPath = if ($requiresLocalSql) {
        Resolve-SPStepConfigFile -StepObject "sql-install" -EditionCode $edUpper -ModeNumber $effMode -OsCode $effOs -ConfigDir $ConfigDir
    } else { "" }
    $optCfgPath = if ($requiresLocalSql) {
        Resolve-SPStepConfigFile -StepObject "sql-optimize" -EditionCode $edUpper -ModeNumber $effMode -OsCode $effOs -ConfigDir $ConfigDir
    } else { "" }
    $setupCfgRel = if ($setupCfgPath) { "config/sql/$(Split-Path -Leaf $setupCfgPath)" } else { "" }
    $optCfgRel   = if ($optCfgPath)   { "config/sql/$(Split-Path -Leaf $optCfgPath)" }   else { "" }

    $sqlProfileObj = [PSCustomObject]@{
        EditionCode              = $edUpper
        OsCode                   = $effOs
        OsFamily                 = $osFamily
        ModeNumber               = $effMode
        ModeName                 = $modeName
        RequiresLocalSql         = $requiresLocalSql
        NeedsLocalSql            = $requiresLocalSql
        IsFoundation             = $isFoundation
        SqlTier                  = $sqlTier
        RequiresSqlProductKey    = $requiresSqlKey
        RequiresProductKey       = $requiresSqlKey
        DefaultSqlProductKey     = $defaultSqlKey
        DefaultPid               = $defaultSqlKey
        SqlVersionYear           = $sqlVersionYear
        SqlYear                  = $sqlVersionYear
        SqlMajorVersion          = $sqlMajorVersion
        InstancePrefix           = $instancePrefix
        RtmBuild                 = $rtmBuild
        SqlRtmBuild              = $rtmBuild
        CuBuild                  = $cuBuild
        SqlTargetBuild           = $cuBuild
        CuKb                     = $cuKb
        UpdateHotfixId           = $cuKb
        CuCatalogId              = $cuCatalogId
        UpdateItemId             = $cuCatalogId
        CuFileName               = $cuFileName
        UpdateFileName           = $cuFileName
        UpdateLabelPl            = $updLabelPl
        UpdateLabelEn            = $updLabelEn
        UpdateStepNamePl         = "Aktualizacja SQL $sqlVersionYear ($updLabelPl)"
        UpdateStepNameEn         = "SQL $sqlVersionYear Update ($updLabelEn)"
        SqlDisplayName           = $sqlDisplayEn
        SqlDisplayNamePl         = $sqlDisplayPl
        SqlDisplayNameEn         = $sqlDisplayEn
        StepNamePl               = "$sqlDisplayPl (SHAREPOINT)"
        StepNameEn               = "$sqlDisplayEn (SHAREPOINT)"
        InstallerCatalogId       = $installerCatalogId
        InstallerItemId          = $installerCatalogId
        InstallerFileName        = $installerFileName
        DownloadFileName         = $installerFileName
        UnpackedFolderName       = $unpackedFolderName
        UnpackedFolder           = $unpackedFolderName
        RequiredModelCompatLevel = $reqCompatLevel
        AllowedModelCompatLevels = $allowedCompatLevels
        MinSupportedSqlMajor     = $minSupportedSqlMajor
        RequiresLegacyCE         = $requiresLegacyCe
        MaxMemoryMB              = $maxMemoryMb
        TempDbFiles              = $tempDbFiles
        SetupConfigPath          = $setupCfgPath
        InstallConfigRel         = $setupCfgRel
        OptimizeConfigPath       = $optCfgPath
        OptimizeConfigRel        = $optCfgRel
    }

    $matResultObj = [PSCustomObject]@{
        BaselineOs      = if ($mat -and $mat.baselineOs) { [string]$mat.baselineOs } else { "WS2012R2" }
        EditionCode     = $edUpper
        OsCode          = $effOs
        ModeName        = $modeName
        EditionProfile  = $edProf
        ModeProfile     = $modeProf
        OsException     = $osExc
        SqlProfile      = $sqlProfileObj
        ExcludedSteps   = @($exclSet)
        RawMatrix       = $mat
    }
    if ($script:CachedPipelineExceptionMatrix) {
        $script:CachedPipelineExceptionMatrix[$matCacheKey] = $matResultObj
    }
    return $matResultObj
}

function Get-SPInstallationStepsSchema {
    [CmdletBinding()]
    param([string]$ConfigDir = "")
    $cfgRoot = if (-not [string]::IsNullOrWhiteSpace($ConfigDir) -and (Test-Path -LiteralPath $ConfigDir)) {
        (Remove-SPProviderPrefix -InputPath $ConfigDir).TrimEnd('\')
    } else {
        Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) "config"
    }
    if ($script:CachedInstallationStepsSchema.ContainsKey($cfgRoot)) {
        return $script:CachedInstallationStepsSchema[$cfgRoot]
    }
    $stepsJsonPath = Join-Path $cfgRoot "installation-steps.json"
    if (Test-Path -LiteralPath $stepsJsonPath -ErrorAction SilentlyContinue) {
        try {
            $raw = [System.IO.File]::ReadAllText($stepsJsonPath, [System.Text.Encoding]::UTF8)
            $parsed = ConvertFrom-Json -InputObject $raw -ErrorAction Stop
            $script:CachedInstallationStepsSchema[$cfgRoot] = $parsed
            return $parsed
        } catch { $null = $_ }
    }
    return $null
}

function ConvertTo-SPInstallModeName {
    [CmdletBinding()]
    param([string]$ModeInput = "2")
    switch ($ModeInput.Trim().ToLower()) {
        { $_ -in @("1", "complete", "farm") }                 { return "complete" }
        { $_ -in @("2", "standalone", "auto") }               { return "standalone" }
        { $_ -in @("3", "singleserverfarm", "singleserver") } { return "singleserverfarm" }
        default                                               { return "standalone" }
    }
}

function Resolve-SPStepConfigFile {
    [CmdletBinding()]
    param(
        [Alias("Step")]
        $StepObject,
        [string]$EditionCode = "SPF2013",
        [Alias("Mode")]
        [string]$ModeNumber = "2",
        [string]$OsCode = "WS2012R2",
        [string]$ProductKey = "",
        [string]$KeyTier = "",
        [string]$ConfigDir = "",
        [string]$ProjectRoot = ""
    )
    if ([string]::IsNullOrWhiteSpace($ConfigDir) -and -not [string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ConfigDir = Join-Path $ProjectRoot "config"
    }
    $modeName = ConvertTo-SPInstallModeName -ModeInput $ModeNumber
    $edUpper  = if ($EditionCode) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $osUpper  = Resolve-SPOsCode -OsCode $OsCode

    # Determine keyTier ("none", "enterprise", or "standard") for Server editions
    $desiredTier = "none"
    $edInfo = Get-SPEditionInfo -EditionCode $edUpper
    if ($edInfo -and $edInfo.RequiresProductKey) {
        if (-not [string]::IsNullOrWhiteSpace($KeyTier) -and $KeyTier.Trim().ToLower() -in @("enterprise", "standard")) {
            $desiredTier = $KeyTier.Trim().ToLower()
        } else {
            $desiredTier = "enterprise"
            if (-not [string]::IsNullOrWhiteSpace($ProductKey) -and $edInfo.TrialKeys) {
                foreach ($tk in $edInfo.TrialKeys) {
                    if ($tk.Key -ieq $ProductKey.Trim() -and $tk.Tier) {
                        $desiredTier = $tk.Tier.Trim().ToLower()
                        break
                    }
                }
            }
        }
    }

    if ($StepObject -is [string] -and -not [string]::IsNullOrWhiteSpace($StepObject)) {
        $schema = Get-SPInstallationStepsSchema -ConfigDir $ConfigDir
        if ($schema -and $schema.steps) {
            $stepIdLookup = $StepObject.Trim()
            $foundDef = $schema.steps | Where-Object {
                $_.id -ieq $stepIdLookup -or
                (($stepIdLookup -like "lp-install-*" -or $stepIdLookup -ieq "sp-langpack") -and $_.id -eq "lp-install-{culture}")
            } | Select-Object -First 1
            if ($foundDef) {
                $StepObject = $foundDef
            }
        }
    }

    $cfgEntries = @()
    if ($StepObject) {
        if ($StepObject -is [hashtable] -and $StepObject.ContainsKey("ConfigFile") -and $StepObject["ConfigFile"]) {
            $cfgEntries = @($StepObject["ConfigFile"])
        } elseif ($StepObject.PSObject.Properties["configFile"] -and $StepObject.configFile) {
            $cfgEntries = @($StepObject.configFile)
        } elseif ($StepObject.PSObject.Properties["ConfigFile"] -and $StepObject.ConfigFile) {
            $cfgEntries = @($StepObject.ConfigFile)
        }
    }

    $matchedRelPath = ""
    foreach ($entry in $cfgEntries) {
        if (-not $entry) { continue }
        $spList   = @($entry.applyToSharePoint | ForEach-Object { ([string]$_).ToUpper() })
        $modeList = @($entry.applyToMode       | ForEach-Object { ([string]$_).ToLower() })
        $sysList  = @($entry.applyToSystem     | ForEach-Object { ([string]$_).ToUpper() })
        $tierVal  = if ($entry.keyTier) { ([string]$entry.keyTier).ToLower() } else { "none" }

        $spOk   = ($spList.Count -eq 0 -or ($spList -contains "ALL") -or ($spList -contains $edUpper))
        $modeOk = ($modeList.Count -eq 0 -or ($modeList -contains "all") -or ($modeList -contains $modeName))
        $sysOk  = ($sysList.Count -eq 0 -or ($sysList -contains "ALL") -or ($sysList -contains $osUpper))
        $tierOk = ($tierVal -eq "none" -or $tierVal -eq "any" -or $tierVal -eq $desiredTier)

        if ($spOk -and $modeOk -and $sysOk -and $tierOk) {
            $matchedRelPath = [string]$entry.path
            break
        }
    }

    # Fallback if exact tier/OS wasn't matched (except for SQL steps in complete mode, which intentionally have no config file)
    $rawStepId = if ($StepObject -is [string]) { $StepObject } elseif ($StepObject -is [hashtable] -and $StepObject["Id"]) { [string]$StepObject["Id"] } elseif ($StepObject -and $StepObject.PSObject.Properties["id"]) { [string]$StepObject.id } else { "" }
    $isSqlStep = ($rawStepId -in @("sql-install", "sql-optimize"))
    if ($isSqlStep -and $modeName -eq "complete") {
        return ""
    }

    if ([string]::IsNullOrWhiteSpace($matchedRelPath)) {
        foreach ($entry in $cfgEntries) {
            if (-not $entry) { continue }
            $spList   = @($entry.applyToSharePoint | ForEach-Object { ([string]$_).ToUpper() })
            $modeList = @($entry.applyToMode       | ForEach-Object { ([string]$_).ToLower() })
            if (($spList -contains $edUpper) -and ($modeList -contains $modeName)) {
                $matchedRelPath = [string]$entry.path
                break
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($matchedRelPath)) {
        if ($isSqlStep) {
            return ""
        }
        $shortDir = switch ($edUpper) {
            "SPF2010" { "spf-2010" }
            "SPS2010" { "sps-2010" }
            "SPF2013" { "spf-2013" }
            "SPS2013" { "sps-2013" }
            "SPS2016" { "sps-2016" }
            "SPS2019" { "sps-2019" }
            "SPSSE"   { "sps-se" }
            default   { "spf-2013" }
        }
        $isLangPackStep = ($rawStepId -in @("sp-langpack", "lp-install-{culture}") -or $rawStepId -like "lp-install-*")
        if ($isLangPackStep) {
            $lpClientSuffix = if ($osUpper -in @("WIN7SP1", "WIN81", "WIN10", "WIN11") -and $edUpper -in @("SPF2010", "SPS2010")) { "-winclient" } else { "" }
            $matchedRelPath = "config/$shortDir/$shortDir-langpack$lpClientSuffix.xml"
        } else {
            $tierSuffix = if ($desiredTier -in @("enterprise", "standard")) { "-$desiredTier" } else { "" }
            $clientSuffix = if ($osUpper -in @("WIN7SP1", "WIN81", "WIN10", "WIN11") -and $edUpper -in @("SPF2010", "SPS2010") -and $modeName -ne "complete") { "-winclient" } else { "" }
            $matchedRelPath = "config/$shortDir/$shortDir-$modeName$clientSuffix$tierSuffix.xml"
        }
    }

    $sep = [System.IO.Path]::DirectorySeparatorChar
    $normRel = $matchedRelPath.Replace('/', $sep).Replace('\', $sep)
    if (-not [string]::IsNullOrWhiteSpace($ConfigDir)) {
        $subRel = $normRel -replace '^config[/\\]', ''
        $candFull = Join-Path $ConfigDir $subRel
        if (Test-Path -LiteralPath $candFull -ErrorAction SilentlyContinue) {
            return $candFull
        }
    }
    return $normRel
}

function Get-SPSqlProductKeyCatalog {
    [CmdletBinding()]
    param(
        [switch]$IncludeExpress
    )
    $list = @(
        [PSCustomObject]@{
            Tier      = "Developer"
            Key       = "22222-00000-00000-00000-00000"
            IsDefault = $true
            LabelPl   = "Enterprise Developer / Developer Edition (domy$([char]0x015B)lny, pe$([char]0x0142)ne funkcje Dev/Test) - 22222-00000-00000-00000-00000"
            LabelEn   = "Enterprise Developer / Developer Edition (default, full Dev/Test features) - 22222-00000-00000-00000-00000"
        },
        [PSCustomObject]@{
            Tier      = "StandardDeveloper"
            Key       = "33333-00000-00000-00000-00000"
            IsDefault = $false
            LabelPl   = "Standard Developer Edition (SQL 2025 Dev/Test o profilu Standard) - 33333-00000-00000-00000-00000"
            LabelEn   = "Standard Developer Edition (SQL 2025 Standard profile Dev/Test) - 33333-00000-00000-00000-00000"
        },
        [PSCustomObject]@{
            Tier      = "Evaluation"
            Key       = "00000-00000-00000-00000-00000"
            IsDefault = $false
            LabelPl   = "Evaluation Trial (180 dni, pe$([char]0x0142)ny Enterprise) - 00000-00000-00000-00000-00000"
            LabelEn   = "Evaluation Trial (180-day full Enterprise) - 00000-00000-00000-00000-00000"
        }
    )
    if ($IncludeExpress) {
        $list += [PSCustomObject]@{
            Tier      = "Express"
            Key       = "11111-00000-00000-00000-00000"
            IsDefault = $false
            LabelPl   = "Express with Advanced Services / Full-Text (darmowy, wbudowany klucz) - 11111-00000-00000-00000-00000"
            LabelEn   = "Express with Advanced Services / Full-Text (free, built-in key) - 11111-00000-00000-00000-00000"
        }
    }
    return $list
}

function Get-SPInstallationSteps {
    [CmdletBinding()]
    param(
        [Alias("InstallMode", "Mode")]
        [string]$ModeNumber = "2",
        [Alias("TargetOs")]
        [string]$OsCode = "WS2012R2",
        [Alias("SelectedSpLanguages")]
        [string[]]$SelectedLanguages = @(),
        [string]$BaseLanguage = "en-US",
        [Alias("Culture")]
        [string]$UiCulture = "en-US",
        [string]$EditionCode = "SPF2013",
        [string]$ConfigDir = ""
    )

    $effMode  = if ($ModeNumber -in @("1", "2", "3")) { $ModeNumber } else { "2" }
    $effOs    = Resolve-SPOsCode -OsCode $OsCode
    $edUpper  = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $edLower  = $edUpper.ToLower()
    if ($effMode -eq "2" -and $edUpper -in @("SPS2016", "SPS2019", "SPSSE")) {
        $effMode = "3"
    }
    $modeName = ConvertTo-SPInstallModeName -ModeInput $effMode
    $baseCult = if (-not [string]::IsNullOrWhiteSpace($BaseLanguage)) { $BaseLanguage.Trim().ToLower() } else { "en-us" }
    $baseCultUpper = $baseCult.ToUpper()
    $isSp2010 = ($edUpper -in @("SPF2010", "SPS2010"))

    $rawSelNorm = New-Object System.Collections.Generic.List[string]
    foreach ($lKey in $SelectedLanguages) {
        if (-not [string]::IsNullOrWhiteSpace($lKey)) {
            $rawSelNorm.Add($lKey.Trim().ToLower())
        }
    }
    if ($rawSelNorm.Count -gt 1) { $rawSelNorm.Sort([System.StringComparer]::Ordinal) }
    $stepsCacheKey = "$ConfigDir|$edUpper|$effOs|$effMode|$baseCult|$($UiCulture.Trim().ToLower())|$([string]::Join(',', $rawSelNorm.ToArray()))"
    if ($script:CachedInstallationSteps -and $script:CachedInstallationSteps.ContainsKey($stepsCacheKey)) {
        $cachedArr = $script:CachedInstallationSteps[$stepsCacheKey]
        $clonedOut = New-Object System.Collections.Generic.List[object] ($cachedArr.Count)
        foreach ($stItem in $cachedArr) {
            if ($stItem -is [hashtable]) {
                $clonedOut.Add($stItem.Clone())
            } else {
                $clonedOut.Add($stItem)
            }
        }
        return $clonedOut.ToArray()
    }

    $tCurr = Get-SPLanguageStrings -Culture $UiCulture
    $tPl   = Get-SPLanguageStrings -Culture "pl-PL"
    $tEn   = Get-SPLanguageStrings -Culture "en-US"

    $edObjForSteps    = Get-SPEditionInfo -EditionCode $edUpper
    $spFolderForSteps = if ($edObjForSteps -and $edObjForSteps.FolderName) { [string]$edObjForSteps.FolderName } else { "SharePointFundation2013" }
    $matInfo          = Get-SPPipelineExceptionMatrix -EditionCode $edUpper -OsCode $effOs -ModeInput $effMode -ConfigDir $ConfigDir
    $sqlProfile       = if ($matInfo) { $matInfo.SqlProfile } else { $null }
    $edMatProfile     = if ($matInfo) { $matInfo.EditionProfile } else { $null }
    $osMatException   = if ($matInfo) { $matInfo.OsException } else { $null }
    $matrixExclSet    = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
    if ($matInfo -and $matInfo.ExcludedSteps) {
        foreach ($exId in $matInfo.ExcludedSteps) { if ($exId) { $null = $matrixExclSet.Add([string]$exId) } }
    }

    $edSupCults = Get-SPEditionSupportedCultures -EditionCode $edUpper
    $supLpMap   = if ($edSupCults -and $edSupCults.SupportedCultureMap) { $edSupCults.SupportedCultureMap } else { $null }
    $lpLangs = New-Object System.Collections.Generic.List[string]
    foreach ($l in $SelectedLanguages) {
        if (-not [string]::IsNullOrWhiteSpace($l)) {
            $lc = $l.Trim().ToLower()
            if ($lc -and $lc -ne $baseCult -and -not $lpLangs.Contains($lc)) {
                if (-not $supLpMap -or $supLpMap.Count -eq 0 -or $supLpMap.ContainsKey($lc)) {
                    $lpLangs.Add($lc)
                }
            }
        }
    }
    $proofingLangs = if ($edUpper -in @("SPF2013", "SPS2013")) {
        @(Get-SPRequiredProofingCultures -BaseLanguage $baseCult -SelectedLanguages $lpLangs.ToArray() -EditionCode $edUpper)
    } else {
        @()
    }

    $GetStepField = {
        param($StringsObj, [string]$LookupKey, [string]$FieldName, [string]$FormatArg = "")
        if ([string]::IsNullOrWhiteSpace($LookupKey)) { return "" }
        if ($StringsObj -and $StringsObj.PSObject.Properties['Steps'] -and $StringsObj.Steps.PSObject.Properties[$LookupKey]) {
            $entry = $StringsObj.Steps.$LookupKey
            if ($entry -is [string]) {
                if ($FieldName -eq "Name" -and -not [string]::IsNullOrWhiteSpace($entry)) {
                    if (-not [string]::IsNullOrEmpty($FormatArg) -and $entry -match '\{0\}') {
                        return [string]::Format($entry, $FormatArg)
                    }
                    return $entry
                }
                return ""
            }
            if ($entry -and $entry.PSObject.Properties[$FieldName] -and -not [string]::IsNullOrWhiteSpace([string]$entry.$FieldName)) {
                $val = [string]$entry.$FieldName
                if (-not [string]::IsNullOrEmpty($FormatArg) -and $val -match '\{0\}') {
                    return [string]::Format($val, $FormatArg)
                }
                return $val
            }
        }
        return ""
    }

    $schema = Get-SPInstallationStepsSchema -ConfigDir $ConfigDir
    if (-not $schema -or -not $schema.steps) {
        return @()
    }

    # Build OS role metadata lookup from Get-SPOsRolePackageDefinitions
    $roleMetaMap = @{}
    foreach ($rp in @(Get-SPOsRolePackageDefinitions -OsCode $effOs -EditionCode $edUpper)) {
        if ($rp -and $rp.Key) { $roleMetaMap[[string]$rp.Key] = $rp }
    }

    # ==========================================================================
    # STEP 1..4: FILTERING & LANGUAGE EXPANSION PIPELINE
    # Order: 0. Exception Matrix -> 1. applyToSharePoint -> 2. applyToSystem -> 3. applyToMode -> 4. applyToLanguage
    # ==========================================================================
    $filteredCandidates = New-Object System.Collections.Generic.List[hashtable]

    foreach ($rawDef in $schema.steps) {
        if (-not $rawDef) { continue }

        # 0. Filter by Declarative OS/Edition/Mode Exception Matrix
        if ($rawDef.id -and $matrixExclSet.Contains([string]$rawDef.id)) {
            continue
        }

        # 1. Filter by applyToSharePoint (case-insensitive -contains without pipeline overhead)
        $spTargets = $rawDef.applyToSharePoint
        if ($spTargets -and $spTargets.Count -gt 0 -and ($spTargets -notcontains "ALL") -and ($spTargets -notcontains $edUpper)) {
            continue
        }

        # 2. Filter by applyToSystem
        $sysTargets = $rawDef.applyToSystem
        if ($sysTargets -and $sysTargets.Count -gt 0 -and ($sysTargets -notcontains "ALL") -and ($sysTargets -notcontains $effOs)) {
            continue
        }

        # 3. Filter by applyToMode
        $modeTargets = $rawDef.applyToMode
        if ($modeTargets -and $modeTargets.Count -gt 0 -and ($modeTargets -notcontains "all") -and ($modeTargets -notcontains $modeName) -and ($modeTargets -notcontains $effMode)) {
            continue
        }

        # 4. Filter & expand by applyToLanguage
        $langMode = if ($rawDef.applyToLanguage) { ([string]$rawDef.applyToLanguage).ToLower() } else { "all" }
        $culturesToExpand = @("")
        if ($langMode -eq "selected") {
            if ($lpLangs.Count -eq 0) { continue }
            $culturesToExpand = $lpLangs.ToArray()
        } elseif ($langMode -eq "proofing") {
            if ($proofingLangs.Count -eq 0) { continue }
            $culturesToExpand = $proofingLangs
        } elseif ($rawDef.id -eq "prep-proofing-cabs" -and $proofingLangs.Count -eq 0) {
            continue
        }

        foreach ($expCult in $culturesToExpand) {
            $expCultLower = if ($expCult) { $expCult.ToLower() } else { "" }
            $expCultUpper = if ($expCult) { $expCult.ToUpper() } else { "" }

            if ($rawDef.id -eq "prep-lp-sp1-mark2-{culture}" -and (-not (Test-SP2013CultureHasLpSp1Mark2 -EditionCode $edUpper -Culture $expCultLower))) {
                continue
            }

            $stepId = ([string]$rawDef.id).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)

            # Resolve Category (supporting categoryByEdition and categoryBySystem)
            $catVal = [string]$rawDef.category
            if ($rawDef.PSObject.Properties["categoryByEdition"] -and $rawDef.categoryByEdition -and $rawDef.categoryByEdition.PSObject.Properties[$edUpper]) {
                $catVal = [string]$rawDef.categoryByEdition.$edUpper
            }
            if ($rawDef.PSObject.Properties["categoryBySystem"] -and $rawDef.categoryBySystem -and $rawDef.categoryBySystem.PSObject.Properties[$effOs]) {
                $catVal = [string]$rawDef.categoryBySystem.$effOs
            }

            # Resolve Version / Build string
            $verVal = [string]$rawDef.versionBuild
            if ($rawDef.PSObject.Properties["versionBuildByEdition"] -and $rawDef.versionBuildByEdition -and $rawDef.versionBuildByEdition.PSObject.Properties[$edUpper]) {
                $verVal = [string]$rawDef.versionBuildByEdition.$edUpper
            }
            if ($stepId -eq "install-netfx48") {
                $verVal = if ($osMatException -and $osMatException.dotNet48Version) {
                    [string]$osMatException.dotNet48Version
                } else {
                    switch ($effOs) {
                        "WS2016" { "4.8.03761 (KB4486129)" }
                        "WS2019" { "4.8.03761 (KB4486153)" }
                        default  { "4.8.03761 (KB4486105)" }
                    }
                }
            } elseif ($stepId -eq "prep-sqlncli" -and $isSp2010) {
                $verVal = if ($edMatProfile -and $edMatProfile.sqlNativeClientBuild) { [string]$edMatProfile.sqlNativeClientBuild } else { "10.53.6560.0 (KB4057113)" }
            }
            $verVal = $verVal.Replace("{os}", $effOs).Replace("{edition}", $edUpper).Replace("{spFolder}", $spFolderForSteps).Replace("{baseCulture}", $baseCultUpper).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)

            # Resolve localized Name & Phase
            $dictLookup = $stepId
            $fmtArg     = ""
            if ($stepId -eq "prep-sp-core") {
                $dictLookup = "prep-sp-core-$edLower"
                $fmtArg     = $baseCultUpper
            } elseif ($stepId -eq "prep-sp-sp1-mark2") {
                $dictLookup = if ($edUpper -eq "SPS2010") { "prep-sp-sp2-2010" } elseif ($edUpper -eq "SPS2013") { "prep-sp-sp1-mark2-sps2013" } else { "prep-sp-sp1-mark2" }
                $fmtArg     = $baseCultUpper
            } elseif ($stepId -eq "prep-wsssetup") {
                $dictLookup = "prep-wsssetup"
                $fmtArg     = $baseCultUpper
            } elseif ($stepId -eq "prep-svrsetup") {
                $dictLookup = "prep-svrsetup"
                $fmtArg     = $baseCultUpper
            } elseif ($stepId -like "prep-lp-sp1-mark2-*") {
                $dictLookup = if ($edUpper -eq "SPS2013") { "prep-lp-sp1-mark2-sps2013-fmt" } else { "prep-lp-sp1-mark2-fmt" }
                $fmtArg     = $expCultUpper
            } elseif ($stepId -like "prep-lp-*") {
                $dictLookup = "prep-lp-$edLower-fmt"
                $fmtArg     = $expCultUpper
            } elseif ($stepId -like "lp-install-*") {
                $dictLookup = "lp-install-$edLower-fmt"
                $fmtArg     = $expCultUpper
            } elseif ($stepId -like "proofing-kb2920730-*") {
                $dictLookup = "proofing-kb2920730-fmt"
                $fmtArg     = $expCultLower
            } elseif ($stepId -eq "reboot-check-sp-cu" -and $edMatProfile -and $edMatProfile.cuHotfixId) {
                $dictLookup = "reboot-check-sp-cu-fmt"
                $fmtArg     = if ($edMatProfile.PSObject.Properties["cuLocHotfixId"] -and $edMatProfile.cuLocHotfixId) { "$($edMatProfile.cuHotfixId) / $($edMatProfile.cuLocHotfixId)" } else { [string]$edMatProfile.cuHotfixId }
            } elseif ($stepId -eq "sp-install") {
                $dictLookup = if ($effMode -eq "2") { "sp-install-standalone" } else { "sp-install-farm" }
            }

            $nameCurr = & $GetStepField $tCurr $dictLookup "Name" $fmtArg
            if ([string]::IsNullOrWhiteSpace($nameCurr)) {
                $fallbackKey = switch -Wildcard ($dictLookup) {
                    "prep-sp-core-*"    { "prep-sp-core" }
                    "prep-lp-*-fmt"     { "prep-lp-fmt" }
                    "lp-install-*-fmt"  { "lp-install-fmt" }
                    "reboot-check-sp-cu-fmt" { "reboot-check-sp-cu" }
                    default             { $stepId }
                }
                $nameCurr = & $GetStepField $tCurr $fallbackKey "Name" $fmtArg
            }
            $namePl   = & $GetStepField $tPl   $dictLookup "Name" $fmtArg
            $nameEn   = & $GetStepField $tEn   $dictLookup "Name" $fmtArg

            if ($stepId -eq "prereq-sqlncli-2008r2") {
                $namePl   = "SQL Server 2008 R2 SP3 Native Client z obs$([char]0x0142)ug$([char]0x0105) TLS 1.2 (sqlncli_2008r2.msi)"
                $nameEn   = "SQL Server 2008 R2 SP3 Native Client with TLS 1.2 (sqlncli_2008r2.msi)"
                $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
            } elseif ($stepId -eq "prep-sqlncli" -and $isSp2010) {
                $namePl   = "Weryfikacja instalatora SQL Server 2008 R2 Native Client x64 (InstallersUnpacked\sqlncli_2008r2.msi)"
                $nameEn   = "Verify SQL Server 2008 R2 Native Client x64 Installer (InstallersUnpacked\sqlncli_2008r2.msi)"
                $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
            } elseif ($stepId -eq "sp-install" -and $edMatProfile) {
                $spCfgResolved = Resolve-SPStepConfigFile -StepObject $rawDef -EditionCode $edUpper -ModeNumber $effMode -OsCode $effOs -ConfigDir $ConfigDir
                $spXmlLeaf     = if ($spCfgResolved) { Split-Path -Leaf $spCfgResolved } else { "$($edMatProfile.shortDir)-$modeName.xml" }
                $modeTagPl     = if ($effMode -eq "2") { "Stand-alone ($spXmlLeaf)" } else { "tryb Farm ($spXmlLeaf)" }
                $modeTagEn     = if ($effMode -eq "2") { "Stand-alone ($spXmlLeaf)" } else { "Farm mode ($spXmlLeaf)" }
                $namePl        = "$($edMatProfile.coreTitlePl) $([char]0x2014) $modeTagPl"
                $nameEn        = "$($edMatProfile.coreTitleEn) $([char]0x2014) $modeTagEn"
                $nameCurr      = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
            } elseif ($stepId -eq "sp-cu-update" -and $edMatProfile) {
                $namePl   = [string]$edMatProfile.cuTitlePl
                $nameEn   = [string]$edMatProfile.cuTitleEn
                $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
            }

            if ($roleMetaMap.ContainsKey($stepId)) {
                $rm = $roleMetaMap[$stepId]
                $useRoleVariantName = (($stepId -in @("role-iis-appdev", "role-wcf-activation") -and $isSp2010) -or ($edUpper -eq "SPSSE" -and $stepId -in @("role-was", "role-iis-appdev", "role-iis-mgmt", "role-wcf-activation")))
                if ([string]::IsNullOrWhiteSpace($nameCurr) -or $useRoleVariantName) {
                    $nameCurr = if ($UiCulture -like "pl*") { [string]$rm.NamePl } else { [string]$rm.NameEn }
                }
                if ([string]::IsNullOrWhiteSpace($namePl) -or $useRoleVariantName) { $namePl = [string]$rm.NamePl }
                if ([string]::IsNullOrWhiteSpace($nameEn) -or $useRoleVariantName) { $nameEn = [string]$rm.NameEn }
            }

            $defNameExpanded = ([string]$rawDef.name).Replace("{baseCulture}", $baseCultUpper).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)
            if ([string]::IsNullOrWhiteSpace($nameEn))   { $nameEn   = $defNameExpanded }
            if ([string]::IsNullOrWhiteSpace($nameCurr)) { $nameCurr = $nameEn }
            if ([string]::IsNullOrWhiteSpace($namePl))   { $namePl   = $nameCurr }

            $phaseCurr = & $GetStepField $tCurr $dictLookup "Phase" ""
            if ([string]::IsNullOrWhiteSpace($phaseCurr) -and $catVal -eq "os_roles") {
                $phaseCurr = & $GetStepField $tCurr "install role IIS, WAS, WCF" "Phase" ""
            }
            $phasePl = & $GetStepField $tPl $dictLookup "Phase" ""
            $phaseEn = & $GetStepField $tEn $dictLookup "Phase" ""
            if ([string]::IsNullOrWhiteSpace($phaseEn))   { $phaseEn   = $catVal }
            if ([string]::IsNullOrWhiteSpace($phaseCurr)) { $phaseCurr = $phaseEn }
            if ([string]::IsNullOrWhiteSpace($phasePl))   { $phasePl   = $phaseCurr }

            # Expand requirementChain arrays with {culture} substitution
            $reqChain = $rawDef.requirementChain
            $reqIds      = @()
            $beforeIds   = @()
            $afterIds    = @()
            $triggerIds  = @()
            if ($reqChain) {
                if ($reqChain.requires)      { $reqIds     = @($reqChain.requires      | ForEach-Object { ([string]$_).Replace("{culture}", $expCultLower) }) }
                if ($reqChain.orderBefore)   { $beforeIds  = @($reqChain.orderBefore   | ForEach-Object { ([string]$_).Replace("{culture}", $expCultLower) }) }
                if ($reqChain.orderAfter)    { $afterIds   = @($reqChain.orderAfter    | ForEach-Object { ([string]$_).Replace("{culture}", $expCultLower) }) }
                if ($reqChain.triggersAfter) { $triggerIds = @($reqChain.triggersAfter | ForEach-Object { ([string]$_).Replace("{culture}", $expCultLower) }) }
            }

            $stepCulture = if (-not [string]::IsNullOrWhiteSpace($expCultLower)) {
                $expCultLower
            } elseif ($stepId -in @("prep-sp-core", "prep-sp-sp1-mark2", "prep-wsssetup", "prep-svrsetup", "sp-install")) {
                $baseCult
            } else {
                ""
            }

            $hotfixVal = if ($rawDef.PSObject.Properties["hotfixId"] -and $rawDef.hotfixId) { [string]$rawDef.hotfixId } else { "" }
            if ($stepId -eq "install-netfx48") {
                $hotfixVal = if ($osMatException -and $osMatException.dotNet48Kb) {
                    [string]$osMatException.dotNet48Kb
                } else {
                    switch ($effOs) {
                        "WS2016"  { "KB4486129" }
                        "WS2019"  { "KB4486153" }
                        "WIN7SP1" { "KB4503548" }
                        default   { "KB4486105" }
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($hotfixVal)) {
                    $nameCurr = $nameCurr -replace '\(KB\d+\)', "($hotfixVal)"
                    $namePl   = $namePl   -replace '\(KB\d+\)', "($hotfixVal)"
                    $nameEn   = $nameEn   -replace '\(KB\d+\)', "($hotfixVal)"
                }
            } elseif ($stepId -eq "sp-cu-update" -and $edMatProfile -and $edMatProfile.cuHotfixId) {
                $hotfixVal = if ($edMatProfile.PSObject.Properties["cuLocHotfixId"] -and $edMatProfile.cuLocHotfixId) { "$($edMatProfile.cuHotfixId),$($edMatProfile.cuLocHotfixId)" } else { [string]$edMatProfile.cuHotfixId }
            } elseif ($stepId -eq "sp-install" -and $edMatProfile -and $edMatProfile.PSObject.Properties["coreHotfixId"]) {
                $hotfixVal = [string]$edMatProfile.coreHotfixId
            } elseif ($stepId -eq "prep-sp-sp1-mark2" -and $edMatProfile -and $edMatProfile.PSObject.Properties["coreHotfixId"]) {
                $hotfixVal = [string]$edMatProfile.coreHotfixId
            } elseif ($stepId -like "prep-lp-sp1-mark2-*") {
                $hotfixVal = if ($edUpper -eq "SPS2013") { "KB2880554" } else { "KB2880555" }
            } elseif ($stepId -like "lp-install-*" -and $edMatProfile -and $edMatProfile.PSObject.Properties["lpHotfixId"]) {
                if (Test-SP2013CultureHasLpSp1Mark2 -EditionCode $edUpper -Culture $expCultLower) {
                    $hotfixVal = [string]$edMatProfile.lpHotfixId
                } else {
                    $hotfixVal = ""
                    $verVal    = "15.0.4569.1506 (SP1 LIP)"
                }
            }

            if ($sqlProfile -and $sqlProfile.NeedsLocalSql) {
                switch ($stepId) {
                    "prep-sql-installer" {
                        $verVal   = "$($sqlProfile.InstallerFileName) -> InstallersUnpacked\$($sqlProfile.UnpackedFolderName)"
                        $namePl   = "Rozpakowanie instalatora $($sqlProfile.SqlDisplayNamePl)"
                        $nameEn   = "Unpack $($sqlProfile.SqlDisplayNameEn) Installer"
                        $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                    "sql-install" {
                        $cfgLeaf  = if ($sqlProfile.SetupConfigPath) { Split-Path -Leaf $sqlProfile.SetupConfigPath } else { "SETUP.INI" }
                        $verVal   = "$($sqlProfile.SqlRtmBuild) ($cfgLeaf)"
                        $namePl   = "$($sqlProfile.SqlDisplayNamePl) (Instalacja g$([char]0x0142)$([char]0x00F3)wna - $cfgLeaf)"
                        $nameEn   = "$($sqlProfile.SqlDisplayNameEn) (Core Installation - $cfgLeaf)"
                        $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                    "sql-cu-update" {
                        $verVal    = $sqlProfile.SqlTargetBuild
                        $hotfixVal = $sqlProfile.UpdateHotfixId
                        $namePl    = "Aktualizacja SQL $($sqlProfile.SqlYear) ($($sqlProfile.UpdateLabelPl))"
                        $nameEn    = "SQL $($sqlProfile.SqlYear) Update ($($sqlProfile.UpdateLabelEn))"
                        $nameCurr  = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                    "sql-optimize" {
                        $optLeaf  = if ($sqlProfile.OptimizeConfigPath) { Split-Path -Leaf $sqlProfile.OptimizeConfigPath } else { "opt-sql.sql" }
                        $ceTag    = if ($sqlProfile.RequiresLegacyCE) { ", LegacyCE=ON" } else { "" }
                        $verVal   = "$optLeaf (Compat=$($sqlProfile.RequiredModelCompatLevel)$ceTag, MAXDOP=1, RAM=$($sqlProfile.MaxMemoryMB)MB)"
                        $namePl   = "Optymalizacja $($sqlProfile.SqlDisplayNamePl) wg profilu ($optLeaf)"
                        $nameEn   = "Optimize $($sqlProfile.SqlDisplayNameEn) via profile ($optLeaf)"
                        $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                    "sql-standalone-reg-spoof" {
                        $spoofTarget = if ($edMatProfile -and $edMatProfile.dbwrapSpoofTarget) { [string]$edMatProfile.dbwrapSpoofTarget } elseif ($isSp2010) { "10.0.5500.0 (SQL 2008 SP3)" } else { "10.50.6000.34 (SQL 2008 R2 SP3)" }
                        $verVal      = "SQL $($sqlProfile.SqlYear) ($($sqlProfile.SqlMajorVersion)) -> $spoofTarget"
                        $namePl      = "SQL $($sqlProfile.SqlYear): Tymczasowy wpis rejestru dla kreatora Standalone"
                        $nameEn      = "SQL $($sqlProfile.SqlYear): Temporary Registry Spoof for Standalone Wizard"
                        $nameCurr    = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                    "sql-standalone-reg-restore" {
                        $verVal   = "SQL $($sqlProfile.SqlYear) ($($sqlProfile.SqlTargetBuild))"
                        $namePl   = "SQL $($sqlProfile.SqlYear): Przywr$([char]0x00F3)cenie oryginalnego rejestru po instalacji"
                        $nameEn   = "SQL $($sqlProfile.SqlYear): Restore Original Registry after Installation"
                        $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                    }
                }
            }

            if ($stepId -eq "ssms-install") {
                if ($effOs -in @("WIN7SP1", "WIN81", "WS2012R2")) {
                    $verVal   = "15.0.18424.0 (SSMS 18.12.1)"
                    $namePl   = "SQL Server Management Studio 18.12.1 (SSMS-Setup-ENU-18.12.1.exe)"
                    $nameEn   = "Microsoft SQL Server Management Studio 18.12.1 (SSMS-Setup-ENU-18.12.1.exe)"
                    $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                } else {
                    $verVal   = "20.2.37.0 (SSMS 20.2.1)"
                    $namePl   = "SQL Server Management Studio 20.2.1 (SSMS-Setup-ENU.exe)"
                    $nameEn   = "Microsoft SQL Server Management Studio 20.2.1 (SSMS-Setup-ENU.exe)"
                    $nameCurr = if ($UiCulture -like "pl*") { $namePl } else { $nameEn }
                }
            }

            $rawDescKey = if ($rawDef.PSObject.Properties["id"] -and $rawDef.id) { [string]$rawDef.id } else { $stepId }
            $descPl = if ($rawDef.PSObject.Properties["descriptionPl"] -and $rawDef.descriptionPl) { [string]$rawDef.descriptionPl } else { "" }
            $descEn = if ($rawDef.PSObject.Properties["descriptionEn"] -and $rawDef.descriptionEn) { [string]$rawDef.descriptionEn } else { "" }
            $descLoc = ""
            if ($tCurr -and $tCurr.PSObject.Properties["StepDescriptions"] -and $tCurr.StepDescriptions) {
                $sdObj = $tCurr.StepDescriptions
                if ($sdObj -is [System.Collections.IDictionary]) {
                    if ($sdObj.Contains($rawDescKey)) { $descLoc = [string]$sdObj[$rawDescKey] }
                } elseif ($sdObj.PSObject.Properties[$rawDescKey]) {
                    $descLoc = [string]$sdObj.$rawDescKey
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($descLoc)) {
                $descLoc = $descLoc.Replace("{os}", $effOs).Replace("{edition}", $edUpper).Replace("{spFolder}", $spFolderForSteps).Replace("{baseCulture}", $baseCultUpper).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)
            }
            if (-not [string]::IsNullOrWhiteSpace($descPl)) {
                $descPl = $descPl.Replace("{os}", $effOs).Replace("{edition}", $edUpper).Replace("{spFolder}", $spFolderForSteps).Replace("{baseCulture}", $baseCultUpper).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)
            }
            if (-not [string]::IsNullOrWhiteSpace($descEn)) {
                $descEn = $descEn.Replace("{os}", $effOs).Replace("{edition}", $edUpper).Replace("{spFolder}", $spFolderForSteps).Replace("{baseCulture}", $baseCultUpper).Replace("{culture}", $expCultLower).Replace("{cultureUpper}", $expCultUpper)
            }
            $hasDynamicDescOverride = $false
            if ($stepId -eq "ssms-install") {
                $hasDynamicDescOverride = $true
                if ($effOs -in @("WIN7SP1", "WIN81", "WS2012R2")) {
                    $descPl = "Instaluje $([char]0x015B)rodowisko graficzne Microsoft SQL Server Management Studio 18.12.1 (ostatnia wersja zgodna z Windows 7 SP1, Windows 8.1 i Windows Server 2012 R2). Opcjonalne narz$([char]0x0119)dzie do zarz$([char]0x0105)dzania SQL Server, bazami SharePoint i zapytaniami T-SQL."
                    $descEn = "Installs Microsoft SQL Server Management Studio 18.12.1 (the final release supporting Windows 7 SP1, Windows 8.1, and Windows Server 2012 R2). Optional GUI tool for managing SQL Server, SharePoint databases, and T-SQL queries."
                } else {
                    $descPl = "Instaluje $([char]0x015B)rodowisko graficzne Microsoft SQL Server Management Studio 20.2.1 (dla Windows 10/11 i Windows Server 2016$([char]0x2013)2025). Opcjonalne narz$([char]0x0119)dzie do zarz$([char]0x0105)dzania SQL Server, bazami SharePoint, loginami i zapytaniami T-SQL."
                    $descEn = "Installs Microsoft SQL Server Management Studio 20.2.1 (for Windows 10/11 and Windows Server 2016$([char]0x2013)2025). Optional GUI tool for managing SQL Server instances, SharePoint databases, logins, and T-SQL queries."
                }
            } elseif ($stepId -eq "prep-sqlncli" -and $isSp2010) {
                $hasDynamicDescOverride = $true
                $descPl = "Weryfikuje i przygotowuje plik instalacyjny sqlncli_2008r2.msi (SQL Server 2008 R2 SP3 Native Client z obs$([char]0x0142)ug$([char]0x0105) TLS 1.2) do cichej instalacji w kolejnym kroku."
                $descEn = "Verifies and stages sqlncli_2008r2.msi (SQL Server 2008 R2 SP3 Native Client with TLS 1.2 support) for unattended installation in the next step."
            } elseif ($sqlProfile -and $sqlProfile.NeedsLocalSql) {
                switch ($stepId) {
                    "prep-sql-installer" {
                        $hasDynamicDescOverride = $true
                        $descPl = "Wypakowuje pobrany instalator $($sqlProfile.SqlDisplayNamePl) ($($sqlProfile.InstallerFileName)) do folderu InstallersUnpacked\$($sqlProfile.UnpackedFolderName), przygotowuj$([char]0x0105)c pliki do instalacji lokalnej instancji SHAREPOINT."
                        $descEn = "Extracts the downloaded $($sqlProfile.SqlDisplayNameEn) media ($($sqlProfile.InstallerFileName)) into InstallersUnpacked\$($sqlProfile.UnpackedFolderName), staging files for local SHAREPOINT instance installation."
                    }
                    "sql-install" {
                        $hasDynamicDescOverride = $true
                        $descPl = "Wykonuje nienadzorowan$([char]0x0105) instalacj$([char]0x0119) lokalnej instancji $($sqlProfile.SqlDisplayNamePl) (SHAREPOINT) z sortowaniem Latin1_General_CI_AS_KS_WS, w$([char]0x0142)$([char]0x0105)czonym protoko$([char]0x0142)em TCP/IP i skonfigurowanymi kontami us$([char]0x0142)ugowymi."
                        $descEn = "Runs unattended installation of the local $($sqlProfile.SqlDisplayNameEn) instance (SHAREPOINT) with Latin1_General_CI_AS_KS_WS collation, TCP/IP enabled, and configured service accounts."
                    }
                    "sql-cu-update" {
                        $hasDynamicDescOverride = $true
                        $descPl = "Instaluje pakiet zbiorczy $($sqlProfile.UpdateLabelPl) ($($sqlProfile.UpdateHotfixId)) dla lokalnej instancji SQL Server $($sqlProfile.SqlYear). Eliminuje znane b$([char]0x0142)$([char]0x0119)dy silnika bazy danych i poprawia bezpiecze$([char]0x0144)stwo."
                        $descEn = "Installs $($sqlProfile.UpdateLabelEn) ($($sqlProfile.UpdateHotfixId)) for the local SQL Server $($sqlProfile.SqlYear) instance, patching database engine defects and security vulnerabilities."
                    }
                    "sql-optimize" {
                        $hasDynamicDescOverride = $true
                        $ceDescPl = if ($sqlProfile.RequiresLegacyCE) { ", Legacy CE = ON" } else { "" }
                        $ceDescEn = if ($sqlProfile.RequiresLegacyCE) { ", Legacy CE = ON" } else { "" }
                        $descPl = "Optymalizuje $($sqlProfile.SqlDisplayNamePl) przez sqlcmd pod SharePoint: ustawia MAXDOP = 1, limit pami$([char]0x0119)ci RAM = $($sqlProfile.MaxMemoryMB) MB, poziom zgodno$([char]0x015B)ci bazy model = $($sqlProfile.RequiredModelCompatLevel)$ceDescPl oraz nadaje loginy i role kontom SharePoint."
                        $descEn = "Optimizes $($sqlProfile.SqlDisplayNameEn) via sqlcmd for SharePoint: sets MAXDOP = 1, max memory = $($sqlProfile.MaxMemoryMB) MB, model DB compatibility level = $($sqlProfile.RequiredModelCompatLevel)$ceDescEn, and grants SharePoint logins and roles."
                    }
                }
            }
            $descCurr = if ($UiCulture -like "pl*") {
                if ($hasDynamicDescOverride -and -not [string]::IsNullOrWhiteSpace($descPl)) { $descPl }
                elseif (-not [string]::IsNullOrWhiteSpace($descLoc)) { $descLoc }
                elseif (-not [string]::IsNullOrWhiteSpace($descPl)) { $descPl }
                else { $descEn }
            } elseif ($UiCulture -like "en*") {
                if ($hasDynamicDescOverride -and -not [string]::IsNullOrWhiteSpace($descEn)) { $descEn }
                elseif (-not [string]::IsNullOrWhiteSpace($descLoc)) { $descLoc }
                elseif (-not [string]::IsNullOrWhiteSpace($descEn)) { $descEn }
                else { $descPl }
            } else {
                if (-not [string]::IsNullOrWhiteSpace($descLoc)) { $descLoc }
                elseif (-not [string]::IsNullOrWhiteSpace($descEn)) { $descEn }
                else { $descPl }
            }

            $defaultRestart = if ($rawDef.restart) { [string]$rawDef.restart } else { "DETECT AFTER INSTALL" }
            # Role chain adjustment: if role-media-foundation is present after role-wif, role-wif becomes FORCE SKIP until NEXT and role-media-foundation is FORCED RESTART
            $hasAddsDnsRoleStep = ($modeName -eq "singleserverfarm" -and $effOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022", "WS2025"))
            if ($stepId -eq "role-wif" -and (((-not $isSp2010) -and ($effOs -in @("WS2012R2", "WS2016", "WS2019", "WS2022"))) -or $hasAddsDnsRoleStep)) {
                $defaultRestart = "FORCE SKIP until NEXT"
            }
            if ($stepId -eq "role-media-foundation" -and $hasAddsDnsRoleStep) {
                $defaultRestart = "FORCE SKIP until NEXT"
            }
            if ($stepId -eq "role-adds-dns" -and $hasAddsDnsRoleStep) {
                $defaultRestart = "FORCED RESTART"
            }
            if ($stepId -eq "role-wcf-activation" -and ($effOs -eq "WIN7SP1" -or ($edUpper -eq "SPSSE" -and (-not $hasAddsDnsRoleStep)))) {
                $defaultRestart = "FORCED RESTART"
            }

            $cfgFilesArr = if ($rawDef.PSObject.Properties["configFile"] -and $rawDef.configFile) { @($rawDef.configFile) } else { @() }
            $appliedBuilds = if ($rawDef.PSObject.Properties["appliedBySystemBuilds"]) { $rawDef.appliedBySystemBuilds } else { $null }

            $filteredCandidates.Add(@{
                Id                    = $stepId
                Key                   = $stepId
                Name                  = $nameCurr
                NamePl                = $namePl
                NameEn                = $nameEn
                Description           = $descCurr
                DescriptionPl         = $descPl
                DescriptionEn         = $descEn
                Category              = $catVal
                CategoryOrder         = [int]$rawDef.categoryOrder
                InitialIndex          = $filteredCandidates.Count
                Culture               = $stepCulture
                Version               = $verVal
                Phase                 = $phaseCurr
                PhasePl               = $phasePl
                PhaseEn               = $phaseEn
                HotfixId              = $hotfixVal
                DefaultStatus         = "UNPREPARED"
                Restart               = $defaultRestart
                RestartMode           = $defaultRestart
                EffectiveRestart      = $defaultRestart
                RebootAfter           = ($defaultRestart -in @("FORCE RESTART", "FORCED RESTART"))
                Requires              = $reqIds
                OrderBefore           = $beforeIds
                OrderAfter            = $afterIds
                TriggersAfter         = $triggerIds
                ApplyToSharePoint     = $spTargets
                ApplyToSystem         = $sysTargets
                ApplyToMode           = $modeTargets
                ApplyToLanguage       = $langMode
                ConfigFile            = $cfgFilesArr
                AppliedBySystemBuilds = $appliedBuilds
                IsDynamicRestart      = $false
            })
        }
    }

    # ==========================================================================
    # STEP 5: INITIAL SORT BY CATEGORY (categoryOrder, then InitialIndex)
    # ==========================================================================
    $sortedByCat = @($filteredCandidates | Sort-Object -Property @{Expression={ $_.CategoryOrder }; Ascending=$true}, @{Expression={ $_.InitialIndex }; Ascending=$true})

    # Build lookup map of active step IDs after filtering
    $activeStepMap = @{}
    for ($i = 0; $i -lt $sortedByCat.Count; $i++) {
        $s = $sortedByCat[$i]
        $s.CatSortIndex = $i
        $activeStepMap[$s.Id] = $s
    }

    # Normalize requirementChain references so they only include IDs present in the filtered set,
    # and ensure sp-cu-update comes after any expanded language packs & proofing tools.
    $lpAndProofIds = @($sortedByCat | Where-Object { $_.Id -like "lp-install-*" -or $_.Id -like "proofing-kb2920730-*" -or $_.Id -eq "sql-standalone-reg-restore" } | ForEach-Object { [string]$_.Id })
    if ($activeStepMap.ContainsKey("prep-proofing-cabs")) {
        $firstPrf = $sortedByCat | Where-Object { $_.Id -like "proofing-kb2920730-*" } | Select-Object -First 1
        if ($firstPrf) {
            $activeStepMap["prep-proofing-cabs"].OrderBefore = @([string]$firstPrf.Id)
        }
    }
    if ($activeStepMap.ContainsKey("prep-7zip")) {
        $allOtherPrepIds = @($sortedByCat | Where-Object { $_.Category -eq "prep_extract" -and $_.Id -ne "prep-7zip" } | ForEach-Object { [string]$_.Id })
        $activeStepMap["prep-7zip"].OrderBefore = @($allOtherPrepIds)
        foreach ($prepStepId in $allOtherPrepIds) {
            $pObj = $activeStepMap[$prepStepId]
            if ($pObj) {
                $pObj.Requires   = @(@("prep-7zip") + $pObj.Requires   | Select-Object -Unique)
                $pObj.OrderAfter = @(@("prep-7zip") + $pObj.OrderAfter | Select-Object -Unique)
            }
        }
    }
    if ($activeStepMap.ContainsKey("sp-cu-update") -and $lpAndProofIds.Count -gt 0) {
        $cuStep = $activeStepMap["sp-cu-update"]
        $cuStep.OrderAfter = @($cuStep.OrderAfter + $lpAndProofIds | Select-Object -Unique)
    }

    foreach ($s in $sortedByCat) {
        $sIdSelf = [string]$s.Id
        foreach ($propName in @("Requires", "OrderBefore", "OrderAfter", "TriggersAfter")) {
            $rawArr = $s[$propName]
            if (-not $rawArr -or $rawArr.Count -eq 0) {
                $s[$propName] = @()
                continue
            }
            $dedupSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            $dedupOut = New-Object System.Collections.Generic.List[string]
            foreach ($depVal in $rawArr) {
                if ($depVal -and $depVal -ne $sIdSelf -and $activeStepMap.ContainsKey($depVal) -and $dedupSet.Add([string]$depVal)) {
                    $dedupOut.Add([string]$depVal)
                }
            }
            $s[$propName] = $dedupOut.ToArray()
        }
    }

    # ==========================================================================
    # STEP 6: CYCLE-SAFE REQUIREMENT CHAIN ORDERING (OVERRIDING CATEGORIES)
    # ==========================================================================
    # 1. Build DAG edges (u -> v means u must appear before v)
    $adj      = @{}
    $inDegree = @{}
    foreach ($s in $sortedByCat) {
        $adj[$s.Id]      = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $inDegree[$s.Id] = 0
    }

    foreach ($s in $sortedByCat) {
        $sIdNow = [string]$s.Id
        foreach ($rId in $s.Requires) {
            if ($adj[$rId].Add($sIdNow)) { $inDegree[$sIdNow] = [int]$inDegree[$sIdNow] + 1 }
        }
        foreach ($aId in $s.OrderAfter) {
            if ($adj[$aId].Add($sIdNow)) { $inDegree[$sIdNow] = [int]$inDegree[$sIdNow] + 1 }
        }
        foreach ($bId in $s.OrderBefore) {
            if ($adj[$sIdNow].Add($bId)) { $inDegree[$bId] = [int]$inDegree[$bId] + 1 }
        }
        foreach ($tId in $s.TriggersAfter) {
            if ($adj[$sIdNow].Add($tId)) { $inDegree[$tId] = [int]$inDegree[$tId] + 1 }
        }
    }

    # Precompute O(1) non-prep_extract blocker counts & forward adjacency for linear-time readiness lookahead
    $nonPrepAdj           = @{}
    $unplacedNonPrepCount = @{}
    foreach ($s in $sortedByCat) {
        $nonPrepAdj[$s.Id]           = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $unplacedNonPrepCount[$s.Id] = 0
    }
    foreach ($s in $sortedByCat) {
        $sIdNow = [string]$s.Id
        foreach ($predId in @($s.Requires + $s.OrderAfter)) {
            if ([string]::IsNullOrWhiteSpace($predId) -or $predId -eq "prep-7zip") { continue }
            $predObj = $activeStepMap[$predId]
            if ($predObj -and $predObj.Category -ne "prep_extract") {
                if ($nonPrepAdj[$predObj.Id].Add($sIdNow)) {
                    $unplacedNonPrepCount[$sIdNow] = [int]$unplacedNonPrepCount[$sIdNow] + 1
                }
            }
        }
        foreach ($trigTargetId in $s.TriggersAfter) {
            if ([string]::IsNullOrWhiteSpace($trigTargetId) -or $s.Category -eq "prep_extract") { continue }
            if ($activeStepMap.ContainsKey($trigTargetId)) {
                if ($nonPrepAdj[$sIdNow].Add([string]$trigTargetId)) {
                    $unplacedNonPrepCount[$trigTargetId] = [int]$unplacedNonPrepCount[$trigTargetId] + 1
                }
            }
        }
    }

    # 2. Kahn's topological sort with O(V + E) per-consumer prep-* grouping and cycle guard
    $topoList  = New-Object System.Collections.Generic.List[hashtable]
    $placedSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $totalN    = $sortedByCat.Count
    $maxGuard  = ($totalN * 2) + 10
    $iter      = 0
    $readyNodesList = New-Object System.Collections.Generic.List[hashtable]

    while ($placedSet.Count -lt $totalN -and $iter -lt $maxGuard) {
        $iter++
        $readyNodesList.Clear()
        $nextConsumerCatIdx = [int]::MaxValue
        foreach ($candStep in $sortedByCat) {
            if ($placedSet.Contains($candStep.Id)) { continue }
            if ([int]$inDegree[$candStep.Id] -le 0) {
                $readyNodesList.Add($candStep)
            }
            if ($candStep.Category -ne "prep_extract" -and [int]$unplacedNonPrepCount[$candStep.Id] -le 0) {
                $cIdx = [int]$candStep.CatSortIndex
                if ($cIdx -lt $nextConsumerCatIdx) {
                    $nextConsumerCatIdx = $cIdx
                }
            }
        }

        if ($readyNodesList.Count -eq 0) {
            # Cycle detected in JSON: break cycle deterministically by picking the earliest unplaced step
            $pick = $null
            foreach ($unplacedStep in $sortedByCat) {
                if (-not $placedSet.Contains($unplacedStep.Id)) {
                    $pick = $unplacedStep
                    break
                }
            }
        } else {
            # Delay standalone prep-* items until their OrderBefore consumer is the next ready non-prep step,
            # and delay prep-7zip until the earliest active prep-* step is ready to run right after it.
            $pickedCandidate = $null
            foreach ($cand in $readyNodesList) {
                if ($cand.Id -eq "prep-7zip") {
                    $anyPrepReadyNow = $false
                    foreach ($prepStepId in $cand.OrderBefore) {
                        if ($placedSet.Contains($prepStepId)) { continue }
                        $pStep = $activeStepMap[$prepStepId]
                        if (-not $pStep -or $pStep.Id -eq "prep-7zip") { continue }
                        if ([int]$unplacedNonPrepCount[$pStep.Id] -gt 0) { continue }
                        if ($pStep.OrderBefore.Count -eq 0) {
                            if ([int]$pStep.CatSortIndex -le $nextConsumerCatIdx) {
                                $anyPrepReadyNow = $true
                                break
                            }
                            continue
                        }
                        foreach ($tbId in $pStep.OrderBefore) {
                            if ($placedSet.Contains($tbId)) { continue }
                            $tbStep = $activeStepMap[$tbId]
                            if ($tbStep -and $tbStep.Category -ne "prep_extract" -and [int]$unplacedNonPrepCount[$tbStep.Id] -le 0 -and [int]$tbStep.CatSortIndex -le $nextConsumerCatIdx) {
                                $anyPrepReadyNow = $true
                                break
                            }
                        }
                        if ($anyPrepReadyNow) { break }
                    }
                    if ($anyPrepReadyNow) {
                        $pickedCandidate = $cand
                        break
                    }
                } elseif ($cand.Category -eq "prep_extract" -and $cand.OrderBefore.Count -gt 0) {
                    if ([int]$unplacedNonPrepCount[$cand.Id] -le 0) {
                        $targetReady = $false
                        foreach ($tbId in $cand.OrderBefore) {
                            if ($placedSet.Contains($tbId)) { continue }
                            $tbStep = $activeStepMap[$tbId]
                            if ($tbStep -and $tbStep.Category -ne "prep_extract" -and [int]$unplacedNonPrepCount[$tbStep.Id] -le 0 -and [int]$tbStep.CatSortIndex -le $nextConsumerCatIdx) {
                                $targetReady = $true
                                break
                            }
                        }
                        if ($targetReady) {
                            $pickedCandidate = $cand
                            break
                        }
                    }
                } else {
                    $pickedCandidate = $cand
                    break
                }
            }
            $pick = if ($pickedCandidate) { $pickedCandidate } else { $readyNodesList[0] }
        }

        $null = $placedSet.Add($pick.Id)
        $topoList.Add($pick)
        foreach ($nbr in $adj[$pick.Id]) {
            $inDegree[$nbr] = [int]$inDegree[$nbr] - 1
        }
        if ($pick.Category -ne "prep_extract") {
            foreach ($npNbr in $nonPrepAdj[$pick.Id]) {
                $unplacedNonPrepCount[$npNbr] = [int]$unplacedNonPrepCount[$npNbr] - 1
            }
        }

        # If $pick has TriggersAfter (e.g. prereq-sync -> kb3126434), immediately place any ready triggered step right after $pick
        foreach ($trigId in $pick.TriggersAfter) {
            if (-not $placedSet.Contains($trigId) -and [int]$inDegree[$trigId] -le 0) {
                $trigStep = $activeStepMap[$trigId]
                if ($trigStep) {
                    $null = $placedSet.Add($trigStep.Id)
                    $topoList.Add($trigStep)
                    foreach ($nbr2 in $adj[$trigStep.Id]) {
                        $inDegree[$nbr2] = [int]$inDegree[$nbr2] - 1
                    }
                    if ($trigStep.Category -ne "prep_extract") {
                        foreach ($npNbr2 in $nonPrepAdj[$trigStep.Id]) {
                            $unplacedNonPrepCount[$npNbr2] = [int]$unplacedNonPrepCount[$npNbr2] - 1
                        }
                    }
                }
            }
        }
    }

    $finalArr = $topoList.ToArray()
    if ($script:CachedInstallationSteps) {
        $storeCopy = New-Object System.Collections.Generic.List[object] ($finalArr.Count)
        foreach ($stItem in $finalArr) {
            if ($stItem -is [hashtable]) { $storeCopy.Add($stItem.Clone()) } else { $storeCopy.Add($stItem) }
        }
        $script:CachedInstallationSteps[$stepsCacheKey] = $storeCopy.ToArray()
    }
    return $finalArr
}

function Resolve-SPRestartChainAndRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [Alias("Steps")]
        $BaseSteps = @(),
        [Alias("CheckedMap")]
        [hashtable]$CheckMap = @{},
        [hashtable]$StatusMap = @{},
        [hashtable]$RestartOverrides = @{},
        [string]$UiCulture = "en-US"
    )
    if (-not $BaseSteps -or $BaseSteps.Count -eq 0) { return @() }

    $cleanSteps = @($BaseSteps | Where-Object { $_ -and -not $_.IsDynamicRestart })
    $n = $cleanSteps.Count
    if ($n -eq 0) { return @() }

    # 1. Apply user selection overrides or default restart mode
    for ($i = 0; $i -lt $n; $i++) {
        $st = $cleanSteps[$i]
        $id = [string]$st.Id
        $mode = if ($RestartOverrides -and $RestartOverrides.ContainsKey($id)) {
            [string]$RestartOverrides[$id]
        } elseif ($st.Restart) {
            [string]$st.Restart
        } else {
            "DETECT AFTER INSTALL"
        }
        if ($mode -notin @("DETECT AFTER INSTALL", "FORCE SKIP until NEXT", "FORCED RESTART", "FORCE RESTART")) {
            $mode = "DETECT AFTER INSTALL"
        }
        # Last step in the list cannot be FORCE SKIP until NEXT
        if ($i -eq ($n - 1) -and $mode -eq "FORCE SKIP until NEXT") {
            $mode = "FORCED RESTART"
        }
        $st.RestartMode            = $mode
        $st.EffectiveRestart       = $mode
        $st.IsChainFallbackRestart = $false
        $st.RestartChainIds        = @()
        $st.RestartEnforcedByIds   = @()
    }

    # 2. Enforce Chain Rule 1:
    # - A step can only stay "FORCED RESTART" if preceded by "FORCE SKIP until NEXT"; otherwise it reverts to "DETECT AFTER INSTALL".
    # - If step i is "FORCE SKIP until NEXT", step i+1 must be "FORCED RESTART", "FORCE SKIP until NEXT", or manual "FORCE RESTART".
    for ($i = 0; $i -lt $n; $i++) {
        if ($cleanSteps[$i].RestartMode -eq "FORCED RESTART") {
            $prevIsSkip = ($i -gt 0 -and $cleanSteps[$i - 1].RestartMode -eq "FORCE SKIP until NEXT")
            if (-not $prevIsSkip) {
                $cleanSteps[$i].RestartMode      = "DETECT AFTER INSTALL"
                $cleanSteps[$i].EffectiveRestart = "DETECT AFTER INSTALL"
            }
        }
        if ($i -lt ($n - 1) -and $cleanSteps[$i].RestartMode -eq "FORCE SKIP until NEXT") {
            if ($cleanSteps[$i + 1].RestartMode -eq "DETECT AFTER INSTALL") {
                $cleanSteps[$i + 1].RestartMode      = "FORCED RESTART"
                $cleanSteps[$i + 1].EffectiveRestart = "FORCED RESTART"
            }
        }
    }

    # Helper to check whether step i is checked in GUI
    $IsStepCheckedForRestart = {
        param($StepItem)
        $sid = [string]$StepItem.Id
        $chk = $true
        if ($CheckMap -and $CheckMap.ContainsKey($sid)) {
            $chk = [bool]$CheckMap[$sid]
        }
        return $chk
    }

    # Helper to check whether step i is active (checked and not APPLIED / APPLIED BY SYSTEM)
    $IsStepActiveForRestart = {
        param($StepItem)
        if (-not (& $IsStepCheckedForRestart $StepItem)) { return $false }

        $sid   = [string]$StepItem.Id
        $stVal = ""
        if ($StatusMap -and $StatusMap.ContainsKey($sid)) {
            $rawSt = $StatusMap[$sid]
            if ($null -ne $rawSt) {
                $stVal = if ($rawSt -is [string]) { $rawSt } elseif ($rawSt.Status) { [string]$rawSt.Status } else { [string]$rawSt }
            }
        }
        if ($stVal -in @("ok", "APPLIED", "APPLIED BY SYSTEM", "applied_by_system")) {
            return $false
        }
        return $true
    }

    # 3. Identify contiguous "FORCE SKIP until NEXT" -> ... -> ("FORCED RESTART" / "FORCE RESTART") chains and apply Chain Rule 2
    $idx = 0
    while ($idx -lt $n) {
        if ($cleanSteps[$idx].RestartMode -eq "FORCE SKIP until NEXT") {
            $chainStart = $idx
            while ($idx -lt ($n - 1) -and $cleanSteps[$idx].RestartMode -eq "FORCE SKIP until NEXT") {
                $idx++
            }
            $chainEnd = $idx
            $chainSlice = @($cleanSteps[$chainStart..$chainEnd])
            $chainIds   = @($chainSlice | ForEach-Object { [string]$_.Id })

            # Find last active step in the chain (checked and not yet APPLIED / APPLIED BY SYSTEM)
            $termOffset = -1
            for ($k = ($chainSlice.Count - 1); $k -ge 0; $k--) {
                if (& $IsStepActiveForRestart $chainSlice[$k]) {
                    $termOffset = $k
                    break
                }
            }

            # Check if there is at least one checked preceding step (0 .. termOffset-1) that defers its restart to termOffset
            $hasPrecedingCheckedInChain = $false
            if ($termOffset -gt 0) {
                for ($k = 0; $k -lt $termOffset; $k++) {
                    if (& $IsStepCheckedForRestart $chainSlice[$k]) {
                        $hasPrecedingCheckedInChain = $true
                        break
                    }
                }
            }

            if ($termOffset -gt 0 -and $hasPrecedingCheckedInChain) {
                $enforcers = @($chainSlice[0..$termOffset] | Where-Object { & $IsStepCheckedForRestart $_ } | ForEach-Object { [string]$_.Id })

                for ($k = 0; $k -lt $chainSlice.Count; $k++) {
                    $cs = $chainSlice[$k]
                    $cs.RestartChainIds = $chainIds
                    if ($k -lt $termOffset) {
                        if (& $IsStepCheckedForRestart $cs) {
                            $cs.EffectiveRestart     = "FORCE SKIP until NEXT"
                            $cs.RestartEnforcedByIds = @($chainSlice[$termOffset].Id)
                        } else {
                            $cs.EffectiveRestart     = if ($cs.RestartMode -eq "FORCE RESTART") { "FORCE RESTART" } else { "DETECT AFTER INSTALL" }
                            $cs.RestartEnforcedByIds = @()
                        }
                    } elseif ($k -eq $termOffset) {
                        $isFallback = ($termOffset -lt ($chainSlice.Count - 1))
                        $cs.IsChainFallbackRestart = $isFallback
                        $cs.EffectiveRestart = if ($cs.RestartMode -eq "FORCE RESTART" -and -not $isFallback) {
                            "FORCE RESTART"
                        } else {
                            "FORCED RESTART"
                        }
                        $cs.RestartEnforcedByIds = $enforcers
                    } else {
                        # Inactive tail steps (unchecked or APPLIED / APPLIED BY SYSTEM): do not duplicate FORCED RESTART
                        $cs.EffectiveRestart     = if ($cs.RestartMode -eq "FORCE RESTART") { "FORCE RESTART" } else { "DETECT AFTER INSTALL" }
                        $cs.RestartEnforcedByIds = @()
                    }
                }
            } else {
                # Only 1 active step at the very start of the chain (termOffset == 0 because tail is APPLIED/unchecked)
                # or no active steps remain (termOffset == -1): revert chain items to DETECT AFTER INSTALL (unless manual FORCE RESTART).
                for ($k = 0; $k -lt $chainSlice.Count; $k++) {
                    $cs = $chainSlice[$k]
                    $cs.RestartChainIds        = $chainIds
                    $cs.IsChainFallbackRestart = $false
                    $cs.EffectiveRestart       = if ($cs.RestartMode -eq "FORCE RESTART") { "FORCE RESTART" } else { "DETECT AFTER INSTALL" }
                    $cs.RestartEnforcedByIds   = @()
                }
            }
        }
        $idx++
    }

    # 4. Finalize RebootAfter flag on each step (no extra dynamic restart rows are inserted)
    foreach ($st in $cleanSteps) {
        $st.RebootAfter = ($st.EffectiveRestart -in @("FORCE RESTART", "FORCED RESTART"))
    }

    return $cleanSteps
}


# ==============================================================================
# SHAREPOINT EDITION CATALOG, LOGOS & MODULAR LINKS MANIFEST LOADER
# ==============================================================================
function Get-SPEditionsCatalog {
    [CmdletBinding()]
    param()
    return (Get-SPEditionCatalog)
}

function Get-SPEditionCatalog {
    [CmdletBinding()]
    param()
    $spCoreBaseExcluded = @(
        "az-Latn-AZ", "bg-BG", "bs-Latn-BA", "ca-ES", "cy-GB", "et-EE", "eu-ES", "ga-IE", "gl-ES",
        "hi-IN", "hr-HR", "id-ID", "kk-KZ", "lt-LT", "lv-LV", "mk-MK", "ms-MY",
        "prs-AF", "ro-RO", "sk-SK", "sl-SI", "sr-Cyrl-CS", "sr-Latn-CS", "uk-UA", "vi-VN"
    )
    $spf2010LpExcluded  = @("gl-ES", "mk-MK")
    $sps2010LpExcluded  = @("eu-ES", "gl-ES", "hi-IN", "mk-MK", "ms-MY")
    $spsseLpExcluded    = @("prs-AF")
    return @(
        [PSCustomObject]@{
            Code                 = "SPF2010"
            Title                = "Microsoft SharePoint Foundation 2010"
            ShortTitle           = "SharePoint Foundation 2010"
            VersionYear          = "2010"
            EditionType          = "Foundation"
            FolderName           = "SharePointFundation2010"
            DlSubfolder          = "sharePointFundation-2010"
            PrereqFolder         = "prerequisities-2010"
            LinksFileName        = "links-sp-fundation-2010.json"
            PrimaryColor         = "#D24726"
            AccentColor          = "#9E2B0E"
            BadgeText            = "14"
            SupportedLpCount     = 48
            SupportedBaseCount   = 25
            ExcludedLpCultures   = $spf2010LpExcluded
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $false
            DefaultTrialKey      = ""
            TrialKeys            = @()
        },
        [PSCustomObject]@{
            Code                 = "SPS2010"
            Title                = "Microsoft SharePoint Server 2010"
            ShortTitle           = "SharePoint Server 2010"
            VersionYear          = "2010"
            EditionType          = "Server"
            FolderName           = "SharePointServer2010"
            DlSubfolder          = "sharePointServer-2010"
            PrereqFolder         = "prerequisities-2010"
            LinksFileName        = "links-sp-server-2010.json"
            PrimaryColor         = "#0072BC"
            AccentColor          = "#D24726"
            BadgeText            = "S10"
            SupportedLpCount     = 45
            SupportedBaseCount   = 25
            ExcludedLpCultures   = $sps2010LpExcluded
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $true
            DefaultTrialKey      = "VK7BD-VBKWR-6FHD9-Q3HM9-6PKMX"
            TrialKeys            = @(
                [PSCustomObject]@{
                    Tier    = "Enterprise"
                    Key     = "VK7BD-VBKWR-6FHD9-Q3HM9-6PKMX"
                    LabelPl = "Enterprise Trial (180 dni) - VK7BD-VBKWR-6FHD9-Q3HM9-6PKMX"
                    LabelEn = "Enterprise Trial (180-day) - VK7BD-VBKWR-6FHD9-Q3HM9-6PKMX"
                },
                [PSCustomObject]@{
                    Tier    = "Standard"
                    Key     = "PTTCF-PCY26-D9V8F-8JF8B-XH8JP"
                    LabelPl = "Standard Trial (180 dni) - PTTCF-PCY26-D9V8F-8JF8B-XH8JP"
                    LabelEn = "Standard Trial (180-day) - PTTCF-PCY26-D9V8F-8JF8B-XH8JP"
                }
            )
        },
        [PSCustomObject]@{
            Code                 = "SPF2013"
            Title                = "Microsoft SharePoint Foundation 2013"
            ShortTitle           = "SharePoint Foundation 2013"
            VersionYear          = "2013"
            EditionType          = "Foundation"
            FolderName           = "SharePointFundation2013"
            DlSubfolder          = "sharePointFundation-2013"
            PrereqFolder         = "prerequisities-2013"
            LinksFileName        = "links-sp-fundation-2013.json"
            PrimaryColor         = "#0072C6"
            AccentColor          = "#004E8C"
            BadgeText            = "15"
            SupportedLpCount     = 50
            SupportedBaseCount   = 25
            ExcludedLpCultures   = @()
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $false
            DefaultTrialKey      = ""
            TrialKeys            = @()
        },
        [PSCustomObject]@{
            Code                 = "SPS2013"
            Title                = "Microsoft SharePoint Server 2013"
            ShortTitle           = "SharePoint Server 2013"
            VersionYear          = "2013"
            EditionType          = "Server"
            FolderName           = "SharePointServer2013"
            DlSubfolder          = "sharePointServer-2013"
            PrereqFolder         = "prerequisities-2013"
            LinksFileName        = "links-sp-server-2013.json"
            PrimaryColor         = "#005A9E"
            AccentColor          = "#003966"
            BadgeText            = "S13"
            SupportedLpCount     = 50
            SupportedBaseCount   = 25
            ExcludedLpCultures   = @()
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $true
            DefaultTrialKey      = "NQTMW-K63MQ-39G6H-B2CH9-FRDWJ"
            TrialKeys            = @(
                [PSCustomObject]@{
                    Tier    = "Enterprise"
                    Key     = "NQTMW-K63MQ-39G6H-B2CH9-FRDWJ"
                    LabelPl = "Enterprise Trial (180 dni) - NQTMW-K63MQ-39G6H-B2CH9-FRDWJ"
                    LabelEn = "Enterprise Trial (180-day) - NQTMW-K63MQ-39G6H-B2CH9-FRDWJ"
                }
            )
        },
        [PSCustomObject]@{
            Code                 = "SPS2016"
            Title                = "Microsoft SharePoint Server 2016"
            ShortTitle           = "SharePoint Server 2016"
            VersionYear          = "2016"
            EditionType          = "Server"
            FolderName           = "SharePointServer2016"
            DlSubfolder          = "sharePointServer-2016"
            PrereqFolder         = "prerequisities-2016"
            LinksFileName        = "links-sp-server-2016.json"
            PrimaryColor         = "#038387"
            AccentColor          = "#015C5F"
            BadgeText            = "16"
            SupportedLpCount     = 50
            SupportedBaseCount   = 25
            ExcludedLpCultures   = @()
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $true
            DefaultTrialKey      = "NQGJR-63HC8-XCRQH-MYVCH-3J3QR"
            TrialKeys            = @(
                [PSCustomObject]@{
                    Tier    = "Enterprise"
                    Key     = "NQGJR-63HC8-XCRQH-MYVCH-3J3QR"
                    LabelPl = "Enterprise Trial (180 dni) - NQGJR-63HC8-XCRQH-MYVCH-3J3QR"
                    LabelEn = "Enterprise Trial (180-day) - NQGJR-63HC8-XCRQH-MYVCH-3J3QR"
                },
                [PSCustomObject]@{
                    Tier    = "Standard"
                    Key     = "RTNGH-MQRV6-M3BWQ-DB748-VH7DM"
                    LabelPl = "Standard Trial (180 dni) - RTNGH-MQRV6-M3BWQ-DB748-VH7DM"
                    LabelEn = "Standard Trial (180-day) - RTNGH-MQRV6-M3BWQ-DB748-VH7DM"
                }
            )
        },
        [PSCustomObject]@{
            Code                 = "SPS2019"
            Title                = "Microsoft SharePoint Server 2019"
            ShortTitle           = "SharePoint Server 2019"
            VersionYear          = "2019"
            EditionType          = "Server"
            FolderName           = "SharePointServer2019"
            DlSubfolder          = "sharePointServer-2019"
            PrereqFolder         = "prerequisities-2019"
            LinksFileName        = "links-sp-server-2019.json"
            PrimaryColor         = "#03787C"
            AccentColor          = "#37A794"
            BadgeText            = "19"
            SupportedLpCount     = 50
            SupportedBaseCount   = 25
            ExcludedLpCultures   = @()
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $true
            DefaultTrialKey      = "M692G-8N2JP-GG8B2-2W2P7-YY7J6"
            TrialKeys            = @(
                [PSCustomObject]@{
                    Tier    = "Enterprise"
                    Key     = "M692G-8N2JP-GG8B2-2W2P7-YY7J6"
                    LabelPl = "Enterprise Trial (180 dni) - M692G-8N2JP-GG8B2-2W2P7-YY7J6"
                    LabelEn = "Enterprise Trial (180-day) - M692G-8N2JP-GG8B2-2W2P7-YY7J6"
                },
                [PSCustomObject]@{
                    Tier    = "Standard"
                    Key     = "F2DPD-HPNPV-WHKMK-G7C38-2G22J"
                    LabelPl = "Standard Trial (180 dni) - F2DPD-HPNPV-WHKMK-G7C38-2G22J"
                    LabelEn = "Standard Trial (180-day) - F2DPD-HPNPV-WHKMK-G7C38-2G22J"
                }
            )
        },
        [PSCustomObject]@{
            Code                 = "SPSSE"
            Title                = "Microsoft SharePoint Server Subscription Edition"
            ShortTitle           = "SharePoint Server SE"
            VersionYear          = "SE"
            EditionType          = "Server"
            FolderName           = "SharePointServerSE"
            DlSubfolder          = "sharePointServer-SE"
            PrereqFolder         = "prerequisities-SE"
            LinksFileName        = "links-sp-server-se.json"
            PrimaryColor         = "#0067B8"
            AccentColor          = "#004E8C"
            BadgeText            = "SE"
            SupportedLpCount     = 49
            SupportedBaseCount   = 25
            ExcludedLpCultures   = $spsseLpExcluded
            ExcludedBaseCultures = $spCoreBaseExcluded
            RequiresProductKey   = $true
            DefaultTrialKey      = "VW2FM-FN9FT-H22J4-WV9GT-H8VKF"
            TrialKeys            = @(
                [PSCustomObject]@{
                    Tier    = "Enterprise"
                    Key     = "VW2FM-FN9FT-H22J4-WV9GT-H8VKF"
                    LabelPl = "Enterprise Trial (180 dni) - VW2FM-FN9FT-H22J4-WV9GT-H8VKF"
                    LabelEn = "Enterprise Trial (180-day) - VW2FM-FN9FT-H22J4-WV9GT-H8VKF"
                },
                [PSCustomObject]@{
                    Tier    = "Standard"
                    Key     = "KGN4V-82BMC-H383V-QJVFT-VCHJ7"
                    LabelPl = "Standard Trial (180 dni) - KGN4V-82BMC-H383V-QJVFT-VCHJ7"
                    LabelEn = "Standard Trial (180-day) - KGN4V-82BMC-H383V-QJVFT-VCHJ7"
                }
            )
        }
    ) | ForEach-Object {
        $edItem = $_
        $winCat = Get-SPWindowsSystemsCatalog
        $edProf = if ($winCat -and $winCat.PSObject.Properties["pipelineExceptionMatrix"] -and $winCat.pipelineExceptionMatrix.editionProfiles -and $winCat.pipelineExceptionMatrix.editionProfiles.PSObject.Properties[$edItem.Code]) {
            $winCat.pipelineExceptionMatrix.editionProfiles.$($edItem.Code)
        } else { $null }
        if ($edProf) {
            if ($edProf.folderName)       { $edItem.FolderName   = [string]$edProf.folderName }
            if ($edProf.dlSubfolder)      { $edItem.DlSubfolder  = [string]$edProf.dlSubfolder }
            if ($edProf.prereqDlSubfolder){ $edItem.PrereqFolder = [string]$edProf.prereqDlSubfolder }
            $hiveVerVal  = if ($edProf.hiveVersion) { [string]$edProf.hiveVersion } else { "15" }
            $lpPrefVal   = if ($edProf.lpUnpackedPrefix) { [string]$edProf.lpUnpackedPrefix } else { "SharePointLP" }
            $lpDirFmtVal = if ($edProf.PSObject.Properties["lpUnpackedDirFmt"] -and $edProf.lpUnpackedDirFmt) { [string]$edProf.lpUnpackedDirFmt } else { "spf_lpk_sp1_x64_{0}" }
            $supStVal    = if ($edProf.PSObject.Properties["supportsStandaloneWorkgroup"] -and $null -ne $edProf.supportsStandaloneWorkgroup) { [bool]$edProf.supportsStandaloneWorkgroup } else { ($edItem.Code -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) }
            $lastPrerVal = if ($edProf.lastPrereqStepId) { [string]$edProf.lastPrereqStepId } else { "prereq-appfabric-hf" }
            $edItem | Add-Member -MemberType NoteProperty -Name "HiveVersion" -Value $hiveVerVal -Force
            $edItem | Add-Member -MemberType NoteProperty -Name "LpUnpackedPrefix" -Value $lpPrefVal -Force
            $edItem | Add-Member -MemberType NoteProperty -Name "LpUnpackedDirFmt" -Value $lpDirFmtVal -Force
            $edItem | Add-Member -MemberType NoteProperty -Name "SupportsStandaloneWorkgroup" -Value $supStVal -Force
            $edItem | Add-Member -MemberType NoteProperty -Name "SupportsAllowWindowsClientInstall" -Value ([bool]$edProf.supportsAllowWindowsClientInstall) -Force
            $edItem | Add-Member -MemberType NoteProperty -Name "LastPrereqStepId" -Value $lastPrerVal -Force
        }
        $effHiveVer = if ($edItem.PSObject.Properties["HiveVersion"] -and $edItem.HiveVersion) {
            [string]$edItem.HiveVersion
        } elseif ($edItem.Code -in @("SPF2010", "SPS2010")) {
            "14"
        } elseif ($edItem.Code -in @("SPF2013", "SPS2013")) {
            "15"
        } else {
            "16"
        }
        $isFoundationEd = ($edItem.EditionType -ieq "Foundation" -or $edItem.Code -in @("SPF2010", "SPF2013"))
        $defInstLoc = if ($isFoundationEd) {
            "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\$effHiveVer"
        } else {
            "C:\Program Files\Microsoft Office Servers"
        }
        $defDataLoc = if ($isFoundationEd) {
            "C:\Program Files\Windows SharePoint Services\$effHiveVer.0\Data"
        } else {
            "C:\Program Files\Microsoft Office Servers\$effHiveVer.0\Data"
        }
        $edItem | Add-Member -MemberType NoteProperty -Name "CanCustomizeInstallLocation" -Value ([bool](-not $isFoundationEd)) -Force
        $edItem | Add-Member -MemberType NoteProperty -Name "DefaultInstallLocation" -Value $defInstLoc -Force
        $edItem | Add-Member -MemberType NoteProperty -Name "DefaultDataLocation" -Value $defDataLoc -Force
        $edItem
    }
}

function Get-SPEditionSupportedCultures {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$EditionCode = "SPF2013"
    )
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    $cat = Get-SPLanguagesCatalog
    $exLp = @{}
    if ($ed -and $ed.PSObject.Properties['ExcludedLpCultures'] -and $ed.ExcludedLpCultures) {
        foreach ($c in $ed.ExcludedLpCultures) { $exLp[$c.ToLower()] = $true }
    }
    $exBase = @{}
    if ($ed -and $ed.PSObject.Properties['ExcludedBaseCultures'] -and $ed.ExcludedBaseCultures) {
        foreach ($c in $ed.ExcludedBaseCultures) { $exBase[$c.ToLower()] = $true }
    }
    $supLpList = New-Object System.Collections.Generic.List[string]
    $supLpMap  = @{}
    $supBaseList = New-Object System.Collections.Generic.List[string]
    $supBaseMap  = @{}
    foreach ($lo in $cat.List) {
        $cult = [string]$lo.culture
        $ck = $cult.ToLower()
        if (-not $exLp.ContainsKey($ck)) {
            $supLpList.Add($cult)
            $supLpMap[$ck] = $true
            if (-not $exBase.ContainsKey($ck)) {
                $supBaseList.Add($cult)
                $supBaseMap[$ck] = $true
            }
        }
    }
    return [PSCustomObject]@{
        EditionCode            = $ed.Code
        SupportedCultures      = $supLpList.ToArray()
        SupportedCultureMap    = $supLpMap
        SupportedBaseCultures  = $supBaseList.ToArray()
        SupportedBaseCultureMap = $supBaseMap
    }
}

function Format-SPCultureFolderName {
    [CmdletBinding()]
    param([string]$Culture = "en-US")
    if ([string]::IsNullOrWhiteSpace($Culture)) { return "en-US" }
    $c = $Culture.Trim().Replace('_', '-')
    if ($c -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})-([a-zA-Z0-9]{2,4})$') {
        return ($matches[1].ToLower() + "-" + $matches[2].Substring(0,1).ToUpper() + $matches[2].Substring(1).ToLower() + "-" + $matches[3].ToUpper())
    }
    if ($c -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})$') {
        return ($matches[1].ToLower() + "-" + $matches[2].ToUpper())
    }
    return $c
}

function Format-SPDlCultureFolderName {
    [CmdletBinding()]
    param([string]$Culture = "en-US")
    if ([string]::IsNullOrWhiteSpace($Culture)) { return "en_US" }
    $c = $Culture.Trim().Replace('-', '_')
    if ($c -match '^([a-zA-Z]{2,3})_([a-zA-Z]{2,4})_([a-zA-Z0-9]{2,4})$') {
        return ($matches[1].ToLower() + "_" + $matches[2].Substring(0,1).ToUpper() + $matches[2].Substring(1).ToLower() + "_" + $matches[3].ToUpper())
    }
    if ($c -match '^([a-zA-Z]{2,3})_([a-zA-Z]{2,4})$') {
        return ($matches[1].ToLower() + "_" + $matches[2].ToUpper())
    }
    return $c
}

function Resolve-SPDlEditionFolderName {
    [CmdletBinding()]
    param([string]$TagOrCode = "sharePointFundation-2013")
    switch -Regex ($TagOrCode.Trim()) {
        '^(SPF2010|2010F|sharePointFundation-2010)$' { return "sharePointFundation-2010" }
        '^(SPS2010|2010S|sharePointServer-2010)$'    { return "sharePointServer-2010" }
        '^(SPF2013|2013F|sharePointFundation-2013)$' { return "sharePointFundation-2013" }
        '^(SPS2013|2013S|sharePointServer-2013)$'    { return "sharePointServer-2013" }
        '^(SPS2016|2016S|sharePointServer-2016)$'    { return "sharePointServer-2016" }
        '^(SPS2019|2019S|sharePointServer-2019)$'    { return "sharePointServer-2019" }
        '^(SPSSE|SE|sharePointServer-SE)$'           { return "sharePointServer-SE" }
        default                                      { return "sharePointFundation-2013" }
    }
}

function Get-SPExpectedDlRelativeDir {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Item,
        [Parameter(Mandatory = $false)]
        [string]$DefaultEditionSubfolder = "sharePointFundation-2013"
    )
    $cat = [string]$Item.category
    $fn  = [string]$Item.downloadFileName
    $id  = [string]$Item.id
    $rawCult = if ($Item.PSObject.Properties['cultureCodes'] -and $Item.cultureCodes -and $Item.cultureCodes.Count -gt 0) {
        [string]$Item.cultureCodes[0]
    } elseif ($Item.PSObject.Properties['culture'] -and $Item.culture) {
        [string]$Item.culture
    } else {
        "en-US"
    }
    $dlCultFolder = Format-SPDlCultureFolderName -Culture $rawCult
    $normDefaultEd = Resolve-SPDlEditionFolderName -TagOrCode $DefaultEditionSubfolder

    $edFolder = if ($id -match '^spf2010' -or $fn -match '^(SharePoint_SP2|SharePointLanguagePack_SP2)') {
        if ($id -eq 'spf2010-cu-april2021-kb4504709' -and $normDefaultEd -eq 'sharePointServer-2010') {
            "sharePointServer-2010"
        } else {
            "sharePointFundation-2010"
        }
    } elseif ($id -match '^sps2010' -or $fn -match '^(SharePointServer|oserversp2010|ServerLanguagePack_SP2|wdsrv-x-none|xlsrvwfe-x-none)') {
        "sharePointServer-2010"
    } elseif ($id -match '^sps?2010-kb4504709-mui-' -or $fn -match '^wssmui-') {
        if ($normDefaultEd -in @("sharePointFundation-2010", "sharePointServer-2010")) { $normDefaultEd } else { "sharePointFundation-2010" }
    } elseif ($id -match '^sps2013' -or $fn -match '^(officeserver.*2013|officeserversp2013|officeserver\.img|officeserver_|coreserversp2013|svr_lpk_sp1_|serverlpksp2013|serverlanguagepacksp2013|ubersrv2013|ubersrv_|svrsetup)') {
        "sharePointServer-2013"
    } elseif ($id -match '^sps2016' -or $fn -match '(officeserver2016|serverlanguagepack2016|sts2016|wssloc2016)') {
        "sharePointServer-2016"
    } elseif ($id -match '^sps2019' -or $fn -match '(officeserver2019|serverlanguagepack2019|sts2019|wssloc2019)') {
        "sharePointServer-2019"
    } elseif ($id -match '^spsse' -or $fn -match '(officeserverSE|serverlanguagepackSE|stsSE|wsslocSE|uber-subscription|sts-subscription|wssloc-subscription)') {
        "sharePointServer-SE"
    } elseif ($id -match '^spf2013' -or $fn -match '^(sharepoint\.exe|sharepoint_sp1_|sharepointsp2013|spf_lpk|sharepointlpksp2013|ubersts2013|wsssetup)') {
        "sharePointFundation-2013"
    } else {
        $normDefaultEd
    }

    $sp2010PrereqIds = @("sqlncli-2008r2-sp3", "sqlsysclrtypes-2008r2-sp3", "adomd-2008r2-sp3", "sync-framework-v1-sp2010", "filterpack-2010-x64", "mschart-net35", "speech-platform-runtime-x64")

    switch ($cat) {
        { $_ -in @("preliminary_tools", "diagnostic_tools", "prep_extract") } { return "DL\tools" }
        "prereq-SP_2010" { return "DL\prerequisities-2010" }
        "prereq-SP_2013" { return "DL\prerequisities-2013" }
        "prereq-SP_2016" { return "DL\prerequisities-2016" }
        "prereq-SP_2019" { return "DL\prerequisities-2019" }
        "prereq-SP_SE"   { return "DL\prerequisities-SE" }
        "sharepoint_prerequisites" {
            if ($id -in $sp2010PrereqIds) { return "DL\prerequisities-2010" }
            $prereqFolder = switch ($normDefaultEd) {
                "sharePointFundation-2010" { "prerequisities-2010" }
                "sharePointServer-2010"    { "prerequisities-2010" }
                "sharePointServer-2016"    { "prerequisities-2016" }
                "sharePointServer-2019"    { "prerequisities-2019" }
                "sharePointServer-SE"      { "prerequisities-SE" }
                default                    { "prerequisities-2013" }
            }
            return "DL\$prereqFolder"
        }
        "sharepoint_core" {
            if ($rawCult -ieq "universal" -or $fn -match "^(wsssetup|svrsetup)") {
                $wssEd = if ($id -match "^svrsetup" -or $fn -match "^svrsetup") {
                    "sharePointServer-2013"
                } elseif ($id -match "^wsssetup" -or $fn -match "^wsssetup") {
                    "sharePointFundation-2013"
                } else {
                    $edFolder
                }
                return "DL\$wssEd\updates"
            }
            return "DL\$edFolder\$dlCultFolder"
        }
        "sharepoint_language_packs" {
            return "DL\$edFolder\$dlCultFolder"
        }
        "proofing_tools" {
            $prfEd = if ($normDefaultEd -eq "sharePointServer-2013") { "sharePointServer-2013" } else { "sharePointFundation-2013" }
            return "DL\$prfEd\$dlCultFolder"
        }
        { $_ -in @("sharepoint_cu", "sharepoint_cumulative_updates") } {
            if ($fn -match '-glb\.exe$' -or $fn -match '^ubersrv_') {
                return "DL\$edFolder\updates"
            }
            if ($rawCult -and $rawCult -ine "universal" -and $rawCult -ine "glb") {
                return "DL\$edFolder\$dlCultFolder"
            }
            return "DL\$edFolder\updates"
        }
        "sql_server" {
            if ($fn -match "^(SQLEXPR|SSMS-Setup|SQLServer20(14|16|17|19|22|25).*\.iso$)") { return "DL\sql" }
            return "DL\sql\updates"
        }
        { $_ -in @("windows_server_2012r2", "windows_updates_2012r2") } {
            if ($id -eq "ws2012r2-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-2012r2\sxs-neutral\9600" }
            return "DL\windows-2012r2\updates"
        }
        { $_ -in @("windows_server_2016", "windows_updates_2016") } {
            if ($id -eq "ws2016-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-2016\sxs-neutral\14393.0" }
            return "DL\windows-2016\updates"
        }
        { $_ -in @("windows_server_2019", "windows_updates_2019") } {
            if ($id -eq "ws2019-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-2019\sxs-neutral\17763.1" }
            return "DL\windows-2019\updates"
        }
        { $_ -in @("windows_server_2022", "windows_updates_2022") } {
            if ($id -eq "ws2022-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-2022\sxs-neutral\20348.1" }
            return "DL\windows-2022\updates"
        }
        { $_ -in @("windows_server_2025", "windows_updates_2025") } {
            if ($id -eq "ws2025-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-2025\sxs-neutral\26100.1" }
            return "DL\windows-2025\updates"
        }
        "windows_client_win7sp1" {
            if ($id -eq "win7sp1-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-7sp1\sxs-neutral\7601" }
            return "DL\windows-7sp1\updates"
        }
        "windows_client_win81" {
            if ($id -eq "win81-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-81\sxs-neutral\9600" }
            return "DL\windows-81\updates"
        }
        "windows_client_win10" {
            if ($id -eq "win10-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-10\sxs-neutral\19045.1" }
            return "DL\windows-10\updates"
        }
        "windows_client_win11" {
            if ($id -eq "win11-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-11\sxs-neutral\26100.1" }
            return "DL\windows-11\updates"
        }
        { $_ -in @("windows_client_sp2010", "windows_updates_client") } {
            if ($id -eq "winclient-netfx35-sxs" -or $fn -match "netfx3-ondemand") { return "DL\windows-10\sxs-neutral\19045.1" }
            return "DL\windows-7sp1\updates"
        }
        default { return "DL\tools" }
    }
}

function Get-SPEditionInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$EditionCode = "SPF2013"
    )
    $cat = Get-SPEditionCatalog
    $match = $cat | Where-Object { $_.Code -ieq $EditionCode } | Select-Object -First 1
    if ($match) { return $match }
    $def = $cat | Where-Object { $_.Code -ieq "SPF2013" } | Select-Object -First 1
    if ($def) { return $def }
    return $cat[0]
}

if ($null -eq $script:CachedLinksJsonByFile -or $script:CachedLinksJsonByFile -isnot [hashtable]) {
    $script:CachedLinksJsonByFile = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}

function Get-SPCatalogItemPipelineRank {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Item,
        [Parameter(Mandatory = $false)]
        [string]$PreferredOsCode = ""
    )
    $idLow  = if ($Item -and $Item.PSObject.Properties['id'] -and $Item.id) { ([string]$Item.id).ToLower() } else { "" }
    $catLow = if ($Item -and $Item.PSObject.Properties['category'] -and $Item.category) { ([string]$Item.category).ToLower() } else { "" }
    $prefOs = if (-not [string]::IsNullOrWhiteSpace($PreferredOsCode)) { $PreferredOsCode.Trim().ToUpper() } else { "" }

    # 1. Extraction utility (7-Zip) needed first to unpack archives
    if ($idLow -like "7zip*") { return 5 }

    # 2. Windows SxS & OS Updates (active/preferred OS placed first, then ordered by OS generation)
    switch ($catLow) {
        { $_ -in @("windows_server_2012r2", "windows_updates_2012r2") } { return $(if ($prefOs -eq "WS2012R2") { 10 } else { 11 }) }
        { $_ -in @("windows_server_2016", "windows_updates_2016") }     { return $(if ($prefOs -eq "WS2016")   { 10 } else { 12 }) }
        { $_ -in @("windows_server_2019", "windows_updates_2019") }     { return $(if ($prefOs -eq "WS2019")   { 10 } else { 13 }) }
        { $_ -in @("windows_server_2022", "windows_updates_2022") }     { return $(if ($prefOs -eq "WS2022")   { 10 } else { 14 }) }
        { $_ -in @("windows_server_2025", "windows_updates_2025") }     { return $(if ($prefOs -eq "WS2025")   { 10 } else { 15 }) }
        "windows_client_win7sp1"                                        { return $(if ($prefOs -eq "WIN7SP1")  { 10 } else { 16 }) }
        "windows_client_win81"                                          { return $(if ($prefOs -eq "WIN81")    { 10 } else { 17 }) }
        { $_ -in @("windows_client_win10", "windows_client_sp2010", "windows_updates_client") } { return $(if ($prefOs -eq "WIN10") { 10 } else { 18 }) }
        "windows_client_win11"                                          { return $(if ($prefOs -eq "WIN11")    { 10 } else { 19 }) }
    }

    # 3. SharePoint Prerequisites
    if ($catLow -like "prereq-sp_*" -or $catLow -eq "sharepoint_prerequisites") { return 20 }

    # 4. SQL Server Engine & Cumulative Updates (SSMS placed at end with management/diagnostic tools)
    if ($catLow -eq "sql_server") {
        if ($idLow -like "ssms*") { return 80 }
        return 30
    }

    # 5. SharePoint Core & Service Packs
    if ($catLow -eq "sharepoint_core") { return 40 }

    # 6. SharePoint Language Packs
    if ($catLow -eq "sharepoint_language_packs") { return 50 }

    # 7. SharePoint Proofing Tools
    if ($catLow -eq "proofing_tools") { return 60 }

    # 8. SharePoint Cumulative Updates
    if ($catLow -in @("sharepoint_cu", "sharepoint_cumulative_updates")) { return 70 }

    # 9. Management & Diagnostic Tools (SSMS, ULS Viewer, etc.)
    if ($catLow -in @("preliminary_tools", "diagnostic_tools")) { return 85 }

    return 90
}

function Get-SPLinksManifestItems {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ConfigDir,
        [Parameter(Mandatory = $false)]
        [string]$EditionCode = "SPF2013",
        [Parameter(Mandatory = $false)]
        [string[]]$EditionCodes = @(),
        [Parameter(Mandatory = $false)]
        [switch]$IncludeAllEditions,
        [Parameter(Mandatory = $false)]
        [string]$PreferredOsCode = ""
    )
    $edCatalog = @(Get-SPEditionCatalog)
    $winUpdatesManifest = if (Test-Path -LiteralPath (Join-Path $ConfigDir "links-windows-updates.json")) {
        "links-windows-updates.json"
    } else {
        "links-w2012r2-updates.json"
    }
    $sharedFiles = @(
        $winUpdatesManifest,
        "links-prerequirements.json",
        "links-sql.json"
    )
    $filesToLoad = New-Object System.Collections.Generic.List[string]
    foreach ($sf in $sharedFiles) { $filesToLoad.Add($sf) }

    $fileEditionMap = @{}
    foreach ($e in $edCatalog) {
        $fileEditionMap[$e.LinksFileName.ToLower()] = $e.Code
    }

    $requestedEdSet = @{}
    if ($IncludeAllEditions) {
        foreach ($e in $edCatalog) {
            $requestedEdSet[$e.Code.ToUpper()] = $true
            if (-not $filesToLoad.Contains($e.LinksFileName)) {
                $filesToLoad.Add($e.LinksFileName)
            }
        }
    } elseif ($EditionCodes -and $EditionCodes.Count -gt 0) {
        foreach ($ec in $EditionCodes) {
            if ([string]::IsNullOrWhiteSpace($ec)) { continue }
            $edObj = Get-SPEditionInfo -EditionCode $ec
            if ($edObj) {
                $requestedEdSet[$edObj.Code.ToUpper()] = $true
                if (-not $filesToLoad.Contains($edObj.LinksFileName)) {
                    $filesToLoad.Add($edObj.LinksFileName)
                }
            }
        }
    } else {
        $ed = Get-SPEditionInfo -EditionCode $EditionCode
        if ($ed) {
            $requestedEdSet[$ed.Code.ToUpper()] = $true
            if (-not $filesToLoad.Contains($ed.LinksFileName)) {
                $filesToLoad.Add($ed.LinksFileName)
            }
        }
    }

    $prereqCatEdMap = @{
        "prereq-SP_2010" = @("SPF2010", "SPS2010")
        "prereq-SP_2013" = @("SPF2013", "SPS2013")
        "prereq-SP_2016" = @("SPS2016")
        "prereq-SP_2019" = @("SPS2019")
        "prereq-SP_SE"   = @("SPSSE")
    }

    $allItems = New-Object System.Collections.Generic.List[object]
    $seenByIdKey = @{}
    foreach ($fn in $filesToLoad) {
        $fullPath = Join-Path $ConfigDir $fn
        $fnLower = $fn.ToLower()
        $ownerEdCode = if ($fileEditionMap.ContainsKey($fnLower)) { $fileEditionMap[$fnLower] } else { "ALL" }

        $list = $null
        if ($script:CachedLinksJsonByFile.ContainsKey($fullPath)) {
            $list = $script:CachedLinksJsonByFile[$fullPath]
        } elseif (Test-Path -LiteralPath $fullPath) {
            try {
                $rawText = Get-Content -LiteralPath $fullPath -Raw -Encoding UTF8 -ErrorAction Stop
                $raw = ConvertFrom-Json -InputObject $rawText -ErrorAction Stop
                $list = if ($null -ne $raw -and $raw.PSObject.Properties['items']) {
                    @($raw.items)
                } elseif ($null -ne $raw) {
                    @($raw)
                } else {
                    @()
                }
                $script:CachedLinksJsonByFile[$fullPath] = $list
            } catch {
                $list = @()
            }
        }
        if (-not $list) { continue }

        foreach ($it in $list) {
            if ($null -eq $it -or -not $it.PSObject.Properties['id']) { continue }
            $itemId = [string]$it.id
            $itemCat = if ($it.PSObject.Properties['category']) { [string]$it.category } else { "" }
            $mappedPrereqEds = if ($prereqCatEdMap.ContainsKey($itemCat)) { $prereqCatEdMap[$itemCat] } else { $null }
            if ($ownerEdCode -eq "ALL" -and $mappedPrereqEds) {
                $hasMatchEd = $false
                foreach ($pe in $mappedPrereqEds) {
                    if ($requestedEdSet.ContainsKey($pe)) { $hasMatchEd = $true; break }
                }
                if (-not $hasMatchEd) { continue }
            }
            $cultKey = if ($it.PSObject.Properties['culture'] -and $it.culture) {
                [string]$it.culture
            } elseif ($it.PSObject.Properties['cultureCodes'] -and $it.cultureCodes) {
                ($it.cultureCodes -join ",")
            } else {
                ""
            }
            $idKey = "$itemId|$cultKey"
            if (-not $seenByIdKey.ContainsKey($idKey)) {
                $edTagList = if ($ownerEdCode -eq "ALL") {
                    if ($mappedPrereqEds) { @($mappedPrereqEds) } else { @("ALL") }
                } else {
                    @($ownerEdCode)
                }
                # Shallow-clone cached manifest item so caller mutations or editionCodes aggregation never corrupt $script:CachedLinksJsonByFile
                $clonedProps = [ordered]@{}
                foreach ($cp in $it.PSObject.Properties) {
                    $clonedProps[$cp.Name] = $cp.Value
                }
                $clonedProps["editionCodes"] = $edTagList
                $clonedIt = [PSCustomObject]$clonedProps
                $seenByIdKey[$idKey] = $clonedIt
                $allItems.Add($clonedIt)
            } else {
                $existingIt = $seenByIdKey[$idKey]
                if ($ownerEdCode -ne "ALL" -and $existingIt.PSObject.Properties['editionCodes']) {
                    $curEds = @($existingIt.editionCodes)
                    if ($curEds -notcontains "ALL" -and $curEds -notcontains $ownerEdCode) {
                        $existingIt.editionCodes = $curEds + @($ownerEdCode)
                    }
                }
            }
        }
    }

    # Legacy fallback if links.json still exists
    if ($allItems.Count -eq 0) {
        $legacyPath = Join-Path $ConfigDir "links.json"
        if (Test-Path -LiteralPath $legacyPath) {
            try {
                $rawText = Get-Content -LiteralPath $legacyPath -Raw -Encoding UTF8 -ErrorAction Stop
                $raw = ConvertFrom-Json -InputObject $rawText -ErrorAction Stop
                $list = if ($null -ne $raw -and $raw.PSObject.Properties['items']) { @($raw.items) } elseif ($null -ne $raw) { @($raw) } else { @() }
                foreach ($it in $list) {
                    if ($null -ne $it -and $it.PSObject.Properties['id']) { $allItems.Add($it) }
                }
            } catch { $null = $_ }
        }
    }
    if ($allItems.Count -gt 1) {
        $indexedList = New-Object System.Collections.Generic.List[object] ($allItems.Count)
        for ($idx = 0; $idx -lt $allItems.Count; $idx++) {
            $curIt = $allItems[$idx]
            $pRank = Get-SPCatalogItemPipelineRank -Item $curIt -PreferredOsCode $PreferredOsCode
            $indexedList.Add([PSCustomObject]@{
                Rank = [int]$pRank
                Idx  = [int]$idx
                Item = $curIt
            })
        }
        $sortedWrappers = @($indexedList | Sort-Object -Property @{Expression={ $_.Rank }; Ascending=$true}, @{Expression={ $_.Idx }; Ascending=$true})
        $orderedOut = New-Object object[] ($sortedWrappers.Count)
        for ($j = 0; $j -lt $sortedWrappers.Count; $j++) {
            $orderedOut[$j] = $sortedWrappers[$j].Item
        }
        return $orderedOut
    }
    return $allItems.ToArray()
}

function Resolve-SPDownloadAllEditionCodes {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string[]]$SelectionKeys = @()
    )
    $out = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($rawKey in @($SelectionKeys)) {
        if ([string]::IsNullOrWhiteSpace($rawKey)) { continue }
        $baseCode = ($rawKey.Trim().ToUpper() -replace ':NON_EN$', '')
        if (-not [string]::IsNullOrWhiteSpace($baseCode) -and $seen.Add($baseCode)) {
            $out.Add($baseCode)
        }
    }
    return @($out.ToArray())
}

function Test-SPCoreItemIsNonEnglishBase {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        $Item
    )
    if (-not $Item) { return $false }
    $cat = if ($Item.PSObject.Properties['category'] -and $Item.category) { ([string]$Item.category).Trim().ToLower() } else { "" }
    if ($cat -ne "sharepoint_core") { return $false }

    $cults = @()
    if ($Item.PSObject.Properties['cultureCodes'] -and $Item.cultureCodes) {
        $cults = @($Item.cultureCodes | ForEach-Object { ([string]$_).Trim().ToLower() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    } elseif ($Item.PSObject.Properties['culture'] -and $Item.culture) {
        $cSingle = ([string]$Item.culture).Trim().ToLower()
        if (-not [string]::IsNullOrWhiteSpace($cSingle)) { $cults = @($cSingle) }
    }
    if ($cults.Count -eq 0) { return $false }
    foreach ($c in $cults) {
        if ($c -eq "en-us" -or $c -eq "universal") {
            return $false
        }
    }
    return $true
}

function Test-SPDownloadAllItemChecked {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Item,
        [Parameter(Mandatory = $false)]
        [string[]]$SelectionKeys = @(),
        [Parameter(Mandatory = $false)]
        [string]$CategoryKind = "",
        [Parameter(Mandatory = $false)]
        [hashtable]$OsCheckedMap = @{},
        [bool]$AnyOs = $true,
        [bool]$IncludePrereq = $true,
        [bool]$IncludeCore = $true,
        [bool]$IncludeLp = $true,
        [bool]$IncludeSql = $true
    )
    if (-not $Item -or -not $SelectionKeys -or $SelectionKeys.Count -eq 0) { return $false }

    $mainSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $nonEnSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($sk in @($SelectionKeys)) {
        if ([string]::IsNullOrWhiteSpace($sk)) { continue }
        $u = $sk.Trim().ToUpper()
        if ($u.EndsWith(":NON_EN")) {
            $bc = $u.Substring(0, $u.Length - 7)
            if (-not [string]::IsNullOrWhiteSpace($bc)) { [void]$nonEnSet.Add($bc) }
        } else {
            [void]$mainSet.Add($u)
        }
    }

    $edCodes = if ($Item.PSObject.Properties['editionCodes'] -and $Item.editionCodes) {
        @($Item.editionCodes | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    } else {
        @("ALL")
    }

    if (Test-SPCoreItemIsNonEnglishBase -Item $Item) {
        if (-not $IncludeCore -or $nonEnSet.Count -eq 0) { return $false }
        foreach ($ec in $edCodes) {
            if ($nonEnSet.Contains($ec)) { return $true }
        }
        return $false
    }

    if ($mainSet.Count -eq 0) { return $false }

    $matchesMain = ($edCodes -contains "ALL")
    if (-not $matchesMain) {
        foreach ($ec in $edCodes) {
            if ($mainSet.Contains($ec)) {
                $matchesMain = $true
                break
            }
        }
    }
    if (-not $matchesMain) { return $false }

    if ($CategoryKind -and $OsCheckedMap -and $OsCheckedMap.ContainsKey($CategoryKind)) {
        return [bool]$OsCheckedMap[$CategoryKind]
    }
    switch ($CategoryKind) {
        "PREREQ_OS"   { return [bool]($IncludePrereq -and $AnyOs) }
        "PREREQ_TOOL" { return [bool]$IncludePrereq }
        "SP_CORE"     { return [bool]$IncludeCore }
        "SP_CU"       { return [bool]$IncludeCore }
        "SP_LP"       { return [bool]$IncludeLp }
        "PROOFING"    { return [bool]$IncludeLp }
        "SQL"         { return [bool]$IncludeSql }
        default       { return $true }
    }
}
