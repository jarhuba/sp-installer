<#
.SYNOPSIS
    Automated static analysis and behavioral unit test suite for SharePoint Unified Installer.
    Runs standalone via `pwsh -NoProfile -NonInteractive -File tests/SPInstaller.Tests.ps1`
    or under Pester.

.NOTES
    File Name: SPInstaller.Tests.ps1
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent $PSScriptRoot
$script:Passed = 0
$script:Failed = 0
$script:Failures = New-Object 'System.Collections.Generic.List[string]'

function Assert-Test {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][scriptblock]$TestBlock
    )
    try {
        $ok = & $TestBlock
        if ($ok -eq $false) {
            throw "Assertion returned false."
        }
        $script:Passed++
        Write-Host "[PASS] $Name" -ForegroundColor Green
    } catch {
        $script:Failed++
        $msg = "[FAIL] $Name : $($_.Exception.Message)"
        $script:Failures.Add($msg)
        Write-Host $msg -ForegroundColor Red
    }
}

function Assert-Equal {
    param($Actual, $Expected, [string]$Context = "")
    if ($Actual -ne $Expected) {
        throw "$Context Expected '$Expected', got '$Actual'."
    }
}

# ==============================================================================
# 1. STATIC ANALYSIS: AST PARSE, ENCODING (BOM/LF), DUPLICATES, PS 2.0, PATTERNS
# ==============================================================================
$allPs1 = @(Get-ChildItem -Path $repoRoot -Include *.ps1 -Recurse | Where-Object {
    $_.FullName -notmatch '[\\/](DL|InstallersUnpacked|logs|\.git)[\\/]'
})

Assert-Test "All .ps1 files parse with zero AST errors ($($allPs1.Count) files)" {
    $bad = @()
    foreach ($f in $allPs1) {
        $t = $null; $e = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$t, [ref]$e)
        if ($e.Count -gt 0) {
            $bad += "$($f.Name): $($e[0].Extent.StartLineNumber): $($e[0].Message)"
        }
    }
    if ($bad.Count -gt 0) { throw ($bad -join "; ") }
    return $true
}

Assert-Test "All .ps1 files use UTF-8 WITH BOM and LF line endings" {
    $bad = @()
    foreach ($f in $allPs1) {
        $b = [System.IO.File]::ReadAllBytes($f.FullName)
        $hasBom = ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
        $hasCrlf = [System.Text.Encoding]::UTF8.GetString($b).Contains("`r`n")
        if (-not $hasBom) { $bad += "$($f.Name): missing UTF-8 BOM" }
        if ($hasCrlf)     { $bad += "$($f.Name): contains CRLF" }
    }
    if ($bad.Count -gt 0) { throw ($bad -join "; ") }
    return $true
}

Assert-Test "install-sp.cmd and check_permissions.sql preserve CRLF line endings" {
    foreach ($rel in @("install-sp.cmd", "scripts/sql/check_permissions.sql")) {
        $fp = Join-Path $repoRoot $rel
        $txt = [System.IO.File]::ReadAllText($fp)
        if (-not $txt.Contains("`r`n")) {
            throw "$rel does not use CRLF"
        }
    }
    return $true
}

Assert-Test "Zero duplicate function definitions across all .ps1 files" {
    $seen = @{}
    $dups = @()
    foreach ($f in $allPs1) {
        $t = $null; $e = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$t, [ref]$e)
        $fns = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
        foreach ($fn in $fns) {
            $k = $fn.Name.ToLower()
            if ($seen.ContainsKey($k)) {
                $dups += "$($fn.Name) ($($seen[$k]) & $($f.Name))"
            } else {
                $seen[$k] = $f.Name
            }
        }
    }
    if ($dups.Count -gt 0) { throw ($dups -join "; ") }
    return $true
}

Assert-Test "PowerShell 2.0 compatibility check on PS 2.0 / Hive 14 scripts" {
    $ps2Scripts = @(
        "install-sp.ps1",
        "clean-local.ps1",
        "scripts/Bootstrap-NetFramework48.ps1",
        "scripts/modules/SPInstaller.Core.ps1",
        "scripts/extra/Upgrade-SPDatabases.ps1",
        "scripts/extra/Initialize-SPStateService.ps1",
        "scripts/extra/Get-SPDatabaseStatus.ps1",
        "scripts/extra/Repair-SPServices.ps1"
    )
    $bad = @()
    foreach ($rel in $ps2Scripts) {
        $fp = Join-Path $repoRoot $rel
        $txt = [System.IO.File]::ReadAllText($fp)
        # Disallow PS 3.0+ syntax in PS 2.0 scripts:
        # - [ordered], [PSCustomObject]@{...}, IsNullOrWhiteSpace, -in / -notin, *>&1
        # - Note: `if ($PSScriptRoot) { ... } else { Split-Path ... }` is valid PS 2.0 fallback; only unguarded $PSScriptRoot breaks PS 2.0.
        $m = [regex]::Match($txt, '(\[ordered\]|\[PSCustomObject\]\s*@\{|IsNullOrWhiteSpace|\s-in\s|\s-notin\s|\*>&1)')
        if ($m.Success) {
            $bad += "$rel matched forbidden PS3+ construct '$($m.Value)'"
        }
    }
    if ($bad.Count -gt 0) { throw ($bad -join "; ") }
    return $true
}

Assert-Test "Forbidden pattern and deleted legacy GUI regression scan" {
    $bad = @()
    foreach ($f in $allPs1) {
        if ($f.Name -eq "SPInstaller.Tests.ps1") { continue }
        $txt = [System.IO.File]::ReadAllText($f.FullName)
        if ($txt -match '(?m)^[^#]*\bUpgrade-SPDatabase\s+-') { $bad += "$($f.Name): calls non-existent Upgrade-SPDatabase" }
        if ($txt -match 'Eviction\s+None')                     { $bad += "$($f.Name): uses Eviction None" }
        if ($txt -match 'Show-SPDownloadGUI\.ps1')             { $bad += "$($f.Name): references deleted Show-SPDownloadGUI.ps1" }
        if ($txt -match 'Show-SPInstallModeDialog\.ps1')       { $bad += "$($f.Name): references deleted Show-SPInstallModeDialog.ps1" }
        if ($txt -match 'RunPackageExtraction')                { $bad += "$($f.Name): references dead RunPackageExtraction" }
        if ($txt -match 'Win32SqlLogonHelper')                 { $bad += "$($f.Name): references removed duplicate Win32SqlLogonHelper" }
        if ($txt -match 'C:\\Users\\Public\\sp_original_user\.txt') { $bad += "$($f.Name): references removed Public sp_original_user.txt" }
        if ($txt -match '\.Replace\(\[char\]\d+,\s*""\)')           { $bad += "$($f.Name): .Replace([char]N, '') binds char overload and throws at runtime" }
    }
    if ($bad.Count -gt 0) { throw ($bad -join "; ") }
    return $true
}

# ==============================================================================
# 2. BEHAVIORAL UNIT TESTS ON EXTRACTED MODULES
# ==============================================================================
. (Join-Path $repoRoot "scripts/modules/SPInstaller.Core.ps1")
. (Join-Path $repoRoot "scripts/modules/SPInstaller.Catalog.ps1")
. (Join-Path $repoRoot "scripts/modules/SPInstaller.ConfigWizard.ps1")

Assert-Test "ConvertTo-SPWindowsArgument quotes spaces, quotes, and trailing backslashes safely" {
    Assert-Equal (ConvertTo-SPWindowsArgument -Value 'simple') 'simple' "simple"
    Assert-Equal (ConvertTo-SPWindowsArgument -Value '') '""' "empty"
    Assert-Equal (ConvertTo-SPWindowsArgument -Value 'C:\Program Files\SharePoint\') '"C:\Program Files\SharePoint\\"' "trailing backslash"
    Assert-Equal (ConvertTo-SPWindowsArgument -Value 'a"b c') '"a\"b c"' "embedded quote"
    return $true
}

Assert-Test "ConvertTo-SPRedactedLogText masks passwords, passphrases, and product keys" {
    # Load ConvertTo-SPRedactedLogText via AST definition from Start-SPInstallerGUI.ps1 without executing GUI
    $startPath = Join-Path $repoRoot "scripts/Start-SPInstallerGUI.ps1"
    $t = $null; $e = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($startPath, [ref]$t, [ref]$e)
    $fnAst = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq "ConvertTo-SPRedactedLogText" }, $true)
    if (-not $fnAst) { throw "ConvertTo-SPRedactedLogText not found in Start-SPInstallerGUI.ps1" }
    Invoke-Expression $fnAst.Extent.Text

    $sample = 'psconfig.exe -cmd configdb -create -passphrase "S3cr3t!Pass" -password "MyP@ss" /PID="12345-12345-12345-12345-12345" Password=TopSecret;'
    $redacted = ConvertTo-SPRedactedLogText -Text $sample
    if ($redacted -match 'S3cr3t!Pass|MyP@ss|12345-12345-12345-12345-12345|TopSecret') {
        throw "Sensitive token leaked in redacted output: $redacted"
    }
    return $true
}

Assert-Test "Resolve-SPDetectedOsCode maps all 9 Windows Server and Client builds accurately" {
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows Server 2012 R2 Standard" -OsBuild 9600 -ProductType 3) "WS2012R2" "WS2012R2"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows Server 2016 Standard" -OsBuild 14393 -ProductType 3) "WS2016" "WS2016"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows Server 2019 Standard" -OsBuild 17763 -ProductType 3) "WS2019" "WS2019"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows Server 2022 Standard" -OsBuild 20348 -ProductType 3) "WS2022" "WS2022"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows Server 2025 Standard" -OsBuild 26100 -ProductType 3) "WS2025" "WS2025"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows 7 Professional" -OsBuild 7601 -ProductType 1) "WIN7SP1" "WIN7SP1"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows 8.1 Pro" -OsBuild 9600 -ProductType 1) "WIN81" "WIN81"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows 10 Pro" -OsBuild 19045 -ProductType 1) "WIN10" "WIN10"
    Assert-Equal (Resolve-SPDetectedOsCode -OsCaption "Microsoft Windows 11 Pro" -OsBuild 22631 -ProductType 1) "WIN11" "WIN11"
    return $true
}

Assert-Test "Resolve-SPEditionProductKey and Resolve-SPSqlProductKey return valid formatted keys" {
    $k2016 = Resolve-SPEditionProductKey -EditionCode "SPS2016"
    if (-not $k2016 -or $k2016 -notmatch '^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$') {
        throw "Invalid SPS2016 default key: $k2016"
    }
    $fakeSettings = [PSCustomObject]@{ EditionSqlKeys = @{ SPS2019 = "33333-00000-00000-00000-00000" } }
    $sql2022 = Resolve-SPSqlProductKey -EditionCode "SPS2019" -OsCode "WIN10" -Settings $fakeSettings
    Assert-Equal $sql2022 "22222-00000-00000-00000-00000" "SQL 2022 WIN10 PID fallback"
    return $true
}

Assert-Test "Get-SPExpectedDlRelativeDir routes renamed 2010/2013 catalog IDs accurately" {
    $d1 = Get-SPExpectedDlRelativeDir -Item ([PSCustomObject]@{ id = "sps2010-wss-cu-april2021-kb4504709"; category = "sharepoint_cu"; downloadFileName = "wss-x-none.cab" }) -DefaultEditionSubfolder "sharePointServer-2010"
    if ($d1 -notlike "DL\sharePointServer-2010*") { throw "Unexpected path for sps2010-wss-cu: $d1" }

    $d2 = Get-SPExpectedDlRelativeDir -Item ([PSCustomObject]@{ id = "sps2010-kb4504709-mui-pl-pl"; category = "sharepoint_language_packs"; downloadFileName = "wssmui-pl-pl.cab"; cultureCodes = @("pl-PL") }) -DefaultEditionSubfolder "sharePointServer-2010"
    if ($d2 -notlike "DL\sharePointServer-2010*") { throw "Unexpected path for sps2010-mui: $d2" }

    $d3 = Get-SPExpectedDlRelativeDir -Item ([PSCustomObject]@{ id = "spf2013-proofing-tools-kb2920730-pl-pl"; category = "proofing_tools"; downloadFileName = "proof-pl-pl.cab"; cultureCodes = @("pl-PL") }) -DefaultEditionSubfolder "sharePointFundation-2013"
    if ($d3 -notlike "DL\sharePointFundation-2013*") { throw "Unexpected path for spf2013 proofing: $d3" }
    return $true
}

Assert-Test "Test-SPIcoHasMinimumSize distinguishes valid 48px ICO from undersized/corrupt ICO" {
    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_ico_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    try {
        $goodIco = Join-Path $tmpDir "good.ico"
        $smallIco = Join-Path $tmpDir "small.ico"
        $badIco = Join-Path $tmpDir "bad.ico"

        # Minimal valid 1-entry 48x48 ICO header (6 + 16 = 22 bytes)
        $goodBytes = [byte[]]@(0,0, 1,0, 1,0,  48,48, 0,0, 1,0, 32,0, 0,0,0,0, 22,0,0,0)
        $smallBytes = [byte[]]@(0,0, 1,0, 1,0, 16,16, 0,0, 1,0, 32,0, 0,0,0,0, 22,0,0,0)
        [System.IO.File]::WriteAllBytes($goodIco, $goodBytes)
        [System.IO.File]::WriteAllBytes($smallIco, $smallBytes)
        [System.IO.File]::WriteAllText($badIco, "not an icon")

        Assert-Equal (Test-SPIcoHasMinimumSize -Path $goodIco -MinDimension 32) $true "48x48 ICO should pass"
        Assert-Equal (Test-SPIcoHasMinimumSize -Path $smallIco -MinDimension 32) $false "16x16 ICO should fail"
        Assert-Equal (Test-SPIcoHasMinimumSize -Path $badIco -MinDimension 32) $false "corrupt ICO should fail"
    } finally {
        Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    return $true
}

Assert-Test "Build-SPFarmConfigScript safely escapes metacharacters and produces valid PS AST" {
    $evilPass = "P@ss'word`$(Get-Date);`"evil`"\end"
    $spec = @{
        DbPrefix            = "SP_O'Reilly_"
        ServiceAppPoolName  = "Pool ' `$(whoami) `"test`""
        FarmAccount         = "LAB\sp_farm"
        ServicesAccount     = "LAB\sp_svc"
        AppPoolAccount      = "LAB\sp_app"
        SearchAccount       = "LAB\sp_srch"
        AccountPassword     = $evilPass
        RegisterManagedAccts = $true
        CreateStateService  = $true
        CreateUsageService  = $true
        CreateWebApp        = $true
        WebAppName          = "SharePoint - 80"
        WebAppPort          = 80
        WebAppUrl           = "http://sp-host"
        ContentDbName       = "WSS_Content"
        SiteTitle           = "O'Reilly `$(whoami) Portal"
        SitePrimaryAdmin    = "LAB\admin"
        SiteTemplate        = "STS#0"
        SiteLcid            = 1033
    }
    $scriptText = Build-SPFarmConfigScript -Spec $spec -EditionCode "SPS2019" -HiveShort "16" -UseEnvironmentSecrets
    if ([string]::IsNullOrWhiteSpace($scriptText)) { throw "Generated script was empty" }
    $t = $null; $e = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptText, [ref]$t, [ref]$e)
    if ($e.Count -gt 0) {
        throw "Generated farm config script failed AST parse: $($e[0].Message)"
    }
    if ($scriptText.Contains($evilPass)) {
        throw "Plaintext secret leaked into script when -UseEnvironmentSecrets was set"
    }
    $scriptInline = Build-SPFarmConfigScript -Spec $spec -EditionCode "SPS2019" -HiveShort "16"
    $t2 = $null; $e2 = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptInline, [ref]$t2, [ref]$e2)
    if ($e2.Count -gt 0) {
        throw "Generated inline farm config script failed AST parse: $($e2[0].Message)"
    }
    # Verify SPF2010 (Hive 14 / PowerShell 2.0) generates native SPSearch4 provisioning without .NET 4.0 IsNullOrWhiteSpace
    $spec10 = @{
        DbPrefix        = "SP10_"
        FarmAccount     = "CANTOSO\sp10-farm"
        AppPoolAccount  = "CANTOSO\sp10-apppool"
        ServicesAccount = "CANTOSO\sp10-services"
        SearchAccount   = "CANTOSO\sp10-search"
        CrawlAccount    = "CANTOSO\sp10-crawl"
        AccountPassword = 'Pa$$w0rd'
        SvcUsage        = $true
        SvcBdc          = $true
        SvcSearch       = $true
        CreateWebApp    = $true
        WebAppAuth      = "ClaimsKerberos"
        WebAppContentDb = "SP10_WSS_Content"
        SiteLcid        = 1045
    }
    $script10 = Build-SPFarmConfigScript -Spec $spec10 -EditionCode "SPF2010" -HiveShort "14" -UseEnvironmentSecrets
    $t10 = $null; $e10 = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($script10, [ref]$t10, [ref]$e10)
    if ($e10.Count -gt 0) {
        throw "Generated SPF2010 Stage-2 script failed AST parse: $($e10[0].Message)"
    }
    if ($script10 -notmatch 'spsearch' -or $script10 -notmatch 'SearchServiceInstance') {
        throw "SPF2010 Stage-2 script must provision SPSearch4 via stsadm -o spsearch and bind SearchServiceInstance on ContentDatabases"
    }
    if ($script10 -match 'IsNullOrWhiteSpace') {
        throw "SPF2010 (Hive 14 / PS 2.0) generated Stage-2 script must not use .NET 4.0-only String.IsNullOrWhiteSpace"
    }
    # Verify SPS2013 Enterprise Stage-2 script (all 8 service apps) parses cleanly and never calls parameterless Get-SPMetadataServiceApplication
    $specSps13 = @{
        DbPrefix           = "SPS13_"
        FarmAccount        = "CANTOSO\sps13-farm"
        AppPoolAccount     = "CANTOSO\sps13-apppool"
        ServicesAccount    = "CANTOSO\sps13-services"
        SearchAccount      = "CANTOSO\sps13-search"
        CrawlAccount       = "CANTOSO\sps13-crawl"
        AccountPassword    = 'Pa$$w0rd'
        SvcState           = $true
        SvcUsage           = $true
        SvcManagedMetadata = $true
        SvcSecureStore     = $true
        SvcBdc             = $true
        SvcUserProfile     = $true
        SvcAppManagement   = $true
        SvcSearch          = $true
        CreateWebApp       = $true
        WebAppAuth         = "ClaimsKerberos"
        WebAppContentDb    = "SPS13_WSS_Content"
        SiteLcid           = 1033
    }
    $scriptSps13 = Build-SPFarmConfigScript -Spec $specSps13 -EditionCode "SPS2013" -HiveShort "15" -UseEnvironmentSecrets
    $ts13 = $null; $es13 = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptSps13, [ref]$ts13, [ref]$es13)
    if ($es13.Count -gt 0) {
        throw "Generated SPS2013 Stage-2 script failed AST parse: $($es13[0].Message)"
    }
    if ($scriptSps13 -match 'Get-SPMetadataServiceApplication\s+-ErrorAction') {
        throw "SPS2013 Stage-2 script must not call parameterless Get-SPMetadataServiceApplication (mandatory -Identity hangs stdin)"
    }
    if ($scriptSps13 -notmatch 'TempPath' -or $scriptSps13 -notmatch 'SearchTemp') {
        throw "SPS2013 Stage-2 Search script must configure Gathering Manager TempPath to prevent Event 1313 / mssdmn 0x80070057"
    }
    # Verify per-account passwords (AppPool/Services/Search/Crawl) route independently with zero plaintext leak under -UseEnvironmentSecrets
    $specSep = @{
        DbPrefix                = "SP14_"
        FarmAccount             = "CANTOSO\sp14-farm"
        AppPoolAccount          = "CANTOSO\sp14-apppool"
        ServicesAccount         = "CANTOSO\sp14-services"
        SearchAccount           = "CANTOSO\sp14-search"
        CrawlAccount            = "CANTOSO\sp14-crawl"
        AccountPassword         = "FarmPass#1"
        UseSeparatePasswords    = $true
        AppPoolPassword         = "AppPoolPass#2"
        ServicesPassword        = "SvcPass#3"
        SearchPassword          = "SearchPass#4"
        CrawlPassword           = "CrawlPass#5"
        RegisterAppPoolAccount  = $true
        RegisterServicesAccount = $true
        RegisterSearchAccount   = $true
        RegisterFarmAccount     = $true
        SvcSearch               = $true
        CreateWebApp            = $true
    }
    $scriptSepEnv = Build-SPFarmConfigScript -Spec $specSep -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $tSep = $null; $eSep = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptSepEnv, [ref]$tSep, [ref]$eSep)
    if ($eSep.Count -gt 0) { throw "Per-account password Stage-2 script failed AST parse: $($eSep[0].Message)" }
    foreach ($leakPw in @("FarmPass#1", "AppPoolPass#2", "SvcPass#3", "SearchPass#4", "CrawlPass#5")) {
        if ($scriptSepEnv.Contains($leakPw)) { throw "Plaintext per-account password leaked into -UseEnvironmentSecrets script: $leakPw" }
    }
    foreach ($reqSepTok in @(
        'SPWIZ_APPPOOL_PASS',
        'SPWIZ_SERVICES_PASS',
        'SPWIZ_SEARCH_PASS',
        'SPWIZ_CRAWL_PASS',
        "PSCredential('CANTOSO\sp14-apppool', `$secAppPoolPass)",
        "PSCredential('CANTOSO\sp14-services', `$secServicesPass)",
        "PSCredential('CANTOSO\sp14-search', `$secSearchPass)",
        "PSCredential('CANTOSO\sp14-farm', `$secAccPass)",
        '-ServicePassword $secSearchPass',
        '-DefaultContentAccessAccountPassword $secCrawlPass'
    )) {
        if ($scriptSepEnv -notlike "*$reqSepTok*") { throw "Per-account password Stage-2 script missing expected wiring: $reqSepTok" }
    }
    if ($scriptSepEnv -notlike '*SP14_WSS_Content_Root*') {
        throw "Build-SPFarmConfigScript must default Content DB to prefixed <DbPrefix>WSS_Content_Root when WebAppContentDb is omitted"
    }
    $scriptSepInline = Build-SPFarmConfigScript -Spec $specSep -EditionCode "SPF2013" -HiveShort "15"
    $tSepIn = $null; $eSepIn = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptSepInline, [ref]$tSepIn, [ref]$eSepIn)
    if ($eSepIn.Count -gt 0) { throw "Inline per-account password Stage-2 script failed AST parse: $($eSepIn[0].Message)" }
    # Verify hyphenated prefix (e.g. SP01- / SP13-) normalizes SQL DB names ('-' -> '_') while keeping Web App & Site Title prefix cleanly
    $specHyphen = @{
        DbPrefix                = "SP13_"
        RawPrefix               = "SP13-"
        FarmAccount             = "CANTOSO\sp13-farm"
        AppPoolAccount          = "CANTOSO\sp13-apppool"
        ServicesAccount         = "CANTOSO\sp13-services"
        SearchAccount           = "CANTOSO\sp13-search"
        AccountPassword         = "Pass#1"
        RegisterAppPoolAccount  = $true
        SvcUsage                = $true
        SvcSearch               = $true
        CreateWebApp            = $true
    }
    $scriptHyphen = Build-SPFarmConfigScript -Spec $specHyphen -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $tHyp = $null; $eHyp = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptHyphen, [ref]$tHyp, [ref]$eHyp)
    if ($eHyp.Count -gt 0) { throw "Hyphen-prefix Stage-2 script failed AST parse: $($eHyp[0].Message)" }
    foreach ($hTok in @('SP13_UsageAndHealth', 'SP13_Search', 'SP13_WSS_Content_Root', "'SP13-SharePoint Web Services Default'", "'SP13-SharePoint Search Service Pool'", "'SP13-SharePoint'", "'SP13-SharePoint Intranet'")) {
        if ($scriptHyphen -notlike "*$hTok*") { throw "Hyphen-prefix Stage-2 script missing expected token: $hTok" }
    }
    if ($scriptHyphen -like '*SP13-WSS_Content*' -or $scriptHyphen -like '*SP13-UsageAndHealth*' -or $scriptHyphen -like '*SharePoint - 80*') {
        throw "Hyphen-prefix Stage-2 script must normalize SQL DB names to '_' and omit '- 80' from WebAppName"
    }

    # Verify empty prefix (Mode 2 Stand-alone default) produces clean unprefixed DB, Pool, Web App, and Site Title names
    $specEmpty = @{
        DbPrefix                = ""
        RawPrefix               = ""
        FarmAccount             = "NT AUTHORITY\NetworkService"
        SitePrimaryAdmin        = "SRV01\Administrator"
        SvcUsage                = $true
        SvcSearch               = $true
        CreateWebApp            = $true
    }
    $scriptEmpty = Build-SPFarmConfigScript -Spec $specEmpty -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $tEmp = $null; $eEmp = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($scriptEmpty, [ref]$tEmp, [ref]$eEmp)
    if ($eEmp.Count -gt 0) { throw "Empty-prefix (Mode 2) Stage-2 script failed AST parse: $($eEmp[0].Message)" }
    foreach ($empTok in @("'UsageAndHealth'", "'Search'", "'WSS_Content_Root'", "'SharePoint Web Services Default'", "'SharePoint'", "'SharePoint Intranet'", "'SRV01\Administrator'")) {
        if ($scriptEmpty -notlike "*$empTok*") { throw "Empty-prefix (Mode 2) Stage-2 script missing expected token: $empTok" }
    }
    if ($scriptEmpty -like '*SP_UsageAndHealth*' -or $scriptEmpty -like '*SP01_*' -or $scriptEmpty -like '*SP01-*') {
        throw "Empty-prefix (Mode 2) Stage-2 script must not inject SP_ or SP01- prefix when DbPrefix/RawPrefix is empty"
    }

    $wizUiSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($wizPwTok in @('$chkSinglePassword', '$txtCommonPass', '$txtPassInstall', '$txtPassAppPool', '$txtPassServices', '$txtPassSearch', '$txtPassCrawl', '$MirrorCommonPasswordToAccounts', '$SyncMaPasswordLayout', '$LayoutTab1Columns', '$LayoutTab2', '$grpExecLive', '$grpDiagReport', '$UpdateExecButtonsVisual', '$ApplyDbPrefixToAllDbs', '$SwapAccountPrefixValue', '$GetOuTagFromPrefix', '$SwapSpOuPrefixValue', '$installerLaunchUser', '$activeSetupAccount', '$txtMaInstall.Enabled = ($InstallMode -eq "3")', '$txtPassInstall.Enabled = (($InstallMode -eq "3") -and (-not $useSingle))', '$initialRawPrefix = if ($InstallMode -eq "2") { "" } else { "SP-" }', '$grpAdSql.Visible = ($InstallMode -eq "3")', 'OU=SP,OU=SharePoint,OU=ServiceAccounts', 'Initialize-SPF2013KerberosAD.ps1', 'WSS_Content_Root', '$tabExec.Controls.Add($grpPreview)', 'SPWIZ_APPPOOL_PASS', 'SPWIZ_CRAWL_PASS', '[switch]$PreConfigMode', '$txtMaInstall', '$grpAdSql', '$txtAdDomFqdn', '$txtAdSpOu', '$chkAdPromoteDc', '$chkAdRelaxPwd', '$txtSqlEngine', '$chkSqlUseGmsa', '$cmbSqlAuthMode', '$btnAdVerify', '$btnAdProvision', '$SaveWizardAccountsConfig', '$ApplyLoadedProfileObject', 'PreConfigSaved')) {
        if (-not $wizUiSrc.Contains($wizPwTok)) { throw "Show-SPConfigWizard.ps1 missing unified wizard / DB prefix / AD-SQL / password / Mode-2 UI element: $wizPwTok" }
    }
    if ($wizUiSrc -like '*$tabFarmCfg*') {
        throw "Show-SPConfigWizard.ps1 must merge Tab 3 into Tab 1 (no leftover `$tabFarmCfg)"
    }
    if ($wizUiSrc.Contains('Show-SPAccountsKerberosGUI') -or $wizUiSrc.Contains('Show-SPAccountsKerberosDialog') -or $wizUiSrc.Contains('$btnWizAccountsKerb')) {
        throw "Show-SPConfigWizard.ps1 must not reference removed Show-SPAccountsKerberosGUI dialog or `$btnWizAccountsKerb button"
    }
    if ($wizUiSrc -like '*Set-SqlAliasRegistry -AliasName "sql-complete"*' -or $wizUiSrc -like '*Set-SqlAliasRegistry -AliasName "sql-single-server-farm"*') {
        throw "Show-SPConfigWizard.ps1 must register only the unified 'sql-server' SQL alias"
    }
    $rAl1 = Resolve-SqlAliasAndTarget -InputText "sql01.corp.local" -CurrentMode "1"
    $rAl3 = Resolve-SqlAliasAndTarget -InputText "localhost\SHAREPOINT" -CurrentMode "3"
    $rAlLeg = Resolve-SqlAliasAndTarget -InputText "sql-complete (sql02.corp.local)" -CurrentMode "1"
    Assert-Equal $rAl1.Alias "sql-server" "Mode 1 unified SQL alias"
    Assert-Equal $rAl3.Alias "sql-server" "Mode 3 unified SQL alias"
    Assert-Equal $rAlLeg.Alias "sql-server" "Legacy alias normalized to sql-server"
    Assert-Equal $rAlLeg.Target "sql02.corp.local" "Legacy alias target preserved"

    $tabModeSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/ui/Tab.Mode.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($reqTm in @('$btnPreConfigWizard', '$lblPreConfigStatus', 'OpenPreConfigWizard', 'IsMode3PreConfigRequiredAndMissing', '$txtInstallLoc')) {
        if ($tabModeSrc -notlike "*$reqTm*") { throw "Tab.Mode.ps1 missing expected streamlined Tab 1 token: $reqTm" }
    }
    foreach ($remTm in @('$txtDataLoc =', '$txtSrv =', '$btnTestSql =', '$btnCliconfg =', '$btnAccountsKerberos =')) {
        if ($tabModeSrc -like "*$remTm*") { throw "Tab.Mode.ps1 should remove moved SQL/Data/Accounts control: $remTm" }
    }
    $tabInstSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/ui/Tab.Install.ps1"), [System.Text.Encoding]::UTF8)
    if ($tabInstSrc -notlike '*IsMode3PreConfigRequiredAndMissing*') {
        throw "Tab.Install.ps1 must enforce Mode 3 pre-configuration readiness check"
    }
    $showGuiSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/Show-SPInstallerGUI.ps1"), [System.Text.Encoding]::UTF8)
    if ($showGuiSrc -notmatch 'OpenPsConfigWizard\s*=\s*\$false') {
        throw "Show-SPInstallerGUI.ps1 must default OpenPsConfigWizard to `$false (READY TO APPLY instead of CONFIG WINDOW)"
    }
    $startGuiSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/Start-SPInstallerGUI.ps1"), [System.Text.Encoding]::UTF8)
    if ($startGuiSrc -notlike '*IsMode3PreConfigRequiredAndMissing*') {
        throw "Start-SPInstallerGUI.ps1 must block Mode 3 installation start until wizard pre-configuration is validated"
    }
    $cwSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts/modules/SPInstaller.ConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    if ($cwSrc -notmatch '-NoProfile -NonInteractive -ExecutionPolicy Bypass') {
        throw "Invoke-SPWizardPowerShellScript must launch child powershell.exe with -NonInteractive to prevent stdin hangs"
    }
    return $true
}

Assert-Test "SPInstaller.State roundtrips settings, accounts config, and progress atomically" {
    $tmpState = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_state_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tmpState -Force | Out-Null
    try {
        $null = Save-SPInstallerSettings -StateDir $tmpState -Updates @{ InstallMode = "3"; SpEdition = "SPS2019"; UiLanguage = "pl-PL"; WizardPreConfigValidated = $true; WizardPreConfigMode = "3"; WizardPreConfigSummary = "SP01_Config | CANTOSO\sp01-farm" }
        $loaded = Get-SPInstallerSettings -StateDir $tmpState -ForceReload
        Assert-Equal $loaded.InstallMode "3" "InstallMode"
        Assert-Equal $loaded.SpEdition "SPS2019" "SpEdition"
        Assert-Equal $loaded.UiLanguage "pl-PL" "UiLanguage"
        Assert-Equal ([bool]$loaded.WizardPreConfigValidated) $true "WizardPreConfigValidated"
        Assert-Equal $loaded.WizardPreConfigMode "3" "WizardPreConfigMode"
        Assert-Equal $loaded.WizardPreConfigSummary "SP01_Config | CANTOSO\sp01-farm" "WizardPreConfigSummary"

        $null = Save-SPAccountsConfig -StateDir $tmpState -ConfigObject ([PSCustomObject]@{ InstallMode = "3"; FarmAccount = "LAB\sp_farm"; RelaxLabPasswordPolicy = $false })
        $acc = Get-SPAccountsConfig -StateDir $tmpState
        Assert-Equal $acc.FarmAccount "LAB\sp_farm" "FarmAccount"
        Assert-Equal ([bool]$acc.RelaxLabPasswordPolicy) $false "RelaxLabPasswordPolicy"

        $null = Save-SPProgressState -StateDir $tmpState -ProgressObject ([PSCustomObject]@{ LastStep = "sql-optimize"; Status = "DONE" })
        $prog = Get-SPProgressState -StateDir $tmpState
        Assert-Equal $prog.LastStep "sql-optimize" "LastStep"
    } finally {
        Remove-Item -LiteralPath $tmpState -Recurse -Force -ErrorAction SilentlyContinue
    }
    return $true
}

Assert-Test "49-language lazy loader resolves Tooltips and StepDescriptions across locales" {
    . (Join-Path $repoRoot "scripts/modules/SPInstaller.Tooltips.ps1")
    $enStr = Get-SPLanguageStrings -Culture "en-US"
    $plStr = Get-SPLanguageStrings -Culture "pl-PL"
    $deStr = Get-SPLanguageStrings -Culture "de-DE"
    $enTip = Get-SPFieldTooltipText -Key "UiLanguage" -Language "en-US"
    $plTip = Get-SPFieldTooltipText -Key "UiLanguage" -Language "pl-PL"
    $deTip = Get-SPFieldTooltipText -Key "UiLanguage" -Language "de-DE"
    if ([string]::IsNullOrWhiteSpace($enTip) -or [string]::IsNullOrWhiteSpace($plTip) -or [string]::IsNullOrWhiteSpace($deTip)) {
        throw "Empty tooltip returned by Get-SPFieldTooltipText"
    }
    if ($enTip -eq $plTip) {
        throw "Expected distinct English and Polish tooltips for UiLanguage"
    }
    if ($deTip -eq $enTip) {
        throw "Expected native German tooltip for UiLanguage (got English fallback)"
    }
    $ttCount = @($enStr.Tooltips.PSObject.Properties).Count
    $sdCount = @($enStr.StepDescriptions.PSObject.Properties).Count
    if ($ttCount -lt 120) { throw "Expected >= 120 Tooltips in en-US, got $ttCount" }
    if ($sdCount -lt 101) { throw "Expected >= 101 StepDescriptions in en-US, got $sdCount" }
    if (-not $deStr.StepDescriptions.'enable-netfx35') { throw "Missing de-DE StepDescriptions['enable-netfx35']" }
    if ([string]$deStr.StepDescriptions.'enable-netfx35' -eq [string]$enStr.StepDescriptions.'enable-netfx35') {
        throw "Expected native German StepDescriptions['enable-netfx35'] (got English fallback)"
    }
    return $true
}

Assert-Test "Startup execution order & split-module hygiene (Steps.* load order, AutoStart clobber, PSScriptRoot depth)" {
    $stepFns = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($sf in @(Get-ChildItem -Path (Join-Path $repoRoot "scripts/steps") -Filter "*.ps1" -File)) {
        $t = $null; $e = $null
        $sAst = [System.Management.Automation.Language.Parser]::ParseFile($sf.FullName, [ref]$t, [ref]$e)
        foreach ($fn in $sAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            [void]$stepFns.Add($fn.Name)
        }
    }

    $startGuiPath = Join-Path $repoRoot "scripts/Start-SPInstallerGUI.ps1"
    $t = $null; $e = $null
    $sgAst = [System.Management.Automation.Language.Parser]::ParseFile($startGuiPath, [ref]$t, [ref]$e)
    $topCmds = @($sgAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | Where-Object {
        $p = $_.Parent
        while ($null -ne $p) {
            if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $false }
            $p = $p.Parent
        }
        return $true
    })
    $stepsDotLine = ($topCmds | Where-Object { $_.InvocationOperator -eq [System.Management.Automation.Language.TokenKind]::Dot -and $_.Extent.Text -match '\$_spStepPath' } | Select-Object -First 1).Extent.StartLineNumber
    if (-not $stepsDotLine) { throw "Could not find dot-source of \$_spStepPath in Start-SPInstallerGUI.ps1" }
    foreach ($c in $topCmds) {
        $cname = $c.GetCommandName()
        if ($cname -and $stepFns.Contains($cname) -and $c.Extent.StartLineNumber -lt $stepsDotLine) {
            throw "Start-SPInstallerGUI.ps1 line $($c.Extent.StartLineNumber) calls '$cname' BEFORE Steps.*.ps1 is dot-sourced at line $stepsDotLine"
        }
    }

    # Verify Show-SPInstallerGUI.ps1 top-level param() does not declare a variable named $AutoStart (would clobber Start-SPInstallerGUI.ps1's $AutoStart on dot-source)
    $showGuiPath = Join-Path $repoRoot "scripts/Show-SPInstallerGUI.ps1"
    $t2 = $null; $e2 = $null
    $shAst = [System.Management.Automation.Language.Parser]::ParseFile($showGuiPath, [ref]$t2, [ref]$e2)
    if ($shAst.ParamBlock) {
        foreach ($pm in $shAst.ParamBlock.Parameters) {
            if ($pm.Name.VariablePath.UserPath -ieq "AutoStart") {
                throw "Show-SPInstallerGUI.ps1 declares top-level `$AutoStart parameter, which clobbers caller's `$AutoStart when dot-sourced"
            }
        }
    }

    # Verify split files in scripts/steps/ and scripts/ui/ never resolve top-level scripts\*.ps1 via Join-Path $PSScriptRoot directly
    foreach ($subDir in @("scripts/steps", "scripts/ui")) {
        foreach ($subFile in @(Get-ChildItem -Path (Join-Path $repoRoot $subDir) -Filter "*.ps1" -File)) {
            $rawSub = [System.IO.File]::ReadAllText($subFile.FullName, [System.Text.Encoding]::UTF8)
            if ($rawSub -match 'Join-Path\s+\$PSScriptRoot\s+"(?:Show-SP|Test-SP|Start-SP|Bootstrap-|Invoke-SP)[^"]*\.ps1"') {
                throw "$($subFile.Name) uses Join-Path `$PSScriptRoot for a parent scripts\ file instead of Split-Path -Parent `$PSScriptRoot"
            }
        }
    }
    return $true
}

Assert-Test "All project function call sites match declared parameter names/aliases (AST audit)" {
    $allFiles = @(Get-ChildItem -Path $repoRoot -Filter "*.ps1" -Recurse -File | Where-Object { $_.FullName -notmatch '[/\\]tests[/\\]' })
    $fnDefs = @{}
    $fileAsts = @{}
    foreach ($f in $allFiles) {
        $tk = $null; $er = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tk, [ref]$er)
        $fileAsts[$f.FullName] = $ast
        foreach ($fn in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $pSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
            $hasCb = $false
            $pb = $fn.Body.ParamBlock
            if ($pb) {
                foreach ($attr in $pb.Attributes) {
                    if ($attr.TypeName.Name -match 'CmdletBinding') { $hasCb = $true }
                }
                foreach ($pm in $pb.Parameters) {
                    [void]$pSet.Add($pm.Name.VariablePath.UserPath)
                    foreach ($a in $pm.Attributes) {
                        if ($a.TypeName.Name -eq 'Alias') {
                            foreach ($pa in $a.PositionalArguments) {
                                if ($pa.Value) { [void]$pSet.Add([string]$pa.Value) }
                            }
                        }
                    }
                }
            } elseif ($fn.Parameters) {
                foreach ($pm in $fn.Parameters) { [void]$pSet.Add($pm.Name.VariablePath.UserPath) }
            }
            if ($hasCb) {
                foreach ($cp in @('Verbose','Debug','ErrorAction','WarningAction','InformationAction','ErrorVariable','WarningVariable','InformationVariable','OutVariable','OutBuffer','PipelineVariable','WhatIf','Confirm')) {
                    [void]$pSet.Add($cp)
                }
            }
            $fnDefs[$fn.Name.ToLowerInvariant()] = @{ Name = $fn.Name; Params = $pSet }
        }
    }
    $mismatches = New-Object System.Collections.Generic.List[string]
    foreach ($kv in $fileAsts.GetEnumerator()) {
        foreach ($cmd in $kv.Value.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $cname = $cmd.GetCommandName()
            if (-not $cname) { continue }
            $ck = $cname.ToLowerInvariant()
            if (-not $fnDefs.ContainsKey($ck)) { continue }
            $def = $fnDefs[$ck]
            foreach ($el in $cmd.CommandElements) {
                if ($el -is [System.Management.Automation.Language.CommandParameterAst]) {
                    if (-not $def.Params.Contains($el.ParameterName)) {
                        $rel = $kv.Key.Substring($repoRoot.Length).TrimStart('/', '\')
                        $mismatches.Add("${rel}:$($el.Extent.StartLineNumber) calls $($def.Name) with unknown -$($el.ParameterName)")
                    }
                }
            }
        }
    }
    if ($mismatches.Count -gt 0) {
        throw ("Parameter mismatches found:`n  " + ($mismatches -join "`n  "))
    }
    return $true
}

Assert-Test "Edition-aware Language Pack LCID resolution (Hive 14-15 vs 16 Serbian) and SP2013 Proofing companions" {
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Cyrl-CS" -EditionCode "SPF2010") 3098 "SPF2010 sr-Cyrl-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Latn-CS" -EditionCode "SPS2010") 2074 "SPS2010 sr-Latn-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Cyrl-CS" -EditionCode "SPF2013") 3098 "SPF2013 sr-Cyrl-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Latn-CS" -EditionCode "SPS2013") 2074 "SPS2013 sr-Latn-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Cyrl-CS" -EditionCode "SPS2016") 10266 "SPS2016 sr-Cyrl-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Latn-CS" -EditionCode "SPS2019") 9242 "SPS2019 sr-Latn-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "sr-Cyrl-CS" -EditionCode "SPSSE") 10266 "SPSSE sr-Cyrl-CS LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "pl-PL" -EditionCode "SPF2013") 1045 "SPF2013 pl-PL LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "bs-Latn-BA" -EditionCode "SPF2010") 5146 "SPF2010 bs-Latn-BA LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "bs-Latn-BA" -EditionCode "SPF2013") 5146 "SPF2013 bs-Latn-BA LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "bs-Latn-BA" -EditionCode "SPS2013") 5146 "SPS2013 bs-Latn-BA LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "bs-Latn-BA" -EditionCode "SPS2016") 5146 "SPS2016 bs-Latn-BA LCID"
    Assert-Equal (Get-SPEditionCultureLcid -Culture "bs-Latn-BA" -EditionCode "SPSSE") 5146 "SPSSE bs-Latn-BA LCID"

    Assert-Equal (Test-SP2013CultureHasLpSp1Mark2 -EditionCode "SPF2013" -Culture "bs-Latn-BA") $false "SPF2013 bs-Latn-BA is SP1 Mark 1 LIP"
    Assert-Equal (Test-SP2013CultureHasLpSp1Mark2 -EditionCode "SPS2013" -Culture "bs-Latn-BA") $false "SPS2013 bs-Latn-BA is integrated post-SP1 LIP"
    foreach ($lipC in @("az-Latn-AZ", "bs-Latn-BA", "cy-GB", "ga-IE", "mk-MK", "prs-AF")) {
        Assert-Equal (Test-SP2013CultureHasLpSp1Mark2 -EditionCode "SPS2013" -Culture $lipC) $false "SPS2013 $lipC is integrated post-SP1 LIP"
    }
    Assert-Equal (Test-SP2013CultureHasLpSp1Mark2 -EditionCode "SPF2013" -Culture "hr-HR") $true "SPF2013 hr-HR has SP1 Mark 2"
    $sps13Ed = @(Get-SPEditionCatalog | Where-Object { $_.Code -eq "SPS2013" })[0]
    Assert-Equal $sps13Ed.SupportedLpCount 50 "SPS2013 supports all 50 Language Packs"

    $langCat = Get-SPLanguagesCatalog
    Assert-Equal $langCat.List.Count 50 "Static language catalog must contain 50 languages (including bs-Latn-BA)"
    $bsStrs = Get-SPLanguageStrings -Culture "bs-Latn-BA"
    if (-not $bsStrs -or [string]::IsNullOrWhiteSpace([string]$bsStrs.WindowTitle)) { throw "Failed to load native bs-Latn-BA strings" }

    $bsPrfF = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("bs-latn-ba") -EditionCode "SPF2013")
    if ($bsPrfF -notcontains "bs-latn-ba") { throw "Get-SPRequiredProofingCultures(SPF2013, bs-latn-ba) must include bs-latn-ba" }
    $bsPrfS = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("bs-latn-ba", "az-latn-az", "cy-gb", "ga-ie", "mk-mk", "prs-af") -EditionCode "SPS2013")
    foreach ($reqLipPrf in @("bs-latn-ba", "az-latn-az", "cy-gb", "ga-ie", "mk-mk")) {
        if ($bsPrfS -notcontains $reqLipPrf) { throw "Get-SPRequiredProofingCultures(SPS2013) must include $reqLipPrf" }
    }
    if ($bsPrfS -contains "prs-af") { throw "Get-SPRequiredProofingCultures(SPS2013) must exclude prs-af (no KB2920730)" }

    $srLatnPrf = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("sr-latn-cs") -EditionCode "SPF2013")
    foreach ($req in @("sr-latn-cs", "sr-cyrl-cs", "hr-hr")) {
        if ($srLatnPrf -notcontains $req) { throw "Get-SPRequiredProofingCultures(sr-latn-cs) missing companion '$req': $($srLatnPrf -join ',')" }
    }
    if ($srLatnPrf -contains "bs-latn-ba") { throw "Get-SPRequiredProofingCultures(sr-latn-cs) must not include bs-latn-ba" }

    $hrPrf = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("hr-hr") -EditionCode "SPS2013")
    if ($hrPrf -contains "bs-latn-ba") { throw "Get-SPRequiredProofingCultures(hr-hr) must not include bs-latn-ba" }
    foreach ($req in @("hr-hr", "it-it", "sr-latn-cs", "sr-cyrl-cs")) {
        if ($hrPrf -notcontains $req) { throw "Get-SPRequiredProofingCultures(hr-hr) missing companion '$req'" }
    }

    $msMyPrf = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("ms-my") -EditionCode "SPF2013")
    if ($msMyPrf -notcontains "zh-cn") { throw "Get-SPRequiredProofingCultures(ms-my) must include zh-cn companion" }

    $prsPrf = @(Get-SPRequiredProofingCultures -BaseLanguage "en-US" -SelectedLanguages @("prs-af") -EditionCode "SPF2013")
    if ($prsPrf -contains "prs-af") { throw "Get-SPRequiredProofingCultures(prs-af) must exclude prs-af (no KB2920730)" }
    return $true
}

Assert-Test "All 7 editions expose 25 localized sharepoint_core base languages with clean DL routing" {
    $expectedCoreCults = @(
        "ar-sa", "cs-cz", "da-dk", "de-de", "el-gr",
        "en-us", "es-es", "fi-fi", "fr-fr", "he-il",
        "hu-hu", "it-it", "ja-jp", "ko-kr", "nb-no",
        "nl-nl", "pl-pl", "pt-br", "pt-pt", "ru-ru",
        "sv-se", "th-th", "tr-tr", "zh-cn", "zh-tw"
    )
    $expectedCoreCounts = @{
        "SPF2010" = 25
        "SPS2010" = 50
        "SPF2013" = 51
        "SPS2013" = 36
        "SPS2016" = 25
        "SPS2019" = 25
        "SPSSE"   = 25
    }
    foreach ($ed in @(Get-SPEditionCatalog)) {
        Assert-Equal $ed.SupportedBaseCount 25 "$($ed.Code) SupportedBaseCount"
        $sup = Get-SPEditionSupportedCultures -EditionCode $ed.Code
        Assert-Equal $sup.SupportedBaseCultures.Count 25 "$($ed.Code) SupportedBaseCultures count"
        foreach ($cc in $expectedCoreCults) {
            if (-not $sup.SupportedBaseCultureMap.ContainsKey($cc)) {
                throw "$($ed.Code) missing expected base culture '$cc'"
            }
        }
        $cfgDir = Join-Path $repoRoot "config"
        $items = @(Get-SPLinksManifestItems -ConfigDir $cfgDir -EditionCode $ed.Code)
        $coreItems = @($items | Where-Object { $_.category -eq "sharepoint_core" })
        Assert-Equal $coreItems.Count $expectedCoreCounts[$ed.Code] "$($ed.Code) sharepoint_core item count"

        $dlCoreCults = @{}
        foreach ($ci in $coreItems) {
            $relDir = Get-SPExpectedDlRelativeDir -Item $ci -DefaultEditionSubfolder $ed.DlSubfolder
            if ($relDir -notlike "DL\$($ed.DlSubfolder)*") {
                throw "$($ed.Code) core item '$($ci.id)' routed to wrong DL dir: $relDir"
            }
            if ($ci.cultureCodes -and ($ci.cultureCodes -notcontains "universal") -and -not [string]::IsNullOrWhiteSpace([string]$ci.downloadUrl)) {
                $dlCoreCults[([string]$ci.cultureCodes[0]).ToLower()] = $true
            }
        }
        foreach ($cc in $expectedCoreCults) {
            if (-not $dlCoreCults.ContainsKey($cc)) {
                throw "$($ed.Code) missing downloadable sharepoint_core entry for '$cc'"
            }
        }
    }
    return $true
}

Assert-Test "SP2013 WS2019+ ReOpenFile fix uses zero-DLL-modification shim without modifying Microsoft.SharePoint.dll or StrongName" {
    # 1. Edition & OS build matrix check
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPF2013" -OsBuild 9600)  $false "SPF2013 on WS2012R2"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPF2013" -OsBuild 14393) $false "SPF2013 on WS2016"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPF2013" -OsBuild 17763) $true  "SPF2013 on WS2019"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPS2013" -OsBuild 20348) $true  "SPS2013 on WS2022"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPF2013" -OsBuild 26100) $true  "SPF2013 on WS2025"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPF2010" -OsBuild 26100) $false "SPF2010 on WS2025"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPS2016" -OsBuild 26100) $false "SPS2016 on WS2025"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPS2019" -OsBuild 26100) $false "SPS2019 on WS2025"
    Assert-Equal (Test-SPRequiresReOpenFileCompatPatch -EditionCode "SPSSE"   -OsBuild 26100) $false "SPSSE on WS2025"

    # 2. Verify shim source & installer exist and guard against APTCA / signed-file / TrustedInstaller regressions
    $shimCsPath  = Join-Path $repoRoot "scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs"
    $shimPs1Path = Join-Path $repoRoot "scripts/extra/Install-SP2013ReOpenFileShim.ps1"
    if (-not (Test-Path -LiteralPath $shimCsPath))  { throw "Missing $shimCsPath" }
    if (-not (Test-Path -LiteralPath $shimPs1Path)) { throw "Missing $shimPs1Path" }

    $shimCs = Get-Content -LiteralPath $shimCsPath -Raw
    foreach ($reqType in @("class ReOpenFileShimInstaller", "class ReOpenFileAppDomainManager", "class OwsTimerReOpenFileAppDomainManager", "IsDefaultAppDomain", "RtlGetVersion")) {
        if ($shimCs -notlike "*$reqType*") { throw "SP2013ReOpenFileShim.cs missing '$reqType'" }
    }
    if ($shimCs -like "*AllowPartiallyTrustedCallers*") {
        throw "SP2013ReOpenFileShim.cs must NOT declare AllowPartiallyTrustedCallers (breaks System.AppDomainManager Level 2 inheritance)"
    }

    $shimPs1 = Get-Content -LiteralPath $shimPs1Path -Raw
    if ($shimPs1 -like "*powershell.exe.config*") {
        throw "Install-SP2013ReOpenFileShim.ps1 must NOT modify WRP/TrustedInstaller-protected powershell.exe.config"
    }
    if ($shimPs1 -like "*Registration\SharePoint.ps1*") {
        throw "Install-SP2013ReOpenFileShim.ps1 must NOT modify Microsoft Authenticode-signed SharePoint.ps1"
    }

    # 3. Verify Repair-SP2013WindowsServer2019ReOpenFileBug delegates to Install-SP2013ReOpenFileShim.ps1
    #    and NEVER binary-patches Microsoft.SharePoint.dll or adds StrongName\Verification bypass entries
    $stepsSpPath = Join-Path $repoRoot "scripts/steps/Steps.SharePoint.ps1"
    $tk = $null; $er = $null
    $spAst = [System.Management.Automation.Language.Parser]::ParseFile($stepsSpPath, [ref]$tk, [ref]$er)
    $fnAst = $spAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq "Repair-SP2013WindowsServer2019ReOpenFileBug" }, $true)
    if (-not $fnAst) { throw "Repair-SP2013WindowsServer2019ReOpenFileBug not found in Steps.SharePoint.ps1" }
    $fnBody = $fnAst.Extent.Text
    if ($fnBody -notlike "*Install-SP2013ReOpenFileShim.ps1*") {
        throw "Repair-SP2013WindowsServer2019ReOpenFileBug must delegate to Install-SP2013ReOpenFileShim.ps1"
    }
    foreach ($forbidden in @("SPBinaryPatcher", "WriteAllBytes", "StrongName\Verification")) {
        if ($fnBody -like "*$forbidden*") {
            throw "Repair-SP2013WindowsServer2019ReOpenFileBug must NOT contain legacy binary patch logic ('$forbidden')"
        }
    }

    # 4. Verify Get-SPInstallerVersionInfo (used by Sync-SPInstallerLocalCopy) includes .cs/.aspx assets under scripts\extra\
    $verInfo = Get-SPInstallerVersionInfo -RootPath $repoRoot
    $normSynced = @($verInfo.FileHashes.Keys | ForEach-Object { $_.Replace('\', '/').ToLower() })
    foreach ($reqSyncAsset in @(
        "scripts/extra/sp2013-reopenfile-shim/sp2013reopenfileshim.cs",
        "scripts/extra/spf2013-ca-gui/src/foundationprovisioner.cs",
        "scripts/extra/spf2013-ca-gui/template/admin/spf2013ca/foundationserviceshub.aspx"
    )) {
        if ($normSynced -notcontains $reqSyncAsset) {
            throw "Get-SPInstallerVersionInfo/Sync-SPInstallerLocalCopy is missing '$reqSyncAsset' (SMB sync regression!)"
        }
    }

    # 5. Verify Stage-2 generated script (Hive 15) and PostConfig activate SP2013.ReOpenFileShim in -NoProfile PowerShell
    $stage2Hive15 = Build-SPFarmConfigScript -Spec @{ DbPrefix = "SP_"; SvcSearch = $false; CreateWebApp = $true } -EditionCode "SPF2013" -HiveShort "15"
    if ($stage2Hive15 -notlike "*SP2013.ReOpenFileShim*") {
        throw "Build-SPFarmConfigScript (Hive 15) must activate SP2013.ReOpenFileShim for -NoProfile PowerShell subprocesses"
    }
    if ($stage2Hive15 -notlike "*-Zone Default -Internal*" -or $stage2Hive15 -like "*-Zone Intranet*") {
        throw "Build-SPFarmConfigScript must register FQDN AAM via '-Zone Default -Internal' (not unextended '-Zone Intranet')"
    }
    $postCfgRaw = Get-Content -LiteralPath (Join-Path $repoRoot "scripts/Invoke-SPPostConfigVerifyAndSite.ps1") -Raw
    if ($postCfgRaw -notlike "*SP2013.ReOpenFileShim*") {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must activate SP2013.ReOpenFileShim for Hive 15 on Build 17763+"
    }

    # 6. Verify Build-SPPsConfigStepSequence for FarmOperation='Connect' omits -user/-password (psconfig ParameterException rule)
    $connSteps = Build-SPPsConfigStepSequence -Config @{
        FarmOperation = "Connect"; InstallMode = "1"; IsNewFarm = $false; EditionCode = "SPF2013"
        Server = "sql-server"; Database = "SharePoint_Config"; User = "CANTOSO\sp-farm"; Password = "P"; Passphrase = "P"
        HostCentralAdmin = $false
    } -UseMinRole $false
    $cfgDbStep = $connSteps | Where-Object { $_.Name -eq "configdb" } | Select-Object -First 1
    if (-not $cfgDbStep -or $cfgDbStep.Args -notlike "*-cmd configdb -connect*" -or $cfgDbStep.Args -notlike "*-passphrase*") {
        throw "Connect configdb step malformed: $($cfgDbStep.Args)"
    }
    if ($cfgDbStep.Args -match '(?i)\s-(user|password)\b') {
        throw "psconfig -cmd configdb -connect MUST NOT include -user or -password: $($cfgDbStep.Args)"
    }

    # 7. Verify legacy duplicate Show-SPAccountsKerberosGUI.ps1 is removed and backend module SPInstaller.Accounts.ps1 parses cleanly with ADSI LDAP fallback and default sp-installer account
    $legacyAccGuiPath = Join-Path $repoRoot "scripts/Show-SPAccountsKerberosGUI.ps1"
    if (Test-Path -LiteralPath $legacyAccGuiPath) {
        throw "Legacy duplicate dialog scripts/Show-SPAccountsKerberosGUI.ps1 must be deleted (migrated into Show-SPConfigWizard.ps1 + SPInstaller.Accounts.ps1)"
    }
    $accModPath = Join-Path $repoRoot "scripts/modules/SPInstaller.Accounts.ps1"
    $tkAcc = $null; $erAcc = $null
    $accAst = [System.Management.Automation.Language.Parser]::ParseFile($accModPath, [ref]$tkAcc, [ref]$erAcc)
    if ($erAcc -and $erAcc.Count -gt 0) {
        throw "SPInstaller.Accounts.ps1 AST parse error: $($erAcc[0].Message)"
    }
    $accText = Get-Content -LiteralPath $accModPath -Raw
    foreach ($reqTok in @('LDAP://RootDSE', 'DirectoryEntry]::Exists', 'SetPassword', 'msDS-SupportedEncryptionTypes', '"sp-installer"')) {
        if ($accText -notlike "*$reqTok*") {
            throw "SPInstaller.Accounts.ps1 missing required token '$reqTok'"
        }
    }
    if ($accText.Contains('Show-SPAccountsKerberosDialog')) {
        throw "SPInstaller.Accounts.ps1 must be headless (must not define Show-SPAccountsKerberosDialog)"
    }
    return $true
}

Assert-Test "File-based license compliance gate blocks restricted variants until config/license-override.ini is edited, persists unlock in settings, and survives sync" {
    # 1. Default repository config/license-override.ini must be locked (commented out)
    Assert-Equal (Test-SPLicenseOverrideConfigEnabled -RootPath $repoRoot) $false "Default repo license-override.ini must be locked"

    # 2. Officially supported Microsoft combinations must NOT require override
    foreach ($offCase in @(
        @{ Os = "WS2012R2"; Ed = "SPF2010"; Mode = "1" },
        @{ Os = "WS2016";   Ed = "SPF2013"; Mode = "1" },
        @{ Os = "WS2016";   Ed = "SPS2013"; Mode = "3" },
        @{ Os = "WS2019";   Ed = "SPS2016"; Mode = "1" },
        @{ Os = "WS2022";   Ed = "SPS2019"; Mode = "3" },
        @{ Os = "WS2025";   Ed = "SPSSE";   Mode = "1" }
    )) {
        $chkOff = Test-SPLicenseOverrideAuthorized -OsCode $offCase.Os -EditionCode $offCase.Ed -ModeInput $offCase.Mode -RootPath $repoRoot
        Assert-Equal $chkOff.RequiresOverride $false "Official $($offCase.Ed) on $($offCase.Os) Mode $($offCase.Mode) RequiresOverride"
        Assert-Equal $chkOff.IsAuthorized $true "Official $($offCase.Ed) on $($offCase.Os) Mode $($offCase.Mode) IsAuthorized"
    }

    # 3. Restricted combinations (Client OS, unsupported Server OS, Stand-alone Mode 2 dbwrap bypass) MUST be blocked by default
    $tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_lic_test_" + [guid]::NewGuid().ToString("N"))
    $tmpCfgDir = Join-Path $tmpRoot "config"
    $tmpState  = Join-Path $tmpCfgDir "state"
    $tmpLog    = Join-Path $tmpRoot "logs\install.log"
    New-Item -ItemType Directory -Path $tmpState -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $repoRoot "config\license-override.ini") -Destination (Join-Path $tmpCfgDir "license-override.ini") -Force
    Copy-Item -LiteralPath (Join-Path $repoRoot "config\version.json") -Destination (Join-Path $tmpCfgDir "version.json") -Force
    try {
        foreach ($resCase in @(
            @{ Os = "WIN11";    Ed = "SPF2013"; Mode = "2" },
            @{ Os = "WIN7SP1";  Ed = "SPF2010"; Mode = "2" },
            @{ Os = "WS2025";   Ed = "SPF2013"; Mode = "1" },
            @{ Os = "WS2025";   Ed = "SPS2019"; Mode = "1" },
            @{ Os = "WS2016";   Ed = "SPF2013"; Mode = "2" }
        )) {
            $chkRes = Test-SPLicenseOverrideAuthorized -OsCode $resCase.Os -EditionCode $resCase.Ed -ModeInput $resCase.Mode -StateDir $tmpState -RootPath $tmpRoot
            Assert-Equal $chkRes.RequiresOverride $true "Restricted $($resCase.Ed) on $($resCase.Os) Mode $($resCase.Mode) RequiresOverride"
            Assert-Equal $chkRes.IsAuthorized $false "Restricted $($resCase.Ed) on $($resCase.Os) Mode $($resCase.Mode) blocked by default"
        }

        # 4. Attempting to grant while config/license-override.ini is still commented MUST BE REJECTED
        $rCommented = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -AcceptedResponsibility $true -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rCommented.Success $false "Grant must fail when config line is commented"
        Assert-Equal $rCommented.ErrorCode "CONFIG_COMMENTED" "ErrorCode when config line is commented"

        # 5. Editing config/license-override.ini must NOT alter BuildSignature (prevents forced re-sync clobbering local edits)
        $sigBefore = (Get-SPInstallerVersionInfo -RootPath $tmpRoot).BuildSignature
        $iniFile = Join-Path $tmpCfgDir "license-override.ini"
        $iniUnlocked = (Get-Content -LiteralPath $iniFile -Raw) -replace '#\s*ALLOW_UNSUPPORTED_LICENSE_VARIANTS\s*=\s*I_ACCEPT_FULL_LICENSE_RESPONSIBILITY', 'ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY'
        [System.IO.File]::WriteAllText($iniFile, $iniUnlocked, (New-Object System.Text.UTF8Encoding($false)))
        $sigAfter = (Get-SPInstallerVersionInfo -RootPath $tmpRoot).BuildSignature
        Assert-Equal $sigAfter $sigBefore "Editing config/license-override.ini must not change BuildSignature"
        Assert-Equal (Test-SPLicenseOverrideConfigEnabled -RootPath $tmpRoot) $true "Uncommented config file detected"

        # Unchecked responsibility declaration in Grant dialog helper still rejected
        $rNoDecl = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -AcceptedResponsibility $false -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rNoDecl.Success $false "Unchecked responsibility declaration rejected"
        Assert-Equal $rNoDecl.ErrorCode "DECLARATION_REQUIRED" "ErrorCode on unchecked declaration"

        # 6. Uncommented config + responsibility declaration (NO password) -> AUTHORIZED + persisted in settings.json + audit log written
        $rOk = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -AcceptedResponsibility $true -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rOk.Success $true "Uncommented config + declaration unlocks variant without password"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $true "Authorized after unlock"

        $logContent = Get-Content -LiteralPath $tmpLog -Raw
        if ($logContent -notlike "*[LICENSE-OVERRIDE]*") {
            throw "Audit log missing [LICENSE-OVERRIDE]"
        }

        # 7. Once unlocked and persisted in settings.json, re-commenting config/license-override.ini STILL remembers the unlocked scope (just like other settings), while un-unlocked scopes remain locked!
        Copy-Item -LiteralPath (Join-Path $repoRoot "config\license-override.ini") -Destination $iniFile -Force
        Assert-Equal (Test-SPLicenseOverrideConfigEnabled -RootPath $tmpRoot) $false "Re-commented config file detected as commented"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $true "Persisted unlock remembered in settings.json across reboots/updates"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WS2025" -EditionCode "SPS2019" -ModeInput "1" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $false "Other restricted scopes remain locked"

        # 8. Legacy V1 64-char SHA-256 token with LicenseOverrideAccepted=true remains authorized for seamless mid-install upgrade
        $tmpStateV1 = Join-Path $tmpRoot "state_v1"
        New-Item -ItemType Directory -Path $tmpStateV1 -Force | Out-Null
        $null = Save-SPInstallerSettings -StateDir $tmpStateV1 -Updates @{
            LicenseOverrideAccepted = $true
            LicenseOverrideTokens   = @{ "WS2022|SPF2013|FARM" = ("A" * 64) }
        }
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WS2022" -EditionCode "SPF2013" -ModeInput "1" -StateDir $tmpStateV1 -RootPath $tmpRoot).IsAuthorized $true "Legacy V1 persisted token remains authorized"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WS2025" -EditionCode "SPS2019" -ModeInput "1" -StateDir $tmpStateV1 -RootPath $tmpRoot).IsAuthorized $false "Legacy V1 token does not unlock other scopes"

        # 9. Network share fallback: editing NetworkSourcePath\config\license-override.ini authorizes AND auto-persists into local settings.json
        $tmpStateNet = Join-Path $tmpRoot "state_net"
        New-Item -ItemType Directory -Path $tmpStateNet -Force | Out-Null
        $tmpShareRoot = Join-Path $tmpRoot "mock_net_share"
        $tmpShareCfgDir = Join-Path $tmpShareRoot "config"
        New-Item -ItemType Directory -Path $tmpShareCfgDir -Force | Out-Null
        $shareIni = Join-Path $tmpShareCfgDir "license-override.ini"
        [System.IO.File]::WriteAllText($shareIni, $iniUnlocked, (New-Object System.Text.UTF8Encoding($false)))
        $null = Save-SPInstallerSettings -StateDir $tmpStateNet -Updates @{ NetworkSourcePath = $tmpShareRoot }
        $resolvedPaths = @(Resolve-SPLicenseOverrideConfigPaths -RootPath $tmpRoot -StateDir $tmpStateNet)
        Assert-Equal ($resolvedPaths -contains $shareIni) $true "Resolve-SPLicenseOverrideConfigPaths includes NetworkSourcePath config\license-override.ini even when -RootPath is passed"
        Assert-Equal (Get-SPLicenseOverrideEnabledConfigPath -RootPath $tmpRoot -StateDir $tmpStateNet) $shareIni "Get-SPLicenseOverrideEnabledConfigPath resolves active network share config"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpStateNet -RootPath $tmpRoot).IsAuthorized $true "Uncommented network share config authorizes immediately"
        # Remove network share override file and confirm local settings.json remembered it!
        Remove-Item -LiteralPath $shareIni -Force
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpStateNet -RootPath $tmpRoot).IsAuthorized $true "Auto-persisted unlock remembered in settings.json after share override removed"

        # 10. Sync-SPInstallerLocalCopy must preserve an existing local config/license-override.ini instead of overwriting it
        $shellTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\modules\SPInstaller.Shell.ps1") -Raw
        if ($shellTxt -notlike "*license-override*") {
            throw "SPInstaller.Shell.ps1 Sync-SPInstallerLocalCopy must guard existing local config\license-override.ini against overwrite"
        }

        # 11. Verify GUI exposes visible Unlock Variant buttons on both TabMode and TabInstall, refreshes UI when already authorized, brings buttons to front, and hardens dialog state
        $showGuiTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\Show-SPInstallerGUI.ps1") -Raw
        $tabModeTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\ui\Tab.Mode.ps1") -Raw
        $tabInstTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\ui\Tab.Install.ps1") -Raw
        $stateTxt   = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\modules\SPInstaller.State.ps1") -Raw
        foreach ($tok in @("BtnUnlockVariantSys", "BtnUnlockVariantMode", "BtnUnlockInstallVariant")) {
            if ($showGuiTxt -notlike "*$tok*") {
                throw "Show-SPInstallerGUI.ps1 missing controller registration for '$tok'"
            }
        }
        foreach ($modeTok in @("BtnUnlockVariantSys", "BtnUnlockVariantMode", '$wasShowingUnlock', 'BtnUnlockVariantSys.BringToFront()', 'BtnUnlockVariantMode.BringToFront()', 'Add_Activated')) {
            if ($tabModeTxt -notlike "*$modeTok*") {
                throw "Tab.Mode.ps1 missing expected Unlock Variant wiring/refresh token: $modeTok"
            }
        }
        if ($tabInstTxt -notlike "*BtnUnlockInstallVariant*" -or $tabInstTxt -notlike '*BtnUnlockInstallVariant.BringToFront()*') {
            throw "Tab.Install.ps1 missing visible unlock button or BringToFront()"
        }
        foreach ($stTok in @('$script:ActiveLicUnlockDlgState', '$dlg.Add_Shown({', 'Start-Process -FilePath "notepad.exe"')) {
            if ($stateTxt -notlike "*$stTok*") {
                throw "SPInstaller.State.ps1 missing hardened unlock dialog token: $stTok"
            }
        }
    } finally {
        Remove-Item -LiteralPath $tmpRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
    return $true
}

Assert-Test "Support project URL, offline QR Version 3-M matrix, and GUI wiring are valid" {
    $url = Get-SPSupportProjectUrl
    Assert-Equal $url "https://buycoffee.to/jaroslaw-huba" "Get-SPSupportProjectUrl"

    $qrRows = @(Get-SPSupportQrMatrix)
    Assert-Equal $qrRows.Count 29 "QR Version 3 row count"
    foreach ($qrRow in $qrRows) {
        if ($qrRow.Length -ne 29 -or $qrRow -notmatch '^[#.]{29}$') {
            throw "Invalid QR matrix row: '$qrRow'"
        }
    }
    # Verify 3 finder corners and fixed dark module (row=21, col=8)
    Assert-Equal $qrRows[0].Substring(0, 7) "#######" "Top-left finder top bar"
    Assert-Equal $qrRows[0].Substring(22, 7) "#######" "Top-right finder top bar"
    Assert-Equal $qrRows[22].Substring(0, 7) "#######" "Bottom-left finder top bar"
    Assert-Equal ([string]$qrRows[21][8]) "#" "Fixed dark module at (21, 8)"

    # Verify GitHub FUNDING.yml points to the same support URL
    $fundingPath = Join-Path $repoRoot ".github\FUNDING.yml"
    if (-not (Test-Path -LiteralPath $fundingPath)) { throw "Missing .github/FUNDING.yml" }
    $fundingTxt = [System.IO.File]::ReadAllText($fundingPath)
    if ($fundingTxt -notlike "*$url*") { throw ".github/FUNDING.yml does not contain $url" }

    return $true
}

Assert-Test "Download All For separates non-EN base installers and Service Packs from standard EN+LP selection across all 7 editions" {
    $cfgDir = Join-Path $repoRoot "config"
    $resolvedEds = @(Resolve-SPDownloadAllEditionCodes -SelectionKeys @("SPF2013", "SPF2013:NON_EN", "SPS2019:NON_EN"))
    Assert-Equal ($resolvedEds -join ",") "SPF2013,SPS2019" "Resolve-SPDownloadAllEditionCodes deduplicates base codes"

    $expectedNonEnCounts = @{
        SPF2010 = 24; SPS2010 = 48; SPF2013 = 48; SPS2013 = 33; SPS2016 = 24; SPS2019 = 24; SPSSE = 24
    }
    $expectedEnCoreCounts = @{
        SPF2010 = 1;  SPS2010 = 2;  SPF2013 = 3;  SPS2013 = 3;  SPS2016 = 1;  SPS2019 = 1;  SPSSE = 1
    }

    foreach ($edCode in @("SPF2010", "SPS2010", "SPF2013", "SPS2013", "SPS2016", "SPS2019", "SPSSE")) {
        $items = @(Get-SPLinksManifestItems -ConfigDir $cfgDir -EditionCode $edCode -PreferredOsCode "WS2022")
        $coreItems = @($items | Where-Object { $_.category -eq "sharepoint_core" })
        $lpItems   = @($items | Where-Object { $_.category -eq "sharepoint_language_packs" })

        $checkedMainCore  = @($coreItems | Where-Object { Test-SPDownloadAllItemChecked -Item $_ -SelectionKeys @($edCode) -CategoryKind "SP_CORE" }).Count
        $checkedNonEnOnly = @($coreItems | Where-Object { Test-SPDownloadAllItemChecked -Item $_ -SelectionKeys @("${edCode}:NON_EN") -CategoryKind "SP_CORE" }).Count
        $checkedBothCore  = @($coreItems | Where-Object { Test-SPDownloadAllItemChecked -Item $_ -SelectionKeys @($edCode, "${edCode}:NON_EN") -CategoryKind "SP_CORE" }).Count
        $checkedLpOnMain  = @($lpItems   | Where-Object { Test-SPDownloadAllItemChecked -Item $_ -SelectionKeys @($edCode) -CategoryKind "SP_LP" }).Count
        $checkedLpOnNonEn = @($lpItems   | Where-Object { Test-SPDownloadAllItemChecked -Item $_ -SelectionKeys @("${edCode}:NON_EN") -CategoryKind "SP_LP" }).Count

        Assert-Equal $checkedMainCore  $expectedEnCoreCounts[$edCode] "$edCode main selection checks ONLY EN/universal sharepoint_core"
        Assert-Equal $checkedNonEnOnly $expectedNonEnCounts[$edCode]  "$edCode :NON_EN selection checks ONLY non-EN base installers & SP"
        Assert-Equal $checkedBothCore  ($expectedEnCoreCounts[$edCode] + $expectedNonEnCounts[$edCode]) "$edCode main + :NON_EN checks all sharepoint_core"
        Assert-Equal $checkedLpOnMain  $lpItems.Count "$edCode main selection checks all Language Packs"
        Assert-Equal $checkedLpOnNonEn 0 "$edCode :NON_EN-only selection does not check Language Packs"
    }

    return $true
}

Assert-Test "Pre-execution integrity verification validates catalog SHA-256, rejects tampered packages, and guards SQL/OS/Install paths" {
    $cfgDir = Join-Path $repoRoot "config"

    # 1. SQL 2014 CU4 GDR (manual offline binary) must retain its official Microsoft SHA-256 and exact file size
    $kb5029185 = Get-SPCatalogItemByFileName -FileName "SQLServer2014-KB5029185-x64.exe" -ConfigDir $cfgDir
    if (-not $kb5029185) { throw "Get-SPCatalogItemByFileName did not find SQLServer2014-KB5029185-x64.exe" }
    Assert-Equal ([string]$kb5029185.sha256).ToUpperInvariant() "380C9ACE3D4598BB3E90A83443F5DB6A66FA1E9C5FF10B48EC38C65C98C63CCF" "KB5029185 official Microsoft SHA-256"
    Assert-Equal ([long]$kb5029185.downloadFileSizeBytes) ([long]631577040) "KB5029185 exact byte size"

    # 2. SQL 2014 Full ISO is multi-edition (Dev/Std/Ent/Eval) and must use null SHA-256 (verified via Authenticode on unpacked SETUP.EXE)
    $sql14Iso = Get-SPCatalogItemByFileName -FileName "SQLServer2014SP3-FullSlipstream-x64-ENU.iso" -ConfigDir $cfgDir
    if (-not $sql14Iso) { throw "Get-SPCatalogItemByFileName did not find SQLServer2014SP3-FullSlipstream-x64-ENU.iso" }
    Assert-Equal ($null -eq $sql14Iso.sha256) $true "sql2014-full-iso sha256 must be null (multi-edition ISO)"
    Assert-Equal ($null -eq $sql14Iso.downloadUrl) $true "sql2014-full-iso downloadUrl must be null"

    # 3. Ambiguous cross-OS SxS filename must NOT return an arbitrary single OS SHA-256
    $ambigSxs = Get-SPCatalogItemByFileName -FileName "microsoft-windows-netfx3-ondemand-package.cab" -ConfigDir $cfgDir
    Assert-Equal ($null -eq $ambigSxs) $true "Ambiguous cross-OS SxS filename returns null"

    # 4. Assert-SPPackageIntegrityBeforeUse passes on valid SHA-256 and throws on tampered bytes
    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_integrity_test_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    try {
        $goodFile = Join-Path $tmpDir "sample.bin"
        [System.IO.File]::WriteAllText($goodFile, "sp-installer-integrity-check-payload", [System.Text.Encoding]::ASCII)
        $goodHash = Get-SPFileSha256Hex -FilePath $goodFile
        Assert-Equal $goodHash.Length 64 "Get-SPFileSha256Hex returns 64-char hex string"

        $okRes = Assert-SPPackageIntegrityBeforeUse -FilePath $goodFile -ExpectedSha256 $goodHash
        Assert-Equal $okRes.Sha256Verified $true "Valid SHA-256 passes Assert-SPPackageIntegrityBeforeUse"

        $threwOnExplicitMismatch = $false
        try {
            $null = Assert-SPPackageIntegrityBeforeUse -FilePath $goodFile -ExpectedSha256 ("0" * 64)
        } catch {
            if ($_.Exception.Message -match 'SHA-256 mismatch') { $threwOnExplicitMismatch = $true }
        }
        Assert-Equal $threwOnExplicitMismatch $true "Tampered SHA-256 throws hard error"

        # Auto-lookup by catalog filename must reject a tampered SQLServer2014-KB5029185-x64.exe
        $fakeKb = Join-Path $tmpDir "SQLServer2014-KB5029185-x64.exe"
        [System.IO.File]::WriteAllText($fakeKb, "tampered-binary", [System.Text.Encoding]::ASCII)
        $threwOnCatalogMismatch = $false
        try {
            $null = Assert-SPPackageIntegrityBeforeUse -FilePath $fakeKb -ConfigDir $cfgDir
        } catch {
            if ($_.Exception.Message -match '380C9ACE3D4598BB3E90A83443F5DB6A66FA1E9C5FF10B48EC38C65C98C63CCF') {
                $threwOnCatalogMismatch = $true
            }
        }
        Assert-Equal $threwOnCatalogMismatch $true "Catalog auto-lookup rejects tampered manual SQL 2014 KB5029185 package"
    } finally {
        Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    # 5. Static wiring audit: Tab.Install.ps1, Steps.SQL.ps1, and Steps.OS.ps1 must call Assert-SPPackageIntegrityBeforeUse
    foreach ($relScript in @("scripts\ui\Tab.Install.ps1", "scripts\steps\Steps.SQL.ps1", "scripts\steps\Steps.OS.ps1")) {
        $srcTxt = [System.IO.File]::ReadAllText((Join-Path $repoRoot $relScript))
        if ($srcTxt -notlike "*Assert-SPPackageIntegrityBeforeUse*") {
            throw "$relScript does not call Assert-SPPackageIntegrityBeforeUse"
        }
    }

    return $true
}

Assert-Test "SQL Diagnostics exposes full-row tooltips, pre-Apply state diffing, possible values, and unambiguous statuses" {
    . (Join-Path $repoRoot "scripts/modules/SPInstaller.SqlDiagnostics.ps1")

    # 1. Construct realistic Pre-Apply (unoptimized SQL 2022) and Post-Apply probes
    $preProbe = [pscustomobject]@{
        ModeNumber               = "1"
        EditionCode              = "SPF2013"
        LocalHostName            = "SP01"
        LocalIPs                 = @("10.0.0.10")
        TargetServer             = "sql01.corp.local"
        TargetHost               = "sql01.corp.local"
        TargetPort               = 1433
        TargetIPs                = @("10.0.0.20")
        IsSameServer             = $false
        AliasName                = "sql-server"
        Alias64Value             = "DBMSSOCN,sql01.corp.local"
        Alias32Value             = "DBMSSOCN,sql01.corp.local"
        AliasConfiguredOk        = $true
        TcpReachable             = $true
        LocalSqlServices         = @()
        LocalSqlInstalled        = $false
        LocalSqlRunning          = $false
        SqlConnected             = $true
        SqlConnectedVia          = "sql-server"
        SqlConnectedLogin        = "CORP\sp-setup"
        SqlProductVersion        = "16.0.4150.1"
        SqlMajorNumber           = 16
        SqlProductName           = "SQL Server 2022"
        SqlProductLevel          = "RTM"
        SqlEdition               = "Developer Edition (64-bit)"
        SqlVersionSupportedOk    = $true
        SqlEditionTierOk         = $true
        SqlCollation             = "Latin1_General_CI_AS_KS_WS"
        SqlCollationOk           = $true
        IsFullTextInstalled      = 1
        FullTextOk               = $true
        ModelCompatLevel         = 160
        ModelCompatName          = "160 (SQL Server 2022)"
        RequiredModelCompatLevel = 120
        ModelCompatOk            = $false
        MsdbCompatLevel          = 160
        ModelLegacyCe            = -1
        LegacyCeRequired         = $true
        LegacyCeOk               = $true
        ModelPspo                = -1
        PspoRequiredOff          = $true
        PspoOk                   = $true
        MaxDop                   = 0
        MaxDopOk                 = $false
        CostThresholdParallelism = 5
        CostThresholdOk          = $false
        ClrEnabled               = 0
        ClrEnabledOk             = $false
        MaxServerMemoryMB        = 2147483647
        MinServerMemoryMB        = 0
        TempDbFileCount          = 1
        SetupAccount             = "CORP\sp-setup"
        SetupHasSqlLogin         = $true
        SetupLoginDisabled       = $false
        SetupIsSysAdmin          = $false
        SetupIsDbCreator         = $false
        SetupIsSecurityAdmin     = $false
        SetupRightsOk            = $false
        FarmAccount              = "CORP\sp-farm"
        FarmHasSqlLogin          = $false
        FarmRoles                = @()
    }

    $postProbe = $preProbe.PSObject.Copy()
    $postProbe.ModelCompatLevel         = 120
    $postProbe.ModelCompatName          = "120 (SQL Server 2014)"
    $postProbe.ModelCompatOk            = $true
    $postProbe.ModelLegacyCe            = 1
    $postProbe.ModelPspo                = 0
    $postProbe.MaxDop                   = 1
    $postProbe.MaxDopOk                 = $true
    $postProbe.CostThresholdParallelism = 25
    $postProbe.CostThresholdOk          = $true
    $postProbe.ClrEnabled               = 1
    $postProbe.ClrEnabledOk             = $true
    $postProbe.SetupIsDbCreator         = $true
    $postProbe.SetupIsSecurityAdmin     = $true
    $postProbe.SetupRightsOk            = $true

    $preRowsPl  = Build-SPSqlDiagnosticRows -ProbeResult $preProbe  -Language "pl-PL"
    $postRowsPl = Build-SPSqlDiagnosticRows -ProbeResult $postProbe -Language "pl-PL"
    $postRowsEn = Build-SPSqlDiagnosticRows -ProbeResult $postProbe -Language "en-US"

    # 2. Verify ambiguous INFO status was replaced by clear OK_OPT / OK_AUTO / CHECK statuses
    $preEngByKey = @{}
    foreach ($r in $preRowsPl.EngineRows) { $preEngByKey[$r.RowKey] = $r }
    $preAccByKey = @{}
    foreach ($r in $preRowsPl.AccountRows) { $preAccByKey[$r.RowKey] = $r }

    Assert-Equal $preEngByKey["RamTempDb"].Status "OK_OPT" "Unlimited RAM / 1 TempDB file must be OK_OPT (not confusing INFO)"
    Assert-Equal $preEngByKey["LegacyCe"].Status  "CHECK"  "Unreadable LegacyCe (-1) must be CHECK (not confusing INFO)"
    Assert-Equal $preEngByKey["Pspo"].Status      "CHECK"  "Unreadable PSPO (-1) must be CHECK (not confusing INFO)"
    Assert-Equal $preAccByKey["FarmLogin"].Status "OK_AUTO" "Auto-provisioned FarmLogin must be OK_AUTO (not confusing INFO)"

    foreach ($row in (@($preRowsPl.EngineRows) + @($preRowsPl.AccountRows))) {
        if ($row.Status -eq "INFO") {
            throw "Row '$($row.RowKey)' still uses ambiguous INFO status"
        }
    }

    # Verify capped RAM + >=2 TempDB files upgrades RamTempDb to OK
    $ramOkProbe = $postProbe.PSObject.Copy()
    $ramOkProbe.MaxServerMemoryMB = 8192
    $ramOkProbe.TempDbFileCount   = 4
    $ramOkRow = (Build-SPSqlDiagnosticRows -ProbeResult $ramOkProbe -Language "en-US").EngineRows | Where-Object { $_.RowKey -eq "RamTempDb" } | Select-Object -First 1
    Assert-Equal $ramOkRow.Status "OK" "Capped RAM + 4 TempDB files should be OK"

    # Verify Mode 3 local SQL not installed yet uses OK_AUTO
    $localNotInst = $preProbe.PSObject.Copy()
    $localNotInst.ModeNumber        = "3"
    $localNotInst.IsSameServer      = $true
    $localNotInst.SqlConnected      = $false
    $localNotInst.LocalSqlInstalled = $false
    $localSvcRow = (Build-SPSqlDiagnosticRows -ProbeResult $localNotInst -Language "pl-PL").EngineRows | Where-Object { $_.RowKey -eq "LocalSqlService" } | Select-Object -First 1
    Assert-Equal $localSvcRow.Status "OK_AUTO" "Mode 3 missing local SQL service should be OK_AUTO"

    # 3. Verify localized status badges for OK_AUTO, OK_OPT, CHECK
    $stOptPl   = Get-SPSqlDiagnosticStatusInfo -Status "OK_OPT"  -Language "pl-PL"
    $stOptEn   = Get-SPSqlDiagnosticStatusInfo -Status "OK_OPT"  -Language "en-US"
    $stChkPl   = Get-SPSqlDiagnosticStatusInfo -Status "CHECK"   -Language "pl-PL"
    $stChkEn   = Get-SPSqlDiagnosticStatusInfo -Status "CHECK"   -Language "en-US"
    $stAutoPl  = Get-SPSqlDiagnosticStatusInfo -Status "OK_AUTO" -Language "pl-PL"
    Assert-Equal $stOptPl.Text  "✓ OK (opc.)" "PL OK_OPT badge"
    Assert-Equal $stOptEn.Text  "✓ OK (opt.)" "EN OK_OPT badge"
    Assert-Equal $stChkPl.Text  "? SPRAWDŹ"   "PL CHECK badge"
    Assert-Equal $stChkEn.Text  "? CHECK"     "EN CHECK badge"
    Assert-Equal $stAutoPl.Text "✓ OK (auto)" "PL OK_AUTO badge"

    # 4. Verify BEFORE 'Apply on SQL' tooltips contain assessment, pre-Apply state, and possible values
    $tipBeforeMaxDop = Format-SPSqlDiagnosticRowToolTip -Row $preEngByKey["MaxDop"] -ProbeResult $preProbe -ApplyExecuted $false -Language "pl-PL"
    Assert-Equal $tipBeforeMaxDop.WasChangedByApply $false "Pre-apply tooltip must not flag changed"
    Assert-Equal $tipBeforeMaxDop.ChangeKind "NOT_RUN" "Pre-apply ChangeKind must be NOT_RUN"
    if ($tipBeforeMaxDop.ToolTip -notlike "*Stan przed 'Zastosuj na SQL'*" -or $tipBeforeMaxDop.ToolTip -notlike "*Inne możliwe wartości*") {
        throw "Pre-apply PL tooltip missing required sections: $($tipBeforeMaxDop.ToolTip)"
    }

    # 5. Verify AFTER 'Apply on SQL' diffing detects CHANGED vs UNCHANGED vs NOT_MANAGED
    $postEngByKey = @{}
    foreach ($r in $postRowsPl.EngineRows) { $postEngByKey[$r.RowKey] = $r }
    $postAccByKey = @{}
    foreach ($r in $postRowsPl.AccountRows) { $postAccByKey[$r.RowKey] = $r }
    $applyMeta = [pscustomobject]@{ GrantSetup = $true; OptimizeSql = $true; CreateFarm = $true }

    $tipAfterMaxDop = Format-SPSqlDiagnosticRowToolTip -Row $postEngByKey["MaxDop"] -ProbeResult $postProbe -PreApplyRow $preEngByKey["MaxDop"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterMaxDop.WasChangedByApply $true "MAXDOP 0 -> 1 must be detected as changed"
    Assert-Equal $tipAfterMaxDop.ChangeKind "CHANGED" "MAXDOP ChangeKind must be CHANGED"
    if ($tipAfterMaxDop.ToolTip -notlike "*ZMIENIONO*" -or $tipAfterMaxDop.ToolTip -notlike "*0 (brak limitu*" -or $tipAfterMaxDop.ToolTip -notlike "*1 (wyłączone*") {
        throw "Post-apply MAXDOP tooltip missing before/after diff: $($tipAfterMaxDop.ToolTip)"
    }

    $tipAfterModel = Format-SPSqlDiagnosticRowToolTip -Row $postEngByKey["ModelCompat"] -ProbeResult $postProbe -PreApplyRow $preEngByKey["ModelCompat"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterModel.WasChangedByApply $true "ModelCompat 160 -> 120 must be detected as changed"
    if ($tipAfterModel.ToolTip -notlike "*160*" -or $tipAfterModel.ToolTip -notlike "*120*") {
        throw "Post-apply ModelCompat tooltip missing 160 -> 120 comparison"
    }

    $tipAfterRam = Format-SPSqlDiagnosticRowToolTip -Row $postEngByKey["RamTempDb"] -ProbeResult $postProbe -PreApplyRow $preEngByKey["RamTempDb"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterRam.WasChangedByApply $false "RamTempDb is not modified by Apply on SQL"
    Assert-Equal $tipAfterRam.ChangeKind "NOT_MANAGED" "RamTempDb ChangeKind must be NOT_MANAGED"
    if ($tipAfterRam.ToolTip -notlike "*Niezmieniane*" -or $tipAfterRam.ToolTip -notlike "*OK (opc.)*") {
        throw "Post-apply RamTempDb tooltip must clarify optional status and non-modification"
    }

    $tipAfterSetupLogin = Format-SPSqlDiagnosticRowToolTip -Row $postAccByKey["SetupLogin"] -ProbeResult $postProbe -PreApplyRow $preAccByKey["SetupLogin"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterSetupLogin.WasChangedByApply $false "Already active SetupLogin must be unchanged"
    Assert-Equal $tipAfterSetupLogin.ChangeKind "UNCHANGED" "Already active SetupLogin ChangeKind must be UNCHANGED"

    $tipAfterDbc = Format-SPSqlDiagnosticRowToolTip -Row $postAccByKey["SetupDbCreator"] -ProbeResult $postProbe -PreApplyRow $preAccByKey["SetupDbCreator"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterDbc.WasChangedByApply $true "SetupDbCreator Missing -> Granted must be detected as changed"

    # 5b. Verify Microsoft least-privilege SQL provisioning: Apply on SQL does NOT pre-create FarmLogin, and pipeline scripts never grant FarmRoles to FarmAccount or pre-create AppPool/Services/Search logins
    Assert-Equal $preAccByKey["FarmLogin"].ManagedByApply "NONE" "FarmLogin must be ManagedByApply=NONE (SharePoint PSConfig creates it automatically)"
    $tipAfterFarm = Format-SPSqlDiagnosticRowToolTip -Row $postAccByKey["FarmLogin"] -ProbeResult $postProbe -PreApplyRow $preAccByKey["FarmLogin"] -PreApplyProbeResult $preProbe -ApplyExecuted $true -LastApplyMeta $applyMeta -Language "pl-PL"
    Assert-Equal $tipAfterFarm.ChangeKind "NOT_MANAGED" "FarmLogin ChangeKind must be NOT_MANAGED"
    $diagGuiSrcChk = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Test-SPDatabaseConnection.ps1"), [System.Text.Encoding]::UTF8)
    if ($diagGuiSrcChk -notlike '*$createFarm = $false*') {
        throw "Test-SPDatabaseConnection.ps1 must keep `$createFarm = `$false (let SharePoint PSConfig create FarmAccount SQL login)"
    }
    $accModSrcChk = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\modules\SPInstaller.Accounts.ps1"), [System.Text.Encoding]::UTF8)
    $stepsSqlChk  = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\steps\Steps.SQL.ps1"), [System.Text.Encoding]::UTF8)
    $stepsSpChk   = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\steps\Steps.SharePoint.ps1"), [System.Text.Encoding]::UTF8)
    $postCfgChk   = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
    if ($accModSrcChk -match 'Account\s*=\s*\$Config\.(?:FarmAccount|AppPoolAccount|ServicesAccount|SearchAccount)') {
        throw "SPInstaller.Accounts.ps1 must not pre-create SQL logins/roles for FarmAccount/AppPool/Services/Search"
    }
    if ($stepsSqlChk -match 'FarmAccount.*FarmRoles' -or $stepsSpChk -match 'FarmAccount.*FarmRoles') {
        throw "Steps.SQL.ps1 and Steps.SharePoint.ps1 must not grant FarmRoles (dbcreator/securityadmin) to FarmAccount"
    }
    if ($postCfgChk -match 'addSqlRole\s+\$cfg(?:Account|AppPoolAccount|ServicesAccount|SearchAccount)') {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must not add SQL server roles or pre-created logins for Farm/AppPool/Services/Search"
    }

    # 6. Verify culture-independent CompareSignature prevents false-positive diffs across language switches
    $postMaxDopEn = $postRowsEn.EngineRows | Where-Object { $_.RowKey -eq "MaxDop" } | Select-Object -First 1
    Assert-Equal $postEngByKey["MaxDop"].CompareSignature $postMaxDopEn.CompareSignature "CompareSignature must be language-independent"

    # 7. Verify Test-SPDatabaseConnection.ps1 XAML is valid XML and wires full-row tooltips on both DataGrids
    $diagGuiSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Test-SPDatabaseConnection.ps1"), [System.Text.Encoding]::UTF8)
    $mXaml = [regex]::Match($diagGuiSrc, '(?s)\[xml\]\$xaml\s*=\s*@"\r?\n(.*?)\r?\n"@')
    if (-not $mXaml.Success) { throw "Could not extract XAML block from scripts/Test-SPDatabaseConnection.ps1" }
    [xml]$parsedXaml = $mXaml.Groups[1].Value
    $xamlTxt = $mXaml.Groups[1].Value
    foreach ($reqToken in @(
        'TargetType="{x:Type ToolTip}"',
        '<Setter.Value>',
        'TextWrapping="Wrap"',
        'x:Key="DiagDataGridRowStyle" TargetType="{x:Type DataGridRow}"',
        'Property="ToolTip" Value="{Binding RowToolTip}"',
        'Property="ToolTipService.ShowDuration" Value="60000"',
        'Name="GridEngine"',
        'Name="GridAccounts"',
        'RowStyle="{StaticResource DiagDataGridRowStyle}"',
        'CellStyle="{StaticResource DiagDataGridCellStyle}"',
        'Name="TxtRowTooltipHint"'
    )) {
        if ($xamlTxt -notlike "*$reqToken*") {
            throw "Test-SPDatabaseConnection.ps1 XAML missing required full-row tooltip wiring: $reqToken"
        }
    }
    if (-not $parsedXaml.DocumentElement) { throw "Parsed XAML has no DocumentElement" }
    # Guard against WPF XamlReader.Load error: System.Windows.Setter has no [ContentProperty], so any child element MUST be <Setter.Value>
    $nsMgr = New-Object System.Xml.XmlNamespaceManager($parsedXaml.NameTable)
    $nsMgr.AddNamespace("wpf", "http://schemas.microsoft.com/winfx/2006/xaml/presentation")
    foreach ($setterNode in $parsedXaml.SelectNodes("//wpf:Setter", $nsMgr)) {
        foreach ($ch in $setterNode.ChildNodes) {
            if ($ch.NodeType -eq [System.Xml.XmlNodeType]::Element -and $ch.LocalName -ne "Setter.Value") {
                throw "Invalid WPF XAML: <Setter Property='$($setterNode.GetAttribute('Property'))'> has direct child <$($ch.LocalName)> without <Setter.Value>"
            }
        }
    }
    # Guard against WPF XamlReader.Load error: Panels and Border do NOT define Control text properties (FontWeight/FontSize/FontFamily/FontStyle/Foreground)
    foreach ($nonCtrlTag in @("Grid", "Border", "DockPanel", "StackPanel", "WrapPanel", "UniformGrid")) {
        foreach ($elNode in $parsedXaml.SelectNodes("//wpf:$nonCtrlTag", $nsMgr)) {
            foreach ($badAttr in @("FontWeight", "FontSize", "FontFamily", "FontStyle", "Foreground")) {
                if ($elNode.HasAttribute($badAttr)) {
                    throw "Invalid WPF XAML: <$nonCtrlTag> cannot set unknown member '$badAttr' (use TextElement.$badAttr or style a Control/TextBlock instead)"
                }
            }
        }
    }

    return $true
}

Assert-Test "SQL Diagnostics exposes existing DB inventory (owner & farm accounts), SQL session login, and Farm Wizard pre-flight wiring" {
    . (Join-Path $repoRoot "scripts/modules/SPInstaller.SqlDiagnostics.ps1")

    $sampleDbs = @(
        [pscustomobject]@{
            DbName         = "SharePoint_Config"
            OwnerName      = "CORP\sp-installer"
            CompatLevel    = 120
            StateDesc      = "ONLINE"
            CreateDate     = "2026-01-10 09:15"
            SizeMB         = 64.5
            HasAccess      = $true
            IsSharePointDb = $true
            DetectedKind   = "CONFIG"
            DbOwners       = "CORP\sp-farm"
            ShellAccess    = "CORP\sp-farm, CORP\sp-installer"
            SpDataAccess   = "CORP\sp-farm"
            AppPools       = "CORP\sp-apppool"
            OtherSpRoles   = ""
        },
        [pscustomobject]@{
            DbName         = "WSS_Content_Intranet"
            OwnerName      = "CORP\sp14-installer"
            CompatLevel    = 120
            StateDesc      = "ONLINE"
            CreateDate     = "2026-01-11 11:30"
            SizeMB         = 256.0
            HasAccess      = $true
            IsSharePointDb = $true
            DetectedKind   = "CONTENT"
            DbOwners       = "CORP\sp-farm"
            ShellAccess    = ""
            SpDataAccess   = ""
            AppPools       = "CORP\sp-apppool"
            OtherSpRoles   = ""
        },
        [pscustomobject]@{
            DbName         = "LegacyERP_NoAccess"
            OwnerName      = "sa"
            CompatLevel    = 150
            StateDesc      = "ONLINE"
            CreateDate     = "2025-05-01 08:00"
            SizeMB         = 128.0
            HasAccess      = $false
            IsSharePointDb = $false
            DetectedKind   = "OTHER"
            DbOwners       = ""
            ShellAccess    = ""
            SpDataAccess   = ""
            AppPools       = ""
            OtherSpRoles   = ""
        }
    )

    $mkProbe = {
        param([string]$Op, [string]$CfgDb, [string]$AdmDb, [int]$CaPort, [bool]$CaFree, [bool]$WinChk, [bool]$WinOk)
        return [pscustomobject]@{
            ModeNumber                  = "1"
            EditionCode                 = "SPF2013"
            TargetServer                = "sql01.corp.local"
            TargetHost                  = "sql01.corp.local"
            TargetInstance              = "MSSQLSERVER"
            TargetPort                  = 1433
            AliasName                   = "sql-complete"
            Alias64Value                = "DBMSSOCN,sql01.corp.local"
            Alias32Value                = "DBMSSOCN,sql01.corp.local"
            AliasConfiguredOk           = $true
            LocalHost                   = "SP2013-01"
            LocalIPs                    = @("10.0.0.10")
            TargetIPs                   = @("10.0.0.20")
            IsSameServer                = $false
            TcpReachable                = $true
            SqlConnected                = $true
            SqlConnectedLogin           = "CORP\sp14-installer"
            SqlProductVersion           = "15.0.2000.5"
            SqlProductLevel             = "RTM"
            SqlProductName              = "SQL Server 2019"
            SqlMajorNumber              = 15
            SqlEdition                  = "Standard Edition (64-bit)"
            SqlEngineEdition            = 2
            SqlVersionSupportedOk       = $true
            SqlEditionTierOk            = $true
            IsFullTextInstalled         = 1
            FullTextOk                  = $true
            SqlCollation                = "Latin1_General_CI_AS_KS_WS"
            SqlCollationOk              = $true
            ModelCompatLevel            = 120
            RequiredModelCompatLevel    = 120
            ModelCompatOk               = $true
            ModelLegacyCe               = 1
            LegacyCeOk                  = $true
            ModelPspo                   = -1
            PspoOk                      = $true
            MaxDop                      = 1
            MaxDopOk                    = $true
            CostThresholdParallelism    = 25
            CostThresholdOk             = $true
            ClrEnabled                  = 1
            ClrEnabledOk                = $true
            MaxServerMemoryMB           = 8192
            MinServerMemoryMB           = 2048
            TempDbFileCount             = 4
            SetupAccount                = "CORP\sp14-installer"
            SetupHasSqlLogin            = $true
            SetupLoginDisabled          = $false
            SetupIsSysAdmin             = $false
            SetupIsSecurityAdmin        = $true
            SetupIsDbCreator            = $true
            SetupRightsOk               = $true
            FarmAccount                 = "CORP\sp-farm"
            FarmHasSqlLogin             = $false
            FarmRoles                   = @()
            FarmOperation               = $Op
            ConfigDbName                = $CfgDb
            AdminDbName                 = $AdmDb
            ConfigDbExists              = (@($sampleDbs | Where-Object { $_.DbName -ieq $CfgDb }).Count -gt 0)
            AdminDbExists               = (@($sampleDbs | Where-Object { $_.DbName -ieq $AdmDb }).Count -gt 0)
            CentralAdminPort            = $CaPort
            CentralAdminPortChecked     = ($CaPort -gt 0)
            CentralAdminPortFree        = $CaFree
            FarmWindowsLogonChecked     = $WinChk
            FarmWindowsLogonOk          = $WinOk
            UserDatabases               = $sampleDbs
            LocalSqlServices            = @()
            LocalSqlInstalled           = $false
            LocalSqlRunning             = $false
        }
    }

    # 1. Initial setup mode (no FarmOperation): existing DBs are informational (OK_OPT) and SetupLogin displays active SQL session
    $initProbe = & $mkProbe "" "" "" 0 $true $false $false
    $initPl = Build-SPSqlDiagnosticRows -ProbeResult $initProbe -Language "pl-PL"
    $initEn = Build-SPSqlDiagnosticRows -ProbeResult $initProbe -Language "en-US"
    Assert-Equal $initPl.DatabaseRows.Count 3 "Initial setup probe must expose all 3 existing user databases"
    foreach ($dr in $initPl.DatabaseRows) {
        Assert-Equal $dr.Status "OK_OPT" "Existing DB '$($dr.DbName)' must be OK_OPT (non-alarming) on initial setup"
    }
    $cfgRowInit = $initPl.DatabaseRows | Where-Object { $_.DbName -eq "SharePoint_Config" } | Select-Object -First 1
    Assert-Equal $cfgRowInit.Badge "CONFIG DB" "SharePoint_Config badge must be CONFIG DB"
    Assert-Equal $cfgRowInit.OwnerName "CORP\sp-installer" "Owner must be preserved verbatim"
    if ($cfgRowInit.FarmAccountsSummary -notlike "*CORP\sp-farm (db_owner, Shell, SPData)*" -or $cfgRowInit.FarmAccountsSummary -notlike "*CORP\sp-apppool (AppPool)*") {
        throw "Inferred farm/service accounts summary unexpected: $($cfgRowInit.FarmAccountsSummary)"
    }
    $noAccRow = $initPl.DatabaseRows | Where-Object { $_.DbName -eq "LegacyERP_NoAccess" } | Select-Object -First 1
    if ($noAccRow.FarmAccountsSummary -notlike "*sysadmin*") {
        throw "Unreadable DB row must explain sysadmin requirement: $($noAccRow.FarmAccountsSummary)"
    }
    $setupLoginPl = $initPl.AccountRows | Where-Object { $_.RowKey -eq "SetupLogin" } | Select-Object -First 1
    $setupLoginEn = $initEn.AccountRows | Where-Object { $_.RowKey -eq "SetupLogin" } | Select-Object -First 1
    if ($setupLoginPl.CurrentValue -notlike "*sesja SQL: CORP\sp14-installer*") { throw "PL SetupLogin must show SQL session account: $($setupLoginPl.CurrentValue)" }
    if ($setupLoginEn.CurrentValue -notlike "*SQL session: CORP\sp14-installer*") { throw "EN SetupLogin must show SQL session account: $($setupLoginEn.CurrentValue)" }

    # 2. Create mode with conflicting ConfigDb + failed AD logon + busy CA port
    $createProbe = & $mkProbe "Create" "SharePoint_Config" "SharePoint_AdminContent" 8080 $false $true $false
    $createPl = Build-SPSqlDiagnosticRows -ProbeResult $createProbe -Language "pl-PL"
    $createTargetEng = $createPl.EngineRows | Where-Object { $_.RowKey -eq "TargetFarmDbs" } | Select-Object -First 1
    $createCaEng     = $createPl.EngineRows | Where-Object { $_.RowKey -eq "CentralAdminPort" } | Select-Object -First 1
    $createWinAcc    = $createPl.AccountRows | Where-Object { $_.RowKey -eq "FarmWindowsLogon" } | Select-Object -First 1
    $createCfgDbRow  = $createPl.DatabaseRows | Where-Object { $_.DbName -eq "SharePoint_Config" } | Select-Object -First 1
    Assert-Equal $createTargetEng.Status "WARN" "Create mode with existing ConfigDB must WARN on TargetFarmDbs"
    Assert-Equal $createCfgDbRow.Status  "WARN" "Create mode conflicting DB row must WARN"
    Assert-Equal $createCaEng.Status     "WARN" "Busy CA port must WARN"
    Assert-Equal $createWinAcc.Status    "WARN" "Failed Farm AD logon must WARN"

    $tipDbConflict = Format-SPSqlDiagnosticRowToolTip -Row $createCfgDbRow -ProbeResult $createProbe -ApplyExecuted $false -Language "pl-PL"
    if ($tipDbConflict.ToolTip -notlike "*CORP\sp-installer*" -or $tipDbConflict.ToolTip -notlike "*CORP\sp-farm*" -or $tipDbConflict.ToolTip -notlike "*Konflikt*") {
        throw "Database row tooltip missing owner, farm account, or conflict context: $($tipDbConflict.ToolTip)"
    }
    $tipWinLogon = Format-SPSqlDiagnosticRowToolTip -Row $createWinAcc -ProbeResult $createProbe -ApplyExecuted $false -Language "pl-PL"
    if ($tipWinLogon.ToolTip -notlike "*CORP\sp14-installer*" -or $tipWinLogon.ToolTip -notlike "*CORP\sp-farm*") {
        throw "FarmWindowsLogon tooltip must clearly distinguish SQL session account vs Farm AD account"
    }

    # 3. Connect (Join Farm) mode: matching ConfigDB -> OK; missing ConfigDB -> synthetic FAIL row
    $joinOkProbe = & $mkProbe "Connect" "SharePoint_Config" "SharePoint_AdminContent" 8080 $true $true $true
    $joinOkRows = Build-SPSqlDiagnosticRows -ProbeResult $joinOkProbe -Language "en-US"
    $joinMatchDb = $joinOkRows.DatabaseRows | Where-Object { $_.DbName -eq "SharePoint_Config" } | Select-Object -First 1
    Assert-Equal $joinMatchDb.Status "OK" "Connect mode matching ConfigDB must be OK"
    Assert-Equal $joinMatchDb.IsTargetMatch $true "Connect mode matching ConfigDB must set IsTargetMatch"

    $joinMissProbe = & $mkProbe "Connect" "SharePoint_Config_Missing" "SharePoint_AdminContent" 8080 $true $true $true
    $joinMissRows = Build-SPSqlDiagnosticRows -ProbeResult $joinMissProbe -Language "en-US"
    $joinMissDb = $joinMissRows.DatabaseRows | Where-Object { $_.RowKey -eq "DbMissing:SharePoint_Config_Missing" } | Select-Object -First 1
    $joinMissEng = $joinMissRows.EngineRows | Where-Object { $_.RowKey -eq "TargetFarmDbs" } | Select-Object -First 1
    if (-not $joinMissDb) { throw "Connect mode missing ConfigDB must emit synthetic DbMissing row" }
    Assert-Equal $joinMissDb.Status "FAIL" "Missing ConfigDB row must be FAIL"
    Assert-Equal $joinMissEng.Status "FAIL" "Missing ConfigDB TargetFarmDbs row must be FAIL"

    # 4. Verify Test-SPDatabaseConnection.ps1 tabs/pills & Show-SPConfigWizard.ps1 wiring
    $diagSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Test-SPDatabaseConnection.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($tok in @('Name="PillSession"', 'Name="PillDatabases"', 'Name="TabResults"', 'Name="TabSqlParams"', 'Name="TabDatabases"', 'Name="GridDatabases"', 'Name="TxtNoDatabasesHint"')) {
        if ($diagSrc -notlike "*$tok*") { throw "Test-SPDatabaseConnection.ps1 missing expected element: $tok" }
    }
    $wizSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($wTok in @('Show-SPDatabaseTestDialog', '-FarmOperation $op', '-ConfigDbName $cfgDbArg', '-AdminDbName $admDbArg', '-CentralAdminPort $caPortArg')) {
        if ($wizSrc -notlike "*$wTok*") { throw "Show-SPConfigWizard.ps1 missing unified SQL dialog wiring: $wTok" }
    }

    return $true
}

Assert-Test "Initialize-SPF2013KerberosAD.ps1 is self-contained single-file GUI+CLI with HNSC host parsing, CLI preview, and random password generator" {
    $kerbScript = Join-Path $repoRoot "scripts/extra/Initialize-SPF2013KerberosAD.ps1"
    # Dot-source into current scope to test helpers without launching GUI or touching AD
    . $kerbScript

    # 1. Host list splitting (comma, semicolon, newline, deduplication) & FQDN parsing for HNSC
    $hosts = @(Split-SPF2013HostList -RawItems @("biuro.pgg.pl, hr.pgg.pl; podatki.pgg.pl`nbiuro.pgg.pl"))
    Assert-Equal $hosts.Count 3 "Split-SPF2013HostList must deduplicate and split on comma/semicolon/newline"
    Assert-Equal $hosts[0] "biuro.pgg.pl" "First HNSC host"
    Assert-Equal $hosts[2] "podatki.pgg.pl" "Third HNSC host"

    $pFqdn = Split-HostShortAndFqdn -HostEntry "https://biuro.pgg.pl:443/sites/home" -DomainDns "pgg.pl"
    Assert-Equal $pFqdn.Short "BIURO" "Short name stripped from URL"
    Assert-Equal $pFqdn.Fqdn "biuro.pgg.pl" "FQDN stripped from URL"

    $pShort = Split-HostShortAndFqdn -HostEntry "SP13-WFE01" -DomainDns "pgg.pl"
    Assert-Equal $pShort.Short "SP13-WFE01" "Short hostname uppercase"
    Assert-Equal $pShort.Fqdn "sp13-wfe01.pgg.pl" "Short hostname expanded with DomainDns"

    # 2. OU DN resolution & LDAP filter escaping
    Assert-Equal (Resolve-AdTargetDn -OuPath "OU=SP2013,OU=ServiceAccounts" -DomainDn "DC=pgg,DC=pl") "OU=SP2013,OU=ServiceAccounts,DC=pgg,DC=pl" "Relative OU DN"
    Assert-Equal (Resolve-AdTargetDn -OuPath "OU=SP2013,DC=pgg,DC=pl" -DomainDn "DC=pgg,DC=pl") "OU=SP2013,DC=pgg,DC=pl" "Full OU DN kept intact"
    Assert-Equal (ConvertTo-LdapFilterEscaped -Value "a*b(c)d\e") 'a\2ab\28c\29d\5ce' "LDAP filter special chars escaped"

    # 3. Random password generator & WinForms tooltip line wrapper (prevents Win32 GDI bottom-line clipping)
    $pwdGen = New-SPF2013RandomPassword -Length 16
    Assert-Equal $pwdGen.Length 16 "Generated password length"
    if ($pwdGen -cnotmatch '[A-Z]' -or $pwdGen -cnotmatch '[a-z]' -or $pwdGen -notmatch '[0-9]' -or $pwdGen -notmatch '[^A-Za-z0-9]') {
        throw "Generated password does not meet AD 4-class complexity: length=$($pwdGen.Length)"
    }
    $qOpen = [char]0x201E
    $qClose = [char]0x201D
    $longTip = "• ZAZNACZ tylko przy scenariuszu ${qOpen}double-hop${qClose} (podwójnego przeskoku), np. gdy BDC / raporty / aplikacja usługowa przekazuje tożsamość użytkownika dalej do zewnętrznej bazy SQL."
    $wrappedTip = Format-SPF2013ToolTipText -Text $longTip -MaxLineChars 76
    foreach ($wl in ($wrappedTip -split "`r?`n")) {
        if ($wl.Length -gt 76) { throw "Wrapped tooltip line exceeded 76 chars ($($wl.Length)): $wl" }
    }
    if ($wrappedTip -notlike "*'double-hop'*" -or $wrappedTip -notlike "*zewnętrznej bazy SQL.*") {
        throw "Wrapped tooltip lost words or curly-quote normalization: $wrappedTip"
    }

    # 4. Masked CLI command preview builds valid reproducible command without password (omits default sp14-installer, emits explicit custom override)
    $cliCmd = Build-SPF2013KerberosAdCliPreview -Spec @{
        SharePointOu                   = "OU=SP2013,OU=ServiceAccounts"
        SqlOu                          = "OU=SQL,OU=ServiceAccounts"
        AccountPrefix                  = "sp14-"
        InstallAccount                 = "sp14-installer"
        FarmAccount                    = "sp14-farm"
        AppPoolAccount                 = "sp14-apppool"
        WfeHostNames                   = @("SP13-WFE01")
        AdditionalWebHosts             = @("biuro.pgg.pl", "hr.pgg.pl", "podatki.pgg.pl")
        SqlServerHost                  = "SQL01"
        SqlPort                        = 1433
        UseSqlGmsa                     = $true
        SqlEngineAccount               = "sql_engine"
        ConfigureConstrainedDelegation = $true
        UseProtocolTransition          = $false
        SimulateOnly                   = $true
    }
    foreach ($expected in @('-NoGui', '-AccountPrefix "sp14-"', '-WfeHostNames "SP13-WFE01"', '"biuro.pgg.pl"', '"podatki.pgg.pl"', '-UseSqlGmsa', '-ConfigureConstrainedDelegation', '-WhatIf')) {
        if ($cliCmd -notlike "*$expected*") { throw "CLI preview missing token '$expected': $cliCmd" }
    }
    if ($cliCmd -like "*-InstallAccount*") { throw "CLI preview should omit default -InstallAccount when equal to <prefix>installer: $cliCmd" }
    if ($cliCmd -like "*-Password*") { throw "CLI preview must never include -Password: $cliCmd" }

    # 5. Manual copy-paste PowerShell script generator: valid PS AST, defaults to <prefix>installer, accounts before SPNs, HNSC + SQL gMSA + delegation
    $manSpec = @{
        SharePointOu                   = "OU=SP2013,OU=SharePoint,OU=ServiceAccounts"
        SqlOu                          = "OU=SQL,OU=SharePoint,OU=ServiceAccounts"
        AccountPrefix                  = "sp14-"
        FarmAccount                    = "sp14-farm"
        AppPoolAccount                 = "sp14-apppool"
        ServicesAccount                = "sp14-services"
        SearchAccount                  = "sp14-search"
        CrawlAccount                   = "sp14-crawl"
        WfeHostNames                   = @("SP13-WFE01")
        AdditionalWebHosts             = @("biuro.pgg.pl", "hr.pgg.pl", "podatki.pgg.pl")
        SqlServerHost                  = "SQL01"
        SqlPort                        = 1433
        UseSqlGmsa                     = $true
        SqlEngineAccount               = "sql_engine"
        ConfigureConstrainedDelegation = $true
        UseProtocolTransition          = $false
    }
    $manEnv = [PSCustomObject]@{ DomainDns = "pgg.pl"; DomainNetBios = "PGG"; DomainDn = "DC=pgg,DC=pl" }
    $manScript = Build-SPF2013KerberosAdManualScript -Spec $manSpec -EnvInfo $manEnv -IsPl $true
    $manTokens = $null; $manErrors = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($manScript, [ref]$manTokens, [ref]$manErrors)
    if ($manErrors -and $manErrors.Count -gt 0) {
        throw "Generated manual PowerShell script has syntax errors: $(($manErrors | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($mTok in @(
        'New-ADOrganizationalUnit -Name "ServiceAccounts"',
        'New-ADUser -Name "sp14-installer"',
        'New-ADUser -Name "sp14-crawl"',
        '-AccountNotDelegated $true',
        'New-ADServiceAccount -Name "sql_engine"',
        'Install-ADServiceAccount -Identity "sql_engine"',
        'Test-ADServiceAccount -Identity "sql_engine"',
        'NIE na serwerze SharePoint',
        'setspn.exe -S "HTTP/SP13-WFE01" "PGG\sp14-apppool"',
        'setspn.exe -S "HTTP/biuro.pgg.pl" "PGG\sp14-apppool"',
        'setspn.exe -S "HTTP/hr.pgg.pl" "PGG\sp14-apppool"',
        'setspn.exe -S "HTTP/podatki.pgg.pl" "PGG\sp14-apppool"',
        'setspn.exe -S "MSSQLSvc/SQL01:1433" "PGG\sql_engine$"',
        'msDS-AllowedToDelegateTo',
        'setspn.exe -X'
    )) {
        if ($manScript -notlike "*$mTok*") { throw "Generated manual script missing expected command: $mTok" }
    }
    $idxUser = $manScript.IndexOf('New-ADUser -Name "sp14-apppool"')
    $idxSpn  = $manScript.IndexOf('setspn.exe -S "HTTP/SP13-WFE01"')
    if ($idxUser -lt 0 -or $idxSpn -lt 0 -or $idxUser -ge $idxSpn) {
        throw "Manual script must output account creation commands before SPN commands (idxUser=$idxUser, idxSpn=$idxSpn)"
    }

    # 5b. Selective Groups 1-4: default 1-3 ON / 4 (SQL) OFF excludes all SQL commands even if SQL fields are populated
    $noSqlSpec = $manSpec.Clone()
    $noSqlSpec['IncludeOus']      = $true
    $noSqlSpec['IncludeAccounts'] = $true
    $noSqlSpec['IncludeHttpSpns'] = $true
    $noSqlSpec['IncludeSql']      = $false
    $noSqlScript = Build-SPF2013KerberosAdManualScript -Spec $noSqlSpec -EnvInfo $manEnv -IsPl $true
    foreach ($forbidSql in @('New-ADServiceAccount', 'MSSQLSvc/', 'msDS-AllowedToDelegateTo', 'Add-KdsRootKey', 'OU=SQL')) {
        if ($noSqlScript -like "*$forbidSql*") { throw "Manual script with IncludeSql=false must omit '$forbidSql'" }
    }
    $noSqlCli = Build-SPF2013KerberosAdCliPreview -Spec $noSqlSpec
    if ($noSqlCli -like "*-SqlServerHost*" -or $noSqlCli -like "*-UseSqlGmsa*" -or $noSqlCli -notlike "*-SkipSqlProvisioning*") {
        throw "CLI preview with IncludeSql=false must omit SQL switches and include -SkipSqlProvisioning: $noSqlCli"
    }

    # 5b2. Explicit CreateKdsRootKey option: emits Add-KdsRootKey when true (even with IncludeSql=false), omits when false
    $kdsOnSpec = $noSqlSpec.Clone()
    $kdsOnSpec['CreateKdsRootKey'] = $true
    $kdsOnScript = Build-SPF2013KerberosAdManualScript -Spec $kdsOnSpec -EnvInfo $manEnv -IsPl $true
    if ($kdsOnScript -notlike '*Add-KdsRootKey*') { throw "Manual script with CreateKdsRootKey=true must include Add-KdsRootKey even when IncludeSql=false" }
    $kdsOnCli = Build-SPF2013KerberosAdCliPreview -Spec $kdsOnSpec
    if ($kdsOnCli -notlike '*-CreateKdsRootKey*') { throw "CLI preview with CreateKdsRootKey=true must include -CreateKdsRootKey: $kdsOnCli" }
    $kdsOffSpec = $manSpec.Clone()
    $kdsOffSpec['CreateKdsRootKey'] = $false
    $kdsOffScript = Build-SPF2013KerberosAdManualScript -Spec $kdsOffSpec -EnvInfo $manEnv -IsPl $true
    if ($kdsOffScript -like '*Add-KdsRootKey*') { throw "Manual script with CreateKdsRootKey=false must NOT emit Add-KdsRootKey" }

    # 5c. Only Group 3 (HTTP/HNSC SPNs only): omits OU/Password/User/SQL blocks and remains valid PowerShell AST
    $spnOnlySpec = $manSpec.Clone()
    $spnOnlySpec['IncludeOus']      = $false
    $spnOnlySpec['IncludeAccounts'] = $false
    $spnOnlySpec['IncludeHttpSpns'] = $true
    $spnOnlySpec['IncludeSql']      = $false
    $spnOnlyScript = Build-SPF2013KerberosAdManualScript -Spec $spnOnlySpec -EnvInfo $manEnv -IsPl $true
    $spnToks = $null; $spnErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($spnOnlyScript, [ref]$spnToks, [ref]$spnErrs)
    if ($spnErrs -and $spnErrs.Count -gt 0) {
        throw "SPN-only manual script has syntax errors: $(($spnErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($forbidSpnOnly in @('New-ADOrganizationalUnit', 'Read-Host', 'New-ADUser', 'MSSQLSvc/')) {
        if ($spnOnlyScript -like "*$forbidSpnOnly*") { throw "SPN-only manual script must omit '$forbidSpnOnly'" }
    }
    if ($spnOnlyScript -notlike '*setspn.exe -S "HTTP/biuro.pgg.pl" "PGG\sp14-apppool"*' -or $spnOnlyScript -notlike '*setspn.exe -X*') {
        throw "SPN-only manual script missing expected HTTP SPN or setspn -X"
    }

    # 5d. Standard (non-gMSA) SQL account in Group 4 emits separate $sqlPwd prompt + New-ADUser (valid PS AST, no gMSA)
    $stdSqlSpec = $manSpec.Clone()
    $stdSqlSpec['IncludeOus']       = $false
    $stdSqlSpec['IncludeAccounts']  = $false
    $stdSqlSpec['IncludeHttpSpns']  = $false
    $stdSqlSpec['IncludeSql']       = $true
    $stdSqlSpec['UseSqlGmsa']       = $false
    $stdSqlSpec['SqlEngineAccount'] = "svc-sql-engine"
    $stdSqlScript = Build-SPF2013KerberosAdManualScript -Spec $stdSqlSpec -EnvInfo $manEnv -IsPl $true
    $stdToks = $null; $stdErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($stdSqlScript, [ref]$stdToks, [ref]$stdErrs)
    if ($stdErrs -and $stdErrs.Count -gt 0) {
        throw "Standard SQL manual script has syntax errors: $(($stdErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($sTok in @('$sqlPwd = Read-Host', 'New-ADUser -Name "svc-sql-engine"', '-AccountPassword $sqlPwd', 'setspn.exe -S "MSSQLSvc/SQL01:1433" "PGG\svc-sql-engine"')) {
        if ($stdSqlScript -notlike "*$sTok*") { throw "Standard SQL manual script missing expected command: $sTok" }
    }
    if ($stdSqlScript -like "*New-ADServiceAccount*" -or $stdSqlScript -like "*Install-ADServiceAccount*") {
        throw "Standard (non-gMSA) SQL manual script must not emit gMSA commands"
    }

    # 5e. Group 5 SPN Write Delegation (AppPool scope vs SharePointOu Descendant User objects)
    $delAppSpec = $manSpec.Clone()
    $delAppSpec['IncludeOus'] = $false; $delAppSpec['IncludeAccounts'] = $false; $delAppSpec['IncludeHttpSpns'] = $false; $delAppSpec['IncludeSql'] = $false
    $delAppSpec['DelegateSpnToGroup'] = $true
    $delAppSpec['SpnDelegateGroup']   = ""
    $delAppSpec['SpnDelegateScope']   = "AppPool"
    $delAppScript = Build-SPF2013KerberosAdManualScript -Spec $delAppSpec -EnvInfo $manEnv -IsPl $true
    $daToks = $null; $daErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($delAppScript, [ref]$daToks, [ref]$daErrs)
    if ($daErrs -and $daErrs.Count -gt 0) {
        throw "SPN Delegation (AppPool) manual script has syntax errors: $(($daErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($dt in @('New-ADGroup -Name "sp14-admins"', 'Add-ADGroupMember -Identity "sp14-admins" -Members "sp14-installer"', 'dsacls.exe $spAppPoolDn /G "PGG\sp14-admins:RPWP;servicePrincipalName"')) {
        if ($delAppScript -notlike "*$dt*") { throw "SPN Delegation (AppPool) script missing expected command: $dt" }
    }
    if ($delAppScript -like "*/I:S*") { throw "AppPool scope delegation must NOT emit /I:S inheritance flag" }
    $delAppCli = Build-SPF2013KerberosAdCliPreview -Spec $delAppSpec
    if ($delAppCli -notlike '*-DelegateSpnToGroup*' -or $delAppCli -notlike '*-SpnDelegateGroup "sp14-admins"*' -or $delAppCli -like '*-SpnDelegateScope*') {
        throw "SPN Delegation (AppPool) CLI preview mismatch: $delAppCli"
    }

    $delOuSpec = $delAppSpec.Clone()
    $delOuSpec['SpnDelegateGroup'] = "SPF_Administrators"
    $delOuSpec['SpnDelegateScope'] = "SharePointOu"
    $delOuScript = Build-SPF2013KerberosAdManualScript -Spec $delOuSpec -EnvInfo $manEnv -IsPl $true
    $doToks = $null; $doErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($delOuScript, [ref]$doToks, [ref]$doErrs)
    if ($doErrs -and $doErrs.Count -gt 0) {
        throw "SPN Delegation (SharePointOu) manual script has syntax errors: $(($doErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($dt2 in @('New-ADGroup -Name "SPF_Administrators"', 'dsacls.exe "OU=SP2013,OU=SharePoint,OU=ServiceAccounts,DC=pgg,DC=pl" /I:S /G "PGG\SPF_Administrators:RPWP;servicePrincipalName;user"')) {
        if ($delOuScript -notlike "*$dt2*") { throw "SPN Delegation (SharePointOu) script missing expected command: $dt2" }
    }
    $delOuCli = Build-SPF2013KerberosAdCliPreview -Spec $delOuSpec
    if ($delOuCli -notlike '*-DelegateSpnToGroup*' -or $delOuCli -notlike '*-SpnDelegateGroup "SPF_Administrators"*' -or $delOuCli -notlike '*-SpnDelegateScope "SharePointOu"*') {
        throw "SPN Delegation (SharePointOu) CLI preview mismatch: $delOuCli"
    }
    if ($manScript -like "*dsacls.exe*" -or $manScript -like "*New-ADGroup*") {
        throw "Manual script must omit dsacls/New-ADGroup when DelegateSpnToGroup is not enabled"
    }

    # 6. Verify standalone single-file GUI + auto-STA + Groups 1-5 checkboxes + dynamic Group 3 tooltips (no external module imports)
    $kerbSrc = [System.IO.File]::ReadAllText($kerbScript, [System.Text.Encoding]::UTF8)
    foreach ($reqTok in @(
        'Show-SPF2013KerberosAdGui',
        'Show-SPF2013KerberosAdOuPicker',
        'Get-SPF2013KerberosAdAudit',
        'Invoke-SPF2013KerberosAdProvisioning',
        'Build-SPF2013KerberosAdManualScript',
        '$btnShowManualCmds',
        '$chkSecOus',
        '$chkSecAccts',
        '$chkSecHttpSpns',
        '$chkSecSql',
        '$chkDelegateSpn',
        '$txtSpnDelGrp',
        '$cmbSpnDelScope',
        '$SyncSectionStates',
        '$RefreshHostTooltips',
        '$toolTip.SetToolTip($lblWfe',
        '$toolTip.SetToolTip($txtWfe',
        '$toolTip.SetToolTip($lblAddH',
        '$toolTip.SetToolTip($txtAddH',
        '$toolTip.SetToolTip($lblSrch',
        '$toolTip.SetToolTip($txtSrch',
        '$toolTip.SetToolTip($txtSqlHost',
        '$toolTip.SetToolTip($txtSqlPort',
        '$toolTip.SetToolTip($txtSqlInst',
        '$toolTip.SetToolTip($chkGmsa',
        '$toolTip.SetToolTip($txtSqlEng',
        '$toolTip.SetToolTip($txtSqlAgt',
        '$toolTip.SetToolTip($txtSqlPwd1',
        '$toolTip.SetToolTip($btnGenSqlPwd',
        '$toolTip.SetToolTip($chkDeleg',
        '$toolTip.SetToolTip($chkProto',
        'Format-SPF2013ToolTipText',
        '-SqlAccountPassword',
        '$grpSql.GetChildAtPoint(',
        '$LayoutResponsiveContainers',
        'Setup / Install (SQL Kerberos/NTLM):',
        'Service Apps (Kerberos, bez HTTP SPN):',
        'Search (OSearch15, Kerberos, bez SPN):',
        'Crawler (NTLM/Kerberos, NoDeleg):',
        'System.Windows.Forms',
        'ApartmentState]::STA',
        '$chkCreateKds',
        '-CreateKdsRootKey',
        '-Gui',
        '-NoGui',
        '-ReturnSpec',
        'Set-StrictMode -Off'
    )) {
        if ($kerbSrc -notlike "*$reqTok*") { throw "Initialize-SPF2013KerberosAD.ps1 missing expected GUI/dual-mode element: $reqTok" }
    }
    if ($kerbSrc -match 'SPInstaller\.(Core|Catalog|Shell|State|SqlDiagnostics|ConfigWizard)\.ps1') {
        throw "Initialize-SPF2013KerberosAD.ps1 must stay 100% self-contained (zero dependency on SPInstaller modules)"
    }

    return $true
}

# 28. Unattended Stage-2 + PostConfig WebApp/ContentDB Prefix Resolution (sp_farm_config.json & live ConfigDB fallback)
Assert-Test "Unattended Stage-2 & PostConfig WebApp/ContentDB Prefix Resolution" {
    . (Join-Path $repoRoot "scripts\modules\SPInstaller.ConfigWizard.ps1")

    # 1. ConvertFrom-SPFarmConfigToStage2Spec: Mode 1 with SP14- prefix, RunAfterPsConfig=$true & individual passwords
    $farmCfg1 = [pscustomobject]@{
        InstallMode    = "1"
        Database       = "SP14_Config"
        AdminContentDb = "SP14_AdminContent"
        DbPrefix       = "SP14-"
        User           = "CANTOSO\sp14-farm"
        Port           = 18080
        AuthMode       = "NTLM"
        Stage2         = [pscustomobject]@{
            RunAfterPsConfig        = $true
            AppPoolAccount          = "CANTOSO\sp14-apppool"
            ServicesAccount         = "CANTOSO\sp14-services"
            SearchAccount           = "CANTOSO\sp14-search"
            CrawlAccount            = "CANTOSO\sp14-crawl"
            RegisterAppPoolAccount  = $true
            RegisterServicesAccount = $true
            RegisterSearchAccount   = $true
            RegisterFarmAccount     = $false
            UseSinglePassword       = $false
            DbPrefix                = "SP14_"
            RawPrefix               = "SP14-"
            ServiceAppPoolName      = "SP14-SharePoint Web Services Default"
            SvcUsage                = $true
            SvcBdc                  = $true
            SvcAppManagement        = $true
            CreateWebApp            = $true
            WebAppName              = "SP14-SharePoint"
            WebAppPoolName          = "SP14-SharePoint"
            WebAppPort              = 80
            WebAppUseHttps          = $false
            WebAppHostHeader        = ""
            WebAppAuth              = "ClaimsKerberos"
            WebAppContentDb         = "SP14_WSS_Content_Root"
            SiteTitle               = "SP14-SharePoint Intranet"
            SitePrimaryAdmin        = "CANTOSO\sp14-installer"
            SiteSecondaryAdmin      = ""
            SiteTemplate            = "STS#0"
            SiteLcid                = 1045
        }
    }
    $accCfgIndiv = [pscustomobject]@{
        UseSinglePassword = $false
        AppPoolPassword   = "AppPool#Pass1"
        ServicesPassword  = "Services#Pass2"
        SearchPassword    = "Search#Pass3"
        CrawlPassword     = "Crawl#Pass4"
    }
    $s2Spec = ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $farmCfg1 -AccountsConfig $accCfgIndiv -InstallMode "1" -FarmAccount "CANTOSO\sp14-farm" -FarmPassword "Farm#Pass0" -FarmPassphrase "Farm#Phrase9" -IsExistingFarm $false
    if ($null -eq $s2Spec) { throw "Expected Stage-2 spec for Mode 1 with RunAfterPsConfig=True" }
    Assert-Equal $s2Spec.DbPrefix "SP14_" "Stage-2 DbPrefix"
    Assert-Equal $s2Spec.RawPrefix "SP14-" "Stage-2 RawPrefix"
    Assert-Equal $s2Spec.WebAppContentDb "SP14_WSS_Content_Root" "Stage-2 Content DB"
    Assert-Equal $s2Spec.WebAppName "SP14-SharePoint" "Stage-2 WebApp Name"
    Assert-Equal $s2Spec.AppPoolPassword "AppPool#Pass1" "Stage-2 individual AppPool password"
    Assert-Equal $s2Spec.ServicesPassword "Services#Pass2" "Stage-2 individual Services password"
    Assert-Equal $s2Spec.SearchPassword "Search#Pass3" "Stage-2 individual Search password"
    Assert-Equal $s2Spec.CrawlPassword "Crawl#Pass4" "Stage-2 individual Crawl password"
    Assert-Equal $s2Spec.SiteLcid 1045 "Stage-2 Site LCID"

    # 1b. Generated Stage-2 PowerShell script for SPF2013 includes State Service, Secure Store, BDC, App Mgmt, Search & SP14_WSS_Content_Root (never WSS_Content), while SPF2010 omits State/SecureStore
    $s2Spec.SvcState = $true
    $s2Spec.SvcSecureStore = $true
    $s2Spec.SvcSearch = $true
    $s2Ps = Build-SPFarmConfigScript -Spec $s2Spec -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    foreach ($reqS2Tok in @("'SP14_WSS_Content_Root'", "'SP14-SharePoint'", "New-SPStateServiceDatabase -Name 'SP14_StateService'", "New-SPSecureStoreServiceApplication", "'SP14_SecureStore'", "'SP14_BDC'", "'SP14_AppManagement'", "'SP14_Search'")) {
        if ($s2Ps -notlike "*$reqS2Tok*") {
            throw "Generated SPF2013 Stage-2 script missing expected service/DB token: $reqS2Tok"
        }
    }
    $s2Ps2010 = Build-SPFarmConfigScript -Spec $s2Spec -EditionCode "SPF2010" -HiveShort "14" -UseEnvironmentSecrets
    if ($s2Ps2010 -like "*New-SPStateServiceApplication*" -or $s2Ps2010 -like "*New-SPSecureStoreServiceApplication*") {
        throw "Generated SPF2010 Stage-2 script must not emit State Service or Secure Store"
    }

    # 1c. UseSinglePassword=$true overrides individual passwords with FarmPassword
    $farmCfgSingle = $farmCfg1.PSObject.Copy()
    $farmCfgSingle.Stage2 = $farmCfg1.Stage2.PSObject.Copy()
    $farmCfgSingle.Stage2.UseSinglePassword = $true
    $s2Single = ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $farmCfgSingle -AccountsConfig $accCfgIndiv -InstallMode "1" -FarmAccount "CANTOSO\sp14-farm" -FarmPassword "Common#Pass99" -FarmPassphrase "Farm#Phrase9" -IsExistingFarm $false
    Assert-Equal $s2Single.AppPoolPassword "Common#Pass99" "Single-password mode must apply common password to AppPool"
    Assert-Equal $s2Single.ServicesPassword "Common#Pass99" "Single-password mode must apply common password to Services"

    # 1d. Explicit RunAfterPsConfig=$false returns $null; IsExistingFarm=$true returns $null; Mode mismatch returns $null
    $farmCfgOff = $farmCfg1.PSObject.Copy()
    $farmCfgOff.Stage2 = $farmCfg1.Stage2.PSObject.Copy()
    $farmCfgOff.Stage2.RunAfterPsConfig = $false
    Assert-Equal (ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $farmCfgOff -InstallMode "1" -FarmPassword "x") $null "RunAfterPsConfig=False must skip Stage-2"
    Assert-Equal (ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $farmCfg1 -InstallMode "1" -FarmPassword "x" -IsExistingFarm $true) $null "Existing farm must skip Stage-2"
    Assert-Equal (ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $farmCfg1 -InstallMode "3" -FarmPassword "x") $null "InstallMode mismatch must skip Stage-2"

    # 2. Resolve-SPPostConfigWebAppConfig: Even when RunAfterPsConfig=$false, PostConfig MUST keep SP14_WSS_Content_Root!
    $postCfgOff = Resolve-SPPostConfigWebAppConfig -FarmConfig $farmCfgOff -InstallMode "1" -SpAuthMode "NTLM" -ComputerName "WFE2013" -ActiveConfigDbName "SP14_Config"
    Assert-Equal $postCfgOff.CreateWebApp $true "PostConfig CreateWebApp"
    Assert-Equal $postCfgOff.ContentDbName "SP14_WSS_Content_Root" "PostConfig must preserve SP14_WSS_Content_Root even when Stage-2 checkbox is unchecked"
    Assert-Equal $postCfgOff.WebAppName "SP14-SharePoint" "PostConfig WebAppName"
    Assert-Equal $postCfgOff.AppPoolName "SP14-SharePoint" "PostConfig AppPoolName"
    Assert-Equal $postCfgOff.WebAppAuth "ClaimsKerberos" "PostConfig WebAppAuth"
    Assert-Equal $postCfgOff.SiteTitle "SP14-SharePoint Intranet" "PostConfig SiteTitle"
    Assert-Equal $postCfgOff.SitePrimaryAdmin "CANTOSO\sp14-installer" "PostConfig PrimaryAdmin"
    Assert-Equal $postCfgOff.SiteLcid 1045 "PostConfig SiteLcid"
    Assert-Equal $postCfgOff.CaPort 18080 "PostConfig CaPort"
    Assert-Equal $postCfgOff.SqlPrefix "SP14_" "PostConfig SqlPrefix"
    Assert-Equal $postCfgOff.HasCustomWebAppConfig $true "PostConfig HasCustomWebAppConfig"

    # 2b. No sp_farm_config.json at all, but live SharePoint ConfigDB is SP14_Config -> infer SP14_WSS_Content_Root!
    $postCfgLiveInfer = Resolve-SPPostConfigWebAppConfig -FarmConfig $null -InstallMode "1" -SpAuthMode "NTLM" -ComputerName "WFE2013" -ActiveConfigDbName "SP14_Config"
    Assert-Equal $postCfgLiveInfer.SqlPrefix "SP14_" "Inferred SqlPrefix from live SP14_Config"
    Assert-Equal $postCfgLiveInfer.ContentDbName "SP14_WSS_Content_Root" "Inferred ContentDbName from live SP14_Config"
    Assert-Equal $postCfgLiveInfer.WebAppName "SP14_SharePoint" "Inferred WebAppName from live SP14_Config"

    # 2c. No sp_farm_config.json and stock SharePoint_Config -> safe legacy default WSS_Content / SharePoint - 80
    $postCfgStock = Resolve-SPPostConfigWebAppConfig -FarmConfig $null -InstallMode "3" -SpAuthMode "NTLM" -ComputerName "WFE2013" -ActiveConfigDbName "SharePoint_Config"
    Assert-Equal $postCfgStock.ContentDbName "WSS_Content" "Stock fallback ContentDbName"
    Assert-Equal $postCfgStock.WebAppName "SharePoint - 80" "Stock fallback WebAppName"
    Assert-Equal $postCfgStock.HasCustomWebAppConfig $false "Stock fallback HasCustomWebAppConfig=False"

    # 2d. CreateWebApp=$false is respected; custom HTTPS/port/HostHeader URL is built cleanly
    $farmCfgNoWa = $farmCfg1.PSObject.Copy()
    $farmCfgNoWa.Stage2 = $farmCfg1.Stage2.PSObject.Copy()
    $farmCfgNoWa.Stage2.CreateWebApp = $false
    $farmCfgNoWa.Stage2.WebAppUseHttps = $true
    $farmCfgNoWa.Stage2.WebAppPort = 8443
    $farmCfgNoWa.Stage2.WebAppHostHeader = "intranet.cantoso.local"
    $postCfgNoWa = Resolve-SPPostConfigWebAppConfig -FarmConfig $farmCfgNoWa -InstallMode "1" -ComputerName "WFE2013"
    Assert-Equal $postCfgNoWa.CreateWebApp $false "CreateWebApp=False must be respected"
    Assert-Equal $postCfgNoWa.WebAppUrl "https://intranet.cantoso.local:8443" "Custom HTTPS + HostHeader + Port URL"

    # 2e. Mode 2 Stand-alone explicit empty prefix must not fabricate a prefix
    $farmCfgMode2 = [pscustomobject]@{
        InstallMode = "2"
        Database    = "SharePoint_Config"
        DbPrefix    = ""
        Stage2      = [pscustomobject]@{
            RunAfterPsConfig = $false
            DbPrefix         = ""
            RawPrefix        = ""
            CreateWebApp     = $true
            WebAppName       = "SharePoint"
            WebAppContentDb  = "WSS_Content_Root"
            WebAppPort       = 80
        }
    }
    $postCfgM2 = Resolve-SPPostConfigWebAppConfig -FarmConfig $farmCfgMode2 -InstallMode "2" -ComputerName "LAB01" -ActiveConfigDbName "SharePoint_Config"
    Assert-Equal $postCfgM2.SqlPrefix "" "Mode 2 empty SqlPrefix"
    Assert-Equal $postCfgM2.ContentDbName "WSS_Content_Root" "Mode 2 explicit ContentDbName"

    # 3. Static pipeline wiring checks (default Stage-2 checked for new farms, unattended Stage-2 wired, no hardcoded -DatabaseName "WSS_Content")
    $wizSrc   = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    $stepsSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\steps\Steps.SharePoint.ps1"), [System.Text.Encoding]::UTF8)
    $postSrc  = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)

    if ($wizSrc -notlike '*$chkRunFarmAfterPsConfig.Checked = ((-not $isExistingFarm) -and ($InstallMode -ne "2"))*') {
        throw "Show-SPConfigWizard.ps1 must default RunAfterPsConfig to checked for new Mode 1/3 farms"
    }
    foreach ($wizSvcTok in @('$supportsStateAndSecure = ((-not $isFoundationEd) -or ($hiveShort -ne "14"))', '$chkSvcState.Checked = $supportsStateAndSecure', '$chkSvcSecure.Checked = $supportsStateAndSecure', '$chkSvcBdc.Checked = $true', '$chkSvcSearch.Checked = $true')) {
        if ($wizSrc -notlike "*$wizSvcTok*") {
            throw "Show-SPConfigWizard.ps1 missing expected all-services default token: $wizSvcTok"
        }
    }
    if ($stepsSrc -notlike '*ConvertFrom-SPFarmConfigToStage2Spec*') {
        throw "Steps.SharePoint.ps1 unattended PSConfig path must load Stage-2 config via ConvertFrom-SPFarmConfigToStage2Spec"
    }
    if ($postSrc -notlike '*Resolve-SPPostConfigWebAppConfig*' -or $postSrc -notlike '*SP2010_WA_DB*') {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must resolve sp_farm_config.json via Resolve-SPPostConfigWebAppConfig for both SP2013+ and SP2010"
    }
    if ($postSrc -match '-DatabaseName\s+"WSS_Content"') {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must not hardcode -DatabaseName `"WSS_Content`""
    }

    return $true
}

Assert-Test "Console Window Layout (Set-SPConsoleWindowLayout wide default & entry points)" {
    if (-not (Get-Command Set-SPConsoleWindowLayout -ErrorAction SilentlyContinue)) {
        throw "Set-SPConsoleWindowLayout must be defined in SPInstaller.Core.ps1"
    }
    # Must be safe / no-op on non-Windows or redirected console hosts without throwing
    Set-SPConsoleWindowLayout

    $coreSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\modules\SPInstaller.Core.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($tok in @('function Set-SPConsoleWindowLayout', '[int]$Width = 175', '$rawUi.BufferSize =', '$rawUi.WindowSize =', 'KeepOnScreen')) {
        if (-not $coreSrc.Contains($tok)) { throw "SPInstaller.Core.ps1 missing expected console layout token: $tok" }
    }
    $idxBuf = $coreSrc.IndexOf('$rawUi.BufferSize =')
    $idxWin = $coreSrc.IndexOf('$rawUi.WindowSize =')
    if ($idxBuf -lt 0 -or $idxWin -lt 0 -or $idxBuf -ge $idxWin) {
        throw "Set-SPConsoleWindowLayout must expand BufferSize before WindowSize (idxBuf=$idxBuf, idxWin=$idxWin)"
    }
    foreach ($entryRel in @("install-sp.ps1", "scripts\Bootstrap-NetFramework48.ps1", "scripts\Start-SPInstallerGUI.ps1", "scripts\Show-SPInstallerGUI.ps1")) {
        $entrySrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot $entryRel), [System.Text.Encoding]::UTF8)
        if ($entrySrc -notlike '*Set-SPConsoleWindowLayout*') {
            throw "$entryRel must invoke Set-SPConsoleWindowLayout on startup"
        }
    }
    return $true
}

Assert-Test "SharePoint DB Schema Upgrade (No Raw DB.Upgrade, StateService Provisioning & B2B Upgrade)" {
    # 1. Generated Stage-2 script for SPF2013 must parse cleanly, provision State Service in Microsoft order, silence proxy output, and run PSConfig B2B for pending service DBs
    $s2SpecSpf13 = @{
        RegisterAppPool    = $true; AppPoolAccount  = "CANTOSO\sp14-apppool"
        RegisterServices   = $true; ServicesAccount = "CANTOSO\sp14-services"
        RegisterSearch     = $true; SearchAccount   = "CANTOSO\sp14-search"
        CrawlAccount       = "CANTOSO\sp14-crawl"
        DbPrefix           = "SP14_"
        RawPrefix          = "SP14-"
        ServiceAppPoolName = "SP14-SharePoint Web Services Default"
        SvcState           = $true
        SvcUsage           = $true
        SvcSecureStore     = $true
        SvcBdc             = $true
        SvcAppManagement   = $true
        SvcSearch          = $true
        CreateWebApp       = $true
        WebAppName         = "SP14-SharePoint"
        WebAppPoolName     = "SP14-SharePoint"
        WebAppContentDb    = "SP14_WSS_Content_Root"
        WebAppPort         = 80
        WebAppAuth         = "ClaimsKerberos"
        SiteTitle          = "SP14-SharePoint Intranet"
        SitePrimaryAdmin   = "CANTOSO\sp14-installer"
        SiteLcid           = 1045
        SiteTemplate       = "STS#0"
    }
    $s2Code = Build-SPFarmConfigScript -Spec $s2SpecSpf13 -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $s2Toks = $null; $s2Errs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($s2Code, [ref]$s2Toks, [ref]$s2Errs)
    if ($s2Errs -and $s2Errs.Count -gt 0) {
        throw "Generated Stage-2 SPF2013 script has syntax errors: $(($s2Errs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($reqTok in @(
        "New-SPStateServiceApplication -Name 'State Service'",
        "New-SPStateServiceDatabase -Name 'SP14_StateService' -ServiceApplication `$stApp",
        "GrantAccessToProcessIdentity",
        "Initialize-SPStateServiceDatabase",
        "IsBackwardsCompatible -eq 'False'",
        "Test-SPStage2CallerDbAccess",
        "SPStage2SqlLogonHelper",
        "QUOTENAME(@acct)",
        "ClearAllPools()",
        "Skipping PSConfig B2B for farm-owned DB(s)",
        "Microsoft Shared\Web Server Extensions\15\BIN\psconfig.exe",
        "-cmd upgrade -inplace b2b -wait -force",
        "Start-Website"
    )) {
        if (-not $s2Code.Contains($reqTok)) { throw "Generated Stage-2 script missing required token: $reqTok" }
    }
    # No unsilenced Add-SPServiceApplicationProxyGroupMember calls (avoid noisy FriendlyName/Proxies tables in console)
    if ($s2Code -match '(?m)(?<!\$null\s*=\s*)Add-SPServiceApplicationProxyGroupMember') {
        throw "Generated Stage-2 script must silence Add-SPServiceApplicationProxyGroupMember output with `$null ="
    }

    # 1b. Helper functions Test-SPDatabaseCallerSqlAccess & Grant-SPSetupAccountFarmDbAccess + PostConfig early IIS/STS startup ordering
    if (-not (Get-Command Test-SPDatabaseCallerSqlAccess -ErrorAction SilentlyContinue)) {
        throw "Test-SPDatabaseCallerSqlAccess must be exported by SPInstaller.ConfigWizard.ps1"
    }
    if (-not (Get-Command Grant-SPSetupAccountFarmDbAccess -ErrorAction SilentlyContinue)) {
        throw "Grant-SPSetupAccountFarmDbAccess must be exported by SPInstaller.ConfigWizard.ps1"
    }
    $emptyGrant = Grant-SPSetupAccountFarmDbAccess -DataSource "" -DatabaseName ""
    Assert-Equal $emptyGrant.Success $false "Empty Grant-SPSetupAccountFarmDbAccess returns Success=False safely"

    $postCode = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($pTok in @(
        'Grant-SPSetupAccountFarmDbAccess',
        'Skipping PSConfig B2B for farm-owned database(s)',
        'http://localhost:32843/SecurityTokenServiceApplication/securitytoken.svc',
        'Started IIS Web Site before site check:'
    )) {
        if (-not $postCode.Contains($pTok)) { throw "Invoke-SPPostConfigVerifyAndSite.ps1 missing required token: $pTok" }
    }
    $idxPreSts = $postCode.IndexOf('http://localhost:32843/SecurityTokenServiceApplication/securitytoken.svc')
    $idxStep5  = $postCode.IndexOf('Step 5/7: Checking Central Administration')
    if ($idxPreSts -lt 0 -or $idxStep5 -lt 0 -or $idxPreSts -ge $idxStep5) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must ensure IIS & STS :32843 are started BEFORE Step 5/7 (idxPreSts=$idxPreSts, idxStep5=$idxStep5)"
    }
    $wizCode = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    if (-not $wizCode.Contains('Grant-SPSetupAccountFarmDbAccess')) {
        throw "Show-SPConfigWizard.ps1 CU/PU Upgrade tab must call Grant-SPSetupAccountFarmDbAccess before PSConfig B2B"
    }

    # 2. Zero active executable calls to raw .Upgrade($true) anywhere in the repository (AST + generated script check)
    $allPs1 = Get-ChildItem -Path $repoRoot -Recurse -Filter "*.ps1" -File
    foreach ($f in $allPs1) {
        if ($f.FullName -like "*\tests\*" -or $f.FullName -like "*/tests/*") { continue }
        $fToks = $null; $fErrs = $null
        $fAst = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$fToks, [ref]$fErrs)
        $badCalls = @($fAst.FindAll({
            param($node)
            ($node -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) -and
            ($node.Member.Extent.Text -ieq 'Upgrade') -and
            ($node.Arguments -and $node.Arguments.Count -gt 0)
        }, $true))
        if ($badCalls.Count -gt 0) {
            throw "Forbidden raw .Upgrade(<arg>) AST call found in $($f.Name):$($badCalls[0].Extent.StartLineNumber): $($badCalls[0].Extent.Text)"
        }
    }
    if ($s2Code -match '(?m)^(?!\s*#).*\.Upgrade\(\s*\$true\s*\)') {
        throw "Generated Stage-2 script must not invoke raw .Upgrade(`$true)"
    }
    return $true
}

Assert-Test "PSConfig SkipDistCache, Join Farm Minimum Defaults & Stage-2 Extra Defaults (ULS/DC/Search/Apps)" {
    # 1. Build-SPPsConfigStepSequence: -skipregisterasdistributedcachehost gating across editions, ops, and MinRole
    $seqConnectSkip = Build-SPPsConfigStepSequence -Config @{
        EditionCode = "SPF2013"; FarmOperation = "Connect"; Server = "sql-server"; Database = "SP14_Config"; Passphrase = "P@ssw0rd!"; SkipRegisterAsDistributedCacheHost = $true
    } -UseMinRole $false
    if (-not $seqConnectSkip[0].Args.Contains('-skipregisterasdistributedcachehost')) {
        throw "SPF2013 Connect with SkipRegisterAsDistributedCacheHost=True must emit -skipregisterasdistributedcachehost: $($seqConnectSkip[0].Args)"
    }
    $seqCreateSkip = Build-SPPsConfigStepSequence -Config @{
        EditionCode = "SPF2013"; FarmOperation = "Create"; Server = "sql-server"; Database = "SP14_Config"; AdminContentDb = "SP14_AdminContent"; User = "CANTOSO\sp14-farm"; Password = "P@ss"; Passphrase = "P@ssw0rd!"; SkipRegisterAsDistributedCacheHost = $true
    } -UseMinRole $false
    if (-not $seqCreateSkip[0].Args.Contains('-skipregisterasdistributedcachehost')) {
        throw "SPF2013 Create with SkipRegisterAsDistributedCacheHost=True must emit -skipregisterasdistributedcachehost: $($seqCreateSkip[0].Args)"
    }
    $seqSp10Skip = Build-SPPsConfigStepSequence -Config @{
        EditionCode = "SPF2010"; FarmOperation = "Connect"; Server = "sql-server"; Database = "SP14_Config"; Passphrase = "P@ssw0rd!"; SkipRegisterAsDistributedCacheHost = $true
    } -UseMinRole $false
    if ($seqSp10Skip[0].Args.Contains('-skipregisterasdistributedcachehost')) {
        throw "SPF2010 (Hive 14) must NEVER emit -skipregisterasdistributedcachehost: $($seqSp10Skip[0].Args)"
    }
    $seqMinRoleNonCustom = Build-SPPsConfigStepSequence -Config @{
        EditionCode = "SPS2019"; FarmOperation = "Connect"; Server = "sql-server"; Database = "SP19_Config"; Passphrase = "P@ssw0rd!"; ServerRole = "WebFrontEndWithDistributedCache"; SkipRegisterAsDistributedCacheHost = $true
    } -UseMinRole $true
    if ($seqMinRoleNonCustom[0].Args.Contains('-skipregisterasdistributedcachehost')) {
        throw "SP2019 MinRole WebFrontEndWithDistributedCache must NOT emit -skipregisterasdistributedcachehost: $($seqMinRoleNonCustom[0].Args)"
    }
    $seqMinRoleCustom = Build-SPPsConfigStepSequence -Config @{
        EditionCode = "SPS2019"; FarmOperation = "Connect"; Server = "sql-server"; Database = "SP19_Config"; Passphrase = "P@ssw0rd!"; ServerRole = "Custom"; SkipRegisterAsDistributedCacheHost = $true
    } -UseMinRole $true
    if (-not $seqMinRoleCustom[0].Args.Contains('-skipregisterasdistributedcachehost')) {
        throw "SP2019 MinRole Custom with SkipRegisterAsDistributedCacheHost=True must emit -skipregisterasdistributedcachehost: $($seqMinRoleCustom[0].Args)"
    }

    # 2. Build-SPFarmConfigScript: emits ULS/Usage limits, Distributed Cache size, Search Crawl schedule, and App Domain with valid PS AST
    $s2ExtraSpec = @{
        FarmAccount                        = "CANTOSO\sp14-farm"
        AppPoolAccount                     = "CANTOSO\sp14-apppool"
        ServicesAccount                    = "CANTOSO\sp14-services"
        SearchAccount                      = "CANTOSO\sp14-search"
        CrawlAccount                       = "CANTOSO\sp14-crawl"
        DbPrefix                           = "SP14_"
        RawPrefix                          = "SP14-"
        SvcUsage                           = $true
        SvcAppManagement                   = $true
        SvcSearch                          = $true
        CreateWebApp                       = $true
        SkipRegisterAsDistributedCacheHost = $false
        ConfigureUlsLimits                 = $true;  UlsDaysToKeep = 7; UlsMaxDiskGB = 5; UsageMaxDiskGB = 5
        ConfigureDistributedCacheSize      = $true;  DistributedCacheSizeMB = 512
        ConfigureSearchSchedule            = $true;  SearchIncIntervalMinutes = 30; SearchFullDayOfWeek = "Sunday"; SearchFullHour = 2
        ConfigureAppDomain                 = $true;  AppDomain = "apps.cantoso.local"; AppPrefix = "app"
    }
    $s2ExtraCode = Build-SPFarmConfigScript -Spec $s2ExtraSpec -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $exToks = $null; $exErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($s2ExtraCode, [ref]$exToks, [ref]$exErrs)
    if ($exErrs -and $exErrs.Count -gt 0) {
        throw "Generated Stage-2 script with extra defaults has syntax errors: $(($exErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    foreach ($tok in @(
        "Set-SPDiagnosticConfig -DaysToKeepLogs 7 -LogMaxDiskSpaceUsageEnabled -LogDiskSpaceUsageGB 5 -EventLogFloodProtectionEnabled",
        "Set-SPUsageService -UsageLogMaxSpaceGB 5",
        "Start-Sleep -Milliseconds 1500",
        "Update-SPDistributedCacheSize -CacheSizeInMB `$effDcMb",
        "Set-SPEnterpriseSearchCrawlContentSource -Identity `$localCsSch -ScheduleType Incremental -DailyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleStartDateTime `$incStartDt -CrawlScheduleRepeatInterval 30 -CrawlScheduleRepeatDuration 1440",
        "Set-SPEnterpriseSearchCrawlContentSource -Identity `$localCsSch -ScheduleType Full -WeeklyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleDaysOfWeek 'Sunday' -CrawlScheduleStartDateTime `$fullStartDt",
        "Set-SPAppDomain -AppDomain `$effAppDom",
        "Set-SPAppSiteSubscriptionName -Name 'app'"
    )) {
        if (-not $s2ExtraCode.Contains($tok)) { throw "Generated Stage-2 script missing expected extra-default command: $tok" }
    }
    if ($s2ExtraCode.Contains("Set-SPEnterpriseSearchCrawlContentSource -SearchApplication `$sApp -Identity `$localCsSch")) {
        throw "Set-SPEnterpriseSearchCrawlContentSource must not pass redundant -SearchApplication with ContentSource object -Identity"
    }

    # 2b. When SkipRegisterAsDistributedCacheHost=True, Stage-2 must NOT emit Update-SPDistributedCacheSize; default blank SMTP must NOT emit UpdateMailSettings
    $s2NoDcSpec = $s2ExtraSpec.Clone()
    $s2NoDcSpec['SkipRegisterAsDistributedCacheHost'] = $true
    $s2NoDcCode = Build-SPFarmConfigScript -Spec $s2NoDcSpec -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    if ($s2NoDcCode.Contains("Update-SPDistributedCacheSize")) {
        throw "Stage-2 script must omit Update-SPDistributedCacheSize when SkipRegisterAsDistributedCacheHost=True"
    }
    if ($s2ExtraCode.Contains("UpdateMailSettings")) {
        throw "Stage-2 script must omit UpdateMailSettings when SmtpServer is blank"
    }

    # 2c. When optional SmtpServer is specified, Stage-2 emits UTF-8 UpdateMailSettings with valid AST
    $s2SmtpSpec = $s2ExtraSpec.Clone()
    $s2SmtpSpec['SmtpServer'] = "smtp.cantoso.local"
    $s2SmtpSpec['SmtpFromAddress'] = "sp@cantoso.local"
    $s2SmtpCode = Build-SPFarmConfigScript -Spec $s2SmtpSpec -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $smToks = $null; $smErrs = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($s2SmtpCode, [ref]$smToks, [ref]$smErrs)
    if ($smErrs -and $smErrs.Count -gt 0) {
        throw "Generated Stage-2 script with SMTP has syntax errors: $(($smErrs | ForEach-Object { $_.Message }) -join '; ')"
    }
    if (-not $s2SmtpCode.Contains("UpdateMailSettings('smtp.cantoso.local', `$effSmtpFrom, `$effSmtpReply, 65001)")) {
        throw "Stage-2 script with SmtpServer must call UpdateMailSettings(..., 65001)"
    }

    # 3. ConvertFrom-SPFarmConfigToStage2Spec roundtrips new fields
    $fcRound = [pscustomobject]@{
        InstallMode                        = "1"
        SkipRegisterAsDistributedCacheHost = $true
        Stage2                             = [pscustomobject]@{
            RunAfterPsConfig              = $true
            ConfigureUlsLimits            = $true
            UlsDaysToKeep                 = 10
            UlsMaxDiskGB                  = 8
            UsageMaxDiskGB                = 6
            ConfigureDistributedCacheSize = $true
            DistributedCacheSizeMB        = 1024
            ConfigureSearchSchedule       = $true
            SearchIncIntervalMinutes      = 15
            SearchFullDayOfWeek           = "Saturday"
            SearchFullHour                = 3
            ConfigureAppDomain            = $true
            AppDomain                     = "apps.pgg.pl"
            AppPrefix                     = "spapp"
        }
    }
    $convS2 = ConvertFrom-SPFarmConfigToStage2Spec -FarmConfig $fcRound -InstallMode "1"
    Assert-Equal $convS2.SkipRegisterAsDistributedCacheHost $true "SkipRegisterAsDistributedCacheHost roundtrip"
    Assert-Equal $convS2.UlsDaysToKeep 10 "UlsDaysToKeep roundtrip"
    Assert-Equal $convS2.UlsMaxDiskGB 8 "UlsMaxDiskGB roundtrip"
    Assert-Equal $convS2.UsageMaxDiskGB 6 "UsageMaxDiskGB roundtrip"
    Assert-Equal $convS2.DistributedCacheSizeMB 1024 "DistributedCacheSizeMB roundtrip"
    Assert-Equal $convS2.SearchIncIntervalMinutes 15 "SearchIncIntervalMinutes roundtrip"
    Assert-Equal $convS2.SearchFullDayOfWeek "Saturday" "SearchFullDayOfWeek roundtrip"
    Assert-Equal $convS2.SearchFullHour 3 "SearchFullHour roundtrip"
    Assert-Equal $convS2.AppDomain "apps.pgg.pl" "AppDomain roundtrip"
    Assert-Equal $convS2.AppPrefix "spapp" "AppPrefix roundtrip"

    # 4. Wiring checks across Show-SPConfigWizard, Steps.SharePoint, and Invoke-SPPostConfigVerifyAndSite
    $wizSrc2   = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    $stepsSrc2 = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\steps\Steps.SharePoint.ps1"), [System.Text.Encoding]::UTF8)
    $postSrc2  = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($wTok in @('$chkSkipDistCache', '$btnAdvFarmOpts', '$ShowExtraFarmOptionsDialog', 'Join existing farm: default to minimum services', '$script:WizardExtraOpts.ConfigureAppDomain      = $false', '$script:WizardExtraOpts.ConfigureUlsLimits      = $false', '$canSearchSchedNow = ($hiveShort -ne "14") -and $chkSvcSearch.Checked', '$canAppDomNow = ($hiveShort -ne "14") -and $chkSvcAppMgmt.Enabled -and $chkSvcAppMgmt.Checked')) {
        if (-not $wizSrc2.Contains($wTok)) { throw "Show-SPConfigWizard.ps1 missing expected token: $wTok" }
    }
    if (-not $stepsSrc2.Contains('SkipRegisterAsDistributedCacheHost') -or -not $stepsSrc2.Contains('Skipping Distributed Cache provisioning/repair')) {
        throw "Steps.SharePoint.ps1 must pass -skipregisterasdistributedcachehost and skip Repair-SPDistributedCache when enabled"
    }
    if (-not $postSrc2.Contains('SkipRegisterAsDistributedCacheHost') -or -not $postSrc2.Contains('Skipping Distributed Cache provisioning/repair')) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must skip Repair-SPDistributedCache when SkipRegisterAsDistributedCacheHost is enabled"
    }

    # 5. Repair-SPDistributedCache.ps1 configures Delayed Start + failure recovery and MaxConnectionsToServer
    $dcRepairSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\extra\Repair-SPDistributedCache.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($dcTok in @(
        "sc.exe config AppFabricCachingService start= delayed-auto",
        "sc.exe failure AppFabricCachingService reset= 86400 actions= restart/60000/restart/60000/restart/60000",
        "sc.exe failureflag AppFabricCachingService 1",
        "MaxConnectionsToServer"
    )) {
        if (-not $dcRepairSrc.Contains($dcTok)) { throw "Repair-SPDistributedCache.ps1 missing expected hardening token: $dcTok" }
    }
    return $true
}

Assert-Test "Elevated SharePoint Edge Shortcuts (Resolve-SPElevatedBrowserTarget, RunAsAdmin SLDF flag & PostConfig Launch)" {
    $edgeFake = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
    $tCa = Resolve-SPElevatedBrowserTarget -Url "http://wfe2013:8080/" -EdgeExecutablePath $edgeFake
    Assert-Equal $tCa.Browser "Edge" "Edge browser mode"
    Assert-Equal $tCa.TargetPath $edgeFake "Edge target path"
    Assert-Equal $tCa.RunAsAdmin $true "Edge RunAsAdmin flag"
    foreach ($argTok in @('--user-data-dir="', 'SharePoint-CA-Edge"', '--do-not-de-elevate', '--no-first-run', '--no-default-browser-check', '"http://wfe2013:8080/"')) {
        if (-not $tCa.Arguments.Contains($argTok)) { throw "Elevated Edge arguments missing '$argTok': $($tCa.Arguments)" }
    }
    if ($tCa.Arguments.Contains('--app=')) {
        throw "Elevated Edge shortcut must open standard tabbed window without --app= mode"
    }

    $shellSrc = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\modules\SPInstaller.Shell.ps1"), [System.Text.Encoding]::UTF8)
    $postSrc3 = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($sTok in @('[switch]$RunAsAdmin', '$lnkBytes[0x15] = $lnkBytes[0x15] -bor 0x20', '$caTarget = Resolve-SPElevatedBrowserTarget -Url $caClean', '$siteTarget = Resolve-SPElevatedBrowserTarget -Url $siteClean', '$needsElevUpgrade')) {
        if (-not $shellSrc.Contains($sTok)) { throw "SPInstaller.Shell.ps1 missing elevated shortcut token: $sTok" }
    }
    if (-not $postSrc3.Contains('Resolve-SPElevatedBrowserTarget -Url $u') -or -not $postSrc3.Contains('--do-not-de-elevate')) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must use Resolve-SPElevatedBrowserTarget when launching browser and creating fallback shortcuts"
    }
    if (-not $postSrc3.Contains('stuck in Provisioning with no active OWSTIMER job')) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must recover orphaned Provisioning service instances with no active timer job"
    }
    if (-not $postSrc3.Contains('Provisioned stopped Usage and Health Data Collection Proxy')) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must auto-provision stopped SPUsageApplicationProxy"
    }
    $wizModSrc3 = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\modules\SPInstaller.ConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    if (-not $wizModSrc3.Contains('Search Host Controller Service stuck in Provisioning with no active timer job')) {
        throw "SPInstaller.ConfigWizard.ps1 must recover Search Host Controller Service if stuck in Provisioning after SPUpdatedConcurrencyException"
    }
    if (-not $wizModSrc3.Contains('Provisioned Usage and Health Data Collection Proxy (Status: Online).')) {
        throw "SPInstaller.ConfigWizard.ps1 must auto-provision SPUsageApplicationProxy after New-SPUsageApplication"
    }
    return $true
}

Assert-Test "Central Administration Extensions (.wsp) sources, 50-language .resx i18n, CA MUI, Stage-2 integration & Wizard wiring" {
    $solBase = Join-Path $repoRoot "scripts\solutions\SPAdminExtensions"
    foreach ($relF in @(
        "Build-SPAdminExtensionsWsp.ps1",
        "Deploy-SPAdminExtensionsWsp.ps1",
        "i18n\SPAdminExtensions.i18n.json",
        "src\AssemblyInfo.cs",
        "src\SPAdminExtensionsHelper.cs",
        "src\CreateSiteWithDbPage.cs",
        "src\RenameSiteAndDbPage.cs",
        "src\CreateFoundationServiceAppPage.cs",
        "src\KerberosDiagnosticsPage.cs",
        "pkg\manifest.xml",
        "pkg\Feature\Feature.xml",
        "pkg\Feature\Elements.xml",
        "pkg\Template\ADMIN\SPAdminExtensions\CreateSiteWithDb.aspx",
        "pkg\Template\ADMIN\SPAdminExtensions\RenameSiteAndDb.aspx",
        "pkg\Template\ADMIN\SPAdminExtensions\CreateFoundationServiceApp.aspx",
        "pkg\Template\ADMIN\SPAdminExtensions\KerberosDiagnostics.aspx"
    )) {
        $fp = Join-Path $solBase $relF
        if (-not (Test-Path -LiteralPath $fp -PathType Leaf)) {
            throw "Missing SPAdminExtensions source file: $relF"
        }
    }

    # Verify all WSP XML manifests parse cleanly and use $Resources:SPAdminExtensions tokens
    foreach ($xmlRel in @("pkg\manifest.xml", "pkg\Feature\Feature.xml", "pkg\Feature\Elements.xml")) {
        $xDoc = [xml]([System.IO.File]::ReadAllText((Join-Path $solBase $xmlRel), [System.Text.Encoding]::UTF8))
        if (-not $xDoc -or -not $xDoc.DocumentElement) { throw "Failed parsing XML: $xmlRel" }
    }
    $manTxt  = [System.IO.File]::ReadAllText((Join-Path $solBase "pkg\manifest.xml"), [System.Text.Encoding]::UTF8)
    $featTxt = [System.IO.File]::ReadAllText((Join-Path $solBase "pkg\Feature\Feature.xml"), [System.Text.Encoding]::UTF8)
    $elemTxt = [System.IO.File]::ReadAllText((Join-Path $solBase "pkg\Feature\Elements.xml"), [System.Text.Encoding]::UTF8)
    if (-not $manTxt.Contains('__RESOURCE_ROOTFILES__')) { throw "manifest.xml missing __RESOURCE_ROOTFILES__ placeholder" }
    if (-not $featTxt.Contains('$Resources:SPAdminExtensions,FeatureTitle;')) { throw "Feature.xml must use native SharePoint resource token for Title" }
    foreach ($eTok in @('CreateSiteWithDb.aspx', 'RenameSiteAndDb.aspx', 'SPAdminExt_RenameSiteAndDb', 'CreateFoundationServiceApp.aspx', 'KerberosDiagnostics.aspx', 'SPAdminExt_KerberosDiagnostics_Sec', 'Ribbon.SvcApp.Create.NewFoundation', 'SPAdminExtRibbonComponent', '$Resources:SPAdminExtensions,RibbonNewFoundationLabel;')) {
        if (-not $elemTxt.Contains($eTok)) { throw "Elements.xml missing expected token: $eTok" }
    }
    if (-not $manTxt.Contains('RenameSiteAndDb.aspx')) { throw "manifest.xml missing RenameSiteAndDb.aspx" }

    # Verify RenameSiteAndDbPage.cs includes SP2013 SiteCounts CU dismount guard, 1/1 safe mount limits, and pool release
    $renCsSrc = [System.IO.File]::ReadAllText((Join-Path $solBase "src\RenameSiteAndDbPage.cs"), [System.Text.Encoding]::UTF8)
    foreach ($rt in @('elevSite.Rename(new Uri(targetUrl))', 'MountContentDatabasePreservingLimits', 'SiteCounts', 'SqlConnection.ClearAllPools()', 'SP-HTTPS-Redirect', 'KerberosDiagnostics.aspx')) {
        if (-not $renCsSrc.Contains($rt)) { throw "RenameSiteAndDbPage.cs missing expected token: $rt" }
    }

    # Verify SPAdminExtensions.i18n.json encoding (UTF-8 no BOM, LF), 50-locale parity, key/placeholder parity & full code coverage
    $i18nFile = Join-Path $solBase "i18n\SPAdminExtensions.i18n.json"
    $rawI18nBytes = [System.IO.File]::ReadAllBytes($i18nFile)
    if ($rawI18nBytes.Length -ge 3 -and $rawI18nBytes[0] -eq 0xEF -and $rawI18nBytes[1] -eq 0xBB -and $rawI18nBytes[2] -eq 0xBF) {
        throw "SPAdminExtensions.i18n.json must be UTF-8 without BOM"
    }
    $rawI18nTxt = [System.Text.Encoding]::UTF8.GetString($rawI18nBytes)
    if ($rawI18nTxt.Contains("`r`n")) { throw "SPAdminExtensions.i18n.json must use LF line endings" }
    $i18nObj = $rawI18nTxt | ConvertFrom-Json
    $expectedLangCodes = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot "config\languages") -Filter "*.json" -File | Sort-Object BaseName | Select-Object -ExpandProperty BaseName)
    $actualLangCodes   = @($i18nObj.PSObject.Properties | Sort-Object Name | Select-Object -ExpandProperty Name)
    Assert-Equal $actualLangCodes.Count $expectedLangCodes.Count "SPAdminExtensions.i18n.json locale count matches config/languages"
    $missingLocs = @($expectedLangCodes | Where-Object { $actualLangCodes -notcontains $_ })
    if ($missingLocs.Count -gt 0) { throw "SPAdminExtensions.i18n.json missing locales: $($missingLocs -join ', ')" }

    $enProps = @($i18nObj.'en-US'.PSObject.Properties)
    $enKeySet = @{}
    $enPlaceholders = @{}
    foreach ($ep in $enProps) {
        $enKeySet[$ep.Name] = $true
        $enPlaceholders[$ep.Name] = (@([regex]::Matches([string]$ep.Value, '\{\d+\}') | ForEach-Object { $_.Value } | Sort-Object) -join ',')
    }
    foreach ($locC in $expectedLangCodes) {
        $locObj = $i18nObj.PSObject.Properties[$locC].Value
        $locProps = @($locObj.PSObject.Properties)
        if ($locProps.Count -ne $enProps.Count) {
            throw "SPAdminExtensions.i18n.json locale '$locC' key count ($($locProps.Count)) != en-US ($($enProps.Count))"
        }
        foreach ($lp in $locProps) {
            if (-not $enKeySet.ContainsKey($lp.Name)) { throw "SPAdminExtensions.i18n.json locale '$locC' has extra key '$($lp.Name)'" }
            if ([string]::IsNullOrWhiteSpace([string]$lp.Value)) { throw "SPAdminExtensions.i18n.json locale '$locC' has empty value for '$($lp.Name)'" }
            $phStr = (@([regex]::Matches([string]$lp.Value, '\{\d+\}') | ForEach-Object { $_.Value } | Sort-Object) -join ',')
            if ($phStr -ne $enPlaceholders[$lp.Name]) {
                throw "SPAdminExtensions.i18n.json placeholder mismatch at $locC.$($lp.Name): '$phStr' != '$($enPlaceholders[$lp.Name])'"
            }
        }
    }
    # Verify every key referenced in C#/ASPX/XML exists in en-US
    $srcScanFiles = @(Get-ChildItem -LiteralPath $solBase -Recurse -File | Where-Object { $_.Extension -in @('.cs', '.aspx', '.xml') })
    foreach ($sf in $srcScanFiles) {
        $sTxt = [System.IO.File]::ReadAllText($sf.FullName, [System.Text.Encoding]::UTF8)
        foreach ($m in [regex]::Matches($sTxt, '\$Resources:SPAdminExtensions,([A-Za-z0-9_]+);')) {
            if (-not $enKeySet.ContainsKey($m.Groups[1].Value)) { throw "Missing i18n key '$($m.Groups[1].Value)' referenced in $($sf.Name)" }
        }
        foreach ($m in [regex]::Matches($sTxt, '(?:\bR|\bRes|\bResRaw|\bResFormat)\s*\(\s*"([A-Za-z0-9_]+)"')) {
            if (-not $enKeySet.ContainsKey($m.Groups[1].Value)) { throw "Missing i18n key '$($m.Groups[1].Value)' referenced in $($sf.Name)" }
        }
    }

    # Verify SPAdminExtensionsHelper runs PowerShell out-of-process (never in-process System.Management.Automation under SP2013 legacyCasModel="true")
    $helperCsSrc = [System.IO.File]::ReadAllText((Join-Path $solBase "src\SPAdminExtensionsHelper.cs"), [System.Text.Encoding]::UTF8)
    if ($helperCsSrc.Contains('System.Management.Automation') -or (-not $helperCsSrc.Contains('-EncodedCommand'))) {
        throw "SPAdminExtensionsHelper.cs must run PowerShell out-of-process via powershell.exe -EncodedCommand (avoids legacyCasModel homogenous AppDomain crash)"
    }

    # Verify Central Administration MUI activation & .resx generation/verification
    $buildWspSrc  = [System.IO.File]::ReadAllText((Join-Path $solBase "Build-SPAdminExtensionsWsp.ps1"), [System.Text.Encoding]::UTF8)
    $deployWspSrc = [System.IO.File]::ReadAllText((Join-Path $solBase "Deploy-SPAdminExtensionsWsp.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($bt in @('SPAdminExtensions.i18n.json', 'SPAdminExtensions.resx', 'sr-Latn-RS', '__RESOURCE_ROOTFILES__', '.Set DestinationDir=Resources')) {
        if (-not $buildWspSrc.Contains($bt)) { throw "Build-SPAdminExtensionsWsp.ps1 missing .resx token: $bt" }
    }
    foreach ($dt in @('IsMultilingual', 'AddSupportedUICulture', 'SPAdminExtensions*.resx')) {
        if (-not $deployWspSrc.Contains($dt)) { throw "Deploy-SPAdminExtensionsWsp.ps1 missing CA MUI / .resx check token: $dt" }
    }

    # Stage-2 emits WSP deployment and CA MUI by default on Hive 15+ and omits when disabled or on Hive 14
    $wspSpecOn = @{
        DbPrefix = "SP14_"; FarmAccount = "CANTOSO\sp14-farm"; AccountPassword = "Pass123!"; FarmPassphrase = "Pass123!"
        InstallAdminExtensionsWsp = $true; CreateWebApp = $false
    }
    $wspCodeOn = Build-SPFarmConfigScript -Spec $wspSpecOn -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    $wt = $null; $we = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($wspCodeOn, [ref]$wt, [ref]$we)
    if ($we -and $we.Count -gt 0) { throw "Stage-2 script with WSP has syntax errors: $(($we | ForEach-Object { $_.Message }) -join '; ')" }
    if (-not $wspCodeOn.Contains('Deploy-SPAdminExtensionsWsp.ps1')) {
        throw "Stage-2 script must deploy SPAdminExtensions.wsp when InstallAdminExtensionsWsp=True on Hive 15+"
    }
    if (-not $wspCodeOn.Contains('AddSupportedUICulture')) {
        throw "Stage-2 script must enable Central Administration MUI on Hive 15+"
    }

    $wspSpecOff = $wspSpecOn.Clone(); $wspSpecOff['InstallAdminExtensionsWsp'] = $false
    $wspCodeOff = Build-SPFarmConfigScript -Spec $wspSpecOff -EditionCode "SPF2013" -HiveShort "15" -UseEnvironmentSecrets
    if ($wspCodeOff.Contains('Deploy-SPAdminExtensionsWsp.ps1')) {
        throw "Stage-2 script must omit SPAdminExtensions.wsp when InstallAdminExtensionsWsp=False"
    }
    if (-not $wspCodeOff.Contains('AddSupportedUICulture')) {
        throw "Stage-2 script should still enable Central Administration MUI even when SPAdminExtensions.wsp is disabled"
    }
    $wspCode14 = Build-SPFarmConfigScript -Spec $wspSpecOn -EditionCode "SPF2010" -HiveShort "14" -UseEnvironmentSecrets
    if ($wspCode14.Contains('Deploy-SPAdminExtensionsWsp.ps1') -or $wspCode14.Contains('AddSupportedUICulture')) {
        throw "Stage-2 script must omit SPAdminExtensions.wsp and Hive 15+ CA MUI on SharePoint 2010 (Hive 14)"
    }

    # Wizard, PostConfig & Steps wiring checks (including preserving existing sql-server alias on wizard startup)
    $wizSrcW   = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Show-SPConfigWizard.ps1"), [System.Text.Encoding]::UTF8)
    $stepsSrcW = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\steps\Steps.SharePoint.ps1"), [System.Text.Encoding]::UTF8)
    $postSrcW  = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
    foreach ($wtok in @('InstallAdminExtensionsWsp', '$chkDlgAdminWsp', '$btnToolDeployWsp', 'SPWIZ_PROJECT_ROOT', 'never overwrite or add stray aliases on an existing live farm', '$chosenAlias = if ($newlyAdded.Count -gt 0)')) {
        if (-not $wizSrcW.Contains($wtok)) { throw "Show-SPConfigWizard.ps1 missing WSP/alias token: $wtok" }
    }
    if (-not $stepsSrcW.Contains('SPWIZ_PROJECT_ROOT')) {
        throw "Steps.SharePoint.ps1 must pass SPWIZ_PROJECT_ROOT into Stage-2 child environment"
    }
    if (-not $postSrcW.Contains('Enabled Central Administration MUI')) {
        throw "Invoke-SPPostConfigVerifyAndSite.ps1 must enable Central Administration MUI for installed Language Packs"
    }
    return $true
}

Assert-Test "Automatic IIS HTTP->HTTPS Redirect site (SP-HTTPS-Redirect) files, idempotency, ASP.NET parser safety & PostConfig wiring" {
    $tmpRedir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp_https_redir_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    try {
        # 1. Generate redirect files in temp folder and validate XML + Global.asax
        $r1 = Initialize-SPHttpsRedirectFiles -PhysicalPath $tmpRedir -NoticeSeconds 2 -PlaceholderHost "example.cantoso.local"
        Assert-Equal $r1.WebConfigUpdated $true "Initial web.config creation must report WebConfigUpdated=True"
        Assert-Equal $r1.NoticeSeconds 2 "Initial NoticeSeconds"
        foreach ($fp in @($r1.WebConfigPath, $r1.GlobalAsaxPath, $r1.ReadmePath)) {
            if (-not (Test-Path -LiteralPath $fp -PathType Leaf)) { throw "Missing generated redirect file: $fp" }
        }
        $wcXml = [xml]([System.IO.File]::ReadAllText($r1.WebConfigPath, [System.Text.Encoding]::UTF8))
        $secNode = $wcXml.SelectSingleNode("/configuration/appSettings/add[@key='ShowRedirectNoticeSeconds']")
        if (-not $secNode -or $secNode.value -ne "2") { throw "web.config missing ShowRedirectNoticeSeconds=2" }
        $modNode = $wcXml.SelectSingleNode("/configuration/system.webServer/modules")
        if (-not $modNode -or $modNode.runAllManagedModulesForAllRequests -ne "true") {
            throw "web.config missing runAllManagedModulesForAllRequests='true'"
        }

        # Regression guard: ASP.NET Global.asax parser terminates <script runat="server"> on the first literal </script>
        $gaTxt = [System.IO.File]::ReadAllText($r1.GlobalAsaxPath, [System.Text.Encoding]::UTF8)
        $closeScriptMatches = [regex]::Matches($gaTxt, '(?i)</script>')
        Assert-Equal $closeScriptMatches.Count 1 "Global.asax must contain exactly 1 literal </script> tag (closing <script runat=server>)"
        foreach ($gaTok in @('WebConfigurationManager.AppSettings["ShowRedirectNoticeSeconds"]', 'hostLow.StartsWith("example.")', 'IsApiOrAssetRequest', 'window.location.replace', 'app.CompleteRequest()')) {
            if (-not $gaTxt.Contains($gaTok)) { throw "Global.asax missing expected token: $gaTok" }
        }
        $rmTxt = [System.IO.File]::ReadAllText($r1.ReadmePath, [System.Text.Encoding]::UTF8)
        if (-not $rmTxt.Contains("example.cantoso.local")) { throw "README-IIS-Bindings.txt must show resolved placeholder host" }

        # 2. Idempotency: admin changing ShowRedirectNoticeSeconds to 0 must be preserved on re-run
        $wcZero = ([System.IO.File]::ReadAllText($r1.WebConfigPath, [System.Text.Encoding]::UTF8)) -replace 'value="2"', 'value="0"'
        [System.IO.File]::WriteAllText($r1.WebConfigPath, $wcZero, (New-Object System.Text.UTF8Encoding($false)))
        $r2 = Initialize-SPHttpsRedirectFiles -PhysicalPath $tmpRedir -NoticeSeconds 2 -PlaceholderHost "example.cantoso.local"
        Assert-Equal $r2.WebConfigUpdated $false "Managed web.config with custom ShowRedirectNoticeSeconds must be preserved"
        Assert-Equal $r2.NoticeSeconds 0 "Preserved ShowRedirectNoticeSeconds must read back as 0"

        # 3. Legacy manual <httpRedirect> web.config must be backed up and upgraded to managed handler
        [System.IO.File]::WriteAllText($r1.WebConfigPath, '<?xml version="1.0"?><configuration><system.webServer><httpRedirect enabled="true" destination="https://hr.cantoso.local" /></system.webServer></configuration>', (New-Object System.Text.UTF8Encoding($false)))
        $r3 = Initialize-SPHttpsRedirectFiles -PhysicalPath $tmpRedir -NoticeSeconds 2 -PlaceholderHost "example.cantoso.local"
        Assert-Equal $r3.WebConfigUpdated $true "Legacy static <httpRedirect> web.config must be upgraded"
        if (-not (Test-Path -LiteralPath (Join-Path $tmpRedir "web.config.pre-installer.bak") -PathType Leaf)) {
            throw "Legacy web.config must be backed up to web.config.pre-installer.bak"
        }

        # 4. Wiring checks in SPInstaller.Shell.ps1 and Invoke-SPPostConfigVerifyAndSite.ps1
        $shellSrcR = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\modules\SPInstaller.Shell.ps1"), [System.Text.Encoding]::UTF8)
        $postSrcR  = [System.IO.File]::ReadAllText((Join-Path $repoRoot "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"), [System.Text.Encoding]::UTF8)
        foreach ($st in @('function Ensure-SPHttpsRedirectSite', 'anonymousAuthentication', 'windowsAuthentication', 'example.$effDomain', 'Remove-WebBinding')) {
            if (-not $shellSrcR.Contains($st)) { throw "SPInstaller.Shell.ps1 missing SP-HTTPS-Redirect token: $st" }
        }
        foreach ($pt in @('^SP-HTTPS-Redirect$', 'Ensure-SPHttpsRedirectSite -HttpsHostNames $filteredHttpsHosts', 'if ($domIntLow -ne $hostLower) { $hostsForIntranet += $domIntLow }')) {
            if (-not $postSrcR.Contains($pt)) { throw "Invoke-SPPostConfigVerifyAndSite.ps1 missing SP-HTTPS-Redirect / ZoneMap token: $pt" }
        }
    } finally {
        Remove-Item -LiteralPath $tmpRedir -Recurse -Force -ErrorAction SilentlyContinue
    }
    return $true
}

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "SPInstaller Tests Summary: Passed=$($script:Passed), Failed=$($script:Failed)" -ForegroundColor $(if ($script:Failed -eq 0) { "Green" } else { "Red" })
Write-Host "==============================================" -ForegroundColor Cyan
if ($script:Failed -gt 0) {
    foreach ($fMsg in $script:Failures) {
        Write-Host "  $fMsg" -ForegroundColor Red
    }
    exit 1
}
exit 0
