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
        $null = Save-SPInstallerSettings -StateDir $tmpState -Updates @{ InstallMode = "3"; SpEdition = "SPS2019"; UiLanguage = "pl-PL" }
        $loaded = Get-SPInstallerSettings -StateDir $tmpState -ForceReload
        Assert-Equal $loaded.InstallMode "3" "InstallMode"
        Assert-Equal $loaded.SpEdition "SPS2019" "SpEdition"
        Assert-Equal $loaded.UiLanguage "pl-PL" "UiLanguage"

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
        Server = "sql-complete"; Database = "SharePoint_Config"; User = "CANTOSO\sp-farm"; Password = "P"; Passphrase = "P"
        HostCentralAdmin = $false
    } -UseMinRole $false
    $cfgDbStep = $connSteps | Where-Object { $_.Name -eq "configdb" } | Select-Object -First 1
    if (-not $cfgDbStep -or $cfgDbStep.Args -notlike "*-cmd configdb -connect*" -or $cfgDbStep.Args -notlike "*-passphrase*") {
        throw "Connect configdb step malformed: $($cfgDbStep.Args)"
    }
    if ($cfgDbStep.Args -match '(?i)\s-(user|password)\b') {
        throw "psconfig -cmd configdb -connect MUST NOT include -user or -password: $($cfgDbStep.Args)"
    }

    # 7. Verify Show-SPAccountsKerberosGUI.ps1 parses cleanly and includes ADSI LDAP fallback for non-RSAT member servers
    $accGuiPath = Join-Path $repoRoot "scripts/Show-SPAccountsKerberosGUI.ps1"
    $tkAcc = $null; $erAcc = $null
    $accAst = [System.Management.Automation.Language.Parser]::ParseFile($accGuiPath, [ref]$tkAcc, [ref]$erAcc)
    if ($erAcc -and $erAcc.Count -gt 0) {
        throw "Show-SPAccountsKerberosGUI.ps1 AST parse error: $($erAcc[0].Message)"
    }
    $accText = Get-Content -LiteralPath $accGuiPath -Raw
    foreach ($reqTok in @('LDAP://RootDSE', 'DirectoryEntry]::Exists', 'SetPassword', 'msDS-SupportedEncryptionTypes')) {
        if ($accText -notlike "*$reqTok*") {
            throw "Show-SPAccountsKerberosGUI.ps1 missing ADSI provisioning token '$reqTok'"
        }
    }
    return $true
}

Assert-Test "Two-factor license compliance gate blocks restricted variants until both config/license-override.ini and unlock password are verified" {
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

        # 4. Entering exact valid password 'password!' while config/license-override.ini is still commented MUST BE REJECTED
        $validPwd = 'password!'
        Assert-Equal $validPwd.Length 9 "Single-quoted password must preserve exact characters"
        $rCommented = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -InputPassword $validPwd -AcceptedResponsibility $true -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rCommented.Success $false "Valid password must fail when config line is commented"
        Assert-Equal $rCommented.ErrorCode "CONFIG_COMMENTED" "ErrorCode when config line is commented"

        # 5. Uncommenting config/license-override.ini alone (or with wrong password / unchecked declaration) MUST STILL BE REJECTED
        $iniFile = Join-Path $tmpCfgDir "license-override.ini"
        $iniUnlocked = (Get-Content -LiteralPath $iniFile -Raw) -replace '#\s*ALLOW_UNSUPPORTED_LICENSE_VARIANTS\s*=\s*I_ACCEPT_FULL_LICENSE_RESPONSIBILITY', 'ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY'
        [System.IO.File]::WriteAllText($iniFile, $iniUnlocked, (New-Object System.Text.UTF8Encoding($false)))
        Assert-Equal (Test-SPLicenseOverrideConfigEnabled -RootPath $tmpRoot) $true "Uncommented config file detected"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $false "Uncommenting config alone must not authorize without password"

        $rBadPwd = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -InputPassword 'password' -AcceptedResponsibility $true -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rBadPwd.Success $false "Wrong password rejected"
        Assert-Equal $rBadPwd.ErrorCode "INVALID_PASSWORD" "ErrorCode on wrong password"

        $rNoDecl = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -InputPassword $validPwd -AcceptedResponsibility $false -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rNoDecl.Success $false "Unchecked responsibility declaration rejected"
        Assert-Equal $rNoDecl.ErrorCode "DECLARATION_REQUIRED" "ErrorCode on unchecked declaration"

        # 6. Both uncommented config + valid password + responsibility declaration -> AUTHORIZED + audit log written without password leak
        $rOk = Grant-SPLicenseOverrideAuthorization -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -InputPassword $validPwd -AcceptedResponsibility $true -UserAccount "LAB\Admin" -StateDir $tmpState -RootPath $tmpRoot -LogFilePath $tmpLog
        Assert-Equal $rOk.Success $true "Valid config + password + declaration unlocks variant"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $true "Authorized after unlock"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WS2025" -EditionCode "SPS2019" -ModeInput "1" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $false "Other restricted scopes remain locked"

        $logContent = Get-Content -LiteralPath $tmpLog -Raw
        if ($logContent -notlike "*[LICENSE-OVERRIDE]*" -or $logContent.Contains($validPwd)) {
            throw "Audit log missing [LICENSE-OVERRIDE] or leaked password"
        }

        # 7. Re-commenting config/license-override.ini immediately revokes authorization even when token exists in settings.json
        Copy-Item -LiteralPath (Join-Path $repoRoot "config\license-override.ini") -Destination $iniFile -Force
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $false "Re-commenting config immediately revokes authorization"

        # 8. Network share fallback: when local C:\ProgramData\sp-install copy is still commented out, editing NetworkSourcePath\config\license-override.ini is detected automatically
        $tmpShareRoot = Join-Path $tmpRoot "mock_net_share"
        $tmpShareCfgDir = Join-Path $tmpShareRoot "config"
        New-Item -ItemType Directory -Path $tmpShareCfgDir -Force | Out-Null
        $shareIni = Join-Path $tmpShareCfgDir "license-override.ini"
        [System.IO.File]::WriteAllText($shareIni, $iniUnlocked, (New-Object System.Text.UTF8Encoding($false)))
        $null = Save-SPInstallerSettings -StateDir $tmpState -Updates @{ NetworkSourcePath = $tmpShareRoot }
        $resolvedPaths = @(Resolve-SPLicenseOverrideConfigPaths -RootPath $tmpRoot -StateDir $tmpState)
        Assert-Equal ($resolvedPaths -contains $shareIni) $true "Resolve-SPLicenseOverrideConfigPaths includes NetworkSourcePath config\license-override.ini even when -RootPath is passed"
        Assert-Equal (Get-SPLicenseOverrideEnabledConfigPath -RootPath $tmpRoot -StateDir $tmpState) $shareIni "Get-SPLicenseOverrideEnabledConfigPath resolves active network share config"
        Assert-Equal (Test-SPLicenseOverrideAuthorized -OsCode "WIN11" -EditionCode "SPF2013" -ModeInput "2" -StateDir $tmpState -RootPath $tmpRoot).IsAuthorized $true "NetworkSourcePath uncommented config restores authorization"

        # 9. Verify GUI exposes visible Unlock Variant buttons on both TabMode and TabInstall
        $showGuiTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\Show-SPInstallerGUI.ps1") -Raw
        $tabModeTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\ui\Tab.Mode.ps1") -Raw
        $tabInstTxt = Get-Content -LiteralPath (Join-Path $repoRoot "scripts\ui\Tab.Install.ps1") -Raw
        foreach ($tok in @("BtnUnlockVariantSys", "BtnUnlockVariantMode", "BtnUnlockInstallVariant")) {
            if ($showGuiTxt -notlike "*$tok*") {
                throw "Show-SPInstallerGUI.ps1 missing controller registration for '$tok'"
            }
        }
        if ($tabModeTxt -notlike "*BtnUnlockVariantSys*" -or $tabModeTxt -notlike "*BtnUnlockVariantMode*") {
            throw "Tab.Mode.ps1 missing visible unlock buttons"
        }
        if ($tabInstTxt -notlike "*BtnUnlockInstallVariant*") {
            throw "Tab.Install.ps1 missing visible unlock button"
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
