<#
.SYNOPSIS
    Unified state store, settings persistence, accounts config, and edition defaults.

.NOTES
    Module:   SPInstaller.State.ps1
    Encoding: UTF-8 with BOM
#>

function Get-SPInstallerLocalWorkRoot {
    [CmdletBinding()]
    param(
        [string]$ProjectRoot = "",
        [string]$UserHint = ""
    )
    $null = $ProjectRoot
    $null = $UserHint
    if (-not [string]::IsNullOrWhiteSpace($env:SP_INSTALL_DIR)) {
        $envDir = (Remove-SPProviderPrefix -InputPath $env:SP_INSTALL_DIR).TrimEnd('\')
        if ($envDir -match '^[A-Za-z]:\\' -and $envDir -notmatch '(?i)\\Desktop(\\|$)') {
            return $envDir
        }
    }
    $progData = if (-not [string]::IsNullOrWhiteSpace($env:ProgramData)) {
        $env:ProgramData
    } elseif (-not [string]::IsNullOrWhiteSpace($env:ALLUSERSPROFILE)) {
        $env:ALLUSERSPROFILE
    } else {
        "C:\ProgramData"
    }
    return (Join-Path $progData "sp-install")
}

function Resolve-SPStateDirectory {
    [CmdletBinding()]
    param(
        [string]$ProjectRoot = "",
        [string]$UserHint = ""
    )
    $cleanProj = Remove-SPProviderPrefix -InputPath $ProjectRoot
    if ([string]::IsNullOrWhiteSpace($cleanProj) -or (Test-SPIsNetworkPath -PathToCheck $cleanProj) -or ($cleanProj -match '(?i)\\Desktop(\\|$)')) {
        $localRoot = Get-SPInstallerLocalWorkRoot -ProjectRoot $cleanProj -UserHint $UserHint
        return (Join-Path $localRoot "config\state")
    }
    $st = Join-Path $cleanProj "config\state"
    if (-not (Test-Path -LiteralPath $st -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath (Join-Path $cleanProj ".state") -ErrorAction SilentlyContinue)) {
        return (Join-Path $cleanProj ".state")
    }
    return $st
}

function Test-SPDirectoryWritable {
    [CmdletBinding()]
    param([string]$DirectoryPath)
    $cleanDir = Remove-SPProviderPrefix -InputPath $DirectoryPath
    if ([string]::IsNullOrWhiteSpace($cleanDir)) { return $false }
    try {
        $probeDir = $cleanDir
        if (-not (Test-Path -LiteralPath $probeDir -ErrorAction SilentlyContinue)) {
            $probeDir = Split-Path -Parent $probeDir
            if ([string]::IsNullOrWhiteSpace($probeDir) -or -not (Test-Path -LiteralPath $probeDir -ErrorAction SilentlyContinue)) {
                return $false
            }
        }
        $probeFile = Join-Path $probeDir (".sp_write_probe_" + [Guid]::NewGuid().ToString("N").Substring(0, 8) + ".tmp")
        [System.IO.File]::WriteAllText($probeFile, "1", [System.Text.Encoding]::ASCII)
        try { [System.IO.File]::Delete($probeFile) } catch { Remove-Item -LiteralPath $probeFile -Force -ErrorAction SilentlyContinue }
        return $true
    } catch {
        return $false
    }
}

function Get-SPFileContentQuickHash {
    [CmdletBinding()]
    param([string]$FilePath)
    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath -ErrorAction SilentlyContinue)) {
        return ""
    }
    $sha = $null
    $fs = $null
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $hashBytes = $sha.ComputeHash($fs)
        return ([System.BitConverter]::ToString($hashBytes)).Replace("-", "").ToLower()
    } catch {
        return ""
    } finally {
        if ($fs) { $fs.Dispose() }
        if ($sha) { $sha.Dispose() }
    }
}

function Get-SPInstallerVersionInfo {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$RootPath)
    $cleanRoot = (Remove-SPProviderPrefix -InputPath $RootPath).TrimEnd('\', '/')
    $ver = "2.5.0"
    $relDate = ""
    $verFile = Join-Path (Join-Path $cleanRoot "config") "version.json"
    if (Test-Path -LiteralPath $verFile -ErrorAction SilentlyContinue) {
        try {
            $rawVer = [System.IO.File]::ReadAllText($verFile, [System.Text.Encoding]::UTF8)
            $verObj = ConvertFrom-Json -InputObject $rawVer -ErrorAction SilentlyContinue
            if ($verObj -and $verObj.PSObject.Properties['version'] -and $verObj.version) {
                $ver = ([string]$verObj.version).Trim()
            }
            if ($verObj -and $verObj.PSObject.Properties['releaseDate'] -and $verObj.releaseDate) {
                $relDate = ([string]$verObj.releaseDate).Trim()
            }
        } catch { $null = $_ }
    }

    $fileHashes = @{}
    $sigParts = New-Object System.Collections.Generic.List[string]
    $sigParts.Add("version=$ver")

    $coreRelFiles = New-Object System.Collections.Generic.List[string]
    foreach ($rootScriptName in @("install-sp.ps1", "install-sp.cmd", "clean-local.ps1")) {
        $rootScriptPath = Join-Path $cleanRoot $rootScriptName
        if (Test-Path -LiteralPath $rootScriptPath -ErrorAction SilentlyContinue) {
            $coreRelFiles.Add($rootScriptName)
        }
    }
    foreach ($rootDoc in @(Get-ChildItem -LiteralPath $cleanRoot -Filter "*.md" -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $coreRelFiles.Add($rootDoc.Name)
    }

    $docDir = Join-Path $cleanRoot "doc"
    if (Test-Path -LiteralPath $docDir -ErrorAction SilentlyContinue) {
        $allDocFiles = @(Get-ChildItem -LiteralPath $docDir -File -Recurse -ErrorAction SilentlyContinue | Where-Object {
            $_.Extension -in @(".md", ".txt")
        } | Sort-Object FullName)
        foreach ($df in $allDocFiles) {
            $relDoc = $df.FullName.Substring($cleanRoot.Length).TrimStart('\', '/')
            $coreRelFiles.Add($relDoc)
        }
    }

    $cfgDir = Join-Path $cleanRoot "config"
    if (Test-Path -LiteralPath $cfgDir -ErrorAction SilentlyContinue) {
        $allCfgFiles = @(Get-ChildItem -LiteralPath $cfgDir -File -Recurse -ErrorAction SilentlyContinue | Where-Object {
            $_.Extension -in @(".json", ".xml", ".txt", ".md", ".rtf", ".ini", ".sql") -and
            $_.FullName.Substring($cleanRoot.Length).TrimStart('\', '/') -notmatch '(?i)^config[\\/]state([\\/]|$)'
        } | Sort-Object FullName)
        foreach ($cf in $allCfgFiles) {
            $relCfg = $cf.FullName.Substring($cleanRoot.Length).TrimStart('\', '/')
            $coreRelFiles.Add($relCfg)
        }
    }

    $scrDir = Join-Path $cleanRoot "scripts"
    if (Test-Path -LiteralPath $scrDir -ErrorAction SilentlyContinue) {
        $allScrFiles = @(Get-ChildItem -LiteralPath $scrDir -File -Recurse -ErrorAction SilentlyContinue | Where-Object {
            $_.Extension -in @(".ps1", ".psm1", ".psd1", ".cmd", ".bat", ".sql", ".json", ".xml", ".cs", ".aspx", ".ascx", ".resx", ".config", ".css", ".js", ".txt", ".md") -and
            $_.FullName.Substring($cleanRoot.Length).TrimStart('\', '/') -notmatch '(?i)(^|[\\/])__pycache__([\\/]|$)'
        } | Sort-Object FullName)
        foreach ($sf in $allScrFiles) {
            $relScr = $sf.FullName.Substring($cleanRoot.Length).TrimStart('\', '/')
            $coreRelFiles.Add($relScr)
        }
    }

    foreach ($rel in ($coreRelFiles | Sort-Object -Unique)) {
        $full = Join-Path $cleanRoot $rel
        $h = Get-SPFileContentQuickHash -FilePath $full
        if ($h) {
            $fileHashes[$rel] = $h
            # Exclude operator-editable config\license-override.ini from BuildSignature so local edits never trigger forced re-sync loops
            if ($rel -notmatch '(?i)^config[\\/]license-override\.ini$') {
                $sigParts.Add("$($rel.ToLower()):$h")
            }
        }
    }

    $combined = $sigParts -join "`n"
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($combined)
        $sigBytes = $sha.ComputeHash($bytes)
        $buildSig = ([System.BitConverter]::ToString($sigBytes)).Replace("-", "").ToLower().Substring(0, 16)
    } finally {
        $sha.Dispose()
    }

    return [PSCustomObject]@{
        RootPath       = $cleanRoot
        Version        = $ver
        ReleaseDate    = $relDate
        BuildSignature = $buildSig
        FileHashes     = $fileHashes
        FileCount      = $coreRelFiles.Count
    }
}

function Get-SPNetworkSourceInfo {
    [CmdletBinding()]
    param([string]$LocalWorkRoot = "")
    $workRoot = if (-not [string]::IsNullOrWhiteSpace($LocalWorkRoot)) {
        (Remove-SPProviderPrefix -InputPath $LocalWorkRoot).TrimEnd('\')
    } else {
        Get-SPInstallerLocalWorkRoot
    }
    $stateDir = Join-Path $workRoot "config\state"
    $netFile = Join-Path $stateDir "network_source.json"
    $netRoot = ""
    $lastVer = ""
    $lastSig = ""
    $lastSync = ""

    if (Test-Path -LiteralPath $netFile -ErrorAction SilentlyContinue) {
        try {
            $raw = [System.IO.File]::ReadAllText($netFile, [System.Text.Encoding]::UTF8)
            $obj = ConvertFrom-Json -InputObject $raw -ErrorAction SilentlyContinue
            if ($obj) {
                if ($obj.PSObject.Properties['NetworkRoot'] -and $obj.NetworkRoot) { $netRoot = ([string]$obj.NetworkRoot).Trim() }
                if ($obj.PSObject.Properties['Version'] -and $obj.Version) { $lastVer = ([string]$obj.Version).Trim() }
                if ($obj.PSObject.Properties['BuildSignature'] -and $obj.BuildSignature) { $lastSig = ([string]$obj.BuildSignature).Trim() }
                if ($obj.PSObject.Properties['LastSyncedUtc'] -and $obj.LastSyncedUtc) { $lastSync = ([string]$obj.LastSyncedUtc).Trim() }
            }
        } catch { $null = $_ }
    }

    if ([string]::IsNullOrWhiteSpace($netRoot)) {
        try {
            $settings = Get-SPInstallerSettings -StateDir $stateDir
            if ($settings -and $settings.PSObject.Properties['NetworkSourcePath'] -and $settings.NetworkSourcePath) {
                $netRoot = ([string]$settings.NetworkSourcePath).Trim()
            }
        } catch { $null = $_ }
    }

    if (-not [string]::IsNullOrWhiteSpace($netRoot)) {
        $netRoot = Resolve-SPCanonicalNetworkPath -PathToResolve $netRoot
    }

    return [PSCustomObject]@{
        NetworkRoot       = $netRoot
        NetworkSourcePath = $netRoot
        Version           = $lastVer
        BuildSignature    = $lastSig
        LastSyncedUtc     = $lastSync
    }
}

function Save-SPNetworkSourceInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$NetworkRoot,
        [string]$LocalWorkRoot = "",
        [string]$Version = "",
        [string]$BuildSignature = ""
    )
    $workRoot = if (-not [string]::IsNullOrWhiteSpace($LocalWorkRoot)) {
        (Remove-SPProviderPrefix -InputPath $LocalWorkRoot).TrimEnd('\')
    } else {
        Get-SPInstallerLocalWorkRoot
    }
    $canonNet = Resolve-SPCanonicalNetworkPath -PathToResolve $NetworkRoot
    if ([string]::IsNullOrWhiteSpace($canonNet)) { return }

    $stateDir = Join-Path $workRoot "config\state"
    try {
        if (-not (Test-Path -LiteralPath $stateDir -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $stateDir -Force -ErrorAction SilentlyContinue | Out-Null
        }
        $payload = [ordered]@{
            NetworkRoot    = $canonNet
            Version        = $Version
            BuildSignature = $BuildSignature
            LastSyncedUtc  = ([DateTime]::UtcNow.ToString("o"))
        }
        $netFile = Join-Path $stateDir "network_source.json"
        $json = ConvertTo-Json -InputObject $payload -Depth 3
        [System.IO.File]::WriteAllText($netFile, $json, [System.Text.Encoding]::UTF8)
        $null = Save-SPInstallerSettings -StateDir $stateDir -Updates @{ NetworkSourcePath = $canonNet }
    } catch { $null = $_ }
}

# ==============================================================================
# UNIFIED SETTINGS STORE (config/state/settings.json) WITH IN-MEMORY CACHE
# ==============================================================================
if ($null -eq $script:CachedSettingsByStateDir -or $script:CachedSettingsByStateDir -isnot [hashtable]) {
    $script:CachedSettingsByStateDir = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
}

function Get-SPInstallerSettings {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StateDir,
        [Parameter(Mandatory = $false)]
        [switch]$ForceReload
    )
    if (-not $ForceReload -and $script:CachedSettingsByStateDir.ContainsKey($StateDir)) {
        return $script:CachedSettingsByStateDir[$StateDir]
    }

    $settingsFile = Join-Path $StateDir "settings.json"
    $settings = [ordered]@{
        SpEdition           = "SPF2013"
        InstallMode         = ""
        SqlServer           = ""
        FarmUser            = ""
        FarmPassword        = ""
        FarmPassphrase      = ""
        UiLanguage          = ""
        BaseSpLanguage      = "en-US"
        SelectedSpLanguages = @()
        DownloadAllEditions = @()
        SxsPath             = ""
        OriginalUser        = ""
        NetworkSourcePath   = ""
        EulaAccepted        = $false
        EulaAcceptedBy      = ""
        EulaAcceptedAt      = ""
        EulaAcceptedUsers   = @{}
        CompatPatchConsentAccepted = $false
        CompatPatchConsentBy       = ""
        CompatPatchConsentAt       = ""
        CompatPatchConsentUsers    = @{}
        LicenseOverrideAccepted    = $false
        LicenseOverrideAcceptedBy  = ""
        LicenseOverrideAcceptedAt  = ""
        LicenseOverrideTokens      = @{}
        UseTrialKey         = $true
        ProductKey          = ""
        EditionTrialKeys    = @{}
        UseSqlProductKey        = $true
        SqlProductKey           = "22222-00000-00000-00000-00000"
        EditionSqlKeys          = @{}
        InstallLocation         = ""
        DataLocation            = ""
        EditionInstallLocations = @{}
        EditionDataLocations    = @{}
        WizardPreConfigValidated = $false
        WizardPreConfigMode      = ""
        WizardPreConfigAt        = ""
        WizardPreConfigSummary   = ""
    }

    $loadedFromJson = $false
    if (Test-Path -LiteralPath $settingsFile) {
        try {
            $raw = [System.IO.File]::ReadAllText($settingsFile, [System.Text.Encoding]::UTF8)
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $obj = ConvertFrom-Json -InputObject $raw -ErrorAction Stop
                if ($obj) {
                    foreach ($k in @("SpEdition", "InstallMode", "SqlServer", "FarmUser", "FarmPassword", "FarmPassphrase", "UiLanguage", "BaseSpLanguage", "SxsPath", "OriginalUser", "NetworkSourcePath", "EulaAcceptedBy", "EulaAcceptedAt", "CompatPatchConsentBy", "CompatPatchConsentAt", "LicenseOverrideAcceptedBy", "LicenseOverrideAcceptedAt", "ProductKey", "SqlProductKey", "InstallLocation", "DataLocation", "WizardPreConfigMode", "WizardPreConfigAt", "WizardPreConfigSummary")) {
                        if ($obj.PSObject.Properties[$k] -and $null -ne $obj.$k) {
                            $settings[$k] = [string]$obj.$k
                        }
                    }
                    # Decrypt DPAPI-protected farm secrets if present (backward compatible with legacy plaintext)
                    if ([string]::IsNullOrEmpty($settings.FarmPassword) -and $obj.PSObject.Properties['FarmPasswordProtected'] -and (-not [string]::IsNullOrWhiteSpace([string]$obj.FarmPasswordProtected))) {
                        if (Get-Command Unprotect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
                            $decPwd = Unprotect-SPAutoLogonSecret -ProtectedBase64 ([string]$obj.FarmPasswordProtected)
                            if (-not [string]::IsNullOrEmpty($decPwd)) { $settings.FarmPassword = $decPwd }
                        }
                    }
                    if ([string]::IsNullOrEmpty($settings.FarmPassphrase) -and $obj.PSObject.Properties['FarmPassphraseProtected'] -and (-not [string]::IsNullOrWhiteSpace([string]$obj.FarmPassphraseProtected))) {
                        if (Get-Command Unprotect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
                            $decPp = Unprotect-SPAutoLogonSecret -ProtectedBase64 ([string]$obj.FarmPassphraseProtected)
                            if (-not [string]::IsNullOrEmpty($decPp)) { $settings.FarmPassphrase = $decPp }
                        }
                    }
                    if ($obj.PSObject.Properties['EulaAccepted'] -and $null -ne $obj.EulaAccepted) {
                        $settings.EulaAccepted = [bool]$obj.EulaAccepted
                    }
                    if ($obj.PSObject.Properties['EulaAcceptedUsers'] -and $obj.EulaAcceptedUsers) {
                        $eulaUserMap = @{}
                        if ($obj.EulaAcceptedUsers -is [hashtable]) {
                            foreach ($uk in $obj.EulaAcceptedUsers.Keys) {
                                if ($uk -and $null -ne $obj.EulaAcceptedUsers[$uk]) {
                                    $eulaUserMap[([string]$uk).Trim().ToLower()] = [string]$obj.EulaAcceptedUsers[$uk]
                                }
                            }
                        } else {
                            foreach ($prop in $obj.EulaAcceptedUsers.PSObject.Properties) {
                                if ($prop.Name -and $null -ne $prop.Value) {
                                    $eulaUserMap[$prop.Name.Trim().ToLower()] = [string]$prop.Value
                                }
                            }
                        }
                        $settings.EulaAcceptedUsers = $eulaUserMap
                    }
                    if ($settings.EulaAccepted -and -not [string]::IsNullOrWhiteSpace($settings.EulaAcceptedBy)) {
                        $acceptedByKey = $settings.EulaAcceptedBy.Trim().ToLower()
                        if (-not $settings.EulaAcceptedUsers.ContainsKey($acceptedByKey)) {
                            $settings.EulaAcceptedUsers[$acceptedByKey] = if ($settings.EulaAcceptedAt) { $settings.EulaAcceptedAt } else { "accepted" }
                        }
                    }
                    if ($obj.PSObject.Properties['CompatPatchConsentAccepted'] -and $null -ne $obj.CompatPatchConsentAccepted) {
                        $settings.CompatPatchConsentAccepted = [bool]$obj.CompatPatchConsentAccepted
                    }
                    if ($obj.PSObject.Properties['CompatPatchConsentUsers'] -and $obj.CompatPatchConsentUsers) {
                        $compatUserMap = @{}
                        if ($obj.CompatPatchConsentUsers -is [hashtable]) {
                            foreach ($ck in $obj.CompatPatchConsentUsers.Keys) {
                                if ($ck -and $null -ne $obj.CompatPatchConsentUsers[$ck]) {
                                    $compatUserMap[([string]$ck).Trim().ToLower()] = [string]$obj.CompatPatchConsentUsers[$ck]
                                }
                            }
                        } else {
                            foreach ($cprop in $obj.CompatPatchConsentUsers.PSObject.Properties) {
                                if ($cprop.Name -and $null -ne $cprop.Value) {
                                    $compatUserMap[$cprop.Name.Trim().ToLower()] = [string]$cprop.Value
                                }
                            }
                        }
                        $settings.CompatPatchConsentUsers = $compatUserMap
                    }
                    if ($settings.CompatPatchConsentAccepted -and -not [string]::IsNullOrWhiteSpace($settings.CompatPatchConsentBy)) {
                        $compatByKey = $settings.CompatPatchConsentBy.Trim().ToLower()
                        if (-not $settings.CompatPatchConsentUsers.ContainsKey($compatByKey)) {
                            $settings.CompatPatchConsentUsers[$compatByKey] = if ($settings.CompatPatchConsentAt) { $settings.CompatPatchConsentAt } else { "accepted" }
                        }
                    }
                    if ($obj.PSObject.Properties['LicenseOverrideAccepted'] -and $null -ne $obj.LicenseOverrideAccepted) {
                        $settings.LicenseOverrideAccepted = [bool]$obj.LicenseOverrideAccepted
                    }
                    if ($obj.PSObject.Properties['WizardPreConfigValidated'] -and $null -ne $obj.WizardPreConfigValidated) {
                        $settings.WizardPreConfigValidated = [bool]$obj.WizardPreConfigValidated
                    }
                    if ($obj.PSObject.Properties['LicenseOverrideTokens'] -and $obj.LicenseOverrideTokens) {
                        $licTokMap = @{}
                        if ($obj.LicenseOverrideTokens -is [hashtable]) {
                            foreach ($tk in $obj.LicenseOverrideTokens.Keys) {
                                if ($tk -and $null -ne $obj.LicenseOverrideTokens[$tk]) {
                                    $licTokMap[([string]$tk).Trim().ToUpper()] = ([string]$obj.LicenseOverrideTokens[$tk]).Trim().ToUpper()
                                }
                            }
                        } else {
                            foreach ($tprop in $obj.LicenseOverrideTokens.PSObject.Properties) {
                                if ($tprop.Name -and $null -ne $tprop.Value) {
                                    $licTokMap[$tprop.Name.Trim().ToUpper()] = ([string]$tprop.Value).Trim().ToUpper()
                                }
                            }
                        }
                        $settings.LicenseOverrideTokens = $licTokMap
                    }
                    if ($obj.PSObject.Properties['UseTrialKey'] -and $null -ne $obj.UseTrialKey) {
                        $settings.UseTrialKey = [bool]$obj.UseTrialKey
                    }
                    if ($obj.PSObject.Properties['EditionTrialKeys'] -and $obj.EditionTrialKeys) {
                        $edKeyMap = @{}
                        foreach ($prop in $obj.EditionTrialKeys.PSObject.Properties) {
                            if ($prop.Name -and $null -ne $prop.Value) {
                                $edKeyMap[$prop.Name.ToUpper()] = [string]$prop.Value
                            }
                        }
                        $settings.EditionTrialKeys = $edKeyMap
                    }
                    if ($obj.PSObject.Properties['UseSqlProductKey'] -and $null -ne $obj.UseSqlProductKey) {
                        $settings.UseSqlProductKey = [bool]$obj.UseSqlProductKey
                    }
                    if ($obj.PSObject.Properties['EditionSqlKeys'] -and $obj.EditionSqlKeys) {
                        $sqlKeyMap = @{}
                        if ($obj.EditionSqlKeys -is [hashtable]) {
                            foreach ($sk in $obj.EditionSqlKeys.Keys) {
                                if ($sk -and $null -ne $obj.EditionSqlKeys[$sk]) {
                                    $sqlKeyMap[([string]$sk).ToUpper()] = [string]$obj.EditionSqlKeys[$sk]
                                }
                            }
                        } else {
                            foreach ($prop in $obj.EditionSqlKeys.PSObject.Properties) {
                                if ($prop.Name -and $null -ne $prop.Value) {
                                    $sqlKeyMap[$prop.Name.ToUpper()] = [string]$prop.Value
                                }
                            }
                        }
                        $settings.EditionSqlKeys = $sqlKeyMap
                    }
                    foreach ($locMapProp in @("EditionInstallLocations", "EditionDataLocations")) {
                        if ($obj.PSObject.Properties[$locMapProp] -and $obj.$locMapProp) {
                            $locMap = @{}
                            if ($obj.$locMapProp -is [hashtable]) {
                                foreach ($lk in $obj.$locMapProp.Keys) {
                                    if ($lk -and $null -ne $obj.$locMapProp[$lk]) {
                                        $locMap[([string]$lk).ToUpper()] = [string]$obj.$locMapProp[$lk]
                                    }
                                }
                            } else {
                                foreach ($prop in $obj.$locMapProp.PSObject.Properties) {
                                    if ($prop.Name -and $null -ne $prop.Value) {
                                        $locMap[$prop.Name.ToUpper()] = [string]$prop.Value
                                    }
                                }
                            }
                            $settings[$locMapProp] = $locMap
                        }
                    }
                    if ($obj.PSObject.Properties['SelectedSpLanguages'] -and $obj.SelectedSpLanguages) {
                        $settings.SelectedSpLanguages = @($obj.SelectedSpLanguages | ForEach-Object { [string]$_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                    }
                    if ($obj.PSObject.Properties['DownloadAllEditions'] -and $obj.DownloadAllEditions) {
                        $settings.DownloadAllEditions = @($obj.DownloadAllEditions | ForEach-Object { [string]$_ } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                    }
                    $loadedFromJson = $true
                }
            }
        } catch { $null = $_ }
    }

    # Migrate from legacy .txt files ONLY when settings.json does not exist yet, or when a legacy .txt file
    # was explicitly written more recently than settings.json (never resurrect fields intentionally cleared in settings.json).
    $jsonMtimeUtc = if ($loadedFromJson -and (Test-Path -LiteralPath $settingsFile)) {
        try { (Get-Item -LiteralPath $settingsFile -ErrorAction Stop).LastWriteTimeUtc } catch { [datetime]::MinValue }
    } else {
        [datetime]::MinValue
    }
    $ShouldUseTxt = {
        param([string]$TxtPath, [bool]$HasJsonVal)
        if (-not (Test-Path -LiteralPath $TxtPath -ErrorAction SilentlyContinue)) { return $false }
        if (-not $loadedFromJson) { return $true }
        try {
            $txtMtime = (Get-Item -LiteralPath $TxtPath -ErrorAction Stop).LastWriteTimeUtc
            return ($txtMtime -gt $jsonMtimeUtc.AddSeconds(1))
        } catch {
            return $false
        }
    }

    $edTxt = Join-Path $StateDir "selected_sp_edition.txt"
    if (& $ShouldUseTxt $edTxt (-not [string]::IsNullOrWhiteSpace($settings.SpEdition))) {
        try {
            $v = [System.IO.File]::ReadAllText($edTxt, [System.Text.Encoding]::UTF8).Trim()
            if ($v) { $settings.SpEdition = $v }
        } catch { $null = $_ }
    }
    $modeTxt = Join-Path $StateDir "install_mode.txt"
    if (& $ShouldUseTxt $modeTxt (-not [string]::IsNullOrWhiteSpace($settings.InstallMode))) {
        try {
            $lines = [System.IO.File]::ReadAllLines($modeTxt, [System.Text.Encoding]::UTF8)
            if ($lines.Count -ge 1 -and $lines[0].Trim()) { $settings.InstallMode = $lines[0].Trim() }
            if ($lines.Count -ge 2) { $settings.SqlServer = $lines[1].Trim() }
            if ($lines.Count -ge 3) { $settings.FarmUser = $lines[2].Trim() }
            if ($lines.Count -ge 4) { $settings.FarmPassword = $lines[3] }
            if ($lines.Count -ge 5) { $settings.FarmPassphrase = $lines[4] }
        } catch { $null = $_ }
    }
    $langTxt = Join-Path $StateDir "install_language.txt"
    if (& $ShouldUseTxt $langTxt (-not [string]::IsNullOrWhiteSpace($settings.UiLanguage))) {
        try {
            $v = [System.IO.File]::ReadAllText($langTxt, [System.Text.Encoding]::UTF8).Trim()
            if ($v) { $settings.UiLanguage = $v }
        } catch { $null = $_ }
    }
    $baseTxt = Join-Path $StateDir "base_sp_language.txt"
    if (& $ShouldUseTxt $baseTxt (-not [string]::IsNullOrWhiteSpace($settings.BaseSpLanguage))) {
        try {
            $v = [System.IO.File]::ReadAllText($baseTxt, [System.Text.Encoding]::UTF8).Trim()
            if ($v) { $settings.BaseSpLanguage = $v }
        } catch { $null = $_ }
    }
    $spLangsTxt = Join-Path $StateDir "selected_sp_languages.txt"
    if (& $ShouldUseTxt $spLangsTxt ($settings.SelectedSpLanguages -and $settings.SelectedSpLanguages.Count -gt 0)) {
        try {
            $lines = [System.IO.File]::ReadAllLines($spLangsTxt, [System.Text.Encoding]::UTF8)
            $settings.SelectedSpLanguages = @($lines | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ })
        } catch { $null = $_ }
    }
    $sxsTxt = Join-Path $StateDir "sxs_path.txt"
    if (& $ShouldUseTxt $sxsTxt (-not [string]::IsNullOrWhiteSpace($settings.SxsPath))) {
        try {
            $v = [System.IO.File]::ReadAllText($sxsTxt, [System.Text.Encoding]::UTF8).Trim()
            if ($v) { $settings.SxsPath = $v }
        } catch { $null = $_ }
    }
    $origTxt = Join-Path $StateDir "original_user.txt"
    if (& $ShouldUseTxt $origTxt (-not [string]::IsNullOrWhiteSpace($settings.OriginalUser))) {
        try {
            $v = [System.IO.File]::ReadAllText($origTxt, [System.Text.Encoding]::UTF8).Trim()
            if ($v) { $settings.OriginalUser = $v }
        } catch { $null = $_ }
    }

    $psObj = [PSCustomObject]$settings
    $script:CachedSettingsByStateDir[$StateDir] = $psObj
    if (-not $loadedFromJson -and (Test-Path -LiteralPath $StateDir)) {
        try { $null = Save-SPInstallerSettings -StateDir $StateDir -Settings $psObj } catch { $null = $_ }
    }
    return $psObj
}

function Save-SPInstallerSettings {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StateDir,
        [Parameter(Mandatory = $false)]
        $Settings = $null,
        [Parameter(Mandatory = $false)]
        [hashtable]$Updates = $null
    )
    $unwrapVal = {
        param($v)
        if ($null -eq $v) { return $v }
        if ($v -isnot [string] -and $v.PSObject -and $v.PSObject.Properties['value'] -and $v.PSObject.Properties['PSPath']) {
            return [string]$v.value
        }
        if ($v -is [string]) {
            $plain = [string]$v.ToString()
            if ($plain -match '(?is)^@\{value=(.*?);\s*PSPath=') { return $matches[1] }
            return $plain
        }
        return $v
    }
    $current = if ($Settings) { $Settings } else { Get-SPInstallerSettings -StateDir $StateDir }
    if ($Updates) {
        foreach ($k in $Updates.Keys) {
            $cleanU = & $unwrapVal $Updates[$k]
            if ($current.PSObject.Properties[$k]) {
                $current.$k = $cleanU
            } else {
                $current | Add-Member -MemberType NoteProperty -Name $k -Value $cleanU -Force
            }
        }
    }
    # Sanitize all string properties on $current before ConvertTo-Json so Get-Content PSPath NoteProperties never leak into settings.json
    $cleanObjMap = [ordered]@{}
    foreach ($p in $current.PSObject.Properties) {
        if ($p.Name -in @("FarmPasswordProtected", "FarmPassphraseProtected")) { continue }
        $cleanObjMap[$p.Name] = & $unwrapVal $p.Value
    }
    $current = [PSCustomObject]$cleanObjMap
    $script:CachedSettingsByStateDir[$StateDir] = $current
    try {
        if (-not (Test-Path -LiteralPath $StateDir)) {
            New-Item -ItemType Directory -Path $StateDir -Force | Out-Null
        }
        if ($null -eq $script:SPHardenedStateDirs) {
            $script:SPHardenedStateDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        }
        if ((-not $script:SPHardenedStateDirs.Contains($StateDir)) -and (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue)) {
            Set-SPDirectoryAdminOnlyAcl -DirectoryPath $StateDir
            $null = $script:SPHardenedStateDirs.Add($StateDir)
        }
        # Keep legacy state .txt mirrors synchronized (and remove stale mirrors for cleared fields)
        if ($current.PSObject.Properties['UiLanguage'] -and -not [string]::IsNullOrWhiteSpace([string]$current.UiLanguage)) {
            [System.IO.File]::WriteAllText((Join-Path $StateDir "install_language.txt"), ([string]$current.UiLanguage).Trim(), [System.Text.Encoding]::UTF8)
        }
        if ($current.PSObject.Properties['SpEdition'] -and -not [string]::IsNullOrWhiteSpace([string]$current.SpEdition)) {
            [System.IO.File]::WriteAllText((Join-Path $StateDir "selected_sp_edition.txt"), ([string]$current.SpEdition).Trim(), [System.Text.Encoding]::UTF8)
        }
        if ($current.PSObject.Properties['OriginalUser'] -and -not [string]::IsNullOrWhiteSpace([string]$current.OriginalUser)) {
            [System.IO.File]::WriteAllText((Join-Path $StateDir "original_user.txt"), ([string]$current.OriginalUser).Trim(), [System.Text.Encoding]::UTF8)
        }
        foreach ($staleTxt in @("selected_sp_languages.txt", "sxs_path.txt", "base_sp_language.txt", "install_mode.txt")) {
            $stalePath = Join-Path $StateDir $staleTxt
            if (Test-Path -LiteralPath $stalePath -ErrorAction SilentlyContinue) {
                Remove-Item -LiteralPath $stalePath -Force -ErrorAction SilentlyContinue
            }
        }
        # Protect FarmPassword & FarmPassphrase with DPAPI on disk instead of storing plaintext
        $diskMap = [ordered]@{}
        foreach ($dk in $cleanObjMap.Keys) {
            $diskMap[$dk] = $cleanObjMap[$dk]
        }
        $canProtectSecret = [bool](Get-Command Protect-SPAutoLogonSecret -ErrorAction SilentlyContinue)
        if ($canProtectSecret) {
            $rawFp = if ($diskMap.Contains("FarmPassword") -and $null -ne $diskMap["FarmPassword"]) { [string]$diskMap["FarmPassword"] } else { "" }
            if (-not [string]::IsNullOrEmpty($rawFp)) {
                $encFp = Protect-SPAutoLogonSecret -PlainText $rawFp
                if (-not [string]::IsNullOrEmpty($encFp)) {
                    $diskMap["FarmPasswordProtected"] = $encFp
                    $diskMap["FarmPassword"] = ""
                }
            } else {
                $diskMap["FarmPasswordProtected"] = ""
            }
            $rawPp = if ($diskMap.Contains("FarmPassphrase") -and $null -ne $diskMap["FarmPassphrase"]) { [string]$diskMap["FarmPassphrase"] } else { "" }
            if (-not [string]::IsNullOrEmpty($rawPp)) {
                $encPp = Protect-SPAutoLogonSecret -PlainText $rawPp
                if (-not [string]::IsNullOrEmpty($encPp)) {
                    $diskMap["FarmPassphraseProtected"] = $encPp
                    $diskMap["FarmPassphrase"] = ""
                }
            } else {
                $diskMap["FarmPassphraseProtected"] = ""
            }
        }
        $settingsFile = Join-Path $StateDir "settings.json"
        $json = ConvertTo-Json -InputObject ([PSCustomObject]$diskMap) -Depth 5
        [System.IO.File]::WriteAllText($settingsFile, $json, [System.Text.Encoding]::UTF8)
        if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
            Set-SPPrivateStateFileAcl -FilePath $settingsFile
        }
    } catch { $null = $_ }
    return $current
}

function Test-SPUserEulaAccepted {
    [CmdletBinding()]
    param(
        $Settings = $null,
        [string]$StateDir = "",
        [string]$UserAccount = "",
        [Alias("IsDc")]
        [object]$IsDomainController = $null,
        [string]$ComputerName = ""
    )
    if ([string]::IsNullOrWhiteSpace($UserAccount)) { return $false }
    $cfg = $Settings
    if (-not $cfg -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfg = Get-SPInstallerSettings -StateDir $StateDir
    }
    if (-not $cfg) { return $false }

    $normFull = $UserAccount.Trim().ToLower()
    $normShort = ($normFull -split '\\')[-1]
    $hasDomFull = ($normFull -like "*\*")

    $compNorm = if (-not [string]::IsNullOrWhiteSpace($ComputerName)) {
        $ComputerName.Trim().ToLower()
    } elseif ($env:COMPUTERNAME) {
        ([string]$env:COMPUTERNAME).Trim().ToLower()
    } else {
        ""
    }
    $effIsDc = if ($null -ne $IsDomainController) {
        [bool]$IsDomainController
    } else {
        try {
            $csEula = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
            ($null -ne $csEula -and [int]$csEula.DomainRole -ge 4)
        } catch {
            try {
                $csWmiEula = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop
                ($null -ne $csWmiEula -and [int]$csWmiEula.DomainRole -ge 4)
            } catch { $false }
        }
    }

    $testAcceptedEntry = {
        param([string]$StoredAccount)
        if ([string]::IsNullOrWhiteSpace($StoredAccount)) { return $false }
        $kNorm = $StoredAccount.Trim().ToLower()
        if ($kNorm -eq $normFull) { return $true }
        $kParts = $kNorm -split '\\', 2
        $kShort = $kParts[-1]
        if ($kShort -ne $normShort) { return $false }
        $hasDomKey = ($kParts.Count -gt 1)
        if (-not $hasDomFull -or -not $hasDomKey) { return $true }
        # Preserve EULA acceptance when a Workgroup/local user (<ComputerName>\<user> or .\<user>)
        # is promoted to an Active Directory Domain Controller (<DomainNetBios>\<user>) in Mode 3
        $kDom = $kParts[0]
        $fullDom = ($normFull -split '\\', 2)[0]
        if ($kDom -eq ".") { return $true }
        if ($effIsDc -and $compNorm -and ($kDom -eq $compNorm -or $fullDom -eq $compNorm)) {
            return $true
        }
        return $false
    }

    if ($cfg.PSObject.Properties["EulaAcceptedUsers"] -and $cfg.EulaAcceptedUsers) {
        if ($cfg.EulaAcceptedUsers -is [hashtable]) {
            foreach ($k in $cfg.EulaAcceptedUsers.Keys) {
                if ($null -ne $k -and -not [string]::IsNullOrWhiteSpace([string]$cfg.EulaAcceptedUsers[$k])) {
                    if (& $testAcceptedEntry ([string]$k)) { return $true }
                }
            }
        } else {
            foreach ($p in $cfg.EulaAcceptedUsers.PSObject.Properties) {
                if ($p.Name -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) {
                    if (& $testAcceptedEntry ([string]$p.Name)) { return $true }
                }
            }
        }
    }

    if ($cfg.PSObject.Properties["EulaAccepted"] -and [bool]$cfg.EulaAccepted -and $cfg.PSObject.Properties["EulaAcceptedBy"] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.EulaAcceptedBy)) {
        if (& $testAcceptedEntry ([string]$cfg.EulaAcceptedBy)) { return $true }
    }

    return $false
}

function Test-SPRequiresReOpenFileCompatPatch {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "",
        [int]$OsBuild = 0
    )
    $effBuild = if ($OsBuild -gt 0) {
        $OsBuild
    } else {
        try { [int][Environment]::OSVersion.Version.Build } catch { 0 }
    }
    if ($effBuild -lt 17763) { return $false }
    $edNorm = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "" }
    return ($edNorm -in @("SPF2013", "SPS2013"))
}

# ==============================================================================
# LICENSE RESPONSIBILITY GATE (config/license-override.ini + PERSISTED SETTINGS)
# ==============================================================================
$script:SPLicenseOverrideDirectiveRegex = '^\s*ALLOW_UNSUPPORTED_LICENSE_VARIANTS\s*=\s*I_ACCEPT_FULL_LICENSE_RESPONSIBILITY\s*$'

function Resolve-SPLicenseOverrideConfigPaths {
    [CmdletBinding()]
    param(
        [string]$ConfigFilePath = "",
        [string]$RootPath = "",
        [string]$StateDir = ""
    )
    $paths = New-Object System.Collections.Generic.List[string]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $addUnique = {
        param([string]$Candidate)
        if (-not [string]::IsNullOrWhiteSpace($Candidate)) {
            $norm = $Candidate.Trim()
            if ($seen.Add($norm)) {
                $paths.Add($norm)
            }
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($ConfigFilePath)) {
        & $addUnique $ConfigFilePath
        return @($paths)
    }
    if (-not [string]::IsNullOrWhiteSpace($RootPath)) {
        & $addUnique (Join-Path $RootPath "config\license-override.ini")
    } else {
        $modDir = $PSScriptRoot
        $repoRootFromMod = Split-Path -Parent (Split-Path -Parent $modDir)
        if ($repoRootFromMod) {
            & $addUnique (Join-Path $repoRootFromMod "config\license-override.ini")
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfgParent = Split-Path -Parent $StateDir
        if ($cfgParent) {
            & $addUnique (Join-Path $cfgParent "license-override.ini")
        }
        try {
            $stObj = Get-SPInstallerSettings -StateDir $StateDir
            if ($stObj -and $stObj.PSObject.Properties['NetworkSourcePath'] -and -not [string]::IsNullOrWhiteSpace([string]$stObj.NetworkSourcePath)) {
                & $addUnique (Join-Path ([string]$stObj.NetworkSourcePath).Trim() "config\license-override.ini")
            }
        } catch { $null = $_ }
        try {
            $netJsonPath = Join-Path $StateDir "network_source.json"
            if (Test-Path -LiteralPath $netJsonPath -ErrorAction SilentlyContinue) {
                $netObj = [System.IO.File]::ReadAllText($netJsonPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
                if ($netObj -and $netObj.PSObject.Properties['NetworkRoot'] -and -not [string]::IsNullOrWhiteSpace([string]$netObj.NetworkRoot)) {
                    & $addUnique (Join-Path ([string]$netObj.NetworkRoot).Trim() "config\license-override.ini")
                }
            }
        } catch { $null = $_ }
    }
    return @($paths)
}

function Get-SPLicenseOverrideEnabledConfigPath {
    [CmdletBinding()]
    param(
        [string]$ConfigFilePath = "",
        [string]$RootPath = "",
        [string]$StateDir = ""
    )
    $candPaths = @(Resolve-SPLicenseOverrideConfigPaths -ConfigFilePath $ConfigFilePath -RootPath $RootPath -StateDir $StateDir)
    foreach ($cp in $candPaths) {
        if ([string]::IsNullOrWhiteSpace($cp) -or (-not (Test-Path -LiteralPath $cp -ErrorAction SilentlyContinue))) {
            continue
        }
        try {
            $lines = [System.IO.File]::ReadAllLines($cp, [System.Text.Encoding]::UTF8)
            foreach ($ln in $lines) {
                if ($null -eq $ln) { continue }
                $trimmed = $ln.Trim()
                if ($trimmed.Length -eq 0 -or $trimmed.StartsWith("#") -or $trimmed.StartsWith(";")) {
                    continue
                }
                if ($trimmed -match $script:SPLicenseOverrideDirectiveRegex) {
                    return [string]$cp
                }
            }
        } catch { $null = $_ }
    }
    return ""
}

function Test-SPLicenseOverrideConfigEnabled {
    [CmdletBinding()]
    param(
        [string]$ConfigFilePath = "",
        [string]$RootPath = "",
        [string]$StateDir = ""
    )
    $activePath = Get-SPLicenseOverrideEnabledConfigPath -ConfigFilePath $ConfigFilePath -RootPath $RootPath -StateDir $StateDir
    return (-not [string]::IsNullOrWhiteSpace($activePath))
}

function Get-SPLicenseOverrideExpectedToken {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ScopeKey
    )
    $normScope = $ScopeKey.Trim().ToUpper()
    $payload = "SP_LIC_OVR_V2|$normScope|I_ACCEPT_FULL_LICENSE_RESPONSIBILITY"
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($payload)
        $hash = $sha.ComputeHash($bytes)
        return ([System.BitConverter]::ToString($hash) -replace '-', '').ToUpper()
    } finally {
        $sha.Dispose()
    }
}

function Test-SPLicenseOverrideAuthorized {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$EditionCode = "SPF2013",
        [string]$ModeInput = "",
        [string]$UiCulture = "en-US",
        $Settings = $null,
        [string]$StateDir = "",
        [string]$ConfigFilePath = "",
        [string]$RootPath = ""
    )
    $assess = Get-SPLicenseComplianceAssessment -OsCode $OsCode -EditionCode $EditionCode -ModeInput $ModeInput -UiCulture $UiCulture
    if (-not $assess.RequiresOverride) {
        return [PSCustomObject]@{
            IsAuthorized     = $true
            RequiresOverride = $false
            ConfigEnabled    = $true
            TokenValid       = $true
            ScopeKey         = $assess.ScopeKey
            Assessment       = $assess
        }
    }

    $cfgEnabled = Test-SPLicenseOverrideConfigEnabled -ConfigFilePath $ConfigFilePath -RootPath $RootPath -StateDir $StateDir
    $cfgObj = $Settings
    if (-not $cfgObj -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        try { $cfgObj = Get-SPInstallerSettings -StateDir $StateDir } catch { $cfgObj = $null }
    }

    $expectedTok = Get-SPLicenseOverrideExpectedToken -ScopeKey $assess.ScopeKey
    $storedTok = ""
    if ($cfgObj -and $cfgObj.PSObject.Properties['LicenseOverrideTokens'] -and $cfgObj.LicenseOverrideTokens) {
        $sKey = $assess.ScopeKey.ToUpper()
        if ($cfgObj.LicenseOverrideTokens -is [hashtable]) {
            if ($cfgObj.LicenseOverrideTokens.ContainsKey($sKey)) {
                $storedTok = ([string]$cfgObj.LicenseOverrideTokens[$sKey]).Trim().ToUpper()
            }
        } elseif ($cfgObj.LicenseOverrideTokens.PSObject.Properties[$sKey]) {
            $storedTok = ([string]$cfgObj.LicenseOverrideTokens.$sKey).Trim().ToUpper()
        }
    }
    $legacyAccepted = ($cfgObj -and $cfgObj.PSObject.Properties['LicenseOverrideAccepted'] -and [bool]$cfgObj.LicenseOverrideAccepted)
    $isV2Match = ((-not [string]::IsNullOrEmpty($storedTok)) -and [string]::Equals($storedTok, $expectedTok, [System.StringComparison]::Ordinal))
    $isLegacyV1Match = ($legacyAccepted -and (-not [string]::IsNullOrEmpty($storedTok)) -and ($storedTok -match '^[0-9A-F]{64}$'))
    $tokValid = [bool]($isV2Match -or $isLegacyV1Match)

    # Once the operator uncomments config\license-override.ini, persist the unlock in settings.json
    # so the installer remembers it across reboots and syncs just like other saved settings.
    if ($cfgEnabled -and (-not $isV2Match) -and (-not [string]::IsNullOrWhiteSpace($StateDir))) {
        try {
            $curSet = Get-SPInstallerSettings -StateDir $StateDir -ForceReload
            $tokMap = @{}
            if ($curSet -and $curSet.PSObject.Properties['LicenseOverrideTokens'] -and $curSet.LicenseOverrideTokens) {
                if ($curSet.LicenseOverrideTokens -is [hashtable]) {
                    foreach ($k in $curSet.LicenseOverrideTokens.Keys) {
                        $tokMap[([string]$k).Trim().ToUpper()] = ([string]$curSet.LicenseOverrideTokens[$k]).Trim().ToUpper()
                    }
                } else {
                    foreach ($p in $curSet.LicenseOverrideTokens.PSObject.Properties) {
                        $tokMap[$p.Name.Trim().ToUpper()] = ([string]$p.Value).Trim().ToUpper()
                    }
                }
            }
            $sKeyPersist = $assess.ScopeKey.ToUpper()
            $tokMap[$sKeyPersist] = $expectedTok
            $effUserAuto = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" }
            $tsAuto = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{
                LicenseOverrideAccepted   = $true
                LicenseOverrideAcceptedBy = $effUserAuto
                LicenseOverrideAcceptedAt = $tsAuto
                LicenseOverrideTokens     = $tokMap
            }
            $tokValid = $true
        } catch { $null = $_ }
    }

    return [PSCustomObject]@{
        IsAuthorized     = [bool]($cfgEnabled -or $tokValid)
        RequiresOverride = $true
        ConfigEnabled    = [bool]$cfgEnabled
        TokenValid       = [bool]$tokValid
        ScopeKey         = $assess.ScopeKey
        Assessment       = $assess
    }
}

function Grant-SPLicenseOverrideAuthorization {
    [CmdletBinding()]
    param(
        [string]$OsCode = "WS2012R2",
        [string]$EditionCode = "SPF2013",
        [string]$ModeInput = "",
        [bool]$AcceptedResponsibility = $false,
        [string]$UserAccount = "",
        [Parameter(Mandatory = $true)][string]$StateDir,
        [string]$ConfigFilePath = "",
        [string]$RootPath = "",
        [string]$LogFilePath = "",
        [string]$UiCulture = "en-US"
    )
    $assess = Get-SPLicenseComplianceAssessment -OsCode $OsCode -EditionCode $EditionCode -ModeInput $ModeInput -UiCulture $UiCulture
    if (-not $AcceptedResponsibility) {
        return [PSCustomObject]@{
            Success   = $false
            ErrorCode = "DECLARATION_REQUIRED"
            ScopeKey  = $assess.ScopeKey
        }
    }
    if (-not (Test-SPLicenseOverrideConfigEnabled -ConfigFilePath $ConfigFilePath -RootPath $RootPath -StateDir $StateDir)) {
        return [PSCustomObject]@{
            Success   = $false
            ErrorCode = "CONFIG_COMMENTED"
            ScopeKey  = $assess.ScopeKey
        }
    }

    $curSet = Get-SPInstallerSettings -StateDir $StateDir -ForceReload
    $tokMap = @{}
    if ($curSet -and $curSet.PSObject.Properties['LicenseOverrideTokens'] -and $curSet.LicenseOverrideTokens) {
        if ($curSet.LicenseOverrideTokens -is [hashtable]) {
            foreach ($k in $curSet.LicenseOverrideTokens.Keys) {
                $tokMap[([string]$k).Trim().ToUpper()] = ([string]$curSet.LicenseOverrideTokens[$k]).Trim().ToUpper()
            }
        } else {
            foreach ($p in $curSet.LicenseOverrideTokens.PSObject.Properties) {
                $tokMap[$p.Name.Trim().ToUpper()] = ([string]$p.Value).Trim().ToUpper()
            }
        }
    }
    $sKey = $assess.ScopeKey.ToUpper()
    $tokMap[$sKey] = Get-SPLicenseOverrideExpectedToken -ScopeKey $sKey
    $effUser = if (-not [string]::IsNullOrWhiteSpace($UserAccount)) {
        $UserAccount.Trim()
    } else {
        try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" }
    }
    $tsIso = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")

    $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{
        LicenseOverrideAccepted   = $true
        LicenseOverrideAcceptedBy = $effUser
        LicenseOverrideAcceptedAt = $tsIso
        LicenseOverrideTokens     = $tokMap
    }

    if (-not [string]::IsNullOrWhiteSpace($LogFilePath)) {
        try {
            $logDir = Split-Path -Parent $LogFilePath
            if ($logDir -and (-not (Test-Path -LiteralPath $logDir))) {
                New-Item -ItemType Directory -Path $logDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            $logEntry = "[$tsIso] [LICENSE-OVERRIDE] Operator '$effUser' on '$env:COMPUTERNAME' unlocked restricted variant '$sKey' after manually uncommenting ALLOW_UNSUPPORTED_LICENSE_VARIANTS in config\license-override.ini and confirming full sole legal/licensing responsibility."
            Add-Content -LiteralPath $LogFilePath -Value $logEntry -Encoding UTF8 -ErrorAction SilentlyContinue
        } catch { $null = $_ }
    }

    return [PSCustomObject]@{
        Success   = $true
        ErrorCode = ""
        ScopeKey  = $sKey
    }
}

function Show-SPLicenseOverrideUnlockDialog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Assessment,
        [Parameter(Mandatory = $true)][string]$StateDir,
        [string]$RootPath = "",
        [string]$CurrentAccount = "",
        [string]$UiLanguage = "en-US",
        [string]$LogFilePath = "",
        $OwnerForm = $null
    )
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue

    $isPl = ($UiLanguage -like "pl*")
    $candPaths = @(Resolve-SPLicenseOverrideConfigPaths -RootPath $RootPath -StateDir $StateDir)
    $primaryCfgPath = if ($candPaths.Count -gt 0) { [string]$candPaths[0] } else { "config\license-override.ini" }

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = if ($isPl) {
        "Zastrze$([char]0x017C)enie licencyjne Microsoft (MSLT) — Wymagane odblokowanie na w$([char]0x0142)asn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107)"
    } else {
        "Microsoft Licensing Restriction (MSLT) — Responsibility Unlock Required"
    }
    $dlg.Size = New-Object System.Drawing.Size(720, 540)
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = if ($OwnerForm) { [System.Windows.Forms.FormStartPosition]::CenterParent } else { [System.Windows.Forms.FormStartPosition]::CenterScreen }
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 9.0)

    $pnlTop = New-Object System.Windows.Forms.Panel
    $pnlTop.Location = New-Object System.Drawing.Point(0, 0)
    $pnlTop.Size = New-Object System.Drawing.Size(720, 64)
    $pnlTop.BackColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $dlg.Controls.Add($pnlTop)

    $lblHdr = New-Object System.Windows.Forms.Label
    $lblHdr.Location = New-Object System.Drawing.Point(18, 10)
    $lblHdr.Size = New-Object System.Drawing.Size(676, 44)
    $lblHdr.ForeColor = [System.Drawing.Color]::White
    $lblHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 10.5, [System.Drawing.FontStyle]::Bold)
    $lblHdr.Text = if ($isPl) {
        "UWAGA: Wybrany wariant ($($Assessment.EditionCode) na $($Assessment.OsCode)) jest domy$([char]0x015B)lnie ZABLOKOWANY ze wzgl$([char]0x0119)du na ograniczenia licencyjne Microsoft"
    } else {
        "WARNING: Selected variant ($($Assessment.EditionCode) on $($Assessment.OsCode)) is LOCKED by default due to Microsoft licensing restrictions"
    }
    $pnlTop.Controls.Add($lblHdr)

    $txtReasons = New-Object System.Windows.Forms.TextBox
    $txtReasons.Location = New-Object System.Drawing.Point(18, 76)
    $txtReasons.Size = New-Object System.Drawing.Size(668, 175)
    $txtReasons.Multiline = $true
    $txtReasons.ReadOnly = $true
    $txtReasons.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtReasons.BackColor = [System.Drawing.Color]::FromArgb(254, 242, 242)
    $txtReasons.ForeColor = [System.Drawing.Color]::FromArgb(69, 10, 10)
    $txtReasons.Font = New-Object System.Drawing.Font("Segoe UI", 9.0)
    $reasonsArr = if ($isPl) { @($Assessment.ReasonsPl) } else { @($Assessment.ReasonsEn) }
    $sbR = New-Object System.Text.StringBuilder
    if ($isPl) {
        $null = $sbR.AppendLine("Wykryte zastrze$([char]0x017C)enia prawne i licencyjne (MSLT / EULA):")
    } else {
        $null = $sbR.AppendLine("Detected legal and licensing restrictions (MSLT / EULA):")
    }
    $null = $sbR.AppendLine("")
    foreach ($rLine in $reasonsArr) {
        $null = $sbR.AppendLine(" * $rLine")
        $null = $sbR.AppendLine("")
    }
    if ($isPl) {
        $null = $sbR.AppendLine("Autor sp-installer nie zezwala na instalacj$([char]0x0119) tego wariantu w fabrycznej konfiguracji narz$([char]0x0119)dzia. Aby odblokowa$([char]0x0107) na w$([char]0x0142)asn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107), odkomentuj dyrektyw$([char]0x0119) w pliku config\license-override.ini i potwierd$([char]0x017A) poni$([char]0x017C)sze o$([char]0x015B)wiadczenie. Po odblokowaniu decyzja zostanie zapami$([char]0x0119)tana w ustawieniach instalatora.")
    } else {
        $null = $sbR.AppendLine("The author of sp-installer does not enable this variant in the default configuration. To unlock at your own responsibility, manually uncomment the directive in config\license-override.ini and confirm the declaration below. Once unlocked, this choice is remembered in installer settings across reboots and updates.")
    }
    $txtReasons.Text = $sbR.ToString()
    $txtReasons.SelectionStart = 0
    $txtReasons.SelectionLength = 0
    $dlg.Controls.Add($txtReasons)

    $lblCfgTitle = New-Object System.Windows.Forms.Label
    $lblCfgTitle.Location = New-Object System.Drawing.Point(18, 260)
    $lblCfgTitle.Size = New-Object System.Drawing.Size(505, 44)
    $lblCfgTitle.AutoEllipsis = $true
    $lblCfgTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $dlg.Controls.Add($lblCfgTitle)

    $btnOpenCfg = New-Object System.Windows.Forms.Button
    $btnOpenCfg.Location = New-Object System.Drawing.Point(530, 264)
    $btnOpenCfg.Size = New-Object System.Drawing.Size(156, 30)
    $btnOpenCfg.BackColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $btnOpenCfg.ForeColor = [System.Drawing.Color]::White
    $btnOpenCfg.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenCfg.FlatAppearance.BorderSize = 0
    $btnOpenCfg.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnOpenCfg.Text = if ($isPl) { "Edytuj plik override..." } else { "Edit override file..." }
    $dlg.Controls.Add($btnOpenCfg)

    $chkResp = New-Object System.Windows.Forms.CheckBox
    $chkResp.Location = New-Object System.Drawing.Point(18, 316)
    $chkResp.Size = New-Object System.Drawing.Size(668, 58)
    $chkResp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $chkResp.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $chkResp.Text = if ($isPl) {
        "2. O$([char]0x015B)wiadczam, $([char]0x017C)e posiadam wymagane licencje Microsoft (w tym licencj$([char]0x0119) Windows Server / MSDN dla SharePoint Foundation) i samodzielnie modyfikuj$([char]0x0105)c instalator przejmuj$([char]0x0119) pe$([char]0x0142)n$([char]0x0105), wy$([char]0x0142)$([char]0x0105)czn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107) prawn$([char]0x0105) i licencyjn$([char]0x0105)."
    } else {
        "2. I declare that I hold the required Microsoft licenses (including Windows Server / MSDN rights for SharePoint Foundation) and by modifying the configuration I assume full, sole legal and licensing responsibility."
    }
    $dlg.Controls.Add($chkResp)

    $lblErr = New-Object System.Windows.Forms.Label
    $lblErr.Location = New-Object System.Drawing.Point(18, 384)
    $lblErr.Size = New-Object System.Drawing.Size(668, 52)
    $lblErr.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $lblErr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $lblErr.Text = ""
    $dlg.Controls.Add($lblErr)

    $btnUnlock = New-Object System.Windows.Forms.Button
    $btnUnlock.Location = New-Object System.Drawing.Point(350, 448)
    $btnUnlock.Size = New-Object System.Drawing.Size(216, 36)
    $btnUnlock.BackColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnUnlock.ForeColor = [System.Drawing.Color]::White
    $btnUnlock.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnUnlock.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.0, [System.Drawing.FontStyle]::Bold)
    $btnUnlock.Text = if ($isPl) { "Odblokuj na w$([char]0x0142)asn$([char]0x0105) odpowiedzialno$([char]0x015B)$([char]0x0107)" } else { "Unlock at My Own Responsibility" }
    $dlg.Controls.Add($btnUnlock)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Location = New-Object System.Drawing.Point(576, 448)
    $btnCancel.Size = New-Object System.Drawing.Size(110, 36)
    $btnCancel.Text = if ($isPl) { "Anuluj" } else { "Cancel" }
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCancel)

    $dlg.AcceptButton = $btnUnlock
    $dlg.CancelButton = $btnCancel

    $script:ActiveLicUnlockDlgState = @{
        Dlg            = $dlg
        Assessment     = $Assessment
        StateDir       = $StateDir
        RootPath       = $RootPath
        CurrentAccount = $CurrentAccount
        UiLanguage     = $UiLanguage
        LogFilePath    = $LogFilePath
        IsPl           = $isPl
        CandPaths      = $candPaths
        PrimaryCfgPath = $primaryCfgPath
        LblCfgTitle    = $lblCfgTitle
        ChkResp        = $chkResp
        LblErr         = $lblErr
        Succeeded      = $false
    }

    $updateCfgStatusLabel = {
        $st = $script:ActiveLicUnlockDlgState
        if (-not $st) { return }
        $activeCfgPath = Get-SPLicenseOverrideEnabledConfigPath -RootPath $st.RootPath -StateDir $st.StateDir
        $enabledNow = (-not [string]::IsNullOrWhiteSpace($activeCfgPath))
        if ($enabledNow) {
            $st.LblCfgTitle.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            $st.LblCfgTitle.Text = if ($st.IsPl) {
                "1. Plik konfiguracyjny ($activeCfgPath):`r`n   [AKTYWNY] Wykryto odkomentowan$([char]0x0105) dyrektyw$([char]0x0119) ALLOW_UNSUPPORTED_LICENSE_VARIANTS."
            } else {
                "1. Configuration file ($activeCfgPath):`r`n   [ACTIVE] Uncommented ALLOW_UNSUPPORTED_LICENSE_VARIANTS directive detected."
            }
            $st.LblErr.Text = ""
        } else {
            $allCandStr = if ($st.CandPaths.Count -gt 1) { ($st.CandPaths -join " | ") } else { $st.PrimaryCfgPath }
            $st.LblCfgTitle.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $st.LblCfgTitle.Text = if ($st.IsPl) {
                "1. Plik konfiguracyjny ($allCandStr):`r`n   [ZABLOKOWANY] Usu$([char]0x0144) znak '#' przed ALLOW_UNSUPPORTED_LICENSE_VARIANTS i zapisz plik."
            } else {
                "1. Configuration file ($allCandStr):`r`n   [LOCKED] Remove the leading '#' before ALLOW_UNSUPPORTED_LICENSE_VARIANTS and save."
            }
        }
    }
    $script:ActiveLicUnlockDlgState.UpdateCfgStatus = $updateCfgStatusLabel
    & $updateCfgStatusLabel

    $btnOpenCfg.Add_Click({
        $st = $script:ActiveLicUnlockDlgState
        if (-not $st) { return }
        try {
            $targetToEdit = ""
            foreach ($cpEdit in @($st.CandPaths)) {
                if (-not [string]::IsNullOrWhiteSpace($cpEdit) -and (Test-Path -LiteralPath $cpEdit -ErrorAction SilentlyContinue)) {
                    $targetToEdit = $cpEdit
                    break
                }
            }
            if ([string]::IsNullOrWhiteSpace($targetToEdit)) { $targetToEdit = $st.PrimaryCfgPath }
            if (-not (Test-Path -LiteralPath $targetToEdit -ErrorAction SilentlyContinue)) {
                $st.LblErr.Text = if ($st.IsPl) {
                    "[!] Nie znaleziono pliku '$targetToEdit'. Upewnij si$([char]0x0119), $([char]0x017C)e plik config\license-override.ini istnieje."
                } else {
                    "[!] File not found: '$targetToEdit'. Verify that config\license-override.ini exists."
                }
                return
            }
            $pEd = Start-Process -FilePath "notepad.exe" -ArgumentList @("`"$targetToEdit`"") -PassThru -ErrorAction Stop
            if ($pEd) {
                $pEd.WaitForExit()
            }
            if ($st.UpdateCfgStatus) { & $st.UpdateCfgStatus }
        } catch {
            $st.LblErr.Text = if ($st.IsPl) {
                "[!] Nie uda$([char]0x0142)o si$([char]0x0119) otworzy$([char]0x0107) Notatnika: $($_.Exception.Message)"
            } else {
                "[!] Failed to launch Notepad: $($_.Exception.Message)"
            }
        }
    })

    $btnUnlock.Add_Click({
        $st = $script:ActiveLicUnlockDlgState
        if (-not $st) { return }
        try {
            if ($st.UpdateCfgStatus) { & $st.UpdateCfgStatus }
            $res = Grant-SPLicenseOverrideAuthorization `
                -OsCode $st.Assessment.OsCode `
                -EditionCode $st.Assessment.EditionCode `
                -ModeInput $st.Assessment.ModeNumber `
                -AcceptedResponsibility $st.ChkResp.Checked `
                -UserAccount $st.CurrentAccount `
                -StateDir $st.StateDir `
                -RootPath $st.RootPath `
                -LogFilePath $st.LogFilePath `
                -UiCulture $st.UiLanguage

            if ($res.Success) {
                $st.Succeeded = $true
                $st.Dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
                $st.Dlg.Close()
                return
            }

            switch ($res.ErrorCode) {
                "DECLARATION_REQUIRED" {
                    $st.LblErr.Text = if ($st.IsPl) {
                        "[!] Zaznacz powy$([char]0x017C)sze o$([char]0x015B)wiadczenie o posiadaniu wymaganych licencji i przej$([char]0x0119)ciu pe$([char]0x0142)nej odpowiedzialno$([char]0x015B)ci."
                    } else {
                        "[!] Please check the declaration above confirming license ownership and full sole responsibility."
                    }
                }
                "CONFIG_COMMENTED" {
                    $st.LblErr.Text = if ($st.IsPl) {
                        "[!] W pliku '$($st.PrimaryCfgPath)' nie odkomentowano jeszcze linii ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY. Kliknij 'Edytuj plik override...', usu$([char]0x0144) '#' i zapisz plik."
                    } else {
                        "[!] ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY is still commented out in '$($st.PrimaryCfgPath)'. Click 'Edit override file...', remove '#', save, and try again."
                    }
                }
                default {
                    $st.LblErr.Text = if ($st.IsPl) {
                        "[!] Nie uda$([char]0x0142)o si$([char]0x0119) odblokowa$([char]0x0107) wariantu (kod: $($res.ErrorCode))."
                    } else {
                        "[!] Unable to unlock variant (code: $($res.ErrorCode))."
                    }
                }
            }
        } catch {
            $st.LblErr.Text = "[!] $($_.Exception.Message)"
        }
    })

    $dlg.Add_Shown({
        $st = $script:ActiveLicUnlockDlgState
        if ($st -and $st.Dlg) {
            try { $st.Dlg.TopMost = $true; $st.Dlg.Activate(); $st.Dlg.BringToFront(); $st.Dlg.TopMost = $false } catch { $null = $_ }
        }
    })

    $unlockedOk = $false
    try {
        $dr = if ($OwnerForm) { $dlg.ShowDialog($OwnerForm) } else { $dlg.ShowDialog() }
        $unlockedOk = (($dr -eq [System.Windows.Forms.DialogResult]::OK) -and [bool]$script:ActiveLicUnlockDlgState.Succeeded)
    } finally {
        $script:ActiveLicUnlockDlgState = $null
        $dlg.Dispose()
    }
    return [bool]$unlockedOk
}

function Format-SPProductKeyString {
    [CmdletBinding()]
    param([string]$InputText = "")
    if ([string]::IsNullOrWhiteSpace($InputText)) { return "" }
    if ($InputText -match '([A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5})') {
        return $matches[1].ToUpper()
    }
    $clean = ($InputText -replace '[^A-Za-z0-9]', '').ToUpper()
    if ($clean.Length -eq 25) {
        return ("{0}-{1}-{2}-{3}-{4}" -f $clean.Substring(0,5), $clean.Substring(5,5), $clean.Substring(10,5), $clean.Substring(15,5), $clean.Substring(20,5))
    }
    return ""
}

function Resolve-SPEditionProductKey {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        $Settings = $null,
        [string]$StateDir = ""
    )
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    if (-not $ed -or -not ($ed.PSObject.Properties['RequiresProductKey'] -and $ed.RequiresProductKey)) {
        return ""
    }
    $cfg = $Settings
    if (-not $cfg -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfg = Get-SPInstallerSettings -StateDir $StateDir
    }
    $useTrial = $true
    if ($cfg -and $cfg.PSObject.Properties['UseTrialKey'] -and $null -ne $cfg.UseTrialKey) {
        $useTrial = [bool]$cfg.UseTrialKey
    }
    if (-not $useTrial) {
        return ""
    }

    $edUpper = $ed.Code.ToUpper()
    if ($cfg -and $cfg.PSObject.Properties['EditionTrialKeys'] -and $cfg.EditionTrialKeys) {
        if ($cfg.EditionTrialKeys -is [hashtable] -and $cfg.EditionTrialKeys.ContainsKey($edUpper)) {
            $k = Format-SPProductKeyString -InputText ([string]$cfg.EditionTrialKeys[$edUpper])
            if ($k) { return $k }
        } elseif ($cfg.EditionTrialKeys.PSObject.Properties[$edUpper]) {
            $k = Format-SPProductKeyString -InputText ([string]$cfg.EditionTrialKeys.$edUpper)
            if ($k) { return $k }
        }
    }
    if ($cfg -and $cfg.PSObject.Properties['ProductKey'] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.ProductKey)) {
        $k = Format-SPProductKeyString -InputText ([string]$cfg.ProductKey)
        if ($k) {
            # Accept any valid custom retail/VL key or current edition's trial key, while preventing
            # another edition's built-in trial key from leaking across edition switches.
            $otherEditionTrialKeys = @()
            foreach ($otherEd in @(Get-SPEditionCatalog)) {
                if ($otherEd -and $otherEd.Code -ine $edUpper -and $otherEd.PSObject.Properties['TrialKeys'] -and $otherEd.TrialKeys) {
                    $otherEditionTrialKeys += @($otherEd.TrialKeys | ForEach-Object { ([string]$_.Key).Trim().ToUpper() })
                }
            }
            if ($otherEditionTrialKeys -notcontains $k) {
                return $k
            }
        }
    }
    if ($ed.PSObject.Properties['DefaultTrialKey'] -and $ed.DefaultTrialKey) {
        return ([string]$ed.DefaultTrialKey).Trim().ToUpper()
    }
    return ""
}

function Resolve-SPSqlProductKey {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        [string]$ModeNumber = "2",
        [string]$OsCode = "",
        $Settings = $null,
        [string]$StateDir = ""
    )
    $edUpper = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    $modeName = ConvertTo-SPInstallModeName -ModeInput $ModeNumber
    if ($modeName -eq "complete") {
        return ""
    }
    # Express editions (SPF2010, SPF2013) use embedded Express key
    if ($edUpper -in @("SPF2010", "SPF2013")) {
        return "11111-00000-00000-00000-00000"
    }

    $cfg = $Settings
    if (-not $cfg -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfg = Get-SPInstallerSettings -StateDir $StateDir
    }
    $normOs = if (-not [string]::IsNullOrWhiteSpace($OsCode)) { Resolve-SPOsCode -OsCode $OsCode } else { "" }
    $useSqlKey = $true
    if ($cfg -and $cfg.PSObject.Properties['UseSqlProductKey'] -and $null -ne $cfg.UseSqlProductKey) {
        $useSqlKey = [bool]$cfg.UseSqlProductKey
    }
    if (-not $useSqlKey) {
        if ($normOs -eq "WIN7SP1") {
            return "00000-00000-00000-00000-00000"
        }
        return "22222-00000-00000-00000-00000"
    }

    $resolvedKey = ""
    if ($cfg -and $cfg.PSObject.Properties['EditionSqlKeys'] -and $cfg.EditionSqlKeys) {
        if ($cfg.EditionSqlKeys -is [hashtable] -and $cfg.EditionSqlKeys.ContainsKey($edUpper)) {
            $k = Format-SPProductKeyString -InputText ([string]$cfg.EditionSqlKeys[$edUpper])
            if ($k) { $resolvedKey = $k }
        } elseif ($cfg.EditionSqlKeys.PSObject.Properties[$edUpper]) {
            $k = Format-SPProductKeyString -InputText ([string]$cfg.EditionSqlKeys.$edUpper)
            if ($k) { $resolvedKey = $k }
        }
    }
    if (-not $resolvedKey -and $cfg -and $cfg.PSObject.Properties['SqlProductKey'] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.SqlProductKey)) {
        $k = Format-SPProductKeyString -InputText ([string]$cfg.SqlProductKey)
        if ($k) { $resolvedKey = $k }
    }
    if (-not $resolvedKey) {
        $resolvedKey = "22222-00000-00000-00000-00000"
    }

    # SQL Server 2014 SP3 Full on Windows 7 SP1 (SqlMajorVersion = 12) predates the free SQL 2016+/2025
    # Developer PIDs (22222-... / 33333-...) and uses 00000-00000-00000-00000-00000 for Evaluation Edition.
    if ($normOs -eq "WIN7SP1" -and $resolvedKey -in @("22222-00000-00000-00000-00000", "33333-00000-00000-00000-00000")) {
        return "00000-00000-00000-00000-00000"
    }

    # Standard Developer PID (33333-00000-00000-00000-00000) is specific to SQL Server 2025 (WS2019/WS2022/WS2025/WIN11).
    # On SQL Server 2017 (WS2012R2/WIN81) or SQL Server 2022 (WS2016/WIN10), map it transparently to 22222-00000-00000-00000-00000.
    if ($resolvedKey -eq "33333-00000-00000-00000-00000" -and (-not [string]::IsNullOrWhiteSpace($normOs))) {
        if ($normOs -in @("WIN81", "WIN10", "WS2012R2", "WS2016")) {
            return "22222-00000-00000-00000-00000"
        }
    }
    return $resolvedKey
}

function Format-SPLocalFolderPathString {
    [CmdletBinding()]
    param([string]$InputPath = "")
    if ([string]::IsNullOrWhiteSpace($InputPath)) { return "" }
    $clean = $InputPath.Trim().Trim('"').Trim("'").Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { return "" }
    $clean = $clean -replace '/', '\'
    if ($clean -match '^[A-Za-z]:\\?$') {
        return "$($clean.Substring(0, 2))\"
    }
    return $clean.TrimEnd('\')
}

function Get-SPDefaultInstallLocation {
    [CmdletBinding()]
    param([string]$EditionCode = "SPF2013")
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    if ($ed -and $ed.PSObject.Properties["DefaultInstallLocation"] -and -not [string]::IsNullOrWhiteSpace([string]$ed.DefaultInstallLocation)) {
        return ([string]$ed.DefaultInstallLocation)
    }
    $edUp = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    if ($edUp -eq "SPF2010") {
        return "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\14"
    } elseif ($edUp -eq "SPF2013") {
        return "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15"
    }
    return "C:\Program Files\Microsoft Office Servers"
}

function Get-SPDefaultDataLocation {
    [CmdletBinding()]
    param([string]$EditionCode = "SPF2013")
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    if ($ed -and $ed.PSObject.Properties["DefaultDataLocation"] -and -not [string]::IsNullOrWhiteSpace([string]$ed.DefaultDataLocation)) {
        return ([string]$ed.DefaultDataLocation)
    }
    $edUp = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpper() } else { "SPF2013" }
    switch ($edUp) {
        "SPF2010" { return "C:\Program Files\Windows SharePoint Services\14.0\Data" }
        "SPS2010" { return "C:\Program Files\Microsoft Office Servers\14.0\Data" }
        "SPF2013" { return "C:\Program Files\Windows SharePoint Services\15.0\Data" }
        "SPS2013" { return "C:\Program Files\Microsoft Office Servers\15.0\Data" }
        default   { return "C:\Program Files\Microsoft Office Servers\16.0\Data" }
    }
}

function Resolve-SPEditionInstallLocation {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        $Settings = $null,
        [string]$StateDir = ""
    )
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    $defPath = Get-SPDefaultInstallLocation -EditionCode $(if ($ed) { $ed.Code } else { $EditionCode })
    $canCust = if ($ed -and $ed.PSObject.Properties["CanCustomizeInstallLocation"]) {
        [bool]$ed.CanCustomizeInstallLocation
    } else {
        (($EditionCode.Trim().ToUpper()) -notin @("SPF2010", "SPF2013"))
    }
    if (-not $canCust) {
        return $defPath
    }

    $cfg = $Settings
    if (-not $cfg -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfg = Get-SPInstallerSettings -StateDir $StateDir
    }
    $edUpper = if ($ed -and $ed.Code) { $ed.Code.ToUpper() } else { $EditionCode.Trim().ToUpper() }
    if ($cfg -and $cfg.PSObject.Properties["EditionInstallLocations"] -and $cfg.EditionInstallLocations) {
        $cand = ""
        if ($cfg.EditionInstallLocations -is [hashtable] -and $cfg.EditionInstallLocations.ContainsKey($edUpper)) {
            $cand = Format-SPLocalFolderPathString -InputPath ([string]$cfg.EditionInstallLocations[$edUpper])
        } elseif ($cfg.EditionInstallLocations.PSObject.Properties[$edUpper]) {
            $cand = Format-SPLocalFolderPathString -InputPath ([string]$cfg.EditionInstallLocations.$edUpper)
        }
        if ($cand -match '^[A-Za-z]:\\.+') {
            return $cand
        }
    }
    if ($cfg -and $cfg.PSObject.Properties["InstallLocation"] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.InstallLocation)) {
        $candSingle = Format-SPLocalFolderPathString -InputPath ([string]$cfg.InstallLocation)
        if ($candSingle -match '^[A-Za-z]:\\.+' -and $candSingle -notmatch '(?i)\\Web Server Extensions\\1[45]$') {
            return $candSingle
        }
    }
    return $defPath
}

function Resolve-SPEditionDataLocation {
    [CmdletBinding()]
    param(
        [string]$EditionCode = "SPF2013",
        $Settings = $null,
        [string]$StateDir = ""
    )
    $ed = Get-SPEditionInfo -EditionCode $EditionCode
    $defPath = Get-SPDefaultDataLocation -EditionCode $(if ($ed) { $ed.Code } else { $EditionCode })
    $cfg = $Settings
    if (-not $cfg -and -not [string]::IsNullOrWhiteSpace($StateDir)) {
        $cfg = Get-SPInstallerSettings -StateDir $StateDir
    }
    $edUpper = if ($ed -and $ed.Code) { $ed.Code.ToUpper() } else { $EditionCode.Trim().ToUpper() }
    if ($cfg -and $cfg.PSObject.Properties["EditionDataLocations"] -and $cfg.EditionDataLocations) {
        $cand = ""
        if ($cfg.EditionDataLocations -is [hashtable] -and $cfg.EditionDataLocations.ContainsKey($edUpper)) {
            $cand = Format-SPLocalFolderPathString -InputPath ([string]$cfg.EditionDataLocations[$edUpper])
        } elseif ($cfg.EditionDataLocations.PSObject.Properties[$edUpper]) {
            $cand = Format-SPLocalFolderPathString -InputPath ([string]$cfg.EditionDataLocations.$edUpper)
        }
        if ($cand -match '^[A-Za-z]:\\.+' -and $cand.Length -lt 110) {
            return $cand
        }
    }
    if ($cfg -and $cfg.PSObject.Properties["SpEdition"] -and ([string]$cfg.SpEdition).Trim().ToUpper() -eq $edUpper) {
        if ($cfg.PSObject.Properties["DataLocation"] -and -not [string]::IsNullOrWhiteSpace([string]$cfg.DataLocation)) {
            $candSingle = Format-SPLocalFolderPathString -InputPath ([string]$cfg.DataLocation)
            if ($candSingle -match '^[A-Za-z]:\\.+' -and $candSingle.Length -lt 110) {
                return $candSingle
            }
        }
    }
    return $defPath
}







# ==============================================================================
# ATOMIC STATE HELPERS, ACCOUNTS CONFIG & PROGRESS STATE
# ==============================================================================
function Write-SPAtomicStateFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string]$Content,
        [switch]$RestrictAcl
    )
    $parentDir = Split-Path -Parent $FilePath
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
        New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction SilentlyContinue | Out-Null
    }
    $tmpPath = "$FilePath.tmp.$PID"
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($tmpPath, $Content, $utf8NoBom)
    if ($RestrictAcl -and (Get-Command Set-SPFileAdminOnlyAcl -ErrorAction SilentlyContinue)) {
        $null = Set-SPFileAdminOnlyAcl -FilePath $tmpPath
    }
    Move-Item -LiteralPath $tmpPath -Destination $FilePath -Force
    if ($RestrictAcl -and (Get-Command Set-SPFileAdminOnlyAcl -ErrorAction SilentlyContinue)) {
        $null = Set-SPFileAdminOnlyAcl -FilePath $FilePath
    }
}

function Get-SPAccountsConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$StateDir
    )
    $cfgPath = Join-Path $StateDir "sp_accounts_config.json"
    if (-not (Test-Path -LiteralPath $cfgPath)) { return $null }
    try {
        $raw = [System.IO.File]::ReadAllText($cfgPath, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
        return ($raw | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Save-SPAccountsConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$StateDir,
        [Parameter(Mandatory = $true)]$ConfigObject
    )
    $cfgPath = Join-Path $StateDir "sp_accounts_config.json"
    $json = ConvertTo-Json -InputObject $ConfigObject -Depth 6
    Write-SPAtomicStateFile -FilePath $cfgPath -Content $json -RestrictAcl
    return $cfgPath
}

function Get-SPProgressState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$StateDir
    )
    $progPath = Join-Path $StateDir "progress.json"
    if (-not (Test-Path -LiteralPath $progPath)) { return $null }
    try {
        $raw = [System.IO.File]::ReadAllText($progPath, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
        return ($raw | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Save-SPProgressState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$StateDir,
        [Parameter(Mandatory = $true)]$ProgressObject
    )
    $progPath = Join-Path $StateDir "progress.json"
    $json = ConvertTo-Json -InputObject $ProgressObject -Depth 8
    Write-SPAtomicStateFile -FilePath $progPath -Content $json
    return $progPath
}
