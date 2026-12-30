<#
.SYNOPSIS
    Active Directory environment, service accounts, install mode selection, and AutoResume step handlers.
.NOTES
    Module:   Steps.AD.ps1 (dot-sourced by Start-SPInstallerGUI.ps1)
    Encoding: UTF-8 with BOM
#>

function Get-SPHostDomainState {
    $isJoined = $false
    $domRole  = 0
    $domFqdn  = ""
    $domNb    = ""
    $compName = [string]$env:COMPUTERNAME
    try {
        $csObj = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        if ($csObj) {
            $isJoined = [bool]$csObj.PartOfDomain
            $domRole  = [int]$csObj.DomainRole
            if ($isJoined -and $csObj.Domain) { $domFqdn = [string]$csObj.Domain }
        }
    } catch {
        try {
            $csWmi = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop
            if ($csWmi) {
                $isJoined = [bool]$csWmi.PartOfDomain
                $domRole  = [int]$csWmi.DomainRole
                if ($isJoined -and $csWmi.Domain) { $domFqdn = [string]$csWmi.Domain }
            }
        } catch { $null = $_ }
    }
    $isDc = ($domRole -ge 4)
    if ($isJoined -or $isDc) {
        $candEnvDom = [string]$env:USERDOMAIN
        if ($candEnvDom -and ($candEnvDom -ine $compName) -and ($candEnvDom -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
            $domNb = $candEnvDom
        }
        if ([string]::IsNullOrWhiteSpace($domNb) -and (Get-Command Get-ADDomain -ErrorAction SilentlyContinue)) {
            try {
                $adDomObj = Get-ADDomain -ErrorAction Stop
                if ($adDomObj -and $adDomObj.NetBIOSName) { $domNb = [string]$adDomObj.NetBIOSName }
                if ([string]::IsNullOrWhiteSpace($domFqdn) -and $adDomObj -and $adDomObj.DNSRoot) { $domFqdn = [string]$adDomObj.DNSRoot }
            } catch { $null = $_ }
        }
        if ([string]::IsNullOrWhiteSpace($domNb) -and -not [string]::IsNullOrWhiteSpace($domFqdn)) {
            try {
                $ntDomObj = Get-CimInstance -ClassName Win32_NTDomain -ErrorAction Stop | Where-Object {
                    $_.DnsForestName -ieq $domFqdn -or $_.DomainName -ieq ($domFqdn.Split('.')[0])
                } | Select-Object -First 1
                if ($ntDomObj -and $ntDomObj.DomainName) { $domNb = [string]$ntDomObj.DomainName }
            } catch { $null = $_ }
        }
        if ([string]::IsNullOrWhiteSpace($domNb) -and -not [string]::IsNullOrWhiteSpace($domFqdn)) {
            $domNb = ($domFqdn.Split('.')[0]).ToUpperInvariant()
        }
    }
    return [PSCustomObject]@{
        IsDomainJoined     = ($isJoined -or $isDc)
        IsDomainController = $isDc
        DomainRole         = $domRole
        DomainFqdn         = $domFqdn
        DomainNetBios      = $domNb
        ComputerName       = $compName
    }
}

function Resolve-SPValidWindowsAccount {
    param([string]$AccountName)
    if ([string]::IsNullOrWhiteSpace($AccountName)) { return "" }
    $cand = $AccountName.Trim()
    if ($cand -like "-*") { return "" }
    $hostDom = Get-SPHostDomainState
    if ($cand -match '^\.\\(.+)$') {
        $shortInit = $matches[1]
        $cand = if ($hostDom.IsDomainController -and $hostDom.DomainNetBios) {
            "$($hostDom.DomainNetBios)\$shortInit"
        } else {
            "$env:COMPUTERNAME\$shortInit"
        }
    } elseif ($hostDom.IsDomainController -and $hostDom.DomainNetBios -and $cand -notmatch '\\') {
        $cand = "$($hostDom.DomainNetBios)\$cand"
    }
    try {
        $null = (New-Object System.Security.Principal.NTAccount($cand)).Translate([System.Security.Principal.SecurityIdentifier])
        return $cand
    } catch {
        if ($cand -match '^([^\\]+)\\(.+)$') {
            $domPart = $matches[1]
            $usrPart = $matches[2]
            if ($hostDom.IsDomainJoined -and $hostDom.DomainNetBios -and ($domPart -ine $hostDom.DomainNetBios) -and ($domPart -notin @("NT AUTHORITY", "BUILTIN"))) {
                $domCand = "$($hostDom.DomainNetBios)\$usrPart"
                try {
                    $null = (New-Object System.Security.Principal.NTAccount($domCand)).Translate([System.Security.Principal.SecurityIdentifier])
                    if ($hostDom.IsDomainController) {
                        try {
                            $wlDcFix = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
                            $curWlDcDom = (Get-ItemProperty -LiteralPath $wlDcFix -Name "DefaultDomainName" -ErrorAction SilentlyContinue).DefaultDomainName
                            if ($curWlDcDom -and ($curWlDcDom -ieq $domPart -or $curWlDcDom -ieq $env:COMPUTERNAME -or $curWlDcDom -eq ".")) {
                                Set-ItemProperty -LiteralPath $wlDcFix -Name "DefaultDomainName" -Value $hostDom.DomainNetBios -Force -ErrorAction SilentlyContinue
                            }
                        } catch { $null = $_ }
                    }
                    return $domCand
                } catch { $null = $_ }
            }
            if ((-not $hostDom.IsDomainController) -and ($domPart -ine $env:COMPUTERNAME)) {
                $localCand = "$env:COMPUTERNAME\$usrPart"
                try {
                    $null = (New-Object System.Security.Principal.NTAccount($localCand)).Translate([System.Security.Principal.SecurityIdentifier])
                    try {
                        $wlPathFix = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
                        $curWlDom = (Get-ItemProperty -LiteralPath $wlPathFix -Name "DefaultDomainName" -ErrorAction SilentlyContinue).DefaultDomainName
                        if ($curWlDom -and ($curWlDom -ieq $domPart)) {
                            Set-ItemProperty -LiteralPath $wlPathFix -Name "DefaultDomainName" -Value $env:COMPUTERNAME -Force -ErrorAction SilentlyContinue
                        }
                    } catch { $null = $_ }
                    return $localCand
                } catch { $null = $_ }
            }
        }
        return ""
    }
}

function Ensure-SPDomainControllerSearchAndWpgPermissions {
    param(
        [Parameter(Mandatory = $true)][string]$HiveVersion,
        [string]$DataDirectory = "",
        $AccountsConfig = $null,
        [string]$FarmAccount = ""
    )
    $domSt = Get-SPHostDomainState
    if (-not $domSt.IsDomainController) { return }

    try {
        $admSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
        $sysSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
        $netSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
        $locSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-19")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\LOCAL SERVICE" }

        $domainAccounts = New-Object System.Collections.Generic.List[string]
        $adminWpgAccounts = New-Object System.Collections.Generic.List[string]
        foreach ($candAdminAcc in @(
            $FarmAccount,
            $(if ($AccountsConfig) { [string]$AccountsConfig.InstallAccount } else { "" }),
            $(if ($AccountsConfig) { [string]$AccountsConfig.FarmAccount } else { "" })
        )) {
            if (-not [string]::IsNullOrWhiteSpace($candAdminAcc) -and $candAdminAcc -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
                $validAdmAcc = Resolve-SPValidWindowsAccount -AccountName $candAdminAcc
                if ($validAdmAcc) {
                    if (-not $adminWpgAccounts.Contains($validAdmAcc)) { $adminWpgAccounts.Add($validAdmAcc) }
                    if (-not $domainAccounts.Contains($validAdmAcc)) { $domainAccounts.Add($validAdmAcc) }
                }
            }
        }
        foreach ($candAcc in @(
            $(if ($AccountsConfig) { [string]$AccountsConfig.AppPoolAccount } else { "" }),
            $(if ($AccountsConfig) { [string]$AccountsConfig.ServicesAccount } else { "" }),
            $(if ($AccountsConfig) { [string]$AccountsConfig.SearchAccount } else { "" })
        )) {
            if (-not [string]::IsNullOrWhiteSpace($candAcc) -and $candAcc -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
                $validAcc = Resolve-SPValidWindowsAccount -AccountName $candAcc
                if ($validAcc -and (-not $domainAccounts.Contains($validAcc))) {
                    $domainAccounts.Add($validAcc)
                }
            }
        }

        $hasAdMod = $false
        try {
            if (Get-Module -ListAvailable -Name ActiveDirectory) {
                Import-Module ActiveDirectory -ErrorAction Stop
                $hasAdMod = $true
            }
        } catch { $null = $_ }

        foreach ($wpgName in @("WSS_WPG", "WSS_ADMIN_WPG")) {
            $wpgTargets = if ($wpgName -eq "WSS_ADMIN_WPG") { $adminWpgAccounts } else { $domainAccounts }
            foreach ($dAcc in $wpgTargets) {
                if ($hasAdMod) {
                    try {
                        $shortSam = if ($dAcc -match '^[^\\]+\\(.+)$') { $matches[1] } else { $dAcc }
                        $grpAd = Get-ADGroup -Filter "Name -eq '$wpgName'" -ErrorAction SilentlyContinue
                        if ($grpAd) {
                            Add-ADGroupMember -Identity $grpAd -Members $shortSam -ErrorAction SilentlyContinue
                        }
                    } catch { $null = $_ }
                }
                try { & net.exe localgroup "$wpgName" "$dAcc" /add 2>&1 | Out-Null } catch { $null = $_ }
            }
        }

        $aclPrincipals = @($admSidName, $sysSidName, $netSidName, $locSidName) + @($domainAccounts)
        foreach ($regTarget in @(
            "HKLM:\SOFTWARE\Microsoft\Office Server\$HiveVersion.0",
            "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$HiveVersion.0"
        )) {
            if (Test-Path -LiteralPath $regTarget) {
                try {
                    $regAcl = Get-Acl -LiteralPath $regTarget -ErrorAction Stop
                    foreach ($princ in ($aclPrincipals | Select-Object -Unique)) {
                        if ([string]::IsNullOrWhiteSpace($princ)) { continue }
                        try {
                            $rRule = New-Object System.Security.AccessControl.RegistryAccessRule($princ, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow")
                            $regAcl.AddAccessRule($rRule)
                        } catch { $null = $_ }
                    }
                    Set-Acl -LiteralPath $regTarget -AclObject $regAcl -ErrorAction SilentlyContinue
                } catch { $null = $_ }
            }
        }

        $fsTargets = New-Object System.Collections.Generic.List[string]
        if (-not [string]::IsNullOrWhiteSpace($DataDirectory)) { $fsTargets.Add($DataDirectory.TrimEnd('\')) }
        foreach ($defDir in @(
            "C:\Program Files\Microsoft Office Servers\$HiveVersion.0\Data",
            "C:\Program Files\Windows SharePoint Services\$HiveVersion.0\Data",
            "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$HiveVersion\Data"
        )) {
            if ((Test-Path -LiteralPath $defDir) -and (-not $fsTargets.Contains($defDir))) { $fsTargets.Add($defDir) }
        }
        foreach ($fsDir in $fsTargets) {
            if (Test-Path -LiteralPath $fsDir) {
                try {
                    $dAcl = Get-Acl -LiteralPath $fsDir -ErrorAction Stop
                    foreach ($princ in ($aclPrincipals | Select-Object -Unique)) {
                        if ([string]::IsNullOrWhiteSpace($princ)) { continue }
                        try {
                            $fRule = New-Object System.Security.AccessControl.FileSystemAccessRule($princ, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow")
                            $dAcl.AddAccessRule($fRule)
                        } catch { $null = $_ }
                    }
                    Set-Acl -LiteralPath $fsDir -AclObject $dAcl -ErrorAction SilentlyContinue
                } catch { $null = $_ }
            }
        }
    } catch { $null = $_ }
}

function Invoke-InstallAdEnvironmentAndAccounts {
    Write-InstallLog "Configuring Active Directory environment, KDS Root Key, service accounts, and SPNs (Single-Server Farm)..." "Info"
    $accMod = Join-Path $ScriptDir "scripts\modules\SPInstaller.Accounts.ps1"
    if (-not (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue)) {
        if (Test-Path -LiteralPath $accMod) {
            . $accMod
        } else {
            throw "Accounts & Kerberos/NTLM backend module not found: $accMod"
        }
    }

    $accCfg = try { Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3" } catch { Get-SPAccountsConfiguration }
    $domStAd = Get-SPHostDomainState
    $isDomainJoined = [bool]$domStAd.IsDomainJoined
    $domainRole = [int]$domStAd.DomainRole

    $shouldPromoteDc = $false
    if (-not $isDomainJoined) {
        if ($accCfg -and $accCfg.PSObject.Properties['PromoteToDcInMode3']) {
            $shouldPromoteDc = [bool]$accCfg.PromoteToDcInMode3
        } elseif ($accCfg -and $accCfg.PSObject.Properties['InstallLocalAdIfWorkgroup']) {
            $shouldPromoteDc = [bool]$accCfg.InstallLocalAdIfWorkgroup
        } else {
            $shouldPromoteDc = $true
        }
    }

    $adFeatures = if ($isDomainJoined -and ($domainRole -lt 4)) {
        @('RSAT-AD-Tools', 'RSAT-AD-PowerShell', 'RSAT-ADDS')
    } else {
        @('AD-Domain-Services', 'DNS', 'RSAT-AD-Tools', 'RSAT-AD-PowerShell', 'RSAT-ADDS', 'RSAT-DNS-Server')
    }

    if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
        $missingAd = @(Get-WindowsFeature -Name $adFeatures -ErrorAction SilentlyContinue | Where-Object { -not $_.Installed })
        if ($missingAd.Count -gt 0) {
            Write-InstallLog "Installing Active Directory / DNS / RSAT management tools: $($missingAd.Name -join ', ')..." "Info"
            $cbsMonAdEnv = New-CbsLogMonitorState -TaskLabel "AD DS, DNS & RSAT management tools"
            $missingAdCsv = ($missingAd.Name | ForEach-Object { "'$_'" }) -join ','
            $psCmdAd = "`$res = Install-WindowsFeature -Name @($missingAdCsv) -IncludeManagementTools -ErrorAction Stop; if (-not `$res.Success) { exit 1 }; if (`$res.RestartNeeded -eq 'Yes') { exit 3010 }; exit 0"
            $pFeatAd = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", $psCmdAd) -WindowStyle Hidden -PassThru
            while (-not $pFeatAd.HasExited) {
                Update-CbsLogMonitor -State $cbsMonAdEnv
                Wait-SPGuiResponsive -Milliseconds 250
            }
            Update-CbsLogMonitor -State $cbsMonAdEnv
            if ($pFeatAd.ExitCode -notin @(0, 3010)) {
                throw "Failed to install AD-Domain-Services / DNS / RSAT features (ExitCode: $($pFeatAd.ExitCode))."
            }
            $script:CachedWinFeatures = $null
            if ($script:GUIController) { $script:GUIController.SetSubProgress(40.0, "Active Directory / RSAT features installed.") }
            Write-InstallLog "Active Directory / RSAT features installed successfully." "Success"
        } else {
            Write-InstallLog "Active Directory / RSAT features are already installed." "Success"
        }
    }

    if ((-not $isDomainJoined) -and $shouldPromoteDc) {
        $domainFqdn = if ($accCfg.DomainFqdn -and $accCfg.DomainFqdn -match '\.') {
            $accCfg.DomainFqdn.Trim()
        } elseif ($accCfg.DomainFqdn) {
            "$($accCfg.DomainFqdn.Trim().ToLower()).local"
        } else {
            "$($env:COMPUTERNAME.ToLower()).local"
        }
        $netBios = if ($accCfg.DomainNetBios) {
            $accCfg.DomainNetBios.Trim().ToUpper()
        } else {
            ($domainFqdn -split '\.')[0].ToUpper()
        }
        if ($netBios.Length -gt 15) { $netBios = $netBios.Substring(0, 15) }
        if ($netBios -ieq $env:COMPUTERNAME) {
            $compShort = ($env:COMPUTERNAME -replace '[^A-Za-z0-9]', '').ToUpperInvariant()
            if ($compShort.Length -gt 11) { $compShort = $compShort.Substring($compShort.Length - 11) }
            $netBios = "${compShort}DOM"
            $domainFqdn = "$($netBios.ToLowerInvariant()).local"
        }
        try {
            $nbtOut = (& "$env:SystemRoot\System32\nbtstat.exe" -a $netBios 2>$null) -join "`n"
            if ($nbtOut -match '<(00|1C|1B)>\s+UNIQUE|<(00|1C)>\s+GROUP') {
                $baseNb = ($netBios -replace '\d+$', '')
                if ([string]::IsNullOrWhiteSpace($baseNb)) { $baseNb = "SPFARM" }
                if ($baseNb.Length -gt 13) { $baseNb = $baseNb.Substring(0, 13) }
                $pickedUniqueNb = ""
                for ($nbIdx = 2; $nbIdx -le 99; $nbIdx++) {
                    $candNb = "$baseNb$nbIdx"
                    if ($candNb.Length -gt 15) { $candNb = $candNb.Substring(0, 15) }
                    if ($candNb -ieq $env:COMPUTERNAME) { continue }
                    $candOut = try { (& "$env:SystemRoot\System32\nbtstat.exe" -a $candNb 2>$null) -join "`n" } catch { "" }
                    if ($candOut -notmatch '<(00|1C|1B)>\s+UNIQUE|<(00|1C)>\s+GROUP') {
                        $pickedUniqueNb = $candNb
                        break
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($pickedUniqueNb)) {
                    $netBios = $pickedUniqueNb
                } else {
                    $netBios = "${baseNb}$(Get-Random -Minimum 10 -Maximum 99)"
                    if ($netBios.Length -gt 15) { $netBios = $netBios.Substring(0, 15) }
                }
                $domainFqdn = "$($netBios.ToLowerInvariant()).local"
                Write-InstallLog "Detected active NetBIOS domain collision on local subnet; using unique forest '$domainFqdn' (NetBIOS: '$netBios')." "Warning"
            }
        } catch { $null = $_ }

        # Always persist sp_accounts_config.json with the resolved AD forest/NetBIOS & Mode 3 before promoting to DC
        if ($accCfg) {
            $accCfg.InstallMode = "3"
            $accCfg.PromoteToDcInMode3 = $true
            $accCfg.DomainFqdn = $domainFqdn
            $accCfg.DomainNetBios = $netBios
            foreach ($acctProp in @('InstallAccount', 'FarmAccount', 'AppPoolAccount', 'ServicesAccount', 'SearchAccount', 'CrawlAccount', 'SqlEngineAccount', 'SqlAgentAccount')) {
                if ($accCfg.PSObject.Properties[$acctProp]) {
                    $curAccVal = [string]$accCfg.$acctProp
                    $shortPart = if ($curAccVal -match '^[^\\]+\\(.+)$') { $matches[1] } elseif (-not [string]::IsNullOrWhiteSpace($curAccVal)) { $curAccVal } else { "" }
                    if ($shortPart) { $accCfg.$acctProp = "$netBios\$shortPart" }
                }
            }
            try { $null = Save-SPAccountsConfiguration -RootPath $ScriptDir -ConfigObject $accCfg } catch { $null = $_ }
        }

        # Preserve single-label SMB source host resolution across AD DNS transition
        try {
            $netSrcCandidate = if (-not [string]::IsNullOrWhiteSpace($script:NetworkSourceRoot)) { $script:NetworkSourceRoot } else { "" }
            if ([string]::IsNullOrWhiteSpace($netSrcCandidate)) {
                $sDrive = Get-PSDrive -Name "S" -ErrorAction SilentlyContinue
                if ($sDrive -and $sDrive.DisplayRoot) { $netSrcCandidate = [string]$sDrive.DisplayRoot }
            }
            if ($netSrcCandidate -match '^\\\\([^\\\/]+)\\') {
                $smbHost = $matches[1].Trim()
                if ($smbHost -notmatch '^\d+\.\d+\.\d+\.\d+$' -and $smbHost -notmatch ':') {
                    $smbIps = @([System.Net.Dns]::GetHostAddresses($smbHost) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork })
                    if ($smbIps.Count -gt 0) {
                        $smbIpStr = $smbIps[0].IPAddressToString
                        $hostsFile = "$env:SystemRoot\System32\drivers\etc\hosts"
                        $hostsRaw = if (Test-Path -LiteralPath $hostsFile) { Get-Content -LiteralPath $hostsFile -Raw -ErrorAction SilentlyContinue } else { "" }
                        $escapedHost = [regex]::Escape($smbHost)
                        if ($hostsRaw -notmatch "(?im)^\s*\d+\.\d+\.\d+\.\d+\s+$escapedHost(\s|$)") {
                            Add-Content -LiteralPath $hostsFile -Value "`r`n$smbIpStr`t$smbHost" -Encoding ASCII -Force -ErrorAction SilentlyContinue
                            Write-InstallLog "Pinned SMB source host '$smbHost' ($smbIpStr) in hosts file before AD DNS transition." "Info"
                        }
                    }
                }
            }
        } catch { $null = $_ }

        $safePassPlain = if ($accCfg.PSObject.Properties['SafeModePassword'] -and -not [string]::IsNullOrWhiteSpace($accCfg.SafeModePassword)) {
            $accCfg.SafeModePassword
        } elseif ($accCfg.PSObject.Properties['SafeModeAdminPass'] -and -not [string]::IsNullOrWhiteSpace($accCfg.SafeModeAdminPass)) {
            $accCfg.SafeModeAdminPass
        } elseif (-not [string]::IsNullOrWhiteSpace($accCfg.AccountPassword)) {
            $accCfg.AccountPassword
        } else {
            'Pa$$w0rd!'
        }
        if ($safePassPlain.Length -lt 8 -or $safePassPlain -notmatch '[A-Z]' -or $safePassPlain -notmatch '[a-z]' -or $safePassPlain -notmatch '\d') {
            $safePassPlain = 'Pa$$w0rd!'
        }
        $secSafePass = ConvertTo-SecureString $safePassPlain -AsPlainText -Force

        Write-InstallLog "Server is currently in a Workgroup. Promoting server to Domain Controller for forest '$domainFqdn' (NetBIOS: '$netBios')..." "Warning"
        if ($script:GUIController) {
            $script:GUIController.SetSubProgressMarquee("Promoting server to Active Directory Domain Controller ($domainFqdn)...")
        }

        Import-Module ADDSDeployment -ErrorAction Stop
        $prevAccountLower = if (-not [string]::IsNullOrWhiteSpace($detectedUser)) { $detectedUser.Trim().ToLower() } else { "" }
        $currShortAdmin = if ($detectedUser -match '^[^\\]+\\(.+)$') {
            $matches[1].Trim()
        } elseif (-not [string]::IsNullOrWhiteSpace($detectedUser)) {
            $detectedUser.Trim()
        } else {
            "Administrator"
        }
        $targetResumeAdmin = "$netBios\$currShortAdmin"
        $targetFarmAcct = if ($accCfg -and -not [string]::IsNullOrWhiteSpace($accCfg.FarmAccount)) { [string]$accCfg.FarmAccount } else { "$netBios\sp-farm" }
        $targetFarmPwd  = if ($accCfg -and -not [string]::IsNullOrWhiteSpace($accCfg.AccountPassword)) { [string]$accCfg.AccountPassword } else { "q1!" }
        $targetPhrase   = if ($accCfg -and -not [string]::IsNullOrWhiteSpace($accCfg.FarmPassphrase)) { [string]$accCfg.FarmPassphrase } else { 'Pa$$w0rd' }
        $targetSqlAlias = "sql-server (localhost\SHAREPOINT)"

        $syncDcAutoResumeState = {
            $script:detectedUser = $targetResumeAdmin
            if ($script:GUIController) {
                $script:GUIController.IsDomainJoined = $true
                $script:GUIController.IsDomainController = $true
                $script:GUIController.DetectedDomainFqdn = $domainFqdn
                $script:GUIController.DetectedDomainNetBios = $netBios
                $script:GUIController.CurrentAccount = $targetResumeAdmin
                if ($script:GUIController.EulaAcceptedUsers -and $prevAccountLower -and $script:GUIController.EulaAcceptedUsers.ContainsKey($prevAccountLower)) {
                    $script:GUIController.EulaAcceptedUsers[$targetResumeAdmin.ToLower()] = $script:GUIController.EulaAcceptedUsers[$prevAccountLower]
                }
                $script:GUIController.SyncAutoLogonRegistry()
                $script:GUIController.RefreshModeAndBadges()
            }
            Register-RunOnceResume -TargetUser $targetResumeAdmin
            try {
                $origFileDc = Join-Path $StateDir "original_user.txt"
                [System.IO.File]::WriteAllText($origFileDc, $targetResumeAdmin, [System.Text.Encoding]::UTF8)
                @("3", $targetSqlAlias, $targetFarmAcct, $targetFarmPwd, $targetPhrase) | Out-File -FilePath $InstallModeFile -Encoding UTF8 -Force
                if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                    $curSetDc = Get-SPInstallerSettings -StateDir $StateDir
                    $eulaMapDc = @{}
                    if ($curSetDc -and $curSetDc.PSObject.Properties["EulaAcceptedUsers"] -and $curSetDc.EulaAcceptedUsers) {
                        if ($curSetDc.EulaAcceptedUsers -is [hashtable]) {
                            foreach ($ek in $curSetDc.EulaAcceptedUsers.Keys) { $eulaMapDc[[string]$ek] = [string]$curSetDc.EulaAcceptedUsers[$ek] }
                        } else {
                            foreach ($ep in $curSetDc.EulaAcceptedUsers.PSObject.Properties) { $eulaMapDc[[string]$ep.Name] = [string]$ep.Value }
                        }
                    }
                    $tsEulaDc = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                    if ($eulaMapDc.Count -gt 0 -or ($curSetDc -and $curSetDc.EulaAccepted)) {
                        $eulaMapDc[$targetResumeAdmin.ToLower()] = $tsEulaDc
                    }
                    $compatMapDc = @{}
                    if ($curSetDc -and $curSetDc.PSObject.Properties["CompatPatchConsentUsers"] -and $curSetDc.CompatPatchConsentUsers) {
                        if ($curSetDc.CompatPatchConsentUsers -is [hashtable]) {
                            foreach ($ck in $curSetDc.CompatPatchConsentUsers.Keys) { $compatMapDc[[string]$ck] = [string]$curSetDc.CompatPatchConsentUsers[$ck] }
                        } else {
                            foreach ($cp in $curSetDc.CompatPatchConsentUsers.PSObject.Properties) { $compatMapDc[[string]$cp.Name] = [string]$cp.Value }
                        }
                    }
                    if ($compatMapDc.Count -gt 0 -or ($curSetDc -and $curSetDc.PSObject.Properties["CompatPatchConsentAccepted"] -and $curSetDc.CompatPatchConsentAccepted)) {
                        $compatMapDc[$targetResumeAdmin.ToLower()] = $tsEulaDc
                    }
                    $updDc = @{
                        InstallMode             = "3"
                        OriginalUser            = $targetResumeAdmin
                        SqlServer               = $targetSqlAlias
                        FarmUser                = $targetFarmAcct
                        FarmPassword            = $targetFarmPwd
                        FarmPassphrase          = $targetPhrase
                        EulaAcceptedUsers       = $eulaMapDc
                        CompatPatchConsentUsers = $compatMapDc
                    }
                    if ($curSetDc -and $curSetDc.EulaAccepted) {
                        $updDc["EulaAcceptedBy"] = $targetResumeAdmin
                    }
                    if ($curSetDc -and $curSetDc.PSObject.Properties["CompatPatchConsentAccepted"] -and $curSetDc.CompatPatchConsentAccepted) {
                        $updDc["CompatPatchConsentBy"] = $targetResumeAdmin
                    }
                    $null = Save-SPInstallerSettings -StateDir $StateDir -Updates $updDc
                }
                $alDcFile = Join-Path $StateDir "autologon.json"
                if (Test-Path -LiteralPath $alDcFile -ErrorAction SilentlyContinue) {
                    $alDcObj = Get-Content -LiteralPath $alDcFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue | ConvertFrom-Json -ErrorAction SilentlyContinue
                    if ($alDcObj) {
                        $alDcProt = if ($alDcObj.PSObject.Properties["protectedPassword"] -and $null -ne $alDcObj.protectedPassword) { [string]$alDcObj.protectedPassword } else { "" }
                        $alDcState = @{
                            enabled              = [bool]$alDcObj.enabled
                            account              = $targetResumeAdmin
                            passwordUpdatedAtUtc = [string]$alDcObj.passwordUpdatedAtUtc
                            protectedPassword    = $alDcProt
                        }
                        [System.IO.File]::WriteAllText($alDcFile, ($alDcState | ConvertTo-Json -Depth 2), [System.Text.Encoding]::UTF8)
                        if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                            Set-SPPrivateStateFileAcl -FilePath $alDcFile
                        }
                    }
                }
            } catch { $null = $_ }
        }
        & $syncDcAutoResumeState

        $addsCmd = Get-Command Install-ADDSForest -ErrorAction Stop
        $addsParams = @{
            DomainName                    = $domainFqdn
            DomainNetbiosName             = $netBios
            SafeModeAdministratorPassword = $secSafePass
            InstallDns                    = $true
            NoRebootOnCompletion          = $true
            Force                         = $true
            ErrorAction                   = 'Stop'
        }
        if ($addsCmd.Parameters.ContainsKey('ForestMode') -and $addsCmd.Parameters.ContainsKey('DomainMode')) {
            # Windows Server 2012 R2 (Build 9600) supports up to 'Win2012R2'; WS2016-WS2025 (Build >= 14393) use 'WinThreshold'
            $targetAdLevel = if ($initOsBuild -lt 14393) { 'Win2012R2' } else { 'WinThreshold' }
            $addsParams['ForestMode'] = $targetAdLevel
            $addsParams['DomainMode'] = $targetAdLevel
        }
        if ($initOsBuild -ge 26100 -and $addsCmd.Parameters.ContainsKey('SkipPreChecks')) {
            $addsParams['SkipPreChecks'] = $true
        }
        Install-ADDSForest @addsParams
        & $syncDcAutoResumeState

        Write-InstallLog "AD DS Forest '$domainFqdn' created successfully. Server restart is required to complete Domain Controller promotion." "Warning"
        Set-PendingRebootMarker -Reason "AD DS Domain Controller Promotion ($domainFqdn)"
        if ($script:GUIController -and $script:GUIController.Form.Visible) {
            if ($script:GUIController.PSObject.Methods["ArmOneShotWinlogonAutoLogon"]) {
                if ($script:GUIController.ArmOneShotWinlogonAutoLogon($false, $netBios, $currShortAdmin)) {
                    $script:GUIController.KeepArmedAutoLogonOnClose = $true
                    Write-InstallLog "[SECURITY] Armed one-time Windows AutoAdminLogon (AutoLogonCount=1) for '$targetResumeAdmin' immediately before DC promotion restart." "Info"
                }
            }
            Write-InstallLog "Initiating system restart after AD DS Domain Controller promotion..." "Warning"
            if ($script:InstallMutex) {
                try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
                try { $script:InstallMutex.Dispose() } catch { $null = $_ }
                $script:InstallMutex = $null
            }
            Restart-Computer -Force
            exit 0
        }
        return $true
    }

    if ($isDomainJoined -or $domainRole -ge 4) {
        if ($domainRole -ge 4) {
            Write-InstallLog "Waiting for local Domain Controller services (NTDS, DNS, Netlogon, ADWS) to become ready..." "Info"
            $dcWaitStart = [datetime]::Now
            while ((([datetime]::Now) - $dcWaitStart).TotalSeconds -lt 90) {
                $allDcRunning = $true
                foreach ($dcSvcName in @("NTDS", "DNS", "Netlogon", "ADWS")) {
                    $dcSvc = Get-Service -Name $dcSvcName -ErrorAction SilentlyContinue
                    if ($dcSvc -and $dcSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                        try { Start-Service -Name $dcSvcName -ErrorAction SilentlyContinue } catch { $null = $_ }
                        $allDcRunning = $false
                    }
                }
                if ($allDcRunning) {
                    $adDomReady = try { Import-Module ActiveDirectory -ErrorAction Stop; Get-ADDomain -ErrorAction Stop } catch { $null }
                    if ($adDomReady) { break }
                }
                Wait-SPGuiResponsive -Milliseconds 1000
            }
        }
        $accCfg = try { Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3" } catch { $accCfg }
        if ($accCfg) {
            $accCfg.InstallMode = "3"
            try { $null = Save-SPAccountsConfiguration -RootPath $ScriptDir -ConfigObject $accCfg } catch { $null = $_ }
        }
        Write-InstallLog "Provisioning Active Directory service accounts, KDS Root Key, Local Administrators, LoopbackCheck, and SPNs..." "Info"
        if ($script:GUIController) {
            $script:GUIController.SetSubProgressMarquee("Provisioning AD service accounts, KDS Root Key, and SPNs...")
        }
        $provLogs = @(Invoke-SPProvisionAccountsAndSpns -Config $accCfg -StateDir $StateDir)
        $provErrs = New-Object System.Collections.Generic.List[string]
        foreach ($pl in $provLogs) {
            if ($pl -match '^\[ERR\]') {
                $provErrs.Add([string]$pl)
                Write-InstallLog $pl "Error"
            } else {
                Write-InstallLog $pl "Info"
            }
        }
        if ($accCfg -and -not [string]::IsNullOrWhiteSpace([string]$accCfg.FarmAccount)) {
            $resolvedFarmChk = Resolve-SPValidWindowsAccount -AccountName ([string]$accCfg.FarmAccount)
            if ([string]::IsNullOrWhiteSpace($resolvedFarmChk)) {
                $provErrs.Add("Critical SharePoint Farm account '$($accCfg.FarmAccount)' could not be resolved in Active Directory after provisioning.")
            }
        }
        if ($accCfg -and [bool]$accCfg.UseSqlGmsa -and -not [string]::IsNullOrWhiteSpace([string]$accCfg.SqlEngineAccount)) {
            $resolvedGmsaChk = Resolve-SPValidWindowsAccount -AccountName ([string]$accCfg.SqlEngineAccount)
            if ([string]::IsNullOrWhiteSpace($resolvedGmsaChk)) {
                $provErrs.Add("SQL Server gMSA account '$($accCfg.SqlEngineAccount)' could not be resolved in Active Directory after provisioning.")
            }
        }
        if ($provErrs.Count -gt 0) {
            throw ("Active Directory service account provisioning failed: " + ($provErrs -join " | "))
        }
        # Synchronize install_mode.txt & GUI controller if FarmUser still referenced a pre-promotion local machine account
        try {
            $curModeLinesAd = if (Test-Path -LiteralPath $InstallModeFile) { try { [System.IO.File]::ReadAllLines($InstallModeFile, [System.Text.Encoding]::UTF8) } catch { @() } } else { @() }
            $curFarmUsrAd = if ($curModeLinesAd.Count -gt 2) { $curModeLinesAd[2].Trim() } else { "" }
            if ([string]::IsNullOrWhiteSpace($curFarmUsrAd) -or $curFarmUsrAd -eq "NT AUTHORITY\NetworkService" -or $curFarmUsrAd -match '^(?:\.|' + [regex]::Escape([string]$env:COMPUTERNAME) + ')\\') {
                $updSrvAd = if ($curModeLinesAd.Count -gt 1 -and -not [string]::IsNullOrWhiteSpace($curModeLinesAd[1])) { $curModeLinesAd[1].Trim() } else { "sql-server (localhost\SHAREPOINT)" }
                $updUsrAd = [string]$accCfg.FarmAccount
                $updPwdAd = if ($curModeLinesAd.Count -gt 3 -and -not [string]::IsNullOrWhiteSpace($curModeLinesAd[3])) { [string]$curModeLinesAd[3] } else { [string]$accCfg.AccountPassword }
                $updPhrAd = if ($curModeLinesAd.Count -gt 4 -and -not [string]::IsNullOrWhiteSpace($curModeLinesAd[4])) { [string]$curModeLinesAd[4] } else { [string]$accCfg.FarmPassphrase }
                @("3", $updSrvAd, $updUsrAd, $updPwdAd, $updPhrAd) | Out-File -FilePath $InstallModeFile -Encoding UTF8 -Force
                if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                    $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{
                        InstallMode    = "3"
                        SqlServer      = $updSrvAd
                        FarmUser       = $updUsrAd
                        FarmPassword   = $updPwdAd
                        FarmPassphrase = $updPhrAd
                    }
                }
            }
            if ($script:GUIController) {
                $script:GUIController.RefreshDomainStatus()
                $script:GUIController.RefreshModeAndBadges()
            }
        } catch { $null = $_ }
        Set-Content -Path (Join-Path $StateDir "adds_environment.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
        Write-InstallLog "Active Directory environment, service accounts, and SPNs configured successfully." "Success"
    } else {
        Write-InstallLog "Server is in Workgroup and local AD DS installation was not enabled. Skipping AD provisioning." "Warning"
        Set-Content -Path (Join-Path $StateDir "adds_environment.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
    }
    return $true
}

function Invoke-ChooseInstallMode {
    if (-not (Test-Path $InstallModeFile)) {
        # Check if mode was already selected in download options
        $dlOptFile = Join-Path $StateDir "download_options.json"
        $preselectedMode = "3"
        if (Test-Path $dlOptFile) {
            try {
                $opts = Get-Content -LiteralPath $dlOptFile -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($opts.Architecture) { $preselectedMode = [string]$opts.Architecture }
            } catch { $null = $_ }
        }
        Write-InstallLog "Waiting for installation architecture selection in dialog window (default: mode $preselectedMode)..." "Info"
        if ($script:GUIController) { $script:GUIController.SetSubProgressMarquee("Waiting for installation architecture selection...") }
        $targetComp = "localhost\SHAREPOINT"
        $defaultCompleteSrv = "sql-server ($targetComp)"
        $guiConfig = Show-InstallModeDialog -DefaultMode $preselectedMode -DefaultServer $defaultCompleteSrv -DefaultUser $detectedUser -OriginalUser $detectedUser -DefaultLanguage $script:CurrentSelectedLanguage
        if ($guiConfig -and $guiConfig.Action -eq "OK") {
            $installMode = $guiConfig.InstallMode
            $farmName = $guiConfig.SqlTarget
            $farmAccount = $guiConfig.FarmAccount
            $farmPass = $guiConfig.FarmPassword
            $farmPassphrase = $guiConfig.FarmPassphrase
            $lang = if ($guiConfig.Language) { $guiConfig.Language } else { $script:CurrentSelectedLanguage }
            @($installMode, $farmName, $farmAccount, $farmPass, $farmPassphrase) | Out-File -FilePath $InstallModeFile -Encoding UTF8
            $lang | Out-File -FilePath $script:InstallLanguageFile -Encoding UTF8 -Force
            $script:CurrentSelectedLanguage = $lang
            $script:CurrentSelectedModeNumber = $installMode
            $script:CurrentSelectedMode = switch ($installMode) {
                "1" { "complete" }
                "2" { "stand-alone" }
                "3" { "single-server-farm" }
            }
            if ($script:GUIController) {
                $script:GUIController.SetMode($installMode)
                $script:GUIController.SetLanguage($lang)
            }
            Write-InstallLog "Selected architecture mode: $script:CurrentSelectedMode ($installMode), language: $script:CurrentSelectedLanguage." "Success"
            return $true
        }
        elseif ($guiConfig -and $guiConfig.Action -eq "Logoff") {
            Register-RunOnceResume
            throw "User logged off to apply identity changes."
        }
        else {
            throw "Installation mode selection was cancelled."
        }
    }
    else {
        $cfg = Get-Content $InstallModeFile -ErrorAction SilentlyContinue
        if ($cfg -and $cfg.Count -gt 0) {
            $script:CurrentSelectedMode = switch ($cfg[0].Trim()) {
                "1" { "complete" }
                "2" { "stand-alone" }
                "3" { "single-server-farm" }
                default { "single-server-farm" }
            }
        }
        Write-InstallLog "Installation mode has already been selected ($script:CurrentSelectedMode)." "Success"
        return $true
    }
}

function Show-SharePointConfigDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'DefaultPassphrase')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
    param(
        [string]$InstallMode,
        [string]$DefaultServer,
        [string]$DefaultDatabase = "SharePoint_Config",
        [string]$DefaultAdminDb = "SharePoint_AdminContent",
        [string]$DefaultUser = '.\Administrator',
        [string]$DefaultPass = 'q1!',
        [string]$DefaultPassphrase = 'Pa$$w0rd',
        [string]$DefaultAuth = "NTLM",
        [int]$DefaultPort = 8080,
        [string]$DefaultDataLocation = "C:\Program Files\Microsoft Office Servers\15.0\Data",
        [string]$SaveConfigPath = "",
        [string]$UiLanguage = "",
        [string]$EditionCode = "",
        [string]$DefaultServerRole = "",
        [Nullable[bool]]$ExistingFarmDetected = $null,
        [string]$LogDir = "",
        [switch]$PreConfigMode
    )

    $toolsDir = Join-Path $ScriptDir "scripts"
    $stepsParentDir = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { "" }
    $wizardScript = if ($stepsParentDir -and (Test-Path (Join-Path $stepsParentDir "Show-SPConfigWizard.ps1"))) {
        Join-Path $stepsParentDir "Show-SPConfigWizard.ps1"
    } elseif (Test-Path (Join-Path $toolsDir "Show-SPConfigWizard.ps1")) {
        Join-Path $toolsDir "Show-SPConfigWizard.ps1"
    } else {
        Join-Path $ScriptDir "Show-SPConfigWizard.ps1"
    }
    if (Test-Path $wizardScript) {
        return & $wizardScript @PSBoundParameters
    }
    else {
        Write-InstallLog "Configuration wizard tool not found at $wizardScript!" "Error"
        return @{ Action = "Cancel" }
    }
}

function Show-InstallModeDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'DefaultPassphrase')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
    param(
        [string]$DefaultMode = "3",
        [string]$DefaultServer = "",
        [string]$DefaultUser = "",
        [string]$DefaultPass = "q1!",
        [string]$DefaultPassphrase = 'Pa$$w0rd',
        [string]$OriginalUser = "",
        [string]$DefaultLanguage = ""
    )

    $toolsDir = Join-Path $ScriptDir "scripts"
    $stepsParentDir = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { "" }
    $unifiedGuiScript = if ($stepsParentDir -and (Test-Path (Join-Path $stepsParentDir "Show-SPInstallerGUI.ps1"))) {
        Join-Path $stepsParentDir "Show-SPInstallerGUI.ps1"
    } elseif (Test-Path (Join-Path $toolsDir "Show-SPInstallerGUI.ps1")) {
        Join-Path $toolsDir "Show-SPInstallerGUI.ps1"
    } else {
        Join-Path $ScriptDir "Show-SPInstallerGUI.ps1"
    }
    if (Test-Path $unifiedGuiScript) {
        $langToPass = if (-not [string]::IsNullOrWhiteSpace($DefaultLanguage)) { $DefaultLanguage } else { $script:CurrentSelectedLanguage }
        & $unifiedGuiScript -InitialTab "Mode" -InitialMode $DefaultMode -InitialLanguage $langToPass
        $st = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) { Get-SPInstallerSettings -StateDir $StateDir -ForceReload } else { $null }
        if ($st -and $st.InstallMode) {
            return [PSCustomObject]@{
                Action         = "OK"
                InstallMode    = [string]$st.InstallMode
                SqlTarget      = if ($st.SqlTarget) { [string]$st.SqlTarget } else { $DefaultServer }
                FarmAccount    = if ($st.FarmUser) { [string]$st.FarmUser } else { $DefaultUser }
                FarmPassword   = $DefaultPass
                FarmPassphrase = $DefaultPassphrase
                Language       = if ($st.UiLanguage) { [string]$st.UiLanguage } else { $langToPass }
            }
        }
        return $null
    }
    else {
        Write-InstallLog "File not found: $unifiedGuiScript." "Warning"
        return $null
    }
}

function Register-RunOnceResume {
    param(
        [string]$TargetUser = "",
        [switch]$KeepAdminRelog
    )
    $userForResume = if (-not [string]::IsNullOrWhiteSpace($TargetUser)) {
        $TargetUser.Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($detectedUser)) {
        $detectedUser.Trim()
    } else {
        try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
    }

    if (-not $KeepAdminRelog) {
        try {
            $adminRelogClean = Join-Path $StateDir "admin_relog.txt"
            if (Test-Path -LiteralPath $adminRelogClean) {
                Remove-Item -LiteralPath $adminRelogClean -Force -ErrorAction SilentlyContinue
            }
            if (-not (Test-Path $StateDir)) { New-Item -ItemType Directory -Path $StateDir -Force | Out-Null }
            [System.IO.File]::WriteAllText($script:ResumePipelineFlagFile, (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), [System.Text.Encoding]::UTF8)
        } catch { $null = $_ }
    }

    $localResumeRoot = Get-InstallerLocalDesktopRoot -UserHint $userForResume
    $targetMainScript = Join-Path $localResumeRoot "install-sp.ps1"
    if (-not (Test-Path -LiteralPath $targetMainScript -ErrorAction SilentlyContinue)) {
        $targetMainScript = Join-Path $ScriptDir "install-sp.ps1"
    }

    if (Get-Command Register-SPAutoResume -ErrorAction SilentlyContinue) {
        $regRes = Register-SPAutoResume -TargetScriptPath $targetMainScript -TaskUser $userForResume -StateDir $StateDir -NetworkSourceRoot $script:NetworkSourceRoot -Language $script:CurrentSelectedLanguage
        Write-InstallLog "Registered automatic installer resume (ScheduledTask=$($regRes.ScheduledTask), RunOnce=$($regRes.RegistryKeys), Startup=$($regRes.StartupCmd)) for user '$userForResume'." "Info"
    }
}

function Remove-RunOnceResume {
    param([switch]$KeepScheduledTask)
    if (Get-Command Unregister-SPAutoResume -ErrorAction SilentlyContinue) {
        Unregister-SPAutoResume -KeepScheduledTask:$KeepScheduledTask
    }
}
