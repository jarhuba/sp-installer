<#
.SYNOPSIS
    Verified HTTP downloader, 7-Zip bootstrap, and DL directory hygiene helpers.

.NOTES
    Module:   SPInstaller.Download.ps1
    Encoding: UTF-8 with BOM
#>

function Remove-SPNonCatalogItemsFromDl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$DlDir,
        [Parameter(Mandatory = $false)][array]$CatalogItems = @()
    )

    $removed = New-Object System.Collections.Generic.List[string]
    if (-not (Test-Path -LiteralPath $DlDir -ErrorAction SilentlyContinue)) {
        return $removed
    }

    $allowedFiles = @{}
    $allowedFiles[".gitkeep"] = $true
    $allowedFiles["7z2607-x64.exe"] = $true
    $allowedFiles["ulsviewer.zip"] = $true
    $allowedFiles["ubersrv_1.cab"] = $true
    $allowedFiles["ubersrv_2.cab"] = $true
    $allowedFiles["ubersrv2013-kb5002381-fullfile-x64-glb.exe"] = $true
    $allEditionCatalogItems = New-Object System.Collections.Generic.List[object]
    if ($CatalogItems) {
        foreach ($ci in $CatalogItems) {
            if ($ci) { $allEditionCatalogItems.Add($ci) }
        }
    }
    try {
        $candCfgDir = Join-Path (Split-Path -Parent $DlDir) "config"
        if (-not (Test-Path -LiteralPath $candCfgDir -ErrorAction SilentlyContinue) -and $PSScriptRoot) {
            $candCfgDir = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) "config"
        }
        if ((Test-Path -LiteralPath $candCfgDir -ErrorAction SilentlyContinue) -and (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue)) {
            foreach ($maniItem in @(Get-SPLinksManifestItems -ConfigDir $candCfgDir -IncludeAllEditions)) {
                if ($maniItem) { $allEditionCatalogItems.Add($maniItem) }
            }
        }
    } catch { $null = $_ }

    $hasPrereqItems = $false
    foreach ($it in $allEditionCatalogItems) {
        if (-not $it) { continue }
        if ($it.PSObject.Properties["category"] -and [string]$it.category -like "prereq-SP_*") {
            $hasPrereqItems = $true
        }
        $fn = if ($it.PSObject.Properties["downloadFileName"] -and $it.downloadFileName) {
            [string]$it.downloadFileName
        } elseif ($it.PSObject.Properties["File"] -and $it.File) {
            [string]$it.File
        } else {
            ""
        }
        if (-not [string]::IsNullOrWhiteSpace($fn)) {
            $allowedFiles[$fn.ToLower()] = $true
        }
    }

    # Allowed directory names inside DL (derived statically + dynamically from OS & Edition catalogs)
    $allowedDirNames = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
    foreach ($staticDir in @(
        "sharepointfundation-2010", "sharepointserver-2010",
        "sharepointfundation-2013", "sharepointserver-2013",
        "sharepointserver-2016", "sharepointserver-2019", "sharepointserver-se",
        "prerequisities-2010", "prerequisities-2013", "prerequisities-2016",
        "prerequisities-2019", "prerequisities-se",
        "sql", "tools", "updates",
        "windows-7sp1", "windows-81", "windows-10", "windows-11",
        "windows-2012r2", "windows-2016", "windows-2019", "windows-2022", "windows-2025", "windows-client"
    )) {
        $allowedDirNames[$staticDir] = $true
    }
    try {
        foreach ($osEntry in @(Get-SPOsCatalog)) {
            if ($osEntry -and $osEntry.DlFolder) { $allowedDirNames[[string]$osEntry.DlFolder] = $true }
            if ($osEntry -and $osEntry.FallbackDlFolders) {
                foreach ($fb in $osEntry.FallbackDlFolders) {
                    if ($fb) { $allowedDirNames[[string]$fb] = $true }
                }
            }
        }
        foreach ($edEntry in @(Get-SPEditionCatalog)) {
            if ($edEntry -and $edEntry.DlSubfolder) { $allowedDirNames[[string]$edEntry.DlSubfolder] = $true }
            if ($edEntry -and $edEntry.PrereqFolder) { $allowedDirNames[[string]$edEntry.PrereqFolder] = $true }
        }
        foreach ($it in $CatalogItems) {
            if (-not $it) { continue }
            foreach ($propName in @("downloadSubfolder", "subfolder", "relativePath")) {
                if ($it.PSObject.Properties[$propName] -and $it.$propName) {
                    foreach ($seg in (([string]$it.$propName) -split '[\\/]')) {
                        if ($seg -and $seg -ne "DL" -and $seg -notlike "*.*") {
                            $allowedDirNames[$seg] = $true
                        }
                    }
                }
            }
        }
    } catch { $null = $_ }

    # 1. Remove any stray unpacked directories (e.g., DL\7zip, DL\SQLEXPR*, DL\msipc_temp)
    $allDirs = @(Get-ChildItem -LiteralPath $DlDir -Directory -Recurse -Force -ErrorAction SilentlyContinue | Sort-Object { $_.FullName.Length } -Descending)
    foreach ($d in $allDirs) {
        $fullLow = $d.FullName.ToLower()
        if ($fullLow -match '[\\/]windows-[a-z0-9_-]+[\\/]sxs-') {
            continue
        }
        $dNameLow = $d.Name.ToLower()
        $isCultureDir = ($dNameLow -match '^[a-z]{2,3}((-|_)[a-z0-9]{2,8}){1,2}$')
        $isSxsDir = ($dNameLow -match '^sxs-')
        if (-not $allowedDirNames.ContainsKey($dNameLow) -and -not $isCultureDir -and -not $isSxsDir) {
            try {
                Remove-Item -LiteralPath $d.FullName -Recurse -Force -ErrorAction Stop
                $removed.Add($d.FullName)
            } catch { $null = $_ }
        }
    }

    # 2. Remove any non-catalog files outside windows-*\sxs-* (only if CatalogItems was supplied)
    if ($allowedFiles.Count -gt 3 -and $hasPrereqItems) {
        $allFiles = @(Get-ChildItem -LiteralPath $DlDir -File -Recurse -Force -ErrorAction SilentlyContinue)
        foreach ($f in $allFiles) {
            $fullLow = $f.FullName.ToLower()
            if ($fullLow -match '[\\/]windows-[a-z0-9_-]+[\\/]sxs-') {
                continue
            }
            $fNameLow = $f.Name.ToLower()
            if (-not $allowedFiles.ContainsKey($fNameLow)) {
                try {
                    Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop
                    $removed.Add($f.FullName)
                } catch { $null = $_ }
            }
        }
    }

    return $removed
}

function Get-SP7ZipExpectedSha256 {
    [CmdletBinding()]
    param()
    return "8E060D5A418D7F546BFE731676C8ECCF7955F529F17B15A33BF4059200C37E49"
}

function Get-SP7ZipToolPath {
    [CmdletBinding()]
    param([string]$ProjectRoot = "")
    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $candidates += (Join-Path $ProjectRoot "InstallersUnpacked\7z\7z.exe")
    }
    $candidates += @(
        "C:\Program Files\7-Zip\7z.exe",
        "C:\Program Files (x86)\7-Zip\7z.exe"
    )
    foreach ($p in $candidates) {
        if ($p -and (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
            return $p
        }
    }
    return ""
}

function Invoke-SPVerifiedFileDownload {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Url,
        [Parameter(Mandatory = $true)][string]$DestinationPath,
        [string]$ExpectedSha256 = "",
        [long]$ExpectedSizeBytes = 0,
        [int]$TimeoutMs = 30000,
        [scriptblock]$ProgressCallback = $null,
        [scriptblock]$CancelCheck = $null
    )
    if ($Url -notmatch '^https://') {
        throw "Refusing non-HTTPS download URL: $Url"
    }
    $destDir = Split-Path -Parent $DestinationPath
    if ($destDir -and -not (Test-Path -LiteralPath $destDir)) {
        New-Item -ItemType Directory -Path $destDir -Force | Out-Null
    }
    $tempFile = "$DestinationPath.part"
    if (Test-Path -LiteralPath $tempFile) {
        Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
    }

    $req = [System.Net.HttpWebRequest]::Create($Url)
    $req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SPInstaller/1.0"
    $req.Timeout = $TimeoutMs
    $req.ReadWriteTimeout = $TimeoutMs
    $req.AllowAutoRedirect = $true

    $resp = $null
    $respStream = $null
    $fileStream = $null
    $bytesReadTotal = [long]0
    try {
        $resp = $req.GetResponse()
        $contentLen = $resp.ContentLength
        $respStream = $resp.GetResponseStream()
        $fileStream = [System.IO.File]::Create($tempFile)
        $buffer = New-Object byte[] 65536
        while (($read = $respStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            if ($CancelCheck -and (& $CancelCheck)) {
                throw "Download cancelled by user."
            }
            $fileStream.Write($buffer, 0, $read)
            $bytesReadTotal += $read
            if ($ProgressCallback) {
                & $ProgressCallback $bytesReadTotal $contentLen
            }
        }
        $fileStream.Flush()
        $fileStream.Close(); $fileStream = $null
        $respStream.Close(); $respStream = $null
        $resp.Close(); $resp = $null

        if ($contentLen -gt 0 -and $bytesReadTotal -ne $contentLen) {
            throw "Incomplete download: received $bytesReadTotal bytes, expected Content-Length $contentLen bytes."
        }
        if ($ExpectedSizeBytes -gt 0 -and $bytesReadTotal -ne $ExpectedSizeBytes) {
            throw "Size mismatch: received $bytesReadTotal bytes, expected $ExpectedSizeBytes bytes."
        }
        if (-not [string]::IsNullOrWhiteSpace($ExpectedSha256)) {
            $actualHash = (Get-FileHash -LiteralPath $tempFile -Algorithm SHA256).Hash
            if ($actualHash -ine $ExpectedSha256.Trim()) {
                throw "SHA-256 verification failed for $(Split-Path -Leaf $DestinationPath) (expected $($ExpectedSha256.Trim()), got $actualHash)."
            }
        }
        Move-Item -LiteralPath $tempFile -Destination $DestinationPath -Force
        return $bytesReadTotal
    } catch {
        if ($fileStream) { try { $fileStream.Dispose() } catch { $null = $_ } }
        if ($respStream) { try { $respStream.Dispose() } catch { $null = $_ } }
        if ($resp)       { try { $resp.Close() } catch { $null = $_ } }
        if (Test-Path -LiteralPath $tempFile) {
            Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
        }
        throw
    }
}

function Ensure-SP7ZipTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ProjectRoot,
        [string]$DownloadUrl = "https://github.com/ip7z/7zip/releases/download/26.07/7z2607-x64.exe",
        [string]$ExpectedSha256 = ""
    )
    $existing = Get-SP7ZipToolPath -ProjectRoot $ProjectRoot
    if ($existing) { return $existing }

    $sha = if (-not [string]::IsNullOrWhiteSpace($ExpectedSha256)) { $ExpectedSha256 } else { Get-SP7ZipExpectedSha256 }
    $dlDir = Join-Path $ProjectRoot "DL\prerequisities-2013"
    $installerPath = Join-Path $dlDir "7z2607-x64.exe"
    $needDl = $true
    if (Test-Path -LiteralPath $installerPath) {
        try {
            $curHash = (Get-FileHash -LiteralPath $installerPath -Algorithm SHA256).Hash
            if ($curHash -ieq $sha) { $needDl = $false }
        } catch { $needDl = $true }
    }
    if ($needDl) {
        $null = Invoke-SPVerifiedFileDownload -Url $DownloadUrl -DestinationPath $installerPath -ExpectedSha256 $sha
    }
    $targetDir = Join-Path $ProjectRoot "InstallersUnpacked\7z"
    if (-not (Test-Path -LiteralPath $targetDir)) {
        New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
    }
    $p = Start-Process -FilePath $installerPath -ArgumentList "/S /D=`"$targetDir`"" -Wait -PassThru -WindowStyle Hidden
    if ($p -and $p.ExitCode -ne 0) {
        throw "7-Zip silent installation exited with code $($p.ExitCode)."
    }
    $installed = Get-SP7ZipToolPath -ProjectRoot $ProjectRoot
    if (-not $installed) {
        throw "7z.exe not found after installing $installerPath."
    }
    return $installed
}

$script:SPCatalogItemsByFileCache = @{}

function Get-SPFileSha256Hex {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FilePath
    )
    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        throw "File not found for SHA-256 calculation: $FilePath"
    }
    if (Get-Command Get-FileHash -ErrorAction SilentlyContinue) {
        try {
            $hObj = Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction Stop
            if ($hObj -and -not [string]::IsNullOrWhiteSpace($hObj.Hash)) {
                return ([string]$hObj.Hash).Trim().ToUpperInvariant()
            }
        } catch {
            # Fallback to FileShare.ReadWrite stream (handles AV/SMB sharing locks)
            $null = $_
        }
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $hashBytes = $sha.ComputeHash($fs)
        return ([System.BitConverter]::ToString($hashBytes).Replace("-", "")).ToUpperInvariant()
    } finally {
        if ($fs) { try { $fs.Dispose() } catch { $null = $_ } }
        if ($sha) { try { $sha.Dispose() } catch { $null = $_ } }
    }
}

function Get-SPCatalogItemByFileName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FileName,
        [string]$ConfigDir = "",
        [string]$KbId = ""
    )
    if ([string]::IsNullOrWhiteSpace($FileName)) { return $null }
    $leafLower = (Split-Path -Leaf $FileName).Trim().ToLowerInvariant()
    if ([string]::IsNullOrWhiteSpace($leafLower)) { return $null }

    $resolvedCfgDir = $ConfigDir
    if ([string]::IsNullOrWhiteSpace($resolvedCfgDir) -and $PSScriptRoot) {
        $cand = Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) "config"
        if (Test-Path -LiteralPath $cand -ErrorAction SilentlyContinue) {
            $resolvedCfgDir = $cand
        }
    }
    if ([string]::IsNullOrWhiteSpace($resolvedCfgDir) -or -not (Test-Path -LiteralPath $resolvedCfgDir -ErrorAction SilentlyContinue)) {
        return $null
    }

    $cacheKey = $resolvedCfgDir.ToLowerInvariant()
    if (-not $script:SPCatalogItemsByFileCache.ContainsKey($cacheKey)) {
        $byName = @{}
        if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
            foreach ($ci in @(Get-SPLinksManifestItems -ConfigDir $resolvedCfgDir -IncludeAllEditions)) {
                if (-not $ci) { continue }
                $fn = if ($ci.PSObject.Properties["downloadFileName"] -and $ci.downloadFileName) {
                    ([string]$ci.downloadFileName).Trim().ToLowerInvariant()
                } else {
                    ""
                }
                if ([string]::IsNullOrWhiteSpace($fn)) { continue }
                if (-not $byName.ContainsKey($fn)) {
                    $byName[$fn] = New-Object 'System.Collections.Generic.List[object]'
                }
                $byName[$fn].Add($ci)
            }
        }
        $script:SPCatalogItemsByFileCache[$cacheKey] = $byName
    }

    $table = $script:SPCatalogItemsByFileCache[$cacheKey]
    if (-not $table -or -not $table.ContainsKey($leafLower)) {
        return $null
    }
    $rawList = $table[$leafLower]
    $matchesList = if ($rawList) { $rawList.ToArray() } else { @() }
    if ($matchesList.Count -eq 1) {
        return $matchesList[0]
    }
    if (-not [string]::IsNullOrWhiteSpace($KbId)) {
        $kbNorm = $KbId.Trim().ToUpperInvariant()
        $kbMatched = @($matchesList | Where-Object { $_.PSObject.Properties["kb"] -and $_.kb -and ([string]$_.kb).Trim().ToUpperInvariant() -eq $kbNorm })
        if ($kbMatched.Count -eq 1) {
            return $kbMatched[0]
        }
        if ($kbMatched.Count -gt 1) {
            $matchesList = $kbMatched
        }
    }

    # If multiple catalog entries share a filename (e.g. OS-specific SxS CABs),
    # only return a match when all entries agree on the same SHA-256 (or all have null SHA-256).
    $distinctShas = @(
        $matchesList | ForEach-Object {
            if ($_.PSObject.Properties["sha256"] -and -not [string]::IsNullOrWhiteSpace([string]$_.sha256)) {
                ([string]$_.sha256).Trim().ToUpperInvariant()
            } else {
                ""
            }
        } | Select-Object -Unique
    )
    if ($distinctShas.Count -eq 1) {
        return $matchesList[0]
    }
    return $null
}

function Test-SPMicrosoftAuthenticodeSignature {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [switch]$ExpandMsuCabFallback
    )
    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        return [PSCustomObject]@{
            Supported     = $true
            IsValid       = $false
            Status        = "FileNotFound"
            SignerSubject = ""
            VerifiedFile  = $FilePath
            Detail        = "File does not exist: $FilePath"
        }
    }
    if (-not (Get-Command Get-AuthenticodeSignature -ErrorAction SilentlyContinue)) {
        return [PSCustomObject]@{
            Supported     = $false
            IsValid       = $false
            Status        = "UnavailableOnPlatform"
            SignerSubject = ""
            VerifiedFile  = $FilePath
            Detail        = "Get-AuthenticodeSignature is not available on this OS/runtime."
        }
    }

    $targetToCheck = $FilePath
    $sig = Get-AuthenticodeSignature -FilePath $targetToCheck -ErrorAction SilentlyContinue
    $tmpCabDir = $null

    try {
        if ($sig -and [string]$sig.Status -eq "NotSupportedFileFormat" -and $ExpandMsuCabFallback -and ($FilePath -match '(?i)\.msu$')) {
            $hdrBytes = New-Object byte[] 5
            $hdrAscii = ""
            $fsHdr = $null
            try {
                $fsHdr = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                if ($fsHdr.Read($hdrBytes, 0, 5) -ge 4) {
                    $hdrAscii = [System.Text.Encoding]::ASCII.GetString($hdrBytes)
                }
            } finally {
                if ($fsHdr) { try { $fsHdr.Dispose() } catch { $null = $_ } }
            }

            if ($hdrAscii.StartsWith("MSWIM")) {
                return [PSCustomObject]@{
                    Supported     = $false
                    IsValid       = $false
                    Status        = "NotSupportedFileFormat"
                    SignerSubject = ""
                    VerifiedFile  = $FilePath
                    Detail        = "UUP WIM-based .msu container is not directly supported by WinVerifyTrust Authenticode SIP."
                }
            }
            if ($hdrAscii.StartsWith("MSCF") -and (Test-Path -LiteralPath "$env:windir\System32\expand.exe" -ErrorAction SilentlyContinue)) {
                $tmpCabDir = Join-Path $env:TEMP ("sp_sigcheck_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
                New-Item -ItemType Directory -Path $tmpCabDir -Force | Out-Null
                $expProc = Start-Process -FilePath "$env:windir\System32\expand.exe" -ArgumentList "-F:*.cab `"$FilePath`" `"$tmpCabDir`"" -WindowStyle Hidden -Wait -PassThru
                $null = $expProc
                $innerCabs = @(
                    Get-ChildItem -LiteralPath $tmpCabDir -Filter "*.cab" -File -ErrorAction SilentlyContinue |
                    Sort-Object { if ($_.Name -match '(?i)WSUSSCAN') { 1 } else { 0 } }, Length -Descending
                )
                if ($innerCabs.Count -gt 0) {
                    $targetToCheck = $innerCabs[0].FullName
                    $sig = Get-AuthenticodeSignature -FilePath $targetToCheck -ErrorAction SilentlyContinue
                }
            }
        }

        if (-not $sig) {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $false
                Status        = "QueryFailed"
                SignerSubject = ""
                VerifiedFile  = $targetToCheck
                Detail        = "Get-AuthenticodeSignature returned no result."
            }
        }

        $statusStr = [string]$sig.Status
        if ($statusStr -eq "NotSupportedFileFormat") {
            return [PSCustomObject]@{
                Supported     = $false
                IsValid       = $false
                Status        = $statusStr
                SignerSubject = ""
                VerifiedFile  = $targetToCheck
                Detail        = "File format is not supported by Authenticode SIP."
            }
        }

        $subj = if ($sig.SignerCertificate) { [string]$sig.SignerCertificate.Subject } else { "" }
        $issuer = if ($sig.SignerCertificate) { [string]$sig.SignerCertificate.Issuer } else { "" }
        $isMsSubject = ($subj -match '(?i)(O=Microsoft Corporation|CN=Microsoft )')

        if ($statusStr -eq "HashMismatch") {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $false
                Status        = "HashMismatch"
                SignerSubject = $subj
                VerifiedFile  = $targetToCheck
                Detail        = "File digest does not match embedded Authenticode signature (possible tampering or corruption)."
            }
        }
        if ($statusStr -eq "NotSigned" -or (-not $sig.SignerCertificate)) {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $false
                Status        = "NotSigned"
                SignerSubject = ""
                VerifiedFile  = $targetToCheck
                Detail        = "Binary is not digitally signed."
            }
        }
        if (-not $isMsSubject) {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $false
                Status        = "UntrustedSigner"
                SignerSubject = $subj
                VerifiedFile  = $targetToCheck
                Detail        = "Binary signer '$subj' is not Microsoft."
            }
        }
        if ($statusStr -eq "Valid") {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $true
                Status        = "Valid"
                SignerSubject = $subj
                VerifiedFile  = $targetToCheck
                Detail        = "Valid Microsoft Authenticode signature."
            }
        }

        # Offline / air-gapped tolerance for authentic Microsoft binaries when CRL/OCSP is unreachable
        # or legacy 2010-2016 signing certs have expired without online chain refresh.
        # Digest tampering is ALREADY ruled out above (HashMismatch). Verify the certificate chains
        # to a Microsoft root in the local Trusted Root store (prevents self-signed spoofing).
        $chainTrustedOffline = $false
        $chain = $null
        try {
            $chain = New-Object System.Security.Cryptography.X509Certificates.X509Chain
            $chain.ChainPolicy.RevocationMode = [System.Security.Cryptography.X509Certificates.X509RevocationMode]::NoCheck
            $chain.ChainPolicy.VerificationFlags = (
                [System.Security.Cryptography.X509Certificates.X509VerificationFlags]::IgnoreNotTimeValid -bor
                [System.Security.Cryptography.X509Certificates.X509VerificationFlags]::IgnoreCtlNotTimeValid
            )
            if ($chain.Build($sig.SignerCertificate)) {
                $rootElem = $chain.ChainElements[$chain.ChainElements.Count - 1]
                $rootSubj = if ($rootElem -and $rootElem.Certificate) { [string]$rootElem.Certificate.Subject } else { "" }
                if (($rootSubj -match '(?i)Microsoft') -and ($issuer -match '(?i)Microsoft')) {
                    $chainTrustedOffline = $true
                }
            }
        } catch {
            $chainTrustedOffline = $false
        } finally {
            if ($chain) { try { $chain.Reset() } catch { $null = $_ } }
        }

        if ($chainTrustedOffline) {
            return [PSCustomObject]@{
                Supported     = $true
                IsValid       = $true
                Status        = "ValidOfflineChain"
                SignerSubject = $subj
                VerifiedFile  = $targetToCheck
                Detail        = "Microsoft certificate chains to trusted local Microsoft Root CA (WinVerifyTrust status: $statusStr; offline/legacy tolerance)."
            }
        }

        return [PSCustomObject]@{
            Supported     = $true
            IsValid       = $false
            Status        = $statusStr
            SignerSubject = $subj
            VerifiedFile  = $targetToCheck
            Detail        = "Authenticode verification failed (status: $statusStr, signer: '$subj', issuer: '$issuer')."
        }
    } finally {
        if ($tmpCabDir -and (Test-Path -LiteralPath $tmpCabDir -ErrorAction SilentlyContinue)) {
            Remove-Item -LiteralPath $tmpCabDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Assert-SPPackageIntegrityBeforeUse {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [string]$ExpectedSha256 = "",
        [switch]$RequireMicrosoftSignature,
        [switch]$ExpandMsuCabFallback,
        [string]$ConfigDir = "",
        [string]$KbId = "",
        [string]$DisplayName = "",
        [scriptblock]$LogCallback = $null
    )
    $emitLog = {
        param([string]$Msg, [string]$Level = "Info")
        if ($LogCallback) {
            & $LogCallback $Msg $Level
        } elseif (Get-Command Write-InstallLog -ErrorAction SilentlyContinue) {
            Write-InstallLog $Msg $Level
        }
    }

    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        throw "Package not found for integrity verification: $FilePath"
    }

    $leafName = Split-Path -Leaf $FilePath
    $label = if (-not [string]::IsNullOrWhiteSpace($DisplayName)) { $DisplayName } else { $leafName }
    $resolvedExpectedSha = if (-not [string]::IsNullOrWhiteSpace($ExpectedSha256)) { $ExpectedSha256.Trim().ToUpperInvariant() } else { "" }

    if ([string]::IsNullOrWhiteSpace($resolvedExpectedSha)) {
        $catItem = Get-SPCatalogItemByFileName -FileName $leafName -ConfigDir $ConfigDir -KbId $KbId
        if ($catItem -and $catItem.PSObject.Properties["sha256"] -and -not [string]::IsNullOrWhiteSpace([string]$catItem.sha256)) {
            $resolvedExpectedSha = ([string]$catItem.sha256).Trim().ToUpperInvariant()
        }
    }

    $shaVerified = $false
    $actualSha = ""
    if (-not [string]::IsNullOrWhiteSpace($resolvedExpectedSha)) {
        $actualSha = Get-SPFileSha256Hex -FilePath $FilePath
        if ($actualSha -ine $resolvedExpectedSha) {
            $errMsg = "Integrity check FAILED (SHA-256 mismatch) for $label ('$FilePath'): expected $resolvedExpectedSha, got $actualSha. Refusing to unpack or execute."
            & $emitLog "[INTEGRITY] $errMsg" "Error"
            throw $errMsg
        }
        $shaVerified = $true
        & $emitLog "[INTEGRITY] [OK] SHA-256 verified for $label ($($actualSha.Substring(0, 16))...)" "Success"
    }

    $sigChecked = $false
    $sigStatus = "Skipped"
    $sigSubject = ""
    if ($RequireMicrosoftSignature) {
        $sigRes = Test-SPMicrosoftAuthenticodeSignature -FilePath $FilePath -ExpandMsuCabFallback:$ExpandMsuCabFallback
        $sigStatus = [string]$sigRes.Status
        $sigSubject = [string]$sigRes.SignerSubject
        if ($sigRes.Supported) {
            $sigChecked = $true
            if (-not $sigRes.IsValid) {
                $sigErr = "Integrity check FAILED (Microsoft Authenticode $($sigRes.Status)) for $label ('$FilePath'): $($sigRes.Detail) Refusing to unpack or execute."
                & $emitLog "[INTEGRITY] $sigErr" "Error"
                throw $sigErr
            }
            & $emitLog "[INTEGRITY] [OK] Microsoft Authenticode verified for $label ($($sigRes.Status): $($sigRes.SignerSubject))" "Success"
        } elseif ((-not $shaVerified) -and ($sigStatus -ne "UnavailableOnPlatform")) {
            & $emitLog "[INTEGRITY] [WARN] Authenticode format not supported for $label ($sigStatus) and no catalog SHA-256 is registered." "Warning"
        }
    }

    return [PSCustomObject]@{
        FilePath        = $FilePath
        Sha256Verified  = $shaVerified
        ActualSha256    = $actualSha
        ExpectedSha256  = $resolvedExpectedSha
        SignatureChecked = $sigChecked
        SignatureStatus = $sigStatus
        SignerSubject   = $sigSubject
    }
}
