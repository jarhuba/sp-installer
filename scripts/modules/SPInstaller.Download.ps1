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
    $allowedFiles["7z2603-x64.exe"] = $true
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
    return "0859C524B8A63551848F0C246ABDDCB1D0B7B656B0FBFE879F8D85E61A9E6EDD"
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
        [string]$DownloadUrl = "https://www.7-zip.org/a/7z2603-x64.exe",
        [string]$ExpectedSha256 = ""
    )
    $existing = Get-SP7ZipToolPath -ProjectRoot $ProjectRoot
    if ($existing) { return $existing }

    $sha = if (-not [string]::IsNullOrWhiteSpace($ExpectedSha256)) { $ExpectedSha256 } else { Get-SP7ZipExpectedSha256 }
    $dlDir = Join-Path $ProjectRoot "DL\prerequisities-2013"
    $installerPath = Join-Path $dlDir "7z2603-x64.exe"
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
