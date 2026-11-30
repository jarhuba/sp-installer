<#
.SYNOPSIS
    Initializes the Active Directory KDS Root Key (Key Distribution Services) required for gMSA accounts.

.DESCRIPTION
    Creates the KDS Root Key in Active Directory required to provision and use Group Managed Service
    Accounts (gMSA). By default, sets EffectiveTime to 10 hours in the past so that gMSA accounts
    can be created and used immediately in single-DC or lab environments without waiting 10 hours
    for AD replication. Use -Standard10HourDelay for standard production replication delay.

.PARAMETER Standard10HourDelay
    Uses Add-KdsRootKey -EffectiveImmediately (standard 10-hour AD replication delay before gMSA activation).

.PARAMETER Force
    Forces creation of a new KDS Root Key even if an active key already exists in the domain.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Initialize-KdsRootKey.ps1

.EXAMPLE
    .\scripts\extra\Initialize-KdsRootKey.ps1 -Standard10HourDelay

.NOTES
    File Name: Initialize-KdsRootKey.ps1
    Requires:  PowerShell 5.1+, ActiveDirectory module, Domain/Enterprise Admin privileges
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$Standard10HourDelay,
    [switch]$Force,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$extraDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$scriptsDir = Split-Path -Parent $extraDir
$projectRoot = Split-Path -Parent $scriptsDir
$coreMod = Join-Path $scriptsDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreMod) {
    . $coreMod
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-Warning "Domain Administrator privileges required. Run this script in an elevated PowerShell console."
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " KDS ROOT KEY INITIALIZATION (FOR gMSA ACCOUNTS)" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$compSystem = try {
    if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) { Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop }
    else { Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop }
} catch { $null }

if ($null -eq $compSystem -or -not $compSystem.PartOfDomain) {
    Write-Host "`n[ERROR] This server is not joined to an Active Directory domain!" -ForegroundColor Red
    Write-Host "A KDS Root Key can only be created in an Active Directory domain." -ForegroundColor Yellow
    exit 1
}

$domainName = $compSystem.Domain
Write-Host "`n[INFO] Detected AD domain: $domainName" -ForegroundColor Cyan

if (-not (Get-Module -Name "ActiveDirectory" -ListAvailable -ErrorAction SilentlyContinue)) {
    Write-Host "[INFO] ActiveDirectory module not found. Attempting to install RSAT tools..." -ForegroundColor Yellow
    try {
        if (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue) {
            Install-WindowsFeature -Name RSAT-AD-PowerShell -IncludeAllSubFeature -ErrorAction Stop | Out-Null
        }
    } catch {
        Write-Host "[ERROR] Failed to install RSAT-AD-PowerShell module: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "Please install RSAT for Active Directory manually." -ForegroundColor Yellow
        exit 1
    }
}

Import-Module -Name "ActiveDirectory" -ErrorAction SilentlyContinue

if (-not (Get-Command Add-KdsRootKey -ErrorAction SilentlyContinue)) {
    Write-Host "[ERROR] The Add-KdsRootKey cmdlet is not available on this system." -ForegroundColor Red
    Write-Host "Ensure the forest functional level is at least Windows Server 2012." -ForegroundColor Yellow
    exit 1
}

Write-Host "`n[1/2] Checking existing KDS Root Keys in the domain..." -ForegroundColor Cyan
$existingKeys = @()
try {
    $existingKeys = @(Get-KdsRootKey -ErrorAction SilentlyContinue)
} catch {
    Write-Host "[WARNING] Error querying Get-KdsRootKey: $($_.Exception.Message)" -ForegroundColor Yellow
}

if ($existingKeys.Count -gt 0 -and -not $Force) {
    $now = Get-Date
    $activeKeys = @($existingKeys | Where-Object { $_.EffectiveTime -le $now })
    if ($activeKeys.Count -gt 0) {
        Write-Host "[OK] An active KDS Root Key already exists in domain ${domainName}:" -ForegroundColor Green
    } else {
        Write-Host "[WARNING] KDS Root Key(s) exist in domain ${domainName}, but NONE are active yet (EffectiveTime is in the future):" -ForegroundColor Yellow
    }
    foreach ($k in $existingKeys) {
        Write-Host "  -> KeyId:         $($k.KeyId)" -ForegroundColor $(if ($k.EffectiveTime -le $now) { "Green" } else { "Yellow" })
        Write-Host "     CreationTime:  $($k.CreationTime)" -ForegroundColor Gray
        Write-Host "     EffectiveTime: $($k.EffectiveTime)" -ForegroundColor Gray
        if ($k.EffectiveTime -le $now) {
            Write-Host "     Status:        ACTIVE (gMSA accounts can be created and used)" -ForegroundColor Green
        } else {
            $remaining = [math]::Round(($k.EffectiveTime - $now).TotalHours, 1)
            Write-Host "     Status:        WAITING FOR REPLICATION (approx. $remaining h remaining)" -ForegroundColor Yellow
        }
    }
    if ($activeKeys.Count -gt 0 -or $Standard10HourDelay) {
        Write-Host "`n[INFO] KDS Root Key is already configured. No need to recreate." -ForegroundColor Cyan
        Write-Host "To force creation of a new key, use the -Force parameter." -ForegroundColor DarkGray
        exit 0
    }
    Write-Host "`n[INFO] Existing KDS key is not effective yet; creating a retroactive key because -Standard10HourDelay was not specified..." -ForegroundColor Yellow
}

Write-Host "`n[2/2] Generating new KDS Root Key..." -ForegroundColor Cyan

try {
    $newKeyGuid = $null
    $didCreate = $false
    if (-not $Standard10HourDelay) {
        $pastTime = (Get-Date).AddHours(-10)
        Write-Host "  -> Immediate Mode (Retroactive): Setting EffectiveTime 10 hours in the past ($pastTime)..." -ForegroundColor Cyan
        if ($PSCmdlet.ShouldProcess("Active Directory ($domainName)", "Create retroactive KDS Root Key")) {
            $newKeyGuid = Add-KdsRootKey -EffectiveTime $pastTime -ErrorAction Stop
            $didCreate = $true
        }
    } else {
        Write-Host "  -> Standard10HourDelay Mode: EffectiveImmediately (standard 10h replication)..." -ForegroundColor Cyan
        if ($PSCmdlet.ShouldProcess("Active Directory ($domainName)", "Create KDS Root Key")) {
            $newKeyGuid = Add-KdsRootKey -EffectiveImmediately -ErrorAction Stop
            $didCreate = $true
        }
    }

    if ($didCreate) {
        Write-Host "`n==========================================================" -ForegroundColor Green
        Write-Host " [OK] KDS ROOT KEY CREATED SUCCESSFULLY!" -ForegroundColor Green
        Write-Host "==========================================================" -ForegroundColor Green
        Write-Host "  Key GUID (KeyId): $newKeyGuid" -ForegroundColor Green
        Write-Host "  Target Domain:    $domainName" -ForegroundColor Cyan
        if (-not $Standard10HourDelay) {
            Write-Host "  gMSA Readiness:   IMMEDIATE (You can create gMSA accounts right away)" -ForegroundColor Green
        } else {
            Write-Host "  gMSA Readiness:   10 hours after creation (AD replication)" -ForegroundColor Yellow
        }
    } else {
        Write-Host "`n[INFO] No KDS Root Key was created (cancelled or -WhatIf active)." -ForegroundColor Yellow
    }
} catch {
    Write-Host "`n[ERROR] Failed to create KDS Root Key: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Ensure your account has Enterprise Admin or Domain Admin privileges." -ForegroundColor Yellow
    exit 1
}
exit 0
