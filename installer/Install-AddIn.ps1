<#
.SYNOPSIS
    Installs or uninstalls the Excel Colour Functions add-in for the current user.
.DESCRIPTION
    Copies the XLL to the user's local AppData folder, adds the folder as an
    Excel Trusted Location, and registers the add-in for auto-loading.
    Each user gets their own local copy, avoiding file-locking issues when
    the source files live on a shared network path.
.PARAMETER SourcePath
    Path to the folder containing the XLL files. Defaults to the script's directory.
.PARAMETER Uninstall
    Removes the add-in, trusted location, and auto-load registration.
.EXAMPLE
    .\Install-AddIn.ps1
    .\Install-AddIn.ps1 -SourcePath "\\server\share\installer"
    .\Install-AddIn.ps1 -Uninstall
#>

param(
    [string]$SourcePath,
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'

# --- Configuration ---
$addInName = "ExcelColorFunctions"
$installDir = Join-Path $env:LOCALAPPDATA $addInName

# Resolve SourcePath: parameter > $PSScriptRoot > current directory
if (-not $SourcePath) {
    if ($PSScriptRoot) {
        $SourcePath = $PSScriptRoot
    } else {
        $SourcePath = (Get-Location).Path
    }
}

# --- Helpers ---

function Test-ExcelRunning {
    return [bool](Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue)
}

function Get-ExcelBitness {
    <#
    .SYNOPSIS
        Detects Excel bitness via registry (no file reads).
    #>

    # Microsoft 365 / Office 2016+ stores bitness in the ClickToRun key
    $c2rKey = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
    if (Test-Path $c2rKey) {
        $platform = (Get-ItemProperty $c2rKey -ErrorAction SilentlyContinue).Platform
        if ($platform -eq "x64") { return "64" }
        if ($platform -eq "x86") { return "32" }
    }

    # Office MSI installs store bitness per version
    foreach ($ver in @("16.0", "15.0", "14.0")) {
        $outlookKey = "HKLM:\SOFTWARE\Microsoft\Office\$ver\Outlook"
        if (Test-Path $outlookKey) {
            $bitness = (Get-ItemProperty $outlookKey -ErrorAction SilentlyContinue).Bitness
            if ($bitness -eq "x64") { return "64" }
            if ($bitness -eq "x86") { return "32" }
        }
    }

    # Heuristic: if excel.exe lives under "Program Files (x86)" it's 32-bit
    $excelPath = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe" -ErrorAction SilentlyContinue).'(default)'
    if (-not $excelPath) {
        $excelPath = (Get-ItemProperty "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\excel.exe" -ErrorAction SilentlyContinue).'(default)'
    }
    if ($excelPath -and $excelPath -match "Program Files \(x86\)") {
        return "32"
    }

    Write-Host "  WARNING: Could not detect Excel bitness, defaulting to 64-bit." -ForegroundColor Yellow
    Write-Host "  If the add-in fails to load, re-run with the 32-bit XLL manually." -ForegroundColor Yellow
    return "64"
}

function Find-OfficeVersion {
    <#
    .SYNOPSIS
        Returns the Office registry version string (e.g. "16.0") by checking
        which Excel\Options key exists under HKCU.
    #>
    foreach ($ver in @("16.0", "15.0", "14.0")) {
        if (Test-Path "HKCU:\Software\Microsoft\Office\$ver\Excel") {
            return $ver
        }
    }
    # Fallback: create under 16.0 (most common)
    return "16.0"
}

function Get-TrustedLocationsKey {
    param([string]$officeVer)
    return "HKCU:\Software\Microsoft\Office\$officeVer\Excel\Security\Trusted Locations"
}

function Get-ExcelOptionsKey {
    param([string]$officeVer)
    return "HKCU:\Software\Microsoft\Office\$officeVer\Excel\Options"
}

function Add-TrustedLocation {
    param([string]$officeVer, [string]$folderPath)

    $trustedKey = Get-TrustedLocationsKey $officeVer
    if (-not (Test-Path $trustedKey)) {
        New-Item -Path $trustedKey -Force | Out-Null
    }

    # Normalise: ensure trailing backslash
    $normalised = $folderPath.TrimEnd('\') + '\'

    # Check if already trusted (case-insensitive, ignore trailing slashes)
    $existing = Get-ChildItem $trustedKey -ErrorAction SilentlyContinue
    foreach ($loc in $existing) {
        $existingPath = (Get-ItemProperty $loc.PSPath -ErrorAction SilentlyContinue).Path
        if ($existingPath -and $existingPath.TrimEnd('\').Equals($folderPath.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)) {
            Write-Host "  Trusted location already registered." -ForegroundColor Gray
            return
        }
    }

    # Find a safe next location number (scan all existing, pick max + 1)
    $maxNum = 0
    foreach ($loc in $existing) {
        $leafName = Split-Path $loc.Name -Leaf
        if ($leafName -match '^Location(\d+)$') {
            $num = [int]$Matches[1]
            if ($num -gt $maxNum) { $maxNum = $num }
        }
    }
    $nextNum = $maxNum + 1

    $newKey = Join-Path $trustedKey "Location$nextNum"
    New-Item -Path $newKey -Force | Out-Null
    Set-ItemProperty -Path $newKey -Name "Path" -Value $normalised
    Set-ItemProperty -Path $newKey -Name "Description" -Value "Excel Colour Functions Add-In"
    Set-ItemProperty -Path $newKey -Name "AllowSubFolders" -Value 0 -Type DWord
    Write-Host "  Added '$normalised' as Excel trusted location." -ForegroundColor Green
}

function Remove-TrustedLocation {
    param([string]$officeVer, [string]$folderPath)

    $trustedKey = Get-TrustedLocationsKey $officeVer
    if (-not (Test-Path $trustedKey)) { return }

    $existing = Get-ChildItem $trustedKey -ErrorAction SilentlyContinue
    foreach ($loc in $existing) {
        $existingPath = (Get-ItemProperty $loc.PSPath -ErrorAction SilentlyContinue).Path
        if ($existingPath -and $existingPath.TrimEnd('\').Equals($folderPath.TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)) {
            Remove-Item $loc.PSPath -Recurse -Force
            Write-Host "  Removed trusted location." -ForegroundColor Green
            return
        }
    }
}

function Register-AddInAutoLoad {
    param([string]$officeVer, [string]$xllPath)

    $optKey = Get-ExcelOptionsKey $officeVer
    if (-not (Test-Path $optKey)) {
        New-Item -Path $optKey -Force | Out-Null
    }

    $props = Get-ItemProperty $optKey -ErrorAction SilentlyContinue
    $openKeys = @()
    if ($props) {
        $openKeys = @($props.PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' })
    }

    # Check if already registered
    foreach ($key in $openKeys) {
        if ($key.Value -like "*$addInName*") {
            Write-Host "  Auto-load already registered." -ForegroundColor Gray
            return
        }
    }

    # Find the next safe OPEN key name: OPEN, OPEN1, OPEN2, ...
    # First slot is "OPEN" (no number), subsequent are OPEN1, OPEN2, etc.
    $usedNumbers = @()
    foreach ($key in $openKeys) {
        if ($key.Name -eq "OPEN") {
            $usedNumbers += 0
        } elseif ($key.Name -match '^OPEN(\d+)$') {
            $usedNumbers += [int]$Matches[1]
        }
    }

    if ($usedNumbers.Count -eq 0) {
        $openName = "OPEN"
    } else {
        # Find the first unused number starting from 1
        $candidate = 1
        while ($usedNumbers -contains $candidate) {
            $candidate++
        }
        $openName = "OPEN$candidate"
    }

    Set-ItemProperty -Path $optKey -Name $openName -Value "/R `"$xllPath`""
    Write-Host "  Registered add-in for auto-load ($openName)." -ForegroundColor Green
}

function Unregister-AddInAutoLoad {
    param([string]$officeVer)

    $optKey = Get-ExcelOptionsKey $officeVer
    if (-not (Test-Path $optKey)) { return }

    $props = Get-ItemProperty $optKey -ErrorAction SilentlyContinue
    if (-not $props) { return }

    $openKeys = @($props.PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' })
    foreach ($key in $openKeys) {
        if ($key.Value -like "*$addInName*") {
            Remove-ItemProperty -Path $optKey -Name $key.Name -Force
            Write-Host "  Removed auto-load registration ($($key.Name))." -ForegroundColor Green
            return
        }
    }
}

# ============================================================
# Main
# ============================================================

Write-Host ""
Write-Host "=== Excel Colour Functions ===" -ForegroundColor Cyan
Write-Host ""

# Pre-flight: Excel must be closed
if (Test-ExcelRunning) {
    Write-Host "ERROR: Excel is currently running. Please close all Excel windows and try again." -ForegroundColor Red
    exit 1
}

$officeVer = Find-OfficeVersion
Write-Host "  Office version: $officeVer" -ForegroundColor Gray

# --- Uninstall path ---
if ($Uninstall) {
    Write-Host ""
    Write-Host "Uninstalling..." -ForegroundColor Yellow

    Unregister-AddInAutoLoad $officeVer
    Remove-TrustedLocation $officeVer $installDir

    if (Test-Path $installDir) {
        Remove-Item $installDir -Recurse -Force
        Write-Host "  Deleted $installDir" -ForegroundColor Green
    }

    Write-Host ""
    Write-Host "=== Uninstall Complete ===" -ForegroundColor Cyan
    exit 0
}

# --- Install path ---

# Detect bitness
$bitness = Get-ExcelBitness
Write-Host "  Excel bitness: $bitness-bit" -ForegroundColor Gray

if ($bitness -eq "64") {
    $xllName = "ColorFunctionsAddIn64-packed.xll"
} else {
    $xllName = "ColorFunctionsAddIn-packed.xll"
}

# Locate the XLL file
$searchPaths = @(
    (Join-Path $SourcePath $xllName),
    (Join-Path $SourcePath "publish\$xllName"),
    (Join-Path $SourcePath "bin\Release\net472\publish\$xllName")
)

$xllSource = $null
foreach ($candidate in $searchPaths) {
    if (Test-Path $candidate) {
        $xllSource = $candidate
        break
    }
}

if (-not $xllSource) {
    Write-Host "ERROR: Cannot find $xllName" -ForegroundColor Red
    Write-Host "  Searched:" -ForegroundColor Yellow
    foreach ($p in $searchPaths) {
        Write-Host "    $p" -ForegroundColor Yellow
    }
    exit 2
}

Write-Host "  Source XLL: $xllSource" -ForegroundColor Gray
Write-Host ""

# Create install directory
if (-not (Test-Path $installDir)) {
    New-Item -Path $installDir -ItemType Directory -Force | Out-Null
    Write-Host "  Created $installDir" -ForegroundColor Green
}

# Copy XLL
$xllDest = Join-Path $installDir "$addInName.xll"
try {
    Copy-Item -Path $xllSource -Destination $xllDest -Force
    Write-Host "  Copied XLL to $xllDest" -ForegroundColor Green
} catch {
    Write-Host "ERROR: Failed to copy XLL. Is the file in use?" -ForegroundColor Red
    Write-Host "  $_" -ForegroundColor Red
    exit 3
}

# Trust the install folder
Write-Host ""
Write-Host "Registering..." -ForegroundColor White
Add-TrustedLocation $officeVer $installDir

# Register auto-load
Register-AddInAutoLoad $officeVer $xllDest

Write-Host ""
Write-Host "=== Installation Complete ===" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Open Excel — you should see a 'Colour Functions' tab on the ribbon." -ForegroundColor White
Write-Host "  To uninstall later: .\Install-AddIn.ps1 -Uninstall" -ForegroundColor Gray
Write-Host ""
