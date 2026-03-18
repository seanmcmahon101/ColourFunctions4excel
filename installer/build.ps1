<#
.SYNOPSIS
    Builds the ExcelColorFunctions add-in and optionally creates the installer.
.DESCRIPTION
    Restores NuGet packages, builds the solution in Release configuration,
    copies the generated .xll files to the installer folder, and compiles
    the Inno Setup installer if ISCC.exe is available.
#>

param(
    [switch]$SkipInstaller
)

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$solutionDir = Split-Path -Parent $scriptDir
$srcProject = Join-Path $solutionDir 'src\ExcelColorFunctions\ExcelColorFunctions.csproj'
$releaseDir = Join-Path $solutionDir 'src\ExcelColorFunctions\bin\Release'
$installerDir = $scriptDir

Write-Host "=== ExcelColorFunctions Build Script ===" -ForegroundColor Cyan

# Step 1: Restore packages
Write-Host "`n[1/4] Restoring NuGet packages..." -ForegroundColor Yellow
try {
    dotnet restore $srcProject
    if ($LASTEXITCODE -ne 0) { throw "dotnet restore failed with exit code $LASTEXITCODE" }
    Write-Host "  Restore completed successfully." -ForegroundColor Green
}
catch {
    Write-Host "  ERROR: Package restore failed: $_" -ForegroundColor Red
    exit 1
}

# Step 2: Build in Release
Write-Host "`n[2/4] Building in Release configuration..." -ForegroundColor Yellow
try {
    dotnet build $srcProject -c Release
    if ($LASTEXITCODE -ne 0) { throw "dotnet build failed with exit code $LASTEXITCODE" }
    Write-Host "  Build completed successfully." -ForegroundColor Green
}
catch {
    Write-Host "  ERROR: Build failed: $_" -ForegroundColor Red
    exit 2
}

# Step 3: Copy .xll files to installer folder
Write-Host "`n[3/4] Copying .xll files to installer folder..." -ForegroundColor Yellow
try {
    $xllFiles = Get-ChildItem -Path $releaseDir -Filter "*.xll" -ErrorAction SilentlyContinue
    if ($xllFiles.Count -eq 0) {
        # ExcelDna may output to a subfolder
        $xllFiles = Get-ChildItem -Path $releaseDir -Filter "*.xll" -Recurse -ErrorAction SilentlyContinue
    }
    if ($xllFiles.Count -eq 0) {
        throw "No .xll files found in $releaseDir"
    }
    foreach ($xll in $xllFiles) {
        Copy-Item $xll.FullName -Destination $installerDir -Force
        Write-Host "  Copied: $($xll.Name)" -ForegroundColor Green
    }
}
catch {
    Write-Host "  ERROR: Failed to copy .xll files: $_" -ForegroundColor Red
    exit 3
}

# Step 4: Compile installer (optional)
if (-not $SkipInstaller) {
    Write-Host "`n[4/4] Compiling Inno Setup installer..." -ForegroundColor Yellow

    $isccPath = $null

    # Check PATH first
    $isccInPath = Get-Command "ISCC.exe" -ErrorAction SilentlyContinue
    if ($isccInPath) {
        $isccPath = $isccInPath.Source
    }

    # Check common install locations
    if (-not $isccPath) {
        $commonPaths = @(
            "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
            "${env:ProgramFiles}\Inno Setup 6\ISCC.exe",
            "${env:ProgramFiles(x86)}\Inno Setup 5\ISCC.exe",
            "${env:ProgramFiles}\Inno Setup 5\ISCC.exe"
        )
        foreach ($path in $commonPaths) {
            if (Test-Path $path) {
                $isccPath = $path
                break
            }
        }
    }

    if ($isccPath) {
        try {
            $issFile = Join-Path $installerDir "setup.iss"
            & $isccPath $issFile
            if ($LASTEXITCODE -ne 0) { throw "ISCC.exe failed with exit code $LASTEXITCODE" }

            $setupExe = Join-Path $installerDir "output\ExcelColorFunctions_Setup.exe"
            Write-Host "  Installer created successfully." -ForegroundColor Green
            Write-Host "  Output: $setupExe" -ForegroundColor Cyan
        }
        catch {
            Write-Host "  ERROR: Installer compilation failed: $_" -ForegroundColor Red
            exit 4
        }
    }
    else {
        Write-Host "  SKIPPED: Inno Setup (ISCC.exe) not found. Install Inno Setup to build the installer." -ForegroundColor Yellow
    }
}
else {
    Write-Host "`n[4/4] Installer compilation skipped." -ForegroundColor Yellow
}

Write-Host "`n=== Build Complete ===" -ForegroundColor Cyan
Write-Host "  XLL files: $installerDir" -ForegroundColor White
exit 0
