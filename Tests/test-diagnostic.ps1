#!/usr/bin/env pwsh
<#
.SYNOPSIS
    Diagnostic script for troubleshooting PresBuilder module issues
#>

Write-Host "PresBuilder Diagnostic Report" -ForegroundColor Cyan
Write-Host "=============================" -ForegroundColor Cyan
Write-Host ""

# Check 1: Module import
Write-Host "Check 1: Module Import" -ForegroundColor Yellow
try {
    Import-Module ./PresBuilder.psm1 -ErrorAction Stop
    Write-Host "✓ Module imported successfully" -ForegroundColor Green
} catch {
    Write-Host "✗ Failed to import module:" -ForegroundColor Red
    Write-Host $_.Exception.Message
    exit 1
}

Write-Host ""

# Check 2: Function availability
Write-Host "Check 2: Function Availability" -ForegroundColor Yellow
$func = Get-Command Invoke-PresentationBuilder -ErrorAction SilentlyContinue
if ($func) {
    Write-Host "✓ Invoke-PresentationBuilder found" -ForegroundColor Green
} else {
    Write-Host "✗ Invoke-PresentationBuilder not found" -ForegroundColor Red
}

Write-Host ""

# Check 3: OpenXML SDK
Write-Host "Check 3: OpenXML SDK Assembly" -ForegroundColor Yellow
try {
    [System.Reflection.Assembly]::LoadWithPartialName("DocumentFormat.OpenXml") | Out-Null
    Write-Host "✓ OpenXML SDK assembly found in GAC" -ForegroundColor Green
} catch {
    Write-Host "✗ OpenXML SDK not found in standard locations" -ForegroundColor Red
    Write-Host "  Run: Install-Package DocumentFormat.OpenXml -SkipDependencies" -ForegroundColor Yellow
}

Write-Host ""

# Check 4: NuGet package locations
Write-Host "Check 4: Checking NuGet Package Locations" -ForegroundColor Yellow
$nugetPaths = @(
    "$env:USERPROFILE\.nuget\packages\documentformat.openxml"
    "$env:HOME\.nuget\packages\documentformat.openxml"
    ".\packages\documentformat.openxml*"
)

$found = $false
foreach ($path in $nugetPaths) {
    if (Test-Path $path) {
        Write-Host "✓ Found at: $path" -ForegroundColor Green
        $found = $true
        Get-ChildItem $path | Select-Object -First 3
    }
}

if (-not $found) {
    Write-Host "✗ OpenXML SDK not found in expected locations" -ForegroundColor Yellow
    Write-Host "  Expected locations:" -ForegroundColor Gray
    foreach ($path in $nugetPaths) {
        Write-Host "    - $path" -ForegroundColor Gray
    }
}

Write-Host ""

# Check 5: PowerShell version
Write-Host "Check 5: PowerShell Version" -ForegroundColor Yellow
Write-Host "Version: $($PSVersionTable.PSVersion)" -ForegroundColor Cyan
Write-Host "Edition: $($PSVersionTable.PSEdition)" -ForegroundColor Cyan

Write-Host ""
Write-Host "Diagnostic Complete" -ForegroundColor Green
