#!/usr/bin/env pwsh

Write-Host "Testing PresBuilder Module" -ForegroundColor Cyan
Write-Host "=========================" -ForegroundColor Cyan
Write-Host ""

# Test 1: Direct dot-source
Write-Host "Test 1: Directly sourcing PSM1..." -ForegroundColor Yellow
try {
    . ./PresBuilder.psm1 -Verbose
    Write-Host "✓ PSM1 loaded successfully" -ForegroundColor Green
} catch {
    Write-Host "✗ Error loading PSM1:" -ForegroundColor Red
    Write-Host $_.Exception.Message
    exit 1
}

Write-Host ""

# Test 2: Check if functions are available
Write-Host "Test 2: Checking available functions..." -ForegroundColor Yellow
$funcs = @(
    'Initialize-OpenXmlAssembly'
    'Open-PowerPointPresentation'
    'Find-PlaceholderText'
    'Replace-PlaceholderText'
    'Close-PowerPointPresentation'
    'Invoke-PresentationBuilder'
)

foreach ($func in $funcs) {
    $exists = Test-Path function:$func
    if ($exists) {
        Write-Host "  ✓ $func" -ForegroundColor Green
    } else {
        Write-Host "  ✗ $func" -ForegroundColor Red
    }
}

Write-Host ""

# Test 3: Try to call the assembly loader
Write-Host "Test 3: Calling Initialize-OpenXmlAssembly..." -ForegroundColor Yellow
try {
    $result = Initialize-OpenXmlAssembly
    Write-Host "✓ Assembly initialization result: $result" -ForegroundColor Green
} catch {
    Write-Host "✗ Error calling function:" -ForegroundColor Yellow
    Write-Host $_.Exception.Message
    Write-Host "(This is expected if OpenXML SDK is not installed)"
}
