#!/usr/bin/env pwsh
Import-Module ./PresBuilder.psm1

Write-Host "Testing PresBuilder function..." -ForegroundColor Cyan
Write-Host ""

# Test with non-existent file (should give validation error)
Write-Host "Test 1: Non-existent file (expected to fail with validation error)" -ForegroundColor Yellow
$result = Invoke-PresentationBuilder -TemplatePath './test.pptx' `
  -Variables @{test='value'} `
  -OutputPath './output.pptx' 2>&1

Write-Host $result
