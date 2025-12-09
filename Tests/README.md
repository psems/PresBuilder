# PresBuilder Tests

Test scripts for validating PresBuilder module functionality.

## Test Scripts

### test-module.ps1
Tests basic module loading and function availability.

**Usage:**
```powershell
./test-module.ps1
```

**What it tests:**
- Module imports without errors
- Public functions are exported
- Private functions are not exposed

---

### test-diagnostic.ps1
Runs diagnostic checks for OpenXML SDK and dependencies.

**Usage:**
```powershell
./test-diagnostic.ps1
```

**What it tests:**
- DocumentFormat.OpenXml assembly availability
- Assembly can be loaded
- Type references are accessible

---

### test-function.ps1
Tests the main Invoke-PresentationBuilder function.

**Usage:**
```powershell
./test-function.ps1
```

**What it tests:**
- Function accepts parameters correctly
- Template processing works
- Output files are generated

---

## Running All Tests

Run all test scripts sequentially:

```powershell
Get-ChildItem -Path . -Filter "test-*.ps1" | ForEach-Object {
    Write-Host "`n=== Running $($_.Name) ===" -ForegroundColor Cyan
    & $_.FullName
}
```

## Test Results

See [MODULE_TEST_RESULTS.md](MODULE_TEST_RESULTS.md) for detailed test execution history and results.

## Requirements

- PowerShell 7.0+
- DocumentFormat.OpenXml NuGet package installed
- PresBuilder module loaded
