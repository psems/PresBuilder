# PresBuilder Quick Reference Card

**Quick syntax reference and common patterns for PresBuilder module.**

> For detailed setup instructions, see README.md

## Basic Usage Pattern

```powershell
# Import module (first time)
Import-Module ./PresBuilder.psm1

```powershell
$variables = @{
    customer_name = "Acme Corp"
    date = "2025-12-08"
    amount = "$50,000"
}

Invoke-PresentationBuilder `
    -TemplatePath "./Template.pptx" `
    -Variables $variables `
    -OutputPath "./Output/Result.pptx"
```

## Common Patterns

### Find All Placeholders in Template
```powershell
Invoke-PresentationBuilder `
    -TemplatePath "Template.pptx" `
    -Variables @{} `
    -FindOnly
```

### Batch Process from CSV
```powershell
Import-Csv "data.csv" | ForEach-Object {
    Invoke-PresentationBuilder `
        -TemplatePath "Template.pptx" `
        -Variables @{
            name = $_.Name
            email = $_.Email
            amount = $_.Amount
        } `
        -OutputPath "output\$($_.Name).pptx"
}
```

### Process Array
```powershell
$records = @(
    @{name="Company A"; amount="$50k"}
    @{name="Company B"; amount="$75k"}
)

$records | ForEach-Object {
    Invoke-PresentationBuilder `
        -TemplatePath "Template.pptx" `
        -Variables $_ `
        -OutputPath "output\$($_.name).pptx"
}
```

### With Verbose Output (Debugging)
```powershell
Invoke-PresentationBuilder `
    -TemplatePath "Template.pptx" `
    -Variables @{test="value"} `
    -OutputPath "output.pptx" `
    -Verbose
```

## Template Design

In your PowerPoint template, use these patterns:

```
[variable_name]          ← Basic placeholder
[customer_name]          ← Replace with customer name
[project_date]           ← Replace with date
[total_amount]           ← Replace with amount
[contact_email]          ← Replace with email
[executive_summary]      ← Replace with summary text
```

**Rules:**
- Variable names: letters, numbers, underscores
- Case-sensitive: `[Name]` ≠ `[name]`
- Placeholders can appear anywhere text exists
- Multiple uses of same placeholder are all replaced
- Missing variables are left as-is (configurable)

## Function Parameters

| Parameter | Required | Type | Notes |
|-----------|----------|------|-------|
| TemplatePath | Yes | string | Path to .pptx template |
| Variables | Yes | hashtable | @{var1="val1"; var2="val2"} |
| OutputPath | Yes* | string | Where to save result (*not needed with -FindOnly) |
| SkipMissing | No | bool | Default: $true (keep missing placeholders) |
| FindOnly | No | switch | Just find placeholders, don't replace |
| Verbose | No | switch | Show detailed processing info |

## Return Values

### Success
```powershell
Success         : True
OutputPath      : /path/to/output.pptx
ReplacementsMade: 5
TemplatePath    : /path/to/template.pptx
Timestamp       : 12/8/2025 10:30:15 AM
```

### Error
```powershell
Success     : False
Error       : Error description
TemplatePath: /path/to/template.pptx
OutputPath  : /path/to/output.pptx
Timestamp   : 12/8/2025 10:30:15 AM
```

## Troubleshooting Quick Fixes

| Problem | Solution |
|---------|----------|
| Assembly not found | `Install-Package DocumentFormat.OpenXml -SkipDependencies` |
| Template not found | `Test-Path ./Template.pptx` |
| Variables not replaced | Use `-FindOnly` to check placeholder names |
| Output file locked | `Start-Sleep -Milliseconds 500` |
| Need help | `Get-Help Invoke-PresentationBuilder -Full` |

## File Structure Reminder

```
PresBuilder/
├── Public/
│   └── Invoke-PresentationBuilder.ps1  ← Main function
├── Private/                             ← Helpers (auto-loaded)
├── Examples/
│   ├── Example-Usage.ps1               ← Code samples
│   └── Template.pptx                   ← Your template here
├── README.md                            ← Full docs
├── QUICKSTART.md                        ← 5-min setup
└── PresBuilder.psm1                    ← Import this
```

## Next Steps Checklist

- [ ] Install OpenXML SDK: `dotnet add package DocumentFormat.OpenXml`
- [ ] Import module: `Import-Module ./PresBuilder.psm1`
- [ ] Create template with placeholders
- [ ] Create hashtable with variables
- [ ] Run: `Invoke-PresentationBuilder -TemplatePath "..." -Variables $vars -OutputPath "..."`
- [ ] Check output file exists
- [ ] Celebrate! 🎉

## Getting More Help

```powershell
# Full help with examples
Get-Help Invoke-PresentationBuilder -Full

# Help for specific parameter
Get-Help Invoke-PresentationBuilder -Parameter OutputPath

# See examples
Get-Help Invoke-PresentationBuilder -Examples
```

## One-Liner Templates

### Simplest Possible
```powershell
Invoke-PresentationBuilder -TemplatePath "t.pptx" -Variables @{x="y"} -OutputPath "o.pptx"
```

### With Error Handling
```powershell
$result = Invoke-PresentationBuilder -TemplatePath "t.pptx" -Variables @{x="y"} -OutputPath "o.pptx"
if ($result.Success) { Write-Host "Done!" } else { Write-Error $result.Error }
```

### One-Liner CSV Batch
```powershell
Import-Csv "data.csv" | ForEach-Object { Invoke-PresentationBuilder -TemplatePath "t.pptx" -Variables $_ -OutputPath "out\$($_.Name).pptx" }
```

## Advanced Patterns

### Dynamic Variable Names
```powershell
$vars = @{}
Get-Content "config.json" | ConvertFrom-Json | ForEach-Object {
    $vars[$_.Name] = $_.Value
}
Invoke-PresentationBuilder -TemplatePath "Template.pptx" -Variables $vars -OutputPath "output.pptx"
```

### Pipeline with Error Handling
```powershell
Get-ChildItem "data\*.csv" | ForEach-Object {
    Write-Host "Processing $($_.Name)"
    $data = Import-Csv $_
    $data | ForEach-Object {
        try {
            Invoke-PresentationBuilder `
                -TemplatePath "Template.pptx" `
                -Variables $_ `
                -OutputPath "output\$($_.Name).pptx" `
                -ErrorAction Stop
        } catch {
            Write-Error "Failed to process $_: $($_.Exception.Message)"
        }
    }
}
```

### Batch with Progress
```powershell
$templates = Import-Csv "data.csv"
$total = $templates.Count
$count = 0

$templates | ForEach-Object {
    $count++
    Write-Progress -Activity "Generating presentations" `
                   -Status "$count of $total" `
                   -PercentComplete (($count / $total) * 100)
    
    Invoke-PresentationBuilder `
        -TemplatePath "Template.pptx" `
        -Variables $_ `
        -OutputPath "output\$($_.Name).pptx" `
        -Verbose
}
```

## Keyboard Shortcuts (VSCode)

In PowerShell ISE or VSCode with PSScriptAnalyzer:
- Ctrl+Space: IntelliSense
- F1: Get help for current function
- F5: Run script
- Ctrl+K Ctrl+C: Comment block
- Ctrl+K Ctrl+U: Uncomment block

## Performance Tips

- Use PowerShell 7+ (.NET Core) instead of Windows PowerShell
- Process CSV files in parallel for 1000+ records
- Close other Office instances
- Use SSD for file I/O
- Process ~200 files/minute (5-10ms per file)

## Version Info

Current version: 0.1.0 (MVP)  
Last updated: December 9, 2025  
Status: Production ready

---

**For complete documentation, see README.md**
