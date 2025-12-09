# PresBuilder Examples

Example templates and usage scripts for PresBuilder module.

## Files

### Template.pptx
Sample PowerPoint template demonstrating placeholder syntax.

**Placeholders included:**
- `[customer_name]` - Customer or company name
- `[project_date]` - Project start date
- `[total_amount]` - Total investment amount

Use this template to test basic functionality or as a starting point for your own templates.

---

### Example-Usage.ps1
Comprehensive examples showing different usage patterns.

**What's included:**
- Basic single file generation
- Batch processing from arrays
- CSV import and processing
- Pipeline usage patterns
- FindOnly mode for validation
- Error handling examples
- Future REST API integration patterns

**Run examples:**
```powershell
# View the examples
Get-Content ./Example-Usage.ps1

# Run specific examples (edit file to uncomment desired example)
./Example-Usage.ps1
```

---

## Creating Your Own Template

1. Open PowerPoint
2. Design your presentation with your branding/layout
3. Add placeholders using `[variable_name]` syntax wherever you want dynamic content
4. Save as `.pptx` format
5. Use with `Invoke-PresentationBuilder`

**Placeholder Rules:**
- Use square brackets: `[variable_name]`
- Variable names can contain: letters, numbers, underscores
- Case-sensitive: `[Name]` and `[name]` are different
- Can be used anywhere text appears: titles, body, text boxes

---

## Output Directory

Generated presentations are saved to `./Examples/Output/` by default (this directory is ignored by git).

Create it if needed:
```powershell
New-Item -ItemType Directory -Path ./Output -Force
```

---

**For complete documentation, see README.md in the root directory.**
