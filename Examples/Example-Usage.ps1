<#
.SYNOPSIS
    Example usage of PresBuilder module for PowerPoint automation

.DESCRIPTION
    Demonstrates how to use Invoke-PresentationBuilder to generate presentations
    from templates by replacing variable placeholders with actual data.

.NOTES
    Before running:
    1. Install DocumentFormat.OpenXml NuGet package:
       dotnet add package DocumentFormat.OpenXml
    
    2. Import the PresBuilder module:
       Import-Module "./PresBuilder.psm1"
    
    3. Ensure you have a template file with [variable_name] placeholders
#>

# Import the module (adjust path as needed)
Import-Module "./PresBuilder.psm1" -Verbose

# Example 1: Basic usage with a single presentation
Write-Host "Example 1: Basic Presentation Generation" -ForegroundColor Cyan
$variables = @{
    customer_name = "Acme Corporation"
    project_date = "December 8, 2025"
    total_amount = "$50,000.00"
    contact_person = "John Smith"
    project_description = "Enterprise Software Implementation"
}

# Assuming you have a template at ./Examples/Template.pptx
# Uncomment the line below to run (after creating the template)
# Invoke-PresentationBuilder `
#     -TemplatePath "./Examples/Template.pptx" `
#     -Variables $variables `
#     -OutputPath "./Examples/Output/Acme_Corporation.pptx" `
#     -Verbose

Write-Host "Note: Create a template first with placeholders like [customer_name], [project_date], etc."
Write-Host ""

# Example 2: Using FindOnly mode to validate template variables
Write-Host "Example 2: Finding Placeholders (Validation Mode)" -ForegroundColor Cyan
Write-Host "This shows how to discover all placeholders in a template before processing bulk data"
Write-Host ""

# Uncomment to use:
# $placeholders = Invoke-PresentationBuilder `
#     -TemplatePath "./Examples/Template.pptx" `
#     -Variables @{} `
#     -FindOnly `
#     -Verbose
#
# Write-Host "Template contains these placeholders:" -ForegroundColor Yellow
# $placeholders | ForEach-Object {
#     Write-Host "  [$($_.VariableName)] on Slide $($_.SlideNumber)"
# }
# Write-Host ""

# Example 3: Batch processing with CSV data
Write-Host "Example 3: Batch Processing from CSV Data" -ForegroundColor Cyan
Write-Host "This example shows how to process multiple records from a CSV file"
Write-Host ""

<# Uncomment to use with actual CSV:

# Sample CSV content would be:
# Name,ID,Email,Amount,Date
# Acme Corp,001,john@acme.com,$50000,2025-12-08
# TechStart Inc,002,sarah@techstart.com,$75000,2025-12-09
# Global Services,003,mike@global.com,$100000,2025-12-10

Import-Csv "./Examples/sample_data.csv" | ForEach-Object {
    Write-Host "Processing: $($_.Name)" -ForegroundColor Yellow
    
    $vars = @{
        customer_name = $_.Name
        customer_id = $_.ID
        contact_email = $_.Email
        total_amount = $_.Amount
        project_date = $_.Date
    }
    
    Invoke-PresentationBuilder `
        -TemplatePath "./Examples/Template.pptx" `
        -Variables $vars `
        -OutputPath "./Examples/Output/$($_.Name -replace '\s+', '_').pptx" `
        -Verbose
    
    Write-Host ""
}

#>

# Example 4: Using PSCustomObject for more complex structures
Write-Host "Example 4: Complex Data Structures" -ForegroundColor Cyan
Write-Host "This example shows using PSCustomObject with nested properties"
Write-Host ""

<# Uncomment to use:

$customerData = @{
    customer_name = "Enterprise Global Ltd"
    customer_id = "EG-2025-001"
    contact_person = "Jane Doe"
    contact_email = "jane.doe@enterprise.com"
    contact_phone = "+1-555-0123"
    project_date = "December 8, 2025"
    project_end_date = "June 8, 2026"
    total_amount = "$250,000.00"
    currency = "USD"
    business_unit = "Strategic Partnerships"
    project_description = "Multi-phase digital transformation initiative"
    success_criteria = "30% cost reduction, 50% efficiency gain"
}

Invoke-PresentationBuilder `
    -TemplatePath "./Examples/Template.pptx" `
    -Variables $customerData `
    -OutputPath "./Examples/Output/Enterprise_Global_Ltd.pptx" `
    -SkipMissing $true `
    -Verbose

#>

# Example 5: Future Integration - REST API Data Source
Write-Host "Example 5: Future Extension - REST API Integration" -ForegroundColor Cyan
Write-Host "This is a preview of how REST API integration could work in future versions"
Write-Host ""

<# Planned for future:

# Get customer data from REST API
$customerData = Invoke-RestMethod -Uri "https://api.example.com/customers/123"

# Transform API response to match expected variables
$variables = @{
    customer_name = $customerData.CompanyName
    customer_id = $customerData.AccountID
    contact_person = $customerData.PrimaryContact.Name
    contact_email = $customerData.PrimaryContact.Email
    total_amount = "$($customerData.ContractValue)"
    project_date = $customerData.StartDate
}

Invoke-PresentationBuilder `
    -TemplatePath "./Examples/Template.pptx" `
    -Variables $variables `
    -OutputPath "./Examples/Output/$($customerData.CompanyName).pptx"

#>

Write-Host ""
Write-Host "For more help, use: Get-Help Invoke-PresentationBuilder -Full" -ForegroundColor Cyan
