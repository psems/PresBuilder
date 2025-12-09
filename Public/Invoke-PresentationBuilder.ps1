<#
.SYNOPSIS
    Generates a PowerPoint presentation from a template by replacing placeholders with variable values.

.DESCRIPTION
    Reads a PowerPoint template (.pptx) file and replaces [variable_name] placeholders
    with values from a provided hashtable or PSObject. Outputs a new presentation file
    without modifying the original template.
    
    Supports batch processing and pipeline input for automation workflows.
    Compatible with PowerShell 7.0+ on Windows, macOS, and Linux.

.PARAMETER TemplatePath
    Path to the PowerPoint template file (.pptx). Must exist and be readable.
    Accepts relative or absolute paths. Does not modify the original file.
    Alias: -Template

.PARAMETER Variables
    Hashtable or PSObject containing placeholder names (keys) and replacement values (values).
    Example: @{ customer_name = "Acme Corp"; date = "2025-12-08" }
    
    Placeholder names must match exactly (case-sensitive).
    Supports string, number, boolean, and date values.
    Missing placeholders can be skipped or removed via -SkipMissing parameter.

.PARAMETER OutputPath
    Path where the generated presentation will be saved (.pptx format).
    Parent directory is created if it doesn't exist.
    File is overwritten if it already exists.
    Required unless using -FindOnly mode.

.PARAMETER FindOnly
    If specified, searches for placeholders in the template without making replacements.
    Returns an array of PSObjects with placeholder information.
    Useful for template validation and discovery.

.PARAMETER SkipMissing
    If $true (default), placeholders with no matching variable are left unchanged.
    If $false, placeholders with no matching variable are removed (deleted).

.EXAMPLE
    # Replace placeholders and generate presentation
    $variables = @{
        customer_name = "Acme Corp"
        project_date = "December 8, 2025"
        total_amount = "$50,000.00"
    }
    
    Invoke-PresentationBuilder `
        -TemplatePath "C:\Templates\Sales.pptx" `
        -Variables $variables `
        -OutputPath "C:\Output\Acme_Sales.pptx"

.EXAMPLE
    # Find all placeholders in template (validation mode)
    $placeholders = Invoke-PresentationBuilder `
        -TemplatePath "C:\Templates\Sales.pptx" `
        -Variables @{} `
        -FindOnly
    
    $placeholders | ForEach-Object { Write-Host "Found: $($_.Placeholder)" }

.EXAMPLE
    # Pipeline usage for batch processing
    Import-Csv customers.csv | ForEach-Object {
        $vars = @{
            customer_name = $_.Name
            customer_id = $_.ID
            contact_email = $_.Email
        }
        
        Invoke-PresentationBuilder `
            -TemplatePath "template.pptx" `
            -Variables $vars `
            -OutputPath "output\$($_.Name)_Presentation.pptx"
    }

.NOTES
    - Requires DocumentFormat.OpenXml NuGet package
    - Installation: dotnet add package DocumentFormat.OpenXml
    - Template format: Use [variable_name] for placeholders
    - Placeholders work in any text element: titles, bodies, text boxes, notes
    - Design elements, formatting, and layout are preserved
    - Safe for batch/parallel processing (no file locking)

.LINK
    https://github.com/OfficeDev/Open-XML-SDK
    https://learn.microsoft.com/en-us/office/open-xml/open-xml-sdk
#>

function Invoke-PresentationBuilder {
    [CmdletBinding(DefaultParameterSetName = 'Replace')]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [ValidateScript({
            if (-not (Test-Path $_ -PathType Leaf)) {
                throw "Template file not found: $_"
            }
            if ($_ -notmatch '\.pptx?$') {
                throw "File must be a PowerPoint file (.pptx or .ppt): $_"
            }
            $true
        })]
        [Alias('Template')]
        [string]$TemplatePath,

        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [hashtable]$Variables,

        [Parameter(ParameterSetName = 'Replace')]
        [ValidateNotNullOrEmpty()]
        [string]$OutputPath,

        [Parameter(ParameterSetName = 'FindOnly')]
        [switch]$FindOnly,

        [Parameter()]
        [bool]$SkipMissing = $true
    )

    begin {
        Write-Verbose "PresBuilder v0.1.0 - PowerPoint Template Automation"
        
        # Initialize OpenXml assembly once at the beginning
        try {
            $null = Initialize-OpenXmlAssembly
            Write-Verbose "OpenXML SDK initialized successfully"
        }
        catch {
            Write-Error "Failed to initialize OpenXML SDK: $_"
            return
        }
    }

    process {
        try {
            # Resolve to absolute paths
            $resolvedTemplatePath = Convert-Path -Path $TemplatePath
            
            Write-Verbose "Processing template: $resolvedTemplatePath"

            # Prepare output path and copy template if not in FindOnly mode
            $tempWorkingPath = $null
            if (-not $FindOnly) {
                # Resolve output path
                $resolvedOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
                $outputDirectory = Split-Path -Parent -Path $resolvedOutputPath
                
                # Create output directory if needed
                if (-not (Test-Path -Path $outputDirectory)) {
                    $null = New-Item -ItemType Directory -Path $outputDirectory -Force
                    Write-Verbose "Created output directory: $outputDirectory"
                }
                
                # Copy template to output location (so we can edit it directly)
                Write-Verbose "Copying template to output location: $resolvedOutputPath"
                Copy-Item -Path $resolvedTemplatePath -Destination $resolvedOutputPath -Force
                $tempWorkingPath = $resolvedOutputPath
            }
            else {
                # For FindOnly mode, work with the original template
                $tempWorkingPath = $resolvedTemplatePath
            }

            # Open the presentation (copy that we'll modify)
            $doc = Open-PowerPointPresentation -TemplatePath $tempWorkingPath -EditMode $true

            if ($null -eq $doc) {
                throw "Failed to open presentation"
            }

            try {
                # If FindOnly mode, just find and return placeholders
                if ($FindOnly) {
                    Write-Verbose "FindOnly mode enabled - searching for placeholders"
                    $placeholders = Find-PlaceholderText -PresentationDoc $doc
                    
                    Write-Host "Found $($placeholders.Count) placeholders in template" -ForegroundColor Green
                    return $placeholders
                }

                # Normal mode: replace placeholders
                Write-Verbose "Replacing placeholders with variables from hashtable"
                $replacementCount = Replace-PlaceholderText -PresentationDoc $doc -Variables $Variables -SkipMissing $SkipMissing

                Write-Host "✓ Presentation generated successfully" -ForegroundColor Green
                Write-Host "  Output: $resolvedOutputPath" -ForegroundColor Green
                Write-Host "  Replacements made: $replacementCount" -ForegroundColor Green

                # Return success object
                [PSCustomObject]@{
                    Success = $true
                    OutputPath = $resolvedOutputPath
                    ReplacementsMade = $replacementCount
                    TemplatePath = $resolvedTemplatePath
                    Timestamp = Get-Date
                }
            }
            finally {
                # Ensure document is properly closed
                if ($null -ne $doc) {
                    try {
                        Close-PowerPointPresentation -PresentationDoc $doc
                        Write-Verbose "Presentation document closed"
                    }
                    catch {
                        Write-Warning "Error closing presentation document: $_"
                    }
                }
            }
        }
        catch {
            Write-Error "Failed to build presentation from template: $_"
            
            [PSCustomObject]@{
                Success = $false
                Error = $_.Exception.Message
                TemplatePath = $TemplatePath
                OutputPath = if ($FindOnly) { $null } else { $OutputPath }
                Timestamp = Get-Date
            }
        }
    }

    end {
        # Force garbage collection to ensure file handles are released
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        Write-Verbose "PresBuilder processing complete"
    }
}

# Export function
Export-ModuleMember -Function Invoke-PresentationBuilder
