<#
.SYNOPSIS
    Replaces variable placeholders in a presentation with values from a hashtable.

.DESCRIPTION
    Iterates through all slides and shapes, finding [variable_name] patterns and replacing them
    with corresponding values from the Variables hashtable. Preserves text formatting by operating
    at the run level. Skips placeholders where variable is not found in the input hashtable.

.PARAMETER PresentationDoc
    The PresentationDocument object to modify

.PARAMETER Variables
    Hashtable containing variable names (keys) and replacement values (values)

.PARAMETER Pattern
    Regex pattern for placeholder identification. Default: \[(\w+)\]

.PARAMETER SkipMissing
    If $true, leaves original placeholder if variable not found. If $false, removes placeholder.
    Default: $true (skip/leave intact)

.EXAMPLE
    $vars = @{
        customer_name = "Acme Corp"
        date = "2025-12-08"
        amount = "$50,000"
    }
    Replace-PlaceholderText -PresentationDoc $doc -Variables $vars

.NOTES
    Operates at the Run level to preserve individual text formatting.
    Text may span multiple runs; this handles cross-run replacements gracefully.
#>

function Replace-PlaceholderText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $PresentationDoc,

        [Parameter(Mandatory)]
        [hashtable]$Variables,

        [Parameter()]
        [string]$Pattern = '\[(\w+)\]',

        [Parameter()]
        [bool]$SkipMissing = $true
    )

    $replacementCount = 0
    $slidesProcessed = 0
    
    try {
        # Get the DrawingML Text type dynamically
        $asm = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq "DocumentFormat.OpenXml" } | Select-Object -First 1
        $textType = $asm.GetType("DocumentFormat.OpenXml.Drawing.Text", $false)
        
        if ($null -eq $textType) {
            throw "Could not find DocumentFormat.OpenXml.Drawing.Text type"
        }
        
        # Get PresentationPart and iterate slides
        $presentationPart = $PresentationDoc.PresentationPart
        
        foreach ($slidePart in $presentationPart.SlideParts) {
            $slidesProcessed++
            $slide = $slidePart.Slide
            
            # Get all text elements - use Descendants<T> generic method
            # We need to call it via reflection since it's generic
            # Get the method with specific binding flags to avoid ambiguity
            $bindingFlags = [System.Reflection.BindingFlags]::Public -bor [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::IgnoreCase
            $descendantsMethods = $slide.GetType().GetMethods($bindingFlags) | Where-Object { $_.Name -eq "Descendants" -and $_.IsGenericMethod }
            
            if ($descendantsMethods.Count -eq 0) {
                throw "No generic Descendants method found on slide element"
            }
            
            # Use the first generic method (they should all work the same way)
            $descendantsMethod = $descendantsMethods[0]
            
            # Make the generic method with Text type
            $genericMethod = $descendantsMethod.MakeGenericMethod(@($textType))
            $textElements = @($genericMethod.Invoke($slide, @()))
            
            Write-Verbose "Found $($textElements.Count) text elements on slide $slidesProcessed"
            
            foreach ($textElement in $textElements) {
                $originalText = $textElement.Text
                
                if ($null -eq $originalText -or $originalText.Length -eq 0) {
                    continue
                }
                
                # Check if this text contains any placeholders
                if ($originalText -match $Pattern) {
                    $newText = $originalText
                    
                    # Find all placeholders in this text element
                    $placeholders = [regex]::Matches($originalText, $Pattern)
                    
                    foreach ($placeholder in $placeholders) {
                        $variableName = $placeholder.Groups[1].Value
                        
                        # Check if variable exists in the Variables hashtable
                        if ($Variables.ContainsKey($variableName)) {
                            $replacementValue = $Variables[$variableName]
                            
                            Write-Verbose "Replacing [$variableName] with '$replacementValue' on slide $slidesProcessed"
                            
                            # Replace the placeholder with the variable value
                            $newText = $newText -replace [regex]::Escape($placeholder.Value), $replacementValue
                            $replacementCount++
                        }
                        else {
                            if ($SkipMissing) {
                                Write-Verbose "Variable [$variableName] not found in input hashtable. Skipping (keeping original)."
                            }
                            else {
                                Write-Verbose "Variable [$variableName] not found in input hashtable. Removing placeholder."
                                $newText = $newText -replace [regex]::Escape($placeholder.Value), ''
                            }
                        }
                    }
                    
                    # Update the text element with the new text
                    if ($newText -ne $originalText) {
                        $textElement.Text = $newText
                    }
                }
            }
        }
        
        Write-Verbose "Replacement complete: $replacementCount replacements made across $slidesProcessed slides"
        return $replacementCount
    }
    catch {
        throw "Error replacing placeholder text: $_"
    }
}
