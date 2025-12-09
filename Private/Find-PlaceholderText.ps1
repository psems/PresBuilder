<#
.SYNOPSIS
    Finds all text containing variable placeholders in a presentation.

.DESCRIPTION
    Scans all slides and shapes for text matching the [variable_name] pattern.
    Returns an array of objects containing location and matching text.

.PARAMETER PresentationDoc
    The PresentationDocument object to search

.PARAMETER Pattern
    Regex pattern to search for. Default: \[(\w+)\]

.EXAMPLE
    $matches = Find-PlaceholderText -PresentationDoc $doc

.NOTES
    Uses regex to identify placeholders in format [variable_name]
#>

function Find-PlaceholderText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [DocumentFormat.OpenXml.Packaging.PresentationDocument]$PresentationDoc,

        [Parameter()]
        [string]$Pattern = '\[(\w+)\]'
    )

    $matches = @()
    
    try {
        $slideNumber = 0
        
        foreach ($slidePart in $PresentationDoc.PresentationPart.SlideParts) {
            $slideNumber++
            $shapeNumber = 0
            
            # Get all text elements in the slide
            $textElements = $slidePart.Slide.Descendants([DocumentFormat.OpenXml.Drawing.Text])
            
            foreach ($textElement in $textElements) {
                $shapeNumber++
                $text = $textElement.Text
                
                if ($text -match $Pattern) {
                    $placeholders = [regex]::Matches($text, $Pattern)
                    
                    foreach ($placeholder in $placeholders) {
                        $matches += [PSCustomObject]@{
                            SlideNumber = $slideNumber
                            ShapeNumber = $shapeNumber
                            OriginalText = $text
                            Placeholder = $placeholder.Value
                            VariableName = $placeholder.Groups[1].Value
                            TextElement = $textElement
                        }
                    }
                }
            }
        }
        
        Write-Verbose "Found $($matches.Count) placeholders in presentation"
        return $matches
    }
    catch {
        throw "Error searching for placeholder text: $_"
    }
}
