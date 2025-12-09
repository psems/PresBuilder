<#
.SYNOPSIS
    Opens a PowerPoint presentation using the OpenXml SDK.

.DESCRIPTION
    Opens a .pptx file as a PresentationDocument object with the specified edit mode.
    Returns the PresentationDocument object for further processing.

.PARAMETER TemplatePath
    Full path to the .pptx template file

.PARAMETER EditMode
    If $true, opens in edit mode. If $false, opens in read-only mode. Default: $true

.EXAMPLE
    $doc = Open-PowerPointPresentation -TemplatePath "C:\Templates\Sales.pptx" -EditMode $true

.NOTES
    Caller is responsible for closing the document via Close-PowerPointPresentation
#>

function Open-PowerPointPresentation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateScript({ Test-Path $_ -PathType Leaf })]
        [string]$TemplatePath,

        [Parameter()]
        [bool]$EditMode = $true
    )

    try {
        # Convert to absolute path
        $absolutePath = [string](Convert-Path -Path $TemplatePath)

        Write-Verbose "Opening PowerPoint presentation: $absolutePath (EditMode: $EditMode)"

        # Get all loaded DocumentFormat.OpenXml assemblies
        $asm = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq "DocumentFormat.OpenXml" } | Select-Object -First 1
        
        if ($null -eq $asm) {
            throw "DocumentFormat.OpenXml assembly not loaded in current AppDomain"
        }

        # Get the PresentationDocument type from the loaded assembly
        $presentationType = $asm.GetType("DocumentFormat.OpenXml.Packaging.PresentationDocument", $false)
        
        if ($null -eq $presentationType) {
            throw "PresentationDocument type not found in DocumentFormat.OpenXml assembly"
        }

        # Build parameter types array - need FileMode and FileAccess enums
        $fileStreamType = [System.IO.FileStream]
        $fileModeType = [System.IO.FileMode]
        $fileAccessType = [System.IO.FileAccess]
        
        # The actual signature is: Open(string path, bool isEditable)
        # Let's find the exact method
        $methods = $presentationType.GetMethods([System.Reflection.BindingFlags]"Public,Static") | Where-Object { $_.Name -eq "Open" }
        
        if ($methods.Count -eq 0) {
            throw "Open method not found on PresentationDocument type"
        }
        
        # Find the overload with (string, bool) parameters
        $openMethod = $null
        foreach ($method in $methods) {
            $params = $method.GetParameters()
            if ($params.Count -eq 2 -and $params[0].ParameterType.Name -eq "String" -and $params[1].ParameterType.Name -eq "Boolean") {
                $openMethod = $method
                break
            }
        }
        
        if ($null -eq $openMethod) {
            Write-Verbose "Available Open methods:"
            foreach ($method in $methods) {
                $paramList = ($method.GetParameters() | ForEach-Object { "$($_.ParameterType.Name)" }) -join ", "
                Write-Verbose "  Open($paramList)"
            }
            throw "Could not find Open(string, bool) method"
        }

        # Call the method with explicit string and bool conversion
        $doc = $openMethod.Invoke($null, @([string]$absolutePath, [bool]$EditMode))

        if ($null -eq $doc) {
            throw "Failed to open presentation: $absolutePath"
        }

        Write-Verbose "Presentation opened successfully"
        return $doc
    }
    catch {
        throw "Error opening PowerPoint presentation: $_"
    }
}
