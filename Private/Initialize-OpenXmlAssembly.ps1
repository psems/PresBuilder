<#
.SYNOPSIS
    Initializes and loads the DocumentFormat.OpenXml assembly required for PowerPoint manipulation.

.DESCRIPTION
    Checks if the DocumentFormat.OpenXml NuGet package is installed. If not, provides installation instructions.
    Loads the assembly into the current PowerShell session.

.EXAMPLE
    Initialize-OpenXmlAssembly

.NOTES
    Requires NuGet package: DocumentFormat.OpenXml
    Installation: dotnet add package DocumentFormat.OpenXml
    Or via PowerShell: Install-Package DocumentFormat.OpenXml -SkipDependencies
#>

function Initialize-OpenXmlAssembly {
    [CmdletBinding()]
    param()

    try {
        # Try to load the assembly if already available
        $null = [DocumentFormat.OpenXml.Packaging.PresentationDocument]
        Write-Verbose "DocumentFormat.OpenXml assembly already loaded"
        return $true
    }
    catch {
        Write-Verbose "Assembly not in current session, need to load it..."
    }

    # Assembly not loaded, try to find it in common locations
    $possiblePaths = @(
        # NuGet global packages (macOS/Linux) - prefer newer frameworks first
        "$env:HOME/.nuget/packages/documentformat.openxml/*/lib/net8.0/DocumentFormat.OpenXml.dll",
        "$env:HOME/.nuget/packages/documentformat.openxml/*/lib/net6.0/DocumentFormat.OpenXml.dll",
        "$env:HOME/.nuget/packages/documentformat.openxml/*/lib/net*/DocumentFormat.OpenXml.dll",
        # NuGet global packages (Windows)
        "$env:USERPROFILE\.nuget\packages\documentformat.openxml\*\lib\net8.0\DocumentFormat.OpenXml.dll",
        "$env:USERPROFILE\.nuget\packages\documentformat.openxml\*\lib\net6.0\DocumentFormat.OpenXml.dll",
        "$env:USERPROFILE\.nuget\packages\documentformat.openxml\*\lib\net*\DocumentFormat.OpenXml.dll",
        # Local project packages
        "./packages/DocumentFormat.OpenXml*/lib/net8.0/DocumentFormat.OpenXml.dll",
        "./packages/DocumentFormat.OpenXml*/lib/net6.0/DocumentFormat.OpenXml.dll",
        "./packages/DocumentFormat.OpenXml*/lib/net*/DocumentFormat.OpenXml.dll",
        # dotnet global tools
        "$env:HOME/.dotnet/tools/*/DocumentFormat.OpenXml.dll",
        # Common system locations
        "/usr/local/share/dotnet/*/DocumentFormat.OpenXml.dll",
        "/opt/homebrew/share/dotnet/*/DocumentFormat.OpenXml.dll"
    )

    $assemblyPath = $null
    foreach ($pattern in $possiblePaths) {
        $found = @(Get-Item -Path $pattern -ErrorAction SilentlyContinue | Sort-Object -Property FullName -Descending | Select-Object -First 1)
        if ($found) {
            $assemblyPath = $found[0].FullName
            Write-Verbose "Found assembly candidate at: $assemblyPath"
            break
        }
    }

    if ($null -eq $assemblyPath) {
        throw @"
DocumentFormat.OpenXml assembly not found. Please install the NuGet package:

Option 1 (Recommended): Using dotnet CLI
  dotnet add package DocumentFormat.OpenXml

Option 2: Using PowerShell Package Manager
  Install-Package DocumentFormat.OpenXml -SkipDependencies

For more information: https://github.com/OfficeDev/Open-XML-SDK

Diagnostic info:
  HOME: $env:HOME
  Expected location: $env:HOME/.nuget/packages/documentformat.openxml/*/lib/net*/DocumentFormat.OpenXml.dll
"@
    }

    try {
        Write-Verbose "Loading assembly from: $assemblyPath"
        
        # Load dependencies in correct order:
        # 1. System.IO.Packaging
        # 2. DocumentFormat.OpenXml.Framework
        # 3. DocumentFormat.OpenXml
        
        # First: System.IO.Packaging
        $packagingPaths = @(
            "$env:HOME/.nuget/packages/system.io.packaging/*/lib/net8.0/System.IO.Packaging.dll",
            "$env:HOME/.nuget/packages/system.io.packaging/*/lib/net6.0/System.IO.Packaging.dll"
        )
        
        foreach ($pattern in $packagingPaths) {
            $found = @(Get-Item -Path $pattern -ErrorAction SilentlyContinue | Sort-Object -Property FullName -Descending | Select-Object -First 1)
            if ($found) {
                try {
                    Write-Verbose "Loading dependency: $($found[0].FullName)"
                    [Reflection.Assembly]::LoadFrom($found[0].FullName) | Out-Null
                    break
                }
                catch {
                    Write-Verbose "Could not load System.IO.Packaging: $_"
                }
            }
        }
        
        # Second: DocumentFormat.OpenXml.Framework (this is critical!)
        $frameworkPaths = @(
            "$env:HOME/.nuget/packages/documentformat.openxml.framework/*/lib/net8.0/DocumentFormat.OpenXml.Framework.dll",
            "$env:HOME/.nuget/packages/documentformat.openxml.framework/*/lib/net6.0/DocumentFormat.OpenXml.Framework.dll"
        )
        
        foreach ($pattern in $frameworkPaths) {
            $found = @(Get-Item -Path $pattern -ErrorAction SilentlyContinue | Sort-Object -Property FullName -Descending | Select-Object -First 1)
            if ($found) {
                try {
                    Write-Verbose "Loading dependency: $($found[0].FullName)"
                    [Reflection.Assembly]::LoadFrom($found[0].FullName) | Out-Null
                    break
                }
                catch {
                    Write-Verbose "Could not load DocumentFormat.OpenXml.Framework: $_"
                }
            }
        }
        
        # Finally: DocumentFormat.OpenXml
        $asm = [Reflection.Assembly]::LoadFrom($assemblyPath)
        Write-Verbose "DocumentFormat.OpenXml assembly loaded: $($asm.FullName)"
        
        # Verify we can actually access the type using reflection
        $typeName = "DocumentFormat.OpenXml.Packaging.PresentationDocument"
        $type = $asm.GetType($typeName, $false)
        
        if ($null -eq $type) {
            throw "PresentationDocument type not found in loaded assembly after loading all dependencies"
        }
        
        Write-Verbose "Type '$typeName' verified available in loaded assembly"
        return $true
    }
    catch {
        throw "Failed to load assembly from $assemblyPath : $_"
    }
}
