# PresBuilder Module
# Automates PowerPoint presentation generation by replacing variable placeholders using OpenXML SDK

# Get the script root
$ModuleRoot = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
Write-Verbose "PresBuilder: Module root is $ModuleRoot"

# Load private function files
$PrivateFunctionsPath = Join-Path -Path $ModuleRoot -ChildPath "Private"
if (Test-Path -Path $PrivateFunctionsPath) {
    Write-Verbose "PresBuilder: Loading private functions from $PrivateFunctionsPath"
    Get-ChildItem -Path $PrivateFunctionsPath -Filter "*.ps1" | ForEach-Object {
        Write-Verbose "PresBuilder: Sourcing $($_.Name)"
        . $_.FullName
    }
}

# Load public function files  
$PublicFunctionsPath = Join-Path -Path $ModuleRoot -ChildPath "Public"
if (Test-Path -Path $PublicFunctionsPath) {
    Write-Verbose "PresBuilder: Loading public functions from $PublicFunctionsPath"
    Get-ChildItem -Path $PublicFunctionsPath -Filter "*.ps1" | ForEach-Object {
        Write-Verbose "PresBuilder: Sourcing $($_.Name)"
        . $_.FullName
    }
}

Write-Verbose "PresBuilder module loaded (v0.1.0)"
