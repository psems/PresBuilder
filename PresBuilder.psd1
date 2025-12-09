@{
    RootModule = 'PresBuilder.psm1'
    ModuleVersion = '0.1.0'
    GUID = 'a1b2c3d4-e5f6-g7h8-i9j0-k1l2m3n4o5p6'
    Author = 'PresBuilder'
    CompanyName = 'PresBuilder'
    Description = 'PowerShell utility for building presentations from templates by replacing variable placeholders using OpenXML SDK'
    PowerShellVersion = '7.0'
    
    FunctionsToExport = @(
        'Invoke-PresentationBuilder'
    )
    
    PrivateFunctionPrefix = ''
    
    NestedModules = @()
    
    RequiredModules = @()
    
    RequiredAssemblies = @()
    
    FileList = @(
        'PresBuilder.psm1'
        'PresBuilder.psd1'
        'Public/Invoke-PresentationBuilder.ps1'
        'Private/Initialize-OpenXmlAssembly.ps1'
        'Private/Open-PowerPointPresentation.ps1'
        'Private/Find-PlaceholderText.ps1'
        'Private/Replace-PlaceholderText.ps1'
        'Private/Close-PowerPointPresentation.ps1'
    )
    
    PrivateData = @{
        PSData = @{
            Tags = @('PowerPoint', 'OpenXML', 'Template', 'Automation')
            LicenseUri = 'https://opensource.org/licenses/MIT'
            ProjectUri = 'https://github.com/yourorg/PresBuilder'
            ReleaseNotes = 'Initial release - text placeholder replacement in slides'
        }
    }
    
    HelpInfoURI = ''
}
