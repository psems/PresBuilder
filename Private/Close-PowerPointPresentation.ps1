<#
.SYNOPSIS
    Properly closes a PowerPoint presentation and releases resources.

.DESCRIPTION
    Closes the PresentationDocument by calling Dispose(). When a PresentationDocument
    is opened from a file path in edit mode, closing it will save any changes made.

.PARAMETER PresentationDoc
    The PresentationDocument object to close

.EXAMPLE
    Close-PowerPointPresentation -PresentationDoc $doc

.NOTES
    Always call this function to ensure proper resource cleanup and file handle release
#>

function Close-PowerPointPresentation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $PresentationDoc
    )

    try {
        if ($null -eq $PresentationDoc) {
            Write-Verbose "PresentationDocument is null, nothing to close"
            return
        }

        Write-Verbose "Closing PresentationDocument (disposing)"
        $PresentationDoc.Dispose()

        # Force garbage collection to release file handles
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        
        Write-Verbose "Presentation document disposed"
    }
    catch {
        Write-Error "Error closing PowerPoint presentation: $_"
        throw
    }
}
