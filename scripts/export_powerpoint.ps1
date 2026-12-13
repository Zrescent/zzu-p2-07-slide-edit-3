param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$PdfPath
)
$ErrorActionPreference = 'Stop'
$application = $null
$presentation = $null
try {
    $application = New-Object -ComObject PowerPoint.Application
    # ReadOnly=True, Untitled=False, WithWindow=False.
    $presentation = $application.Presentations.Open($Path, $true, $false, $false)
    # ppSaveAsPDF = 32. The source remains read-only.
    $presentation.SaveAs($PdfPath, 32)
}
finally {
    try {
        if ($null -ne $presentation) {
            try { $presentation.Close() } catch { Write-Warning $_.Exception.Message }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation)
        }
    }
    finally {
        if ($null -ne $application) {
            try { $application.Quit() } catch { Write-Warning $_.Exception.Message }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($application)
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
