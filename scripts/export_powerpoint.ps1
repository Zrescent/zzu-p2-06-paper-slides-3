param(
    [Parameter(Mandatory = $true)][string]$InputPptx,
    [Parameter(Mandatory = $true)][string]$OutputPdf
)
$ErrorActionPreference = "Stop"
$application = $null
$presentation = $null
try {
    $application = New-Object -ComObject PowerPoint.Application
    # ReadOnly=True, Untitled=False, WithWindow=False. ppSaveAsPDF=32.
    $presentation = $application.Presentations.Open($InputPptx, $true, $false, $false)
    $presentation.SaveAs($OutputPdf, 32)
    $presentation.Close()
    $presentation = $null
}
finally {
    if ($null -ne $presentation) { $presentation.Close() }
    if ($null -ne $application) { $application.Quit() }
    if ($null -ne $presentation) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) }
    if ($null -ne $application) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($application) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
