# Create a new SAS Enterprise Guide automation session
# Change the ProgID version if running a different version of EG
$egVersion = "SASEGObjectModel.Application.8.1"

try {
    $application = New-Object -ComObject $egVersion -ErrorAction Stop
}
catch {
    Write-Host "ERROR: Could not create the COM object '$egVersion'." -ForegroundColor Red
    Write-Host "    $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "$($application.Name), Version: $($application.Version)"

$application.Quit()
