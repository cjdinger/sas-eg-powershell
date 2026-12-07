<#
.SYNOPSIS
    Runs a local SAS program through SAS Enterprise Guide automation and saves the log and HTML results.

.DESCRIPTION
    Starts a local SAS Enterprise Guide (EG) session via COM, loads the text of a
    local .sas file into a new code item in a temporary project, runs it on the
    server EG is connected to, then saves the log and HTML result locally.

    Output is written to a subfolder, named after the SAS file, under -OutputPath:
        <OutputPath>\<SasFileName>\<SasFileName>.log
        <OutputPath>\<SasFileName>\<SasFileName>.html

    Requirements:
      * SAS Enterprise Guide installed on this machine
      * A default server/connection that EG can use without prompting
        (or specify one with -Server)
      * A PowerShell host with the same bitness as EG. For 32-bit EG on 64-bit
        Windows, use C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe

    Exit codes: 0 = success, 1 = failure (details written to the error stream).

.PARAMETER Path
    Path of the local SAS program to run.

.PARAMETER OutputPath
    Folder in which the results subfolder is created. Defaults to the current directory.

.PARAMETER Server
    Optional name of the SAS server to run on (for example "SASApp").
    If omitted, EG uses its default server.

.PARAMETER EgVersion
    COM ProgID of the EG automation object. Change this if you run a different EG version.

.EXAMPLE
    .\BatchSubmit.ps1 C:\sas\myprogram.sas

    Runs the program and writes .\myprogram\myprogram.log and .\myprogram\myprogram.html.

.EXAMPLE
    .\BatchSubmit.ps1 -Path .\report.sas -OutputPath D:\results -Server SASApp -Verbose

    Runs on the SASApp server, saves results under D:\results\report\, and shows progress detail.
#>
#Requires -Version 5.0
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateScript({
        if (Test-Path -LiteralPath $_ -PathType Leaf) { $true }
        else { throw "SAS file '$_' does not exist or is not a file." }
    })]
    [string]$Path,

    [ValidateScript({
        if (Test-Path -LiteralPath $_ -PathType Container) { $true }
        else { throw "Output folder '$_' does not exist." }
    })]
    [string]$OutputPath = (Get-Location).ProviderPath,

    [string]$Server,

    [string]$EgVersion = 'SASEGObjectModel.Application.8.1'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$eguideApp = $null
$project = $null

try {
    # Resolve to a full path (EG and .NET resolve relative paths differently than PowerShell)
    $sasFile = Get-Item -LiteralPath $Path
    $rootFileName = $sasFile.BaseName

    # Build the output locations: <OutputPath>\<name>\<name>.log / .html
    $subfolderPath = Join-Path -Path $OutputPath -ChildPath $rootFileName
    $logFullPath = Join-Path -Path $subfolderPath -ChildPath "$rootFileName.log"
    $htmlFullPath = Join-Path -Path $subfolderPath -ChildPath "$rootFileName.html"

    # Create the subfolder if needed (-Force is a no-op when it already exists)
    $null = New-Item -Path $subfolderPath -ItemType Directory -Force
    Write-Verbose "Results folder: $subfolderPath"

    # Read the whole program as ONE string. Without -Raw, Get-Content returns an
    # array of lines, which would not be assigned to the code item correctly.
    $programText = Get-Content -LiteralPath $sasFile.FullName -Raw
    if ([string]::IsNullOrWhiteSpace($programText)) {
        throw "SAS file '$($sasFile.FullName)' is empty."
    }

    # Create an instance of the EG automation model
    try {
        $eguideApp = New-Object -ComObject $EgVersion
    }
    catch {
        throw "Unable to start Enterprise Guide using '$EgVersion'. Check that EG is installed, " +
              "that -EgVersion matches your version, and that PowerShell's bitness matches EG's. " +
              "Details: $($_.Exception.Message)"
    }
    Write-Host "$($eguideApp.Name) $($eguideApp.Version)"

    # Create a new code item to run, within a new temporary project
    Write-Host "Running $($sasFile.FullName) in batch"
    $project = $eguideApp.New()
    $sasProgram = $project.CodeCollection.Add()

    # Override application options to generate HTML output only
    if ($Server) { $sasProgram.Server = $Server }
    $sasProgram.UseApplicationOptions = 0
    $sasProgram.GenListing = 0
    $sasProgram.GenHTML = 1
    $sasProgram.Text = $programText

    # Run the code (blocks until SAS finishes)
    try {
        $sasProgram.Run()
    }
    catch {
        throw "The program failed to run: $($_.Exception.Message)"
    }

    # Save the log; it should exist even when the SAS code has errors
    if ($null -ne $sasProgram.Log) {
        $sasProgram.Log.SaveAs($logFullPath)
        Write-Host "Log saved to:  $logFullPath"
    }
    else {
        Write-Warning 'No log was produced.'
    }

    # Save the HTML result if the program produced any
    if ($sasProgram.Results.Count -gt 0) {
        $sasProgram.Results.Item(0).SaveAs($htmlFullPath)
        Write-Host "HTML saved to: $htmlFullPath"
    }
    else {
        Write-Warning 'The program produced no HTML results; check the log for errors.'
    }
}
catch {
    Write-Error "ERROR: $($_.Exception.Message)"
    exit 1
}
finally {
    # Always close the project and quit EG, even after an error, to avoid orphaned EG processes
    if ($null -ne $project) { try { $project.Close() } catch { Write-Verbose "Close failed: $_" } }
    if ($null -ne $eguideApp) {
        try { $eguideApp.Quit() } catch { Write-Verbose "Quit failed: $_" }
    }
}
