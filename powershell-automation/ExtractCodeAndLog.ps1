<#
.SYNOPSIS
    Exports all SAS programs and logs from a SAS Enterprise Guide project (.egp).

.DESCRIPTION
    Uses SAS Enterprise Guide automation (COM) to open an EGP file and export
    the SAS code and log of each item to files. A subfolder is created for each
    process flow in the project, plus a table-of-contents text file per flow.

    Output layout (created under -OutputPath):
        <ProjectName>_CodeAndLogs\
            <FlowName>\
                <n>_<ItemName>.sas
                <n>_<ItemName>.log
                <FlowName>.txt        (table of contents)

    This script uses the Code.Text / TaskCode.Text properties, which do NOT
    include the "wrapper" code that Enterprise Guide may insert around each
    program at run time.

.PARAMETER ProjectPath
    Full path of the .egp project file.

.PARAMETER OutputPath
    Folder in which the <ProjectName>_CodeAndLogs folder is created.
    Defaults to the current directory.

.PARAMETER EgVersion
    COM ProgID of the Enterprise Guide automation object. Change this if you
    run a different version of EG.

.EXAMPLE
    .\ExtractCodeAndLog.ps1 -ProjectPath C:\projects\DonorsChoose.egp

.NOTES
    Use the PowerShell host whose bitness matches your Enterprise Guide
    install. For 32-bit EG on 64-bit Windows, run the script with:
        C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe
#>
#Requires -Version 5.0
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ProjectPath,

    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$OutputPath = (Get-Location).ProviderPath,

    [string]$EgVersion = 'SASEGObjectModel.Application.8.1'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Enumeration of the EG project item types (only the ones used are handled below)
enum EGItemType {
    Log = 0
    Code = 1
    Data = 2
    Query = 3
    Container = 4
    DocBuilder = 5
    Note = 6
    Result = 7
    Task = 8
    TaskCode = 9
    ProjectParameter = 10
    OutputData = 11
    StoredProcess = 12
    StoredProcessParameter = 13
    PublishAction = 14
    Cube = 15
    Report = 18
    ReportSnapshot = 19
    OrderedList = 20
    Schedule = 21
    Link = 22
    File = 23
    IntrNetApp = 24
    InformationMap = 25
}

# ContainerType value that identifies a process flow
$ProcessFlowContainerType = 0

# UTF-8 without BOM, so SAS and other tools read the files cleanly
$Utf8NoBom = [System.Text.UTF8Encoding]::new($false)

#region Helper functions

function ConvertTo-SafeFileName {
    # Item and flow names may contain characters that are illegal in file names
    param([Parameter(Mandatory)][string]$Name)

    $invalid = [regex]::Escape(([System.IO.Path]::GetInvalidFileNameChars() -join ''))
    $Name -replace "[$invalid]", '_'
}

function Save-TextToFile {
    # Writes a block of text (code or log) to a file, overwriting any existing file
    param(
        [Parameter(Mandatory)][string]$Path,
        [AllowNull()][string]$Text
    )

    [System.IO.File]::WriteAllText($Path, [string]$Text, $Utf8NoBom)
}

function Save-CodeAndLog {
    # Saves the code (optional) and log (optional) of one item/task.
    # Missing code or log objects are skipped rather than treated as errors.
    param(
        [Parameter(Mandatory)][string]$FolderPath,
        [Parameter(Mandatory)][string]$BaseName,
        [AllowNull()]$Code,
        [AllowNull()]$Log
    )

    try {
        if ($null -ne $Code) {
            Save-TextToFile -Path (Join-Path $FolderPath "$BaseName.sas") -Text $Code.Text
        }
        if ($null -ne $Log) {
            Save-TextToFile -Path (Join-Path $FolderPath "$BaseName.log") -Text $Log.Text
        }
    }
    catch {
        # Report and continue with the next item instead of aborting the export
        Write-Warning "There was an error while saving '$BaseName': $($_.Exception.Message)"
    }
}

#endregion

$app = $null
$project = $null

try {
    # Start a new SAS Enterprise Guide automation session
    Write-Host "Opening project: $ProjectPath"
    try {
        $app = New-Object -ComObject $EgVersion
        $project = $app.Open((Resolve-Path -LiteralPath $ProjectPath).ProviderPath, '')
    }
    catch {
        throw "Unable to open '$ProjectPath' as a project file: $($_.Exception.Message)"
    }

    # Create the output folder for this project (no error if it already exists)
    $programsFolder = Join-Path $OutputPath "$(ConvertTo-SafeFileName $project.Name)_CodeAndLogs"
    Write-Host "Target folder for SAS programs is $programsFolder"
    $null = New-Item -ItemType Directory -Path $programsFolder -Force

    # Navigate the process flows in the project
    foreach ($flow in $project.ContainerCollection) {
        if ($flow.ContainerType -ne $ProcessFlowContainerType) { continue }

        Write-Host "Process Flow: $($flow.Name)"
        $flowFolder = Join-Path $programsFolder (ConvertTo-SafeFileName $flow.Name)
        $null = New-Item -ItemType Directory -Path $flowFolder -Force

        # Collect the table of contents as lines, then write it once at the end
        $toc = [System.Collections.Generic.List[string]]::new()
        $toc.Add("Contents of flow: $($flow.Name)")
        $toc.Add('----------------')

        # Navigate the items in the process flow; the number keeps file names ordered
        $itemNumber = 0
        foreach ($item in $flow.Items) {
            $itemNumber++
            $safeName = ConvertTo-SafeFileName $item.Name
            $baseName = "${itemNumber}_$safeName"

            switch ([EGItemType]$item.Type) {
                File {
                    Write-Host "  $($item.Name), File Name: $($item.FileName)"
                    $toc.Add("$($item.Name) (External file)")
                }

                Code {
                    Write-Host "  $($item.Name), SAS Program"
                    $toc.Add("$($item.Name) (SAS Program)")
                    Write-Host "    saving program content to: $(Join-Path $flowFolder "$baseName.sas")"
                    Save-CodeAndLog -FolderPath $flowFolder -BaseName $baseName -Code $item -Log $item.Log
                }

                Data {
                    # For data items, export each subtask that exists, if any
                    Write-Host "  $($item.Name), Data: $($item.FileName)"
                    $toc.Add("$($item.Name) (Data set)")
                    foreach ($task in $item.Tasks) {
                        $toc.Add("   $($task.Name) (Task)")
                        $taskBase = "${itemNumber}_$(ConvertTo-SafeFileName $task.Name)"
                        Save-CodeAndLog -FolderPath $flowFolder -BaseName $taskBase -Code $task.TaskCode -Log $task.Log
                    }
                }

                { $_ -in [EGItemType]::Task, [EGItemType]::Query } {
                    Write-Host "  $($item.Name), $_"
                    $toc.Add("$($item.Name) ($_)")
                    Save-CodeAndLog -FolderPath $flowFolder -BaseName $baseName -Code $item.TaskCode -Log $item.Log
                }

                default {
                    # Other item types have no code/log to export, but still belong in the contents
                    $toc.Add($item.Name)
                }
            }
        }

        Save-TextToFile -Path (Join-Path $flowFolder "$(ConvertTo-SafeFileName $flow.Name).txt") -Text ($toc -join [Environment]::NewLine)
    }
}
catch {
    Write-Error "ERROR: $($_.Exception.Message)"
    exit 1
}
finally {
    # Always close the project and quit EG, even after an error, to avoid orphaned processes
    if ($null -ne $project) { $project.Close() }
    if ($null -ne $app) {
        $app.Quit()
    }
}
