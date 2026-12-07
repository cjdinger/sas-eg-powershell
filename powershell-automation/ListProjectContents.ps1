# Create a Markdown inventory of Enterprise Guide project files piped to this script.
# Example: Get-ChildItem C:\Projects\*.egp | .\ListProjectContents.ps1 | Set-Content project-inventory.md

function ConvertTo-MarkdownCell
{
    param([object] $Value)

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string] $Value))
    {
        return "_(none)_"
    }

    return ([string] $Value -replace '\|', '\|' -replace "`r?`n", '<br>')
}

function Add-ReportLine
{
    param(
        [System.Collections.Generic.List[string]] $Report,
        [string] $Text = ""
    )

    $Report.Add($Text)
}

function Add-Notes
{
    param(
        [System.Collections.Generic.List[string]] $Report,
        [object[]] $Notes,
        [string] $Indent = "  "
    )

    foreach ($note in $Notes)
    {
        $text = [string] $note.Text
        if (-not [string]::IsNullOrWhiteSpace($text))
        {
            $Report.Add("$Indent- $($text -replace "`r?`n", '<br>')")
        }
    }
}

function Add-Inventory
{
    param(
        [System.Collections.Generic.List[string]] $Report,
        [string] $Title,
        [object[]] $Items
    )

    Add-ReportLine $Report "### $Title"
    if ($Items.Count -eq 0)
    {
        Add-ReportLine $Report "_None._"
    }
    else
    {
        foreach ($item in $Items)
        {
            Add-ReportLine $Report "- $(ConvertTo-MarkdownCell $item.Name)"
        }
    }
    Add-ReportLine $Report
}

function Add-CodeBlock
{
    param(
        [System.Collections.Generic.List[string]] $Report,
        [string] $Code
    )

    $fence = '```'
    while ($Code.Contains($fence))
    {
        $fence += '`'
    }

    $Report.Add("")
    $Report.Add("$fence sas")
    $Report.Add($Code)
    $Report.Add("$fence")
    $Report.Add("")
}

function Add-ProjectItem
{
    param(
        [System.Collections.Generic.List[string]] $Report,
        [object] $Item,
        [string] $Indent = ""
    )

    $typeName = $Item.GetType().Name
    $label = switch ($typeName)
    {
        "Data" { "Data reference" }
        "Code" { "SAS program" }
        "Query" { "Query" }
        "Task" { "Task" }
        "Link" { "Link" }
        "File" { "External file" }
        "Report" { "Report" }
        "Cube" { "OLAP cube" }
        "DocumentBuilder" { "Document builder" }
        "StoredProcess" { "Stored process" }
        default { $typeName }
    }

    $Report.Add("$Indent- **$(ConvertTo-MarkdownCell $Item.Name)** _($label)_")
    switch ($typeName)
    {
        "Data"
        {
            $Report.Add("$Indent  - File: $(ConvertTo-MarkdownCell $Item.FileName)")
            $Report.Add("$Indent  - Server: $(ConvertTo-MarkdownCell $Item.Server)")
            Add-Notes $Report @($Item.Notes) "$Indent  "
            foreach ($task in @($Item.Tasks))
            {
                Add-ProjectItem $Report $task "$Indent  "
            }
        }
        "Code"
        {
            $Report.Add("$Indent  - Server: $(ConvertTo-MarkdownCell $Item.Server)")
            Add-Notes $Report @($Item.Notes) "$Indent  "
            if (-not [string]::IsNullOrWhiteSpace([string] $Item.Text))
            {
                $Report.Add("$Indent  - Source code:")
                Add-CodeBlock $Report ([string] $Item.Text)
            }
        }
        "Query"
        {
            $Report.Add("$Indent  - Output table: $(ConvertTo-MarkdownCell $Item.QueryOutputTableName)")
            $Report.Add("$Indent  - Output type: $(ConvertTo-MarkdownCell $Item.QueryOutputTableType)")
            Add-Notes $Report @($Item.Notes) "$Indent  "
            foreach ($task in @($Item.Tasks))
            {
                Add-ProjectItem $Report $task "$Indent  "
            }
        }
        "Task"
        {
            Add-Notes $Report @($Item.Notes) "$Indent  "
        }
        "File"
        {
            $Report.Add("$Indent  - File: $(ConvertTo-MarkdownCell $Item.FileName)")
            $Report.Add("$Indent  - Server: $(ConvertTo-MarkdownCell $Item.Server)")
            Add-Notes $Report @($Item.Notes) "$Indent  "
            foreach ($task in @($Item.Tasks))
            {
                Add-ProjectItem $Report $task "$Indent  "
            }
        }
        "Link"
        {
            $from = $Item.From
            $to = $Item.To
            $fromName = if ($null -eq $from) { $null } elseif ($null -ne $from.PSObject.Properties['Name']) { $from.Name } else { [string] $from }
            $toName = if ($null -eq $to) { $null } elseif ($null -ne $to.PSObject.Properties['Name']) { $to.Name } else { [string] $to }
            $Report.Add("$Indent  - From: $(ConvertTo-MarkdownCell $fromName)")
            $Report.Add("$Indent  - To: $(ConvertTo-MarkdownCell $toName)")
        }
        "Note"
        {
            $Report.Add("$Indent  - Text: $(ConvertTo-MarkdownCell $Item.Text)")
        }
    }
}

$projectPaths = @($input)
if ($projectPaths.Count -eq 0)
{
    Write-Error "Usage: Get-ChildItem <project-directory>\*.egp | .\ListProjectContents.ps1"
    exit 1
}

$egVersion = "SASEGObjectModel.Application.8.1"
$eguideApp = $null
$report = New-Object 'System.Collections.Generic.List[string]'

try
{
    try
    {
        $eguideApp = New-Object -ComObject $egVersion
    }
    catch
    {
        Write-Error -Message "Cannot invoke SAS Enterprise Guide  - check to make sure the application is installed and you're running with the correct bit architecture" -ErrorAction Continue
        exit 1
    }

    foreach ($projectPath in $projectPaths)
    {
        $projectFile = [string] $projectPath
        $project = $null
        try
        {
            $project = $eguideApp.Open($projectFile, "")
            $containers = @($project.ContainerCollection)
            $projectItems = @($project.ProjectItems)
            $dataItems = @($project.DataCollection)
            $codeItems = @($project.CodeCollection)
            $queryItems = @($project.QueryCollection)
            $tasks = @($project.Tasks)
            $cubes = @($project.CubeCollection)
            $storedProcesses = @($project.StoredProcessCollection)
            $informationMaps = @($project.InformationMapCollection)
            $documentBuilders = @($project.DocumentBuilderCollection)
            $parameters = @($project.Parameters)
            $processFlows = @($containers | Where-Object { $_.ContainerType -eq 0 })

            if ($report.Count -gt 0)
            {
                Add-ReportLine $report "---"
                Add-ReportLine $report
            }

            Add-ReportLine $report "# Enterprise Guide Project: $(ConvertTo-MarkdownCell $project.Name)"
            Add-ReportLine $report
            Add-ReportLine $report "## Project details"
            Add-ReportLine $report
            Add-ReportLine $report "| Property | Value |"
            Add-ReportLine $report "| --- | --- |"
            Add-ReportLine $report "| File | $(ConvertTo-MarkdownCell $projectFile) |"
            Add-ReportLine $report "| Project path | $(ConvertTo-MarkdownCell $project.Path) |"
            Add-ReportLine $report "| Modified in Enterprise Guide | $(ConvertTo-MarkdownCell $project.Modified) |"
            Add-ReportLine $report

            Add-ReportLine $report "## Summary"
            Add-ReportLine $report
            Add-ReportLine $report "| Content type | Count |"
            Add-ReportLine $report "| --- | ---: |"
            Add-ReportLine $report "| Process flows | $($processFlows.Count) |"
            Add-ReportLine $report "| Containers | $($containers.Count) |"
            Add-ReportLine $report "| Project items | $($projectItems.Count) |"
            Add-ReportLine $report "| Data references | $($dataItems.Count) |"
            Add-ReportLine $report "| SAS programs | $($codeItems.Count) |"
            Add-ReportLine $report "| Queries | $($queryItems.Count) |"
            Add-ReportLine $report "| Tasks | $($tasks.Count) |"
            Add-ReportLine $report "| OLAP cubes | $($cubes.Count) |"
            Add-ReportLine $report "| Stored processes | $($storedProcesses.Count) |"
            Add-ReportLine $report "| Information maps | $($informationMaps.Count) |"
            Add-ReportLine $report "| Document builders | $($documentBuilders.Count) |"
            Add-ReportLine $report "| Project parameters | $($parameters.Count) |"
            Add-ReportLine $report

            Add-ReportLine $report "## Project notes"
            Add-ReportLine $report
            $projectNotes = @($project.Notes)
            if ($projectNotes.Count -eq 0)
            {
                Add-ReportLine $report "_None._"
            }
            else
            {
                Add-Notes $report $projectNotes ""
            }
            Add-ReportLine $report

            Add-ReportLine $report "## Project parameters"
            Add-ReportLine $report
            if ($parameters.Count -eq 0)
            {
                Add-ReportLine $report "_None._"
            }
            else
            {
                Add-ReportLine $report "| SAS variable | Prompt | Type | Value | Default | Required | Description |"
                Add-ReportLine $report "| --- | --- | --- | --- | --- | --- | --- |"
                foreach ($parameter in $parameters)
                {
                    Add-ReportLine $report "| $(ConvertTo-MarkdownCell $parameter.Name) | $(ConvertTo-MarkdownCell $parameter.Prompt) | $(ConvertTo-MarkdownCell $parameter.Type) | $(ConvertTo-MarkdownCell $parameter.Value) | $(ConvertTo-MarkdownCell $parameter.DefaultValue) | $(ConvertTo-MarkdownCell $parameter.Required) | $(ConvertTo-MarkdownCell $parameter.Description) |"
                }
            }
            Add-ReportLine $report

            Add-ReportLine $report "## Process-flow structure"
            Add-ReportLine $report
            if ($containers.Count -eq 0)
            {
                Add-ReportLine $report "_No containers are defined in this project._"
                Add-ReportLine $report
            }
            else
            {
                foreach ($container in $containers)
                {
                    $containerType = if ($container.ContainerType -eq 0) { "Process flow" } else { "Container type $($container.ContainerType)" }
                    Add-ReportLine $report "### $(ConvertTo-MarkdownCell $container.Name)"
                    Add-ReportLine $report
                    Add-ReportLine $report "- **Container type:** $containerType ($($container.ContainerType))"
                    $items = @($container.Items)
                    Add-ReportLine $report "- **Items:** $($items.Count)"
                    Add-Notes $report @($container.Notes) ""
                    if ($items.Count -eq 0)
                    {
                        Add-ReportLine $report
                        Add-ReportLine $report "_Empty container._"
                    }
                    else
                    {
                        Add-ReportLine $report
                        foreach ($item in $items)
                        {
                            Add-ProjectItem $report $item
                        }
                    }
                    Add-ReportLine $report
                }
            }

            Add-ReportLine $report "## Project-wide inventory"
            Add-ReportLine $report
            Add-Inventory $report "Data references" $dataItems
            Add-Inventory $report "SAS programs" $codeItems
            Add-Inventory $report "Queries" $queryItems
            Add-Inventory $report "Tasks" $tasks
            Add-Inventory $report "OLAP cubes" $cubes
            Add-Inventory $report "Stored processes" $storedProcesses
            Add-Inventory $report "Information maps" $informationMaps
            Add-Inventory $report "Document builders" $documentBuilders
        }
        finally
        {
            if ($null -ne $project)
            {
                try
                {
                    $project.Close()
                }
                finally
                {
                    $project = $null
                }
            }
        }
    }
}
finally
{
    if ($null -ne $eguideApp)
    {
        $eguideApp.Quit()
    }
}

Write-Output ($report -join [Environment]::NewLine)
