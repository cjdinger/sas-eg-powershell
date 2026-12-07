# SAS Enterprise Guide PowerShell Automation

A collection of PowerShell examples for automating SAS Enterprise Guide (EG) through its COM automation interface, plus a reference of the EG object model to help you write or adapt your own scripts — or to use as context for AI coding tools.

## Contents

| File | Description |
|------|-------------|
| [powershell-automation/CheckAppVersion.ps1](powershell-automation/CheckAppVersion.ps1) | Smallest example: starts EG via COM, prints its name and version, and quits. Good for verifying your setup. |
| [powershell-automation/ListProfiles.ps1](powershell-automation/ListProfiles.ps1) | Lists the server connection profiles defined in EG. |
| [powershell-automation/BatchSubmit.ps1](powershell-automation/BatchSubmit.ps1) | Runs a local `.sas` file in a temporary EG project and saves the log and HTML results locally. |
| [powershell-automation/ExtractCodeAndLog.ps1](powershell-automation/ExtractCodeAndLog.ps1) | Exports the SAS code and log of every item in an `.egp` project, organized by process flow, with a table of contents per flow. |
| [powershell-automation/ListProjectContents.ps1](powershell-automation/ListProjectContents.ps1) | Takes `.egp` files from the pipeline and produces a Markdown inventory of their contents. |
| [SAS_EG_Automation_Reference.md](SAS_EG_Automation_Reference.md) | Reference for the EG automation object model: objects, methods, properties, and usage examples. |

## Requirements

- Windows with SAS Enterprise Guide installed (the scripts use COM, `New-Object -ComObject`).
- PowerShell 5.0 or later.
- For scripts that run code, a server connection EG can use without prompting (or specify one with `-Server`).
- **Bitness must match.** Use a PowerShell host with the same bitness as your EG install. For 32-bit EG on 64-bit Windows:
  ```
  C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe
  ```
- **EG version.** The scripts use the ProgID `SASEGObjectModel.Application.8.1`. Change it (or pass `-EgVersion` where supported) if you run a different version.

## Usage

Start by checking that automation works on your machine:

```powershell
.\powershell-automation\CheckAppVersion.ps1
```

Run a SAS program and save the log and results:

```powershell
.\powershell-automation\BatchSubmit.ps1 C:\sas\myprogram.sas -OutputPath C:\output
# -> C:\output\myprogram\myprogram.log and myprogram.html
```

Extract the code and logs from a project:

```powershell
.\powershell-automation\ExtractCodeAndLog.ps1 -ProjectPath C:\projects\MyProject.egp
```

Inventory several projects as Markdown:

```powershell
Get-ChildItem C:\Projects\*.egp | .\powershell-automation\ListProjectContents.ps1 | Set-Content project-inventory.md
```

Each script has comment-based help; see `Get-Help .\powershell-automation\<script>.ps1 -Full` for parameters and examples.

## Using the object model reference

[SAS_EG_Automation_Reference.md](SAS_EG_Automation_Reference.md) documents the EG automation objects (Application, Project, Code, Log, Data, Query, Report, and more). Use it to:

- Look up the methods and properties available when writing your own scripts.
- Provide to an AI assistant as context, so it can generate or adapt scripts that use the real object model rather than guessing.

## Disclaimer

These are examples provided as-is. Test against non-critical projects before using them in production workflows.
