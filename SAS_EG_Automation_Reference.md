# SAS Enterprise Guide Automation Object Model — Reference for PowerShell Scripting

> Generated from the SAS Enterprise Guide Scripting API help (`SASEGScripting.dll`, namespace `SAS.EG.Scripting`, doc version 4.2.0.0). Intended as context for AI tools that generate PowerShell automation of SAS Enterprise Guide (EG). Only objects that can be obtained and used from a PowerShell script are documented; internal base types are not listed, their members are shown on each object that has them.

## 1. Quick Start (PowerShell)

- Automation server is a **COM** object. ProgID: `SASEGObjectModel.Application.8.1` (EG 8.1; version-specific).
- `Application` is the **root** of the hierarchy: `Application -> Project -> (Tasks | CodeCollection | DataCollection | QueryCollection | ContainerCollection | StoredProcessCollection | CubeCollection | DocumentBuilderCollection | InformationMapCollection | ProjectItems | Notes | Parameters)`. Tasks/Code/Query objects have `Results`, `OutputDatasets`, `Log`, `Notes`, `PublishActions`.
- Examples use PowerShell via COM (`New-Object -ComObject`, `$obj.Method(args)`, `$obj.Property`). Objects are obtained from properties and collections; you never construct them directly except `Application`.
- Call `Application.Quit()` when finished; wrap in `try/finally`.
- **COM cleanup: do NOT call `[System.Runtime.InteropServices.Marshal]::ReleaseComObject()` (or `FinalReleaseComObject`) on `$app` or on any object obtained from it (projects, tasks, code, results, etc.), and do not add `[GC]::Collect()` cleanup boilerplate.** `Application.Quit()` shuts down the EG automation server and destroys all of its objects, so manual release is unnecessary. Releasing objects early can also invalidate references still in use (runtime errors such as "COM object that has been separated from its underlying RCW cannot be used"). *For AI/code generators: never emit `ReleaseComObject` in scripts based on this reference; end the script with `$app.Quit()` in `finally`.*
- Failures raise a `ScriptingException`; the SAS return code (`SASEGReturnCodes`, section 4) is in the low 16 bits of the COM `HResult`: `$code = $_.Exception.HResult -band 0xFFFF`.
- Collections expose `Count`, `Item(index)` and are enumerable with `foreach`.
- If `New-Object -ComObject` reports class not registered, try a PowerShell host matching the EG bitness (for 32-bit, the SysWOW64 copy of Windows PowerShell).

### Minimal template

```powershell
$app = New-Object -ComObject 'SASEGObjectModel.Application.8.1'
try {
    $project = $app.Open('C:\work\MyProject.egp', '')            # (fileName, password): '' if no password
    foreach ($task in $project.Tasks) { "Task: $($task.Name)" }
    $project.Run()                                                  # run all items
    $project.Save()
    $project.Close()
}
catch {
    $code = $_.Exception.HResult -band 0xFFFF
    Write-Error "EG error code $code : $($_.Exception.Message)"
}
finally {
    $app.Quit()   # destroys the EG server and all its COM objects; no ReleaseComObject needed (or wanted)
}
```

> Notes: Method signatures below are shown in C# form as in the source docs; in PowerShell call them as `$obj.Method(arg1, arg2)`. `string`/`bool`/`int` map to PowerShell `[string]`/`[bool]`/`[int]`.

## 2. Object Index

| Object | Purpose |
|---|---|
| [Application](#application) | The Application object represents the Enterprise Guide application. This object has the ProgID of SASEGuide.Application. The Application object is the root object of the automation object hierarchy. |
| [Code](#code) | The Code object represents a code element in the project and is a child of the CodeCollection and ProjectItems collection objects. |
| [CodeCollection](#codecollection) | The CodeCollection object is a collection of Code objects. The CodeCollection object is a child of the Project object. |
| [Container](#container) | The Container object represents an element container in Enterprise Guide. |
| [ContainerCollection](#containercollection) | The ContainerCollection class represents a container of elements. |
| [Cube](#cube) | The Cube object represents an OLAP cube in the project. |
| [CubeCollection](#cubecollection) | The CubeCollection object represents a collection of cubes in the project. |
| [CubeDetail](#cubedetail) | The CubeDetail object represents OLAP cube detail data in the project. |
| [CubeDetailCollection](#cubedetailcollection) | The CubeDetailCollection object represents a collection of cube detail objects for a cube. |
| [CubeSlice](#cubeslice) | The CubeSlice object represents a cube slice in the project. |
| [CubeSliceCollection](#cubeslicecollection) | The CubeSliceCollection object represents a collection of cube slice objects for a cube. |
| [Data](#data) | The Data object represents a data element in the project and is a child of the DataCollection and ProjectItems collection object. A given project can contain multiple uniquely named Data objects. Use the data object to save the data file represented by the object to another server or file. |
| [DataCollection](#datacollection) | The DataCollection object is a collection of Data objects. |
| [DocumentBuilder](#documentbuilder) | The DocumentBuilder object represents a document element in the project and is a child of the DoumentBuilderCollection and ProjectItems collection objects. |
| [DocumentBuilderCollection](#documentbuildercollection) | The DocumentBuilderCollection object is a collection of DocumentBuilder objects. The DocumentBuilderCollection object is a child of the Project object. |
| [File](#file) | The File object represents an external file element in the project. |
| [InformationMapCollection](#informationmapcollection) |  |
| [Link](#link) | The Link object represents an explicit dependency link between two items in a container. |
| [Log](#log) | The Log object represents the SAS log file associated with a task in the project and is a child of the Task object. |
| [Note](#note) | The Note object represents a note associated with an object in the project and is a child of the Notes collection object. |
| [Notes](#notes) | The Notes object is a collection of Note. |
| [OrderedList](#orderedlist) | The Ordered List object represents a list of Enterprise Guide items which may be executed in a specified order. |
| [OutputData](#outputdata) | The OutputData object represents an output data element in the project and is a child of the OutputDatasets and ProjectItems collection object. |
| [OutputDatasets](#outputdatasets) | The OutputDatasets object is a collection of Data objects. The OutputDatasets object is a child of the Task and Code object. |
| [Project](#project) | The Project object represents the Enterprise Guide project in the application. The Project object is a child of the Application Object. |
| [ProjectItems](#projectitems) | The ProjectItems object is a collection of Data, Code, StoredProcess, ProcessFlow, DocumentBuilder, and Query objects in a project. The ProjectItems object is a child of the Project object. |
| [ProjectParameter](#projectparameter) | ProjectParameter is an object representing one of the global project (macro) parameters. |
| [ProjectParameterConstraints](#projectparameterconstraints) | (Deprecated) ProjectParameterConstraint defines the contraints on a given ProjectParameter. The project parameter constraints are not implemented through the scripting interface. |
| [ProjectParameterList](#projectparameterlist) | The ProjectParameterList class represents a collection of project parameters. |
| [PublishAction](#publishaction) | The PublishAction object is the mechanism by which you can publish project items to a channel. |
| [PublishActions](#publishactions) | The PublishActions object represents a collection of publish action objects. |
| [Query](#query) | The Query object represents a query element in the project and is a child of the QueryCollection object. |
| [QueryCollection](#querycollection) | The QueryCollection object is a collection of Query objects. The QueryCollection object is a child of the Project object. |
| [Report](#report) | The Report (or ReportSnapshot) object represents a report composed of one or more SAS Report output items. |
| [Result](#result) | The Result object represents the results associated with a task in the project and is a child of the Results collection object. |
| [Results](#results) | The Results object is a collection of Result objects. The Results object is a child of the Task and Query objects. |
| [Schedule](#schedule) | The Schedule object represents a scheduled script. |
| [StoredProcess](#storedprocess) | The StoredProcess object represents a stored process and is a child of the StoredProcessCollection and ProjectItems collection object. |
| [StoredProcessCollection](#storedprocesscollection) | The StoredProcessCollection object is a collection of StoredProcess objects. |
| [StoredProcessParameter](#storedprocessparameter) | Represents a parameter of the StoredProcess object. |
| [StoredProcessParameterList](#storedprocessparameterlist) | Represents the list of parameters for the stored process. |
| [Task](#task) | The Task object represents the task associated with a data set or a query in the project and is a child of the Tasks collection object. |
| [TaskCode](#taskcode) | The TaskCode object represents the code submitted to the SAS server and is a child of the Task object. |
| [Tasks](#tasks) | The Tasks object is a collection of Task objects. The Tasks object is a child of the Data and Query objects. |

## 3. Objects, Methods and Properties

Each section lists the object's purpose, its methods (with parameters) and its properties, including members common to many objects (`Name`, `Type`, `AddNote`, output-option properties such as `GenHTML`).

### 3.1 Core objects

### Application

The Application object represents the Enterprise Guide application. This object has the ProgID of SASEGuide.Application. The Application object is the root object of the automation object hierarchy.

**Remarks:** Use the Application object to: Open an existing project . Shut down the automation server.

**Example (PowerShell):**

```powershell
$app = New-Object -ComObject 'SASEGObjectModel.Application.8.1'
$project = $app.Open('c:\my documents\yeartodate.egp', '')
$project.Run()
```

**Methods**

- `Project New ()` — Creates a new project, and returns an Project object representing the project.
  - Returns: An object that implements the Project interface.
- `Project Open (string fileName, string password)` — Opens the specified project file.
  - `fileName` (String): File name of the project to open.
  - `password` (String): Password.
  - Returns: An object that implements the Project interface.
  - Throws: ScriptingException: Thrown if the open fails with one of the following values for the HResult property: EG_E_INVALID_PROJECT_FILE EG_E_OPENFAILED
- `void Quit ()` — Shuts down Enterprise Guide and frees all system resources.
- `void SetActiveProfile (string profileName)` — 
  - `profileName` (String): 

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `CodeCustomCodeAfter` | bool | read/write | Gets or sets a value indicating whether custom code inserted after the SAS code in the code object should be submitted. |
| `CodeCustomCodeBefore` | bool | read/write | Gets or sets a value indicating whether custom code inserted before the SAS code in the code object should be submitted. |
| `GenHTML` | bool | read/write | Gets or sets a value indicating whether to generate HTML by default. |
| `GenListing` | bool | read/write | Gets or sets a value indicating whether to generate listing by default. |
| `GenPDF` | bool | read/write | Gets or sets a value indicating whether to generate PDF by default. |
| `GenRTF` | bool | read/write | Gets or sets a value indicating whether to generate RTF by default. |
| `GenSasReport` | bool | read/write | Gets or sets a value indicating whether to generate SAS Report by default. |
| `GraphImageFormat` | string | read/write | Gets or sets the graph image format. |
| `HTMLODSStyle` | string | read/write | Gets or sets the default ODS style for HTML output. |
| `Name` | string | read-only | Gets the name of the application. |
| `PDFODSStyle` | string | read/write | Gets or sets the default ODS style for PDF output. |
| `Project` | Project | read-only | Gets the project. |
| `PromptForCredentials` | bool | read/write | Gets or sets a value indicating whether to prompt for credentials when accessing protected resources. |
| `QueryOutputTableType` | string | read/write | Gets or sets the type of query output table. |
| `RTFODSStyle` | string | read/write | Gets or sets the default ODS style for RTF output. |
| `SasReportStyle` | string | read/write | Gets or sets the default ODS style for SAS report output. |
| `TaskCustomCodeAfter` | bool | read/write | Gets or sets a value indicating whether custom code inserted after code that is generated by tasks or the Query builder should be submitted. |
| `TaskCustomCodeBefore` | bool | read/write | Gets or sets a value indicating whether custom code inserted before code that is generated by tasks or the Query builder should be submitted. |
| `TaskDefaultFootnote` | string | read/write | Gets or sets the default footnote for tasks. |
| `TaskUseProcSQLForSort` | bool | read/write | Gets or sets a value indicating whether a task should use proc SQL for sorting. |
| `Version` | string | read-only | Gets the version of Enterprise Guide. |

### Project

The Project object represents the Enterprise Guide project in the application. The Project object is a child of the Application Object.

**Remarks:** Use the Project object to: get a collection object. run all tasks in a project. close a project. save a project. save a project to a new file. send the contents of a project as an attached file to an e-mail message.

**Example (PowerShell):**

```powershell
$project = $app.Project
foreach ($task in $project.Tasks) {
    $task.Run()
}
```

**Methods**

- `void Close ()` — Closes the project.
- `void Run ()` — Run all items in the project.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .
- `void Save ()` — Saves the contents of the Enterprise Guide project.
  - Throws: ScriptingException: Thrown when the save fails with HResult of EG_E_SAVEFAILED .
- `void SaveAs (string fileName)` — Save the contents of the project to a new file.
  - `fileName` (String): Name of the file to save the project to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the project as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `` |  |  | Gets a value indicating whether this Project is modified. |
| `CodeCollection` | CodeCollection | read-only | Gets the collection of code in the project. |
| `ContainerCollection` | ContainerCollection | read-only | Gets the collection of containers in the project. |
| `CubeCollection` | CubeCollection | read-only | Gets the collection of cubes in the project. |
| `DataCollection` | DataCollection | read-only | Gets the collection of data in the project. |
| `DocumentBuilderCollection` | DocumentBuilderCollection | read-only | Gets the document builder collection. |
| `InformationMapCollection` | InformationMapCollection | read-only |  |
| `Name` | string | read-only | Gets the name of the Enterprise Guide project. |
| `Notes` | Notes | read-only | Gets the notes in the project. |
| `Parameters` | ProjectParameterList | read-only | Gets the collection of parameters defined for this project. |
| `Path` | string | read-only | Gets the path of the project. |
| `ProjectItems` | ProjectItems | read-only | Gets the project items. |
| `QueryCollection` | QueryCollection | read-only | Gets the collection of queries in the project. |
| `StoredProcessCollection` | StoredProcessCollection | read-only | Gets the collection of stored processes in the project. |
| `Tasks` | Tasks | read-only | Gets the tasks in the project. |

### 3.2 Other objects

### Code

The Code object represents a code element in the project and is a child of the CodeCollection and ProjectItems collection objects.

**Remarks:** Use the Code object to: Run code on a server. Save the code to a file.

**Example (PowerShell):**

```powershell
foreach ($code in $project.CodeCollection) {
    $code.Run()
}
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the code item.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .
- `void SaveAs (string fileName)` — Save the contents of the code to a new file.
  - `fileName` (String): Name of the file to save the code to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the code object as an attached file in an email message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `GenHTML` | bool | read/write | Gets or sets a value indicating whether to generate HTML. |
| `GenListing` | bool | read/write | Gets or sets a value indicating whether to generate listing. |
| `GenPDF` | bool | read/write | Gets or sets a value indicating whether to generate PDF. |
| `GenRTF` | bool | read/write | Gets or sets a value indicating whether to generate RTF. |
| `GenSasReport` | bool | read/write | Gets or sets a value indicating whether to generate SAS report. |
| `GraphImageFormat` | string | read/write | Gets or sets the graph image format. |
| `HTMLODSStyle` | string | read/write | Gets or sets the style to use for HTML ODS output. |
| `Log` | Log | read-only | Gets the log. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `OutputDatasets` | OutputDatasets | read-only | Gets the output datasets. |
| `PDFODSStyle` | string | read/write | Gets or sets the style to use for PDF ODS output. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Results` | Results | read-only | Gets the results. |
| `RTFODSStyle` | string | read/write | Gets or sets the style to use for RTF ODS output. |
| `SasReportStyle` | string | read/write | Gets or sets the style to use for SAS Report ODS output. |
| `Server` | string | read/write | Gets or sets the server. |
| `TaskCode` | TaskCode | read-only | Gets the last submitted code element. |
| `Text` | string | read/write | Gets or sets the code to run. |
| `Type` | int | read-only | Gets the type. |
| `UseApplicationOptions` | bool | read/write | Gets or sets a value indicating whether to use application options found in the tools options dialog for ODS results, or override them for this task. |

### CodeCollection

The CodeCollection object is a collection of Code objects. The CodeCollection object is a child of the Project object.

**Example (PowerShell):**

```powershell
foreach ($code in $project.CodeCollection) {
    $code.Run()
}
```

**Methods**

- `Code Add ()` — Add a new code item to the collection.
  - Returns: An Code object.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Code | read-only | Gets the code at the specified index. |

### Container

The Container object represents an element container in Enterprise Guide.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the items in the container.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `ContainerType` | int | read-only | Gets the type of the container. |
| `Items` | ProjectItems | read-only | Gets the items. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes collection. |
| `Type` | int | read-only | Gets the type. |

### ContainerCollection

The ContainerCollection class represents a container of elements.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Container | read-only | Gets the container at the specified index. |

### Cube

The Cube object represents an OLAP cube in the project.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `CubeDetailCollection` | CubeDetailCollection | read-only | Gets the cube detail collection. |
| `CubeSliceCollection` | CubeSliceCollection | read-only | Gets the cube slice collection. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `Server` | string | read-only | Gets the server. |
| `Type` | int | read-only | Gets the type. |

### CubeCollection

The CubeCollection object represents a collection of cubes in the project.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Cube | read-only | Gets the cube at the specified index. |

### CubeDetail

The CubeDetail object represents OLAP cube detail data in the project.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the cube slice or detail to a new file.
  - `fileName` (String): Name of the file to save the data to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the data object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `MDX` | string | read-only | Gets the MDX. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Server` | string | read-only | Gets the server. |
| `Tasks` | Tasks | read-only | Gets the tasks. |
| `Type` | int | read-only | Gets the type. |

### CubeDetailCollection

The CubeDetailCollection object represents a collection of cube detail objects for a cube.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | CubeDetail | read-only | Gets the cube detail at the specified index. |

### CubeSlice

The CubeSlice object represents a cube slice in the project.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the cube slice or detail to a new file.
  - `fileName` (String): Name of the file to save the data to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the data object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `MDX` | string | read-only | Gets the MDX. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Server` | string | read-only | Gets the server. |
| `Tasks` | Tasks | read-only | Gets the tasks. |
| `Type` | int | read-only | Gets the type. |

### CubeSliceCollection

The CubeSliceCollection object represents a collection of cube slice objects for a cube.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | CubeSlice | read-only | Gets the cube slice at the specified index. |

### Data

The Data object represents a data element in the project and is a child of the DataCollection and ProjectItems collection object. A given project can contain multiple uniquely named Data objects. Use the data object to save the data file represented by the object to another server or file.

**Example (PowerShell):**

```powershell
$dataset = $project.DataCollection.Item('Data for May')
$dataset.SaveAsDataset('Local', 'sasuser', 'mydataset')
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Saves the contents of the data to a new file.
  - `fileName` (String): Name of the file to save the data to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SaveAsDataset (string server, string libref, string member)` — Saves as contents of the dataset to a new file.
  - `server` (String): The SAS server name.
  - `libref` (String): A library name for the specified SAS server.
  - `member` (String): A member name for the specified Libref.
  - Throws: ScriptingException: Thrown when the save operation fails with an HResult value of EG_E_SAVEASDATASETFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the data object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `FileName` | string | read-only | Gets the name of the file. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `Password` | string | write-only | Sets the password. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Server` | string | read-only | Gets the server. |
| `Tasks` | Tasks | read-only | Gets the tasks. |
| `Type` | int | read-only | Gets the type. |

### DataCollection

The DataCollection object is a collection of Data objects.

**Remarks:** The DataCollection object is a child of the Project object.

**Example (PowerShell):**

```powershell
$dataset = $project.DataCollection.Item('Data for May')
$dataset.SaveAsDataset('Local', 'sasuser', 'mydataset')
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Data | read-only | Gets the data at the specified index. |

### DocumentBuilder

The DocumentBuilder object represents a document element in the project and is a child of the DoumentBuilderCollection and ProjectItems collection objects.

**Remarks:** Use the DocumentBuilder object to Save a document to a file. Send a document as an attached file to an e-mail message.

**Example (PowerShell):**

```powershell
$doc = $project.DocumentBuilderCollection.Item('Document')
$doc.Style = 'sasweb'
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the document builder output to a new file.
  - `fileName` (String): Name of the file to save the document builder output to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the document builder object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Style` | string | read/write | Gets or sets the style. |
| `Type` | int | read-only | Gets the type. |

### DocumentBuilderCollection

The DocumentBuilderCollection object is a collection of DocumentBuilder objects. The DocumentBuilderCollection object is a child of the Project object.

**Example (PowerShell):**

```powershell
foreach ($doc in $project.DocumentBuilderCollection) {
    $doc.Style = 'sasweb'
}
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | DocumentBuilder | read-only | Gets the document at the specified index. |

### File

The File object represents an external file element in the project.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the file object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `FileName` | string | read-only | Gets the name of the file. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Server` | string | read-only | Gets the server. |
| `Tasks` | Tasks | read-only | Gets the tasks. |
| `Type` | int | read-only | Gets the type. |

### InformationMapCollection

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | InformationMap | read-only |  |

### Link

The Link object represents an explicit dependency link between two items in a container.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `From` | Object | read-only | Gets the source of the link. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `To` | Object | read-only | Gets the destination of the link. |
| `Type` | int | read-only | Gets the type. |

### Log

The Log object represents the SAS log file associated with a task in the project and is a child of the Task object.

**Remarks:** Use the Log object to: Save the log to a file. Send the contents of the log as an attached file to an e-mail message.

**Example (PowerShell):**

```powershell
$log = $task.Log
$logText = $log.Text
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the log to a new file.
  - `fileName` (String): Name of the file to save the log to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the output data object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Text` | string | read-only | Gets the text. |
| `Type` | int | read-only | Gets the type. |

### Note

The Note object represents a note associated with an object in the project and is a child of the Notes collection object.

**Example (PowerShell):**

```powershell
$note = $project.Notes.Item('Project Desc')
$note.Text
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Text` | string | read/write | Gets or sets the text. |
| `Type` | int | read-only | Gets the type. |

### Notes

The Notes object is a collection of Note.

**Example (PowerShell):**

```powershell
$note = $project.Notes.Item('Project Desc')
$note.Text
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Note | read-only | Gets the note at the specified index. |

### OrderedList

The Ordered List object represents a list of Enterprise Guide items which may be executed in a specified order.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the items in the list in order.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Items` | ProjectItems | read-only | Gets the items to be run for the ordered list. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Type` | int | read-only | Gets the type. |

### OutputData

The OutputData object represents an output data element in the project and is a child of the OutputDatasets and ProjectItems collection object.

**Remarks:** Use the OutputData object to save the data file represented by the object to another server or file.

**Example (PowerShell):**

```powershell
$dataset = $task.OutputDatasets.Item('Data for May')
$dataset.SaveAsDataset('Local', 'sasuser', 'mydataset')
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Saves the contents of the output data to a new file.
  - `fileName` (String): Name of the file to save the output data to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SaveAsDataset (string server, string libref, string member)` — Saves as contents of the dataset to a new file.
  - `server` (String): The SAS server name.
  - `libref` (String): A library name for the specified SAS server.
  - `member` (String): A member name for the specified Libref.
  - Throws: ScriptingException: Thrown when the save operation fails with an HResult value of EG_E_SAVEASDATASETFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the output data object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `FileName` | string | read-only | Gets the name of the file. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Server` | string | read-only | Gets the server. |
| `Type` | int | read-only | Gets the type. |

### OutputDatasets

The OutputDatasets object is a collection of Data objects. The OutputDatasets object is a child of the Task and Code object.

**Example (PowerShell):**

```powershell
$dataset = $task.OutputDatasets.Item(1)
if ($null -ne $dataset) {
    $dataset.SaveAsDataset('Local', 'sasuser', 'mydataset')
}
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | OutputData | read-only | Gets the dataset at the specified index. |

### ProjectItems

The ProjectItems object is a collection of Data, Code, StoredProcess, ProcessFlow, DocumentBuilder, and Query objects in a project. The ProjectItems object is a child of the Project object.

**Example (PowerShell):**

```powershell
$projectItems = $project.ProjectItems
$processFlow = $projectItems.Item('Year to Date')
$processFlow.Run()
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Object | read-only | This member supports the Enterprise Guide scripting object model and is not intended to be used directly from your code. |

### ProjectParameter

ProjectParameter is an object representing one of the global project (macro) parameters.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Constraints` | ProjectParameterConstraints | read-only | (Deprecated) Constraints are no longer available via the scripting interface. The property always returns null. |
| `DefaultValue` | string | read-only | Gets the default value as a string. Parameters that are complex data types or lists may cause this property to behave in unexpected ways. |
| `Description` | string | read-only | Gets the parameter description. |
| `Name` | string | read-only | Gets the parameter's SAS variable name. |
| `Password` | bool | read-only | (Deprecated) This property always returns false. |
| `Prompt` | string | read-only | Gets the prompt/label. |
| `PromptForValue` | bool | read/write | (Deprecated) Always returns true. Set will not modify value. |
| `Required` | bool | read-only | Boolean indicating whether the parameter is required. |
| `Type` | ProjectParameterType | read-only | Gets the parameter type. |
| `Value` | string | read/write | Gets or sets the value. Parameters that are complex data types or lists may cause this property to behave in unexpected ways. |

### ProjectParameterConstraints

(Deprecated) ProjectParameterConstraint defines the contraints on a given ProjectParameter. The project parameter constraints are not implemented through the scripting interface.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `HasList` | bool | read-only | (Deprecated) Does the parameter have a list of values? |
| `Increment` | double | read-only | (Deprecated) Gets the numeric increment. |
| `MultiSelectList` | bool | read-only | (Deprecated) Gets a value indicating whether multiselect list. |
| `PickList` | Object | read-only | (Deprecated) Gets a list of legal parameter values. |
| `RangeMax` | double | read-only | (Deprecated) Gets the maximum numeric range. |
| `RangeMin` | double | read-only | (Deprecated) Gets the minimum numeric range. |
| `Separator` | string | read-only | (Deprecated) Gets the separator character used in creating the Value for parameters having MultiSelectList = true. |
| `StringLengthMax` | int | read-only | (Deprecated) Gets the maximum string length. |
| `StringLengthMin` | int | read-only | (Deprecated) Gets the minimum string length. |
| `VarType` | VariableNameType | read-only | (Deprecated) Gets the type of the variable name. |

### ProjectParameterList

The ProjectParameterList class represents a collection of project parameters.

**Methods**

- `bool PromptForValues (IntPtr handle)` — Prompts the user for parameter values.
  - `handle` (IntPtr): Handle.
  - Returns: true True true true (True in Visual Basic) if user selects OK; otherwise, false False false false (False in Visual Basic) .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | ProjectParameter | read-only | Gets the parameter at the specified index. |

### PublishAction

The PublishAction object is the mechanism by which you can publish project items to a channel.

**Remarks:** Use the PublishAction object to: Specify a channel to publish to. Specify a SAS server to use for the publish operation. Publish the package.

**Example (PowerShell):**

```powershell
# Create the Enterprise Guide application
$guide = New-Object -ComObject 'SASEGObjectModel.Application.8.1'

# Open an existing project file
$project = $guide.Open('C:\Projects\TaskPublish.egp', '')

# Get the document builder
$doc = $project.DocumentBuilderCollection.Item('My Results Document')

# Get the publish action object
$pub = $doc.PublishActions.Item(0)

# Use PublishAction object properties
$pub.SASServer = 'Local'
$pub.Channel   = 'Procurement Channel'
$pub.Title     = 'This document published via automation!'
$pub.Abstract  = 'Here are the monthly results for June.'
$pub.Run()
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the publish action.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Abstract` | string | read/write | Gets or sets the abstract. |
| `Channel` | string | read/write | Gets or sets the channel to use for publishing. |
| `ExpirationDate` | DateTime | read/write | Gets or sets the expiration date. |
| `GenHTML` | bool | read/write | Gets or sets a value indicating whether to generate HTML. |
| `GenListing` | bool | read/write | Gets or sets a value indicating whether to generate listing. |
| `GenPDF` | bool | read/write | Gets or sets a value indicating whether to generate PDF. |
| `GenRTF` | bool | read/write | Gets or sets a value indicating whether to generate RTF. |
| `GenSasReport` | bool | read/write | Gets or sets a value indicating whether to generate SAS report. |
| `GraphImageFormat` | string | read/write | Gets or sets the graph image format. |
| `HTMLODSStyle` | string | read/write | Gets or sets the style to use for HTML ODS output. |
| `Log` | Log | read-only | Gets the log object. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `PDFODSStyle` | string | read/write | Gets or sets the style to use for PDF ODS output. |
| `RTFODSStyle` | string | read/write | Gets or sets the style to use for RTF ODS output. |
| `SasReportStyle` | string | read/write | Gets or sets the style to use for SAS Report ODS output. |
| `SASServer` | string | read/write | Gets or sets the server used for publishing. |
| `Title` | string | read/write | Gets or sets the title of the package. |
| `Type` | int | read-only | Gets the type. |
| `UseApplicationOptions` | bool | read/write | Gets or sets a value indicating whether to use application options found in the tools options dialog for ODS results, or override them for this task. |

### PublishActions

The PublishActions object represents a collection of publish action objects.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | PublishAction | read-only | Gets the publish action at the specified index. |

### Query

The Query object represents a query element in the project and is a child of the QueryCollection object.

**Remarks:** Use the Query object to: Save the query results represented by the object to another server or file. Reset the parameters of the query to their default values. Get the Parameters collection.

**Example (PowerShell):**

```powershell
$query = $project.QueryCollection.Item('Monthly totals')
$query.ResetParameters()
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the query.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .
- `bool Validate (out string log)` — Performs a PROC SQL with the validate option to ensure proper syntax.
  - `log` (String): % The SAS log of the PROC SQL validation.
  - Returns: true True true true (True in Visual Basic) if the syntax is valid; otherwise, false False false false (False in Visual Basic) .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `GenHTML` | bool | read/write | Gets or sets a value indicating whether to generate HTML. |
| `GenListing` | bool | read/write | Gets or sets a value indicating whether to generate listing. |
| `GenPDF` | bool | read/write | Gets or sets a value indicating whether to generate PDF. |
| `GenRTF` | bool | read/write | Gets or sets a value indicating whether to generate RTF. |
| `GenSasReport` | bool | read/write | Gets or sets a value indicating whether to generate SAS report. |
| `GraphImageFormat` | string | read/write | Gets or sets the graph image format. |
| `HTMLODSStyle` | string | read/write | Gets or sets the style to use for HTML ODS output. |
| `Log` | Log | read-only | Gets the log. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `OutputDatasets` | OutputDatasets | read-only | Gets the output datasets. |
| `PDFODSStyle` | string | read/write | Gets or sets the style to use for PDF ODS output. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `QueryInObs` | int | read/write | Gets or sets the number of input observations for the query. |
| `QueryInObsEnabled` | bool | read/write | Gets or sets a value indicating whether [query in obs enabled]. |
| `QueryOutObs` | int | read/write | Gets or sets the number of output observations for the query. |
| `QueryOutObsEnabled` | bool | read/write | Gets or sets a value indicating whether [query out obs enabled]. |
| `QueryOutputTableName` | string | read/write | Gets or sets the name of the query output table. |
| `QueryOutputTableType` | string | read/write | Gets or sets the type of the query output. |
| `RTFODSStyle` | string | read/write | Gets or sets the style to use for RTF ODS output. |
| `SasReportStyle` | string | read/write | Gets or sets the style to use for SAS Report ODS output. |
| `TaskCode` | TaskCode | read-only | Gets the task code. |
| `Tasks` | Tasks | read-only | Gets the tasks. |
| `Type` | int | read-only | Gets the type. |
| `UseApplicationOptions` | bool | read/write | Gets or sets a value indicating whether to use application options found in the tools options dialog for ODS results, or override them for this task. |

### QueryCollection

The QueryCollection object is a collection of Query objects. The QueryCollection object is a child of the Project object.

**Example (PowerShell):**

```powershell
foreach ($query in $project.QueryCollection) {
    $query.Run()
}
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Query | read-only | Gets the query at the specified index. |

### Report

The Report (or ReportSnapshot) object represents a report composed of one or more SAS Report output items.

**Example (PowerShell):**

```powershell
$report = $reportItems.Item(0)   # $reportItems: collection of report items
$report.Style = 'Gears'
$report.SaveAs('c:\myreport.srx')
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the report to a new file.
  - `fileName` (String): Name of the file to save the report to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the report as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `Style` | string | read/write | Gets or sets the style. |
| `Type` | int | read-only | Gets the type. |

### Result

The Result object represents the results associated with a task in the project and is a child of the Results collection object.

**Example (PowerShell):**

```powershell
$result = $task.Results.Item('HTML')
$result.Style = 'sasweb'
$result.SaveAs('c:\myresults.htm')
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the result to a new file.
  - `fileName` (String): Name of the file to save the result to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the result as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Format` | int | read-only | Gets the format of the result. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions. |
| `Style` | string | read/write | Gets or sets the style. |
| `Type` | int | read-only | Gets the type. |

### Results

The Results object is a collection of Result objects. The Results object is a child of the Task and Query objects.

**Example (PowerShell):**

```powershell
$toList   = @('joe@mycompany.com')
$copyList = @('')

foreach ($result in $task.Results) {
    $result.SendMail('', '', $toList, $copyList, 'Finance Report', 'Here are the results.')
}
```

**Methods**

- `void Remove (ArrayList resultList)` — Remove results that no longer exist.
  - `resultList` (Collections.ArrayList): List of results.
- `void Update (ODSResult result)` — ///
  - `result` (ODSResult): Result.
- `void Update (ArrayList resultList)` — Overloaded.
  - `resultList` (Collections.ArrayList): List of results.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Result | read-only | Gets the result at the specified index. |

### Schedule

The Schedule object represents a scheduled script.

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes associated with the element. |
| `Type` | int | read-only | Gets the type. |

### StoredProcess

The StoredProcess object represents a stored process and is a child of the StoredProcessCollection and ProjectItems collection object.

**Example (PowerShell):**

```powershell
$storedProcess.Run()
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the stored process.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Log` | Log | read-only | Gets the log. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes. |
| `Parameters` | StoredProcessParameterList | read-only | Gets a list of parameters. |
| `Results` | Results | read-only | Gets the results. |
| `Type` | int | read-only | Gets the type. |

### StoredProcessCollection

The StoredProcessCollection object is a collection of StoredProcess objects.

**Example (PowerShell):**

```powershell
$project.StoredProcessCollection.Item('NightlyReport').Run()
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | StoredProcess | read-only | Gets the stored process at the specified index. |

### StoredProcessParameter

Represents a parameter of the StoredProcess object.

**Example (PowerShell):**

```powershell
$parm = $storedProcess.Parameters.Item(0)
$parm.Value = Read-Host $parm.UserPrompt
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `DefaultValue` | string | read-only | Gets the default value. |
| `Description` | string | read-only | Gets the stored process parameter description. |
| `Expert` | bool | read-only | (Deprecated) Always returns false. |
| `Modifiable` | bool | read-only | (Deprecated) Always returns true. |
| `Name` | string | read-only | Gets the name of the stored process parameter. |
| `Required` | bool | read-only | Gets a value indicating whether this StoredProcessParameter is required. |
| `SASVariableName` | string | read-only | (Deprecated) Always returns null value. |
| `Type` | string | read-only | Gets the stored process parameter type. |
| `UserPrompt` | string | read-only | Gets the prompt for this stored process parameter. |
| `Value` | string | read/write | Gets or sets the value for this stored process parameter. Parameters that are complex data types or lists may cause this property to behave in unexpected ways. |
| `Visible` | bool | read-only | Gets a value indicating whether the parameter is visible when prompting for a value. |

### StoredProcessParameterList

Represents the list of parameters for the stored process.

**Example (PowerShell):**

```powershell
foreach ($param in $storedProcess.Parameters) {
    $param.Visible = $true
}
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | StoredProcessParameter | read-only | Gets the stored process parameter at the specified index. |

### Task

The Task object represents the task associated with a data set or a query in the project and is a child of the Tasks collection object.

**Example (PowerShell):**

```powershell
foreach ($task in $dataset.Tasks) {
    $task.Run()
}
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void Run ()` — Run the task.
  - Throws: ScriptingException: Thrown when the run fails with an HResult value of SASEGReturnCodes.EG_E_RUNFAILED .

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `GenHTML` | bool | read/write | Gets or sets a value indicating whether to generate HTML. |
| `GenListing` | bool | read/write | Gets or sets a value indicating whether to generate listing. |
| `GenPDF` | bool | read/write | Gets or sets a value indicating whether to generate PDF. |
| `GenRTF` | bool | read/write | Gets or sets a value indicating whether to generate RTF. |
| `GenSasReport` | bool | read/write | Gets or sets a value indicating whether to generate SAS report. |
| `GraphImageFormat` | string | read/write | Gets or sets the graph image format. |
| `HTMLODSStyle` | string | read/write | Gets or sets the style to use for HTML ODS output. |
| `Log` | Log | read-only | Gets the log. |
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Notes` | Notes | read-only | Gets the notes associated with this task. |
| `OutputDatasets` | OutputDatasets | read-only | Gets the output data for this task. |
| `PDFODSStyle` | string | read/write | Gets or sets the style to use for PDF ODS output. |
| `PublishActions` | PublishActions | read-only | Gets the publish actions for this task. |
| `Results` | Results | read-only | Returns the results for this task. |
| `RTFODSStyle` | string | read/write | Gets or sets the style to use for RTF ODS output. |
| `SasReportStyle` | string | read/write | Gets or sets the style to use for SAS Report ODS output. |
| `TaskCode` | TaskCode | read-only | Gets the task code that was submitted. |
| `Type` | int | read-only | Gets the type. |
| `UseApplicationOptions` | bool | read/write | Gets or sets a value indicating whether to use application options found in the tools options dialog for ODS results, or override them for this task. |

### TaskCode

The TaskCode object represents the code submitted to the SAS server and is a child of the Task object.

**Example (PowerShell):**

```powershell
$taskCode = $task.TaskCode
$code = $taskCode.Text
```

**Methods**

- `void AddNote (Note note)` — Add a new note to this element.
  - `note` (Note): Note to be added.
- `void SaveAs (string fileName)` — Save the contents of the task code to a new file.
  - `fileName` (String): Name of the file to save the data to.
  - Throws: ScriptingException: Thrown when the method fails with the HResult property set to EG_E_SAVEASFAILED .
- `void SendMail (string profile, string password, Object [] toList, Object [] copyList, string subject, string text)` — Sends the task code object as an attached file in an e-mail message.
  - `profile` (String): The MAPI profile to use when sending e-mail on the client machine.
  - `password` (String): The password to use for the e-mail system if required.
  - `toList` (Object[]): An array of strings containing e-mail addresses.
  - `copyList` (Object[]): An array of strings containing e-mail addresses.
  - `subject` (String): Subject for the e-mail message.
  - `text` (String): Body of the e-mail meaage.
  - Throws: ScriptingException: Thrown when the send mail fails with one of the following values for the HResult property. EG_E_SENDMAILFAILED EG_E_MAPI_* (various MAPI mail errors)

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Name` | string | read/write | Gets or sets the name of the project item. |
| `Text` | string | read-only | The task code. |
| `Type` | int | read-only | Gets the type. |

### Tasks

The Tasks object is a collection of Task objects. The Tasks object is a child of the Data and Query objects.

**Example (PowerShell):**

```powershell
foreach ($task in $dataset.Tasks) {
    $task.Run()
}
```

**Properties**

| Property | Type | Access | Description |
|---|---|---|---|
| `Count` | int | read-only | Gets the number of items in the collection. |
| `Item` | Task | read-only | Gets the task at the specified index. |

## 4. Enumerations

Enumeration members are listed with descriptions only; the source docs give no numeric values. Verify values (e.g. by loading `SASEGScripting.dll` via `Add-Type -Path` and inspecting `[SAS.EG.Scripting.SASEGResultFormat]`) before passing integers to COM methods.

### ContainerType

Specifies the type of container.

| Member | Description |
|---|---|
| `ContainerTypeProcessFlow` | A process flow container. |
| `ContainerTypePublish` | A container holding publish action items. |
| `ContainerTypeDocument` | A container holding document builder items |
| `ContainerTypeReport` | A container holding SAS report builder items. |
| `ContainerTypeSchedule` | A container holding schedule items. |
| `ContainerTypeOrderList` | A container holding order list items. |

### ProjectParameterType

Specifies the type for a parameter.

| Member | Description |
|---|---|
| `ProjectParmTypeDate` | SAS Date |
| `ProjectParmTypeDateTime` | SAS DateTime |
| `ProjectParmTypeTime` | SAS Time |
| `ProjectParmTypeFloat` | Float |
| `ProjectParmTypeInteger` | Integer |
| `ProjectParmTypeString` | Edit Box |
| `ProjectParmTypeVariableName` |  |

### SASEGItemType

Specifies the type of element.

| Member | Description |
|---|---|
| `egLog` | Log project item. |
| `egCode` | Code project item. |
| `egData` | Data project item. |
| `egQuery` | Query project item. |
| `egContainer` | Container project item. |
| `egDocBuilder` | Document Builder project item. |
| `egNote` | Note project item. |
| `egResult` | Result project item. |
| `egTask` | Task project item. |
| `egTaskCode` | Task code project item. |
| `egProjectParameter` | Project parameter project item. |
| `egOutputData` | Output data project item. |
| `egStoredProcess` | Stored process project item. |
| `egStoredProcessParameter` | Stored process parameter project item. |
| `egPublishAction` | Publish action project item. |
| `egCube` | Cube project item. |
| `egCubeSlice` | Cube slice project item. |
| `egCubeDetail` | Cube detail project item. |
| `egReport` | Report project item (ReportBuilder, not ODS Report results). |
| `egReportSnapshot` | Report Snapshot project item (ReportBuilder as static snapshot). |
| `egOrderedList` | Ordered list of elements. |
| `egSchedule` | Scheduled script. |
| `egLink` | An explicit dependency link between two items in a container. |
| `egFile` | A file in the project. |
| `egIntrNetApp` | SAS IntrNet App element. |
| `egInformationMap` | Information Map |

### SASEGResultFormat

Specifies the file format of a result.

| Member | Description |
|---|---|
| `egHTMLResult` | HTML result. |
| `egRTFResult` | RTF result. |
| `egPDFResult` | PDF result. |
| `egTextResult` | Text result. |
| `egXMLResult` | SAS report XML. |

### SASEGReturnCodes

Specifies error codes that may be returned by automation.

| Member | Description |
|---|---|
| `EG_E_NOTIMPLEMENTEDYET` | Not implemented. |
| `EG_E_OPENFAILED` | Open failed return code. |
| `EG_E_NEWPROJECTFAILED` | New project failed return code. |
| `EG_E_INVALIDOPTION` | Invalid option return code. |
| `EG_E_NODEFAULTSASSERVER` | No default SAS server return code. |
| `EG_E_RUNFAILED` | Run failed return code. |
| `EG_E_SAVEASFAILED` | Save as failed return code. |
| `EG_E_SENDMAILFAILED` | Send mail failed return code. |
| `EG_E_INVALIDSERVER` | Invalid server return code. |
| `EG_E_SAVEASDATASETFAILED` | Save as dataset failed return code. |
| `EG_E_CLOSEFAILED` | Close failed return code. |
| `EG_E_SAVEFAILED` | Save failed return code. |
| `EG_E_INVALIDDATASETNAME` | Invalid dataset name return code. |
| `EG_E_INVALIDLIBRARYNAME` | Invalid library name return code. |
| `EG_E_INVALIDLIBREFFORMAT` | Invalid library format return code. |
| `EG_E_INVALIDINDEX` | Invalid index return code. |
| `EG_E_MAPI_USER_ABORT` |  |
| `EG_E_MAPI_FAILURE` |  |
| `EG_E_MAPI_LOGIN_FAILURE` |  |
| `EG_E_MAPI_DISK_FULL` |  |
| `EG_E_MAPI_INSUFFICIENT_MEMORY` |  |
| `EG_E_MAPI_BLK_TOO_SMALL` |  |
| `EG_E_MAPI_TOO_MANY_SESSIONS` |  |
| `EG_E_MAPI_TOO_MANY_FILES` |  |
| `EG_E_MAPI_TOO_MANY_RECIPIENTS` |  |
| `EG_E_MAPI_ATTACHMENT_NOT_FOUND` |  |
| `EG_E_MAPI_ATTACHMENT_OPEN_FAILURE` |  |
| `EG_E_MAPI_ATTACHMENT_WRITE_FAILURE` |  |
| `EG_E_MAPI_UNKNOWN_RECIPIENT` |  |
| `EG_E_MAPI_BAD_RECIPTYPE` |  |
| `EG_E_MAPI_NO_MESSAGES` |  |
| `EG_E_MAPI_INVALID_MESSAGE` |  |
| `EG_E_MAPI_TEXT_TOO_LARGE` |  |
| `EG_E_MAPI_INVALID_SESSION` |  |
| `EG_E_MAPI_TYPE_NOT_SUPPORTED` |  |
| `EG_E_MAPI_AMBIGUOUS_RECIPIENT` |  |
| `EG_E_MAPI_MESSAGE_IN_USE` |  |
| `EG_E_MAPI_NETWORK_FAILURE` |  |
| `EG_E_MAPI_INVALID_EDITFIELDS` |  |
| `EG_E_MAPI_INVALID_RECIPS` |  |
| `EG_E_MAPI_NOT_SUPPORTED` |  |
| `EG_E_MAPI_NO_LIBRARY` |  |
| `EG_E_MAPI_INVALID_PARAMETER` |  |
| `EG_E_INVALID_STYLE` |  |
| `EG_E_INVALID_GRAPH_IMAGE_FORMAT` |  |
| `EG_E_INVALID_OUTPUT_TABLE_TYPE` |  |
| `EG_E_INVALIDCHANNEL` |  |
| `EG_E_INVALID_PROJECT_FILE` |  |
| `EG_E_SERVERCONNECTFAILED` |  |
| `EG_E_UNKNOWNPARAMETERTYPE` |  |
| `EG_E_UNKNOWNVARIABLENAMETYPE` |  |
| `EG_E_BADFILENAME` |  |

### VariableNameType



| Member | Description |
|---|---|
| `VariableNameTypeCharacter` |  |
| `VariableNameTypeCurrency` |  |
| `VariableNameTypeDate` |  |
| `VariableNameTypeGeoref` |  |
| `VariableNameTypeNotSet` |  |
| `VariableNameTypeNumeric` |  |
| `VariableNameTypeTime` |  |
