# WordDocIOAddIn: the hybrid sample as a Word add-in

A VSTO add-in that runs the same workflow as [WordDocIOConsole](../WordDocIOConsole/) from a **DocIO Hybrid** tab in Word.

| Button | What it does |
|---|---|
| Preview | Lists what would change. Nothing is modified. |
| Apply | Applies the rules in one Undo step, verifies the result, and rolls back if a check fails. |
| Create sample | Builds a small product catalogue to try the rules on. |

Results appear in a task pane beside the document.

## Requirements

- Windows with desktop Microsoft Word
- Visual Studio with the **Office/SharePoint development** workload (the project does not build with `dotnet build`)
- A Syncfusion license key, registered in `ThisAddIn_Startup` in `ThisAddIn.cs`

## Run

1. Open `WordDocIOAddIn.csproj` in Visual Studio.
2. In the project properties, open **Signing**, check **Sign the ClickOnce manifests** and choose **Create Test Certificate**. VSTO does not build without this. Do not commit the generated `.pfx` file.
3. Press **F5**. Visual Studio builds the add-in, registers it for your user and starts Word.
4. Open a document and use the **DocIO Hybrid** tab.

To remove the add-in from Word, use **Build > Clean Solution**.

## How it differs from the console app

- `Snapshot.cs`, `Analyzer.cs`, `Model.cs`, `Rules.cs`, `WordOps.cs` and `SampleDoc.cs` are linked from `WordDocIOConsole`, so a change there applies to both.
- `Workflow.cs` replaces the step sequence in `Program.cs`. Only the first DocIO analysis runs in the background. Validation, editing and verification run without yielding, so user edits cannot interleave with them.
- There is no Undo/Redo round-trip test: it would run Undo and Redo on the user's own document.

## Deploying to other machines

Publish with ClickOnce (project properties > **Publish**) or build an installer, and sign with a code-signing certificate that the target machines trust. A test certificate is for your own machine only. VSTO add-ins do not run in Word for Mac or Word on the web.
