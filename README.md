# Syncfusion DocIO and Word COM Interop Hybrid Sample

This sample shows how to combine two ways of working with Word documents in one .NET Framework console app:

- **Microsoft Word COM Interop** works on the document that is open in desktop Word. It can change formatting, use Undo, and reflect what the user sees.
- **Syncfusion DocIO** reads the document structure without Word. It walks sections, paragraphs, tables, nested tables and cells, and it is fast and easy to traverse.

The app uses DocIO to understand the document and Word COM to change it. Each tool does the part it is best at.

## How the workflow works

The console app in [WordDocIOConsole](WordDocIOConsole/) runs eight steps:

1. It copies the active Word document into memory as a DOCX, using `Range.WordOpenXML`. Word stays the source of truth, and the original file is not touched.
2. It loads that copy with DocIO on a worker thread. Word COM stays on the main STA thread.
3. It walks the document recursively: sections, paragraphs, tables, rows, cells and nested tables.
4. It turns the DocIO result into a plain model that does not depend on DocIO types.
5. It maps each selected DocIO paragraph to a Word `Range`. The mapping uses the paragraph's position in document order, so the two sides line up.
6. It checks each target before it edits. The document must be unchanged since the snapshot, not protected, and not locked. The paragraph text and its neighbours must match.
7. It applies the formatting through COM inside one Undo record.
8. It verifies the result. The text must be identical, no paragraph may shift, a second snapshot must show only the expected changes, and an Undo and Redo round trip must succeed.

Keeping DocIO and COM apart matters. DocIO reads a copy and never holds a live Word object. COM makes every change, so the edits follow Word's own rules and can be undone.

## Project layout

| Path | Purpose |
|---|---|
| `WordDocIOConsole/Program.cs` | Entry point, command-line options and the step sequence |
| `WordDocIOConsole/Snapshot.cs` | Captures the active document as an in-memory DOCX |
| `WordDocIOConsole/Analyzer.cs` | Loads the snapshot with DocIO and extracts the structure |
| `WordDocIOConsole/Model.cs` | DocIO-free model of the document and a printer for it |
| `WordDocIOConsole/WordOps.cs` | Maps model paragraphs to Word ranges, validates them and applies formatting |
| `WordDocIOConsole/Rules.cs` | Demo rules that choose which paragraphs to format |
| `WordDocIOConsole/SampleDoc.cs` | Builds a synthetic document for trying the sample |
| `WordDocIOConsole/TestDocuments/` | A test document with made-up text |

The demo rules do three things:

- Format the two-line subject line as Arial, bold.
- Format Heading 1 as Arial, 14 pt.
- Make bold any paragraph in a nested table that starts with `NESTED`.

To use your own rules, change `Rules.cs`. The workflow in the other files stays the same.

## Requirements

- Windows with desktop Microsoft Word installed.
- A .NET SDK that can build `net48`, such as Visual Studio 2022 with the .NET Framework targeting pack.
- A Syncfusion license key. Register it once, before the first DocIO call, at the top of `Main`:

  ```csharp
  Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");
  ```

- NuGet packages:
  - `Syncfusion.DocIO.WinForms` (or the `.Wpf` package, depending on your setup)
  - `Microsoft.Office.Interop.Word`

Pin exact package versions in `WordDocIOConsole.csproj`. The project file currently uses `*` as a placeholder for the Syncfusion version.

## Running the sample

Build the project from the `WordDocIOConsole` folder:

```
dotnet build -c Release
```

Then run one of these commands from the build output folder:

```
WordDocIOConsole.exe --create-sample      # creates a synthetic document in Word, then runs on it
WordDocIOConsole.exe                      # runs on the document that is active in Word
```

Useful options:

| Option | Effect |
|---|---|
| `--dry-run` | Stops after validation. Nothing is changed. Run this first. |
| `--undo-test` / `--no-undo-test` | Turns the Undo and Redo round trip on or off. It is on by default only with `--create-sample`. |
| `--full-mapping-check` | Compares DocIO and Word text for every paragraph. It runs by default for documents of 300 paragraphs or fewer. |
| `--save-snapshot <file.docx>` | Writes the snapshot to disk for inspection. The file holds the document's content, so delete it afterwards. |

Do not run the sample on a confidential document that you may not copy. The snapshot stays in memory unless you use `--save-snapshot`.

## Test documents

`WordDocIOConsole/TestDocuments/RulesTestDocument.docx` contains made-up text only. Open it in Word and run the app with `--dry-run` first. With the demo rules, the app selects the subject line, the headings and the nested-table paragraphs, and it reports each target with its Word range.

## Limitations

- The sample has not yet been built and run against a live Word and DocIO installation. Expect small compile fixes on the first build. The code marks the points to check with `VERIFY` comments.
- Heading 1 is matched by its English style name only.
- Building the Word index costs about three COM calls per paragraph, so large documents take longer.
- Tracked changes, hidden text and headers and footers are handled. Each header or footer is changed only when Word and DocIO count the same paragraphs. Otherwise the app leaves it unchanged and reports why. The details are in [WordDocIOConsole/README.md](WordDocIOConsole/README.md).
- For a long-running add-in, release COM objects with `Marshal.ReleaseComObject`. The sample does not do this everywhere.

For the full design notes, see [WordDocIOConsole/README.md](WordDocIOConsole/README.md).
