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
| `WordDocIOConsole/Rules.cs` | Demo rules (headings, nested tables, body text) that choose which paragraphs to format |
| `WordDocIOConsole/SampleDoc.cs` | Builds a small product catalogue in Word for trying the sample |
| `WordDocIOConsole/TestDocuments/` | Test documents with made-up text. Start with `AdventureWorks_ProductCatalog.docx` |
| `WordBenchmark/` | Separate project that times DocIO, Open XML SDK and Word COM on `data/Document-50.docx` (uses the extra `DocumentFormat.OpenXml` package) |

The demo rules standardise a product catalogue. They change only font name, size, bold and spacing, never the text:

1. **Headings:** Heading 1 becomes Arial 14 and Heading 2 becomes Arial 12.
2. **Nested tables:** text in a table inside a table cell (for example the specification table on a product card) becomes Arial 10, and the label column (the first column) is bold.
3. **Body text:** normal paragraphs outside tables, with at least 60 characters, become Arial 11 with 6 pt space after. Short lines such as dates or captions are left alone.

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

**Privacy:** all processing is local. The snapshot is held in memory only, and nothing is written to disk unless you pass `--save-snapshot`.

## Test documents

`WordDocIOConsole/TestDocuments/AdventureWorks_ProductCatalog.docx` is a two-page product catalogue with made-up text: a title, section headings, body text, a bordered product table (photo on the left, details on the right) with a nested specification table inside each details cell, and a delivery table. Open it in Word and run the app with `--dry-run` first. The app reports every target with its Word range.

With the demo rules it selects 29 targets: 7 headings, 16 nested-table paragraphs (two product cards of 4 rows x 2 cells) and 6 body paragraphs. These must stay unchanged: the headings, body paragraphs and the third product card that already follow the rules, the short "Last reviewed" line, the delivery table (a normal table, not a nested one) and the header. After a real run, running the app again on the same document should report "Nothing to do".

## User guide

Read these pages to learn the APIs the sample uses:

- [Syncfusion .NET Word Library (DocIO): getting started](https://help.syncfusion.com/document-processing/word/word-library/net/getting-started): loading, saving and modifying Word documents with DocIO.
- [Syncfusion licensing overview](https://help.syncfusion.com/common/essential-studio/licensing/overview): how to register a license key in your application.
- [Syncfusion license key registration](https://help.syncfusion.com/common/essential-studio/licensing/how-to-register-in-an-application): where to place the `RegisterLicense` call for each platform.
- [Range.WordOpenXML property (Word VBA reference)](https://learn.microsoft.com/en-us/office/vba/api/word.range.wordopenxml): the Word property that the snapshot step uses.

For the design notes behind each step, see [WordDocIOConsole/README.md](WordDocIOConsole/README.md).
