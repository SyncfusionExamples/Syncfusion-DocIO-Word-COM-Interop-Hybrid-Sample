# Syncfusion DocIO and Word COM Interop Hybrid Sample

A working reference for a Word add-in that needs both speed and live editing. **Syncfusion DocIO** analyses a copy of the document without Word. **Microsoft Word COM Interop** changes the real, open document, with Undo. Each tool does the part it does best.

- **Microsoft Word COM Interop** works on the document that is open in desktop Word. It changes formatting, supports Undo, and shows the user what they expect.
- **Syncfusion DocIO** reads the structure of a copy of the document without Word: sections, paragraphs, tables, nested tables and cells. It is fast and easy to walk through.

Everything runs locally. The document copy is held in memory only, and nothing is written to disk unless you pass `--save-snapshot`.

## What the sample covers

- A read-only snapshot of the active document, including unsaved changes
- Analysis on a background thread with DocIO, and a reusable model that has no DocIO or Word types in it
- Recursive reading of tables, nested tables, merged cells, headers, footers, footnotes, endnotes and text boxes
- Mapping each paragraph back to its Word `Range`, with tracked changes and hidden text handled
- Checks before every edit, and one Undo step for all changes
- Verification after the edit, with automatic rollback if a check fails
- A benchmark that compares DocIO, Open XML SDK and Word COM

## Quick start

You need Windows, desktop Microsoft Word 2010 or later, a .NET SDK that can build `net48` (for example Visual Studio 2022 with the .NET Framework targeting pack), and a Syncfusion license key. Add your key at the top of `Main` in `Program.cs`:

```csharp
Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");
```

The project uses two NuGet packages, `Syncfusion.DocIO.WinForms` 36.1.28 and `Microsoft.Office.Interop.Word` 15.0.4797.1004.

```
cd WordDocIOConsole
dotnet build -c Release

bin\Release\net48\WordDocIOConsole.exe --create-sample --dry-run   # builds a small catalogue in Word and lists what would change
bin\Release\net48\WordDocIOConsole.exe --create-sample             # the same, then applies the changes and verifies them
```

To try the ready-made test document, open `WordDocIOConsole\TestDocuments\AdventureWorks_ProductCatalog.docx` in Word, then run `WordDocIOConsole.exe --dry-run` (it works on the document that is active in Word). Remove `--dry-run` to apply the changes.

| Option | Effect |
|---|---|
| `--dry-run` | Stops after validation. Nothing is changed. Run this first. |
| `--undo-test` / `--no-undo-test` | Turns the Undo and Redo round trip on or off. It is on by default only with `--create-sample`. |
| `--full-mapping-check` | Compares DocIO and Word text for every paragraph. It runs by default for documents of 300 paragraphs or fewer. |
| `--save-snapshot <file.docx>` | Writes the snapshot to disk for inspection. The file holds the document's content, so delete it afterwards. |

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

DocIO reads a copy and never holds a live Word object. COM makes every change, so the edits follow Word's own rules and can be undone.

## Demo rules and test document

The demo rules in `Rules.cs` standardise a product catalogue. They change only font name, size, bold and spacing, never the text:

1. **Headings:** Heading 1 becomes Arial 14 and Heading 2 becomes Arial 12.
2. **Nested tables:** text in a table inside a table cell (for example the specification table on a product card) becomes Arial 10, and the label column (the first column) is bold.
3. **Body text:** normal paragraphs outside tables, with at least 60 characters, become Arial 11 with 6 pt space after. Short lines such as dates or captions are left alone.

`WordDocIOConsole/TestDocuments/AdventureWorks_ProductCatalog.docx` is a two-page product catalogue with made-up text: a title, section headings, body text, a bordered product table (photo on the left, details on the right) with a nested specification table inside each details cell, and a delivery table.

With the demo rules it selects 29 targets: 7 headings, 16 nested-table paragraphs (two product cards of 4 rows x 2 cells) and 6 body paragraphs. These must stay unchanged: the headings, body paragraphs and the third product card that already follow the rules, the short "Last reviewed" line, the delivery table (a normal table, not a nested one) and the header. After a real run, running the app again on the same document should report "Nothing to do".

To use your own rules, change `Rules.cs`. The workflow in the other files stays the same.

## How the sample checks itself

Every run goes through these checks, and the app stops or skips a target when one fails.

| Check | What it does | If it fails |
|---|---|---|
| Completeness | The paragraph count from the DocIO walk is compared with DocIO's own search and with Word's count (row-end marks removed). | Stops before any change and says which counts differ. |
| Mapping | The text of every target's Word range is compared with the model text, together with its neighbour. | The target is skipped. |
| Safety before editing | The document is unchanged since the snapshot, not protected, and has no locked content control. | Nothing is changed. |
| Result | After the edit, the text is identical, no paragraph moved, and the requested formatting is present (a second snapshot is compared with the first). | The change is rolled back with Undo. |
| Undo | One Undo step reverts the whole edit, and Redo applies it again (`--undo-test`). | The console reports the failure. |

## What is mapped, and the limits

- Body text, nested tables, headers and footers (primary, first page and even page, in every section), footnotes, endnotes, and text boxes or shapes that contain text are mapped and can be edited.
- Tracked changes: text of tracked deletions is left out on both sides, so a paragraph with tracked changes is matched like any other. Hidden text is included on both sides.
- Footnotes, endnotes and text boxes are numbered in document order on both sides, and a kind is used only if Word has exactly as many as DocIO found. Text boxes and shapes are ordered by where they are anchored.
- Not mapped: shapes inside a group shape (DocIO does not expose a group's children publicly), and footnotes or text boxes inside headers or footers.
- If a header or footer is linked to the previous section, it is edited once, in the section that owns it.
- Heading styles are matched by name, case-insensitive and English only.
- The Undo test and the automatic rollback run only if this app opened the Undo record itself. Do not run the Undo test on a real document unless you intend to.
- Release COM objects (`Marshal.ReleaseComObject`) if you turn this into a long-running add-in.

## Performance benchmark

[WordBenchmark](WordBenchmark/) compares DocIO, Open XML SDK and Word COM Interop on [one 50-page document](WordBenchmark/data/Document-50.docx). Each tool opens the file, visits every element (paragraphs, tables, rows, cells, text, links and pictures) and closes it.

| Tool | Time for the whole job |
|---|---|
| Syncfusion DocIO | about 0.118 seconds |
| Open XML SDK | about 0.120 seconds |
| Word COM Interop | about 15.8 seconds |

The times depend on the machine and the document, so run the project on your own documents:

```
cd WordBenchmark
dotnet run -c Release
```

It needs the .NET 8 SDK and desktop Word (use `dotnet run -c Release -- 10 docio` to run DocIO only). This project also uses the `DocumentFormat.OpenXml` package. See [WordBenchmark/README.md](WordBenchmark/README.md) for the options.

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
| `WordDocIOAddIn/` | The same workflow as a Word (VSTO) add-in. See [WordDocIOAddIn/README.md](WordDocIOAddIn/README.md) |
| `WordBenchmark/` | Separate benchmark project (DocIO, Open XML SDK, Word COM) |

## Learn more

- [Syncfusion .NET Word Library (DocIO): getting started](https://help.syncfusion.com/document-processing/word/word-library/net/getting-started): loading, saving and modifying Word documents with DocIO.
- [Syncfusion licensing overview](https://help.syncfusion.com/common/essential-studio/licensing/overview) and [license key registration](https://help.syncfusion.com/common/essential-studio/licensing/how-to-register-in-an-application): how to register a key.
- [Range.WordOpenXML property (Word VBA reference)](https://learn.microsoft.com/en-us/office/vba/api/word.range.wordopenxml): the Word property that the snapshot step uses.

For the file-by-file notes behind each step, see [WordDocIOConsole/README.md](WordDocIOConsole/README.md).
