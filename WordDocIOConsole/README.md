# WordDocIOConsole: hybrid Word COM + Syncfusion DocIO reference

A console app that walks through the full workflow on a live Word document:

| Step | What happens | File |
|---|---|---|
| 1 | Capture a read-only snapshot of the active document (`Range.WordOpenXML` -> in-memory DOCX) | `Snapshot.cs` |
| 2 | Load the snapshot with DocIO on a worker thread | `Analyzer.cs` |
| 3 | Recursively extract sections, paragraphs, tables, rows, cells (nested tables included) | `Analyzer.cs` |
| 4 | Build a reusable, DocIO-free structure model | `Model.cs` |
| 5 | Map selected DocIO paragraphs to Word `Range` objects (document-order ordinal + one COM pass) | `WordOps.cs` |
| 6 | Validate each target (document unchanged, not protected, not locked, text + neighbour match) | `WordOps.cs` |
| 7 | Apply formatting through COM inside one Undo record | `WordOps.cs` |
| 8 | Verify: text identical, nothing shifted, second snapshot diff, Undo/Redo round trip | `WordOps.cs` |

`Rules.cs` is a small demo rule layer for a product catalogue: Heading 1 -> Arial 14 and Heading 2 -> Arial 12; text in nested tables -> Arial 10 with a bold label column; body text (normal paragraphs outside tables, 60 characters or more) -> Arial 11 with 6 pt space after. `SampleDoc.cs` builds a small catalogue in Word with a heading, body text, a product table with a nested specification table, a footnote, an endnote and a header line.

## Test documents

**`TestDocuments/AdventureWorks_ProductCatalog.docx`** is the document for the demo rules. It has made-up text only: a title, headings, body text, a bordered product table (photo on the left, details on the right) with a nested specification table inside each details cell, and a delivery table. Open it in Word and run the app with `--dry-run` first.

Expected result with the demo rules: 29 targets.

| Rule | Targets | Must stay unchanged |
|---|---|---|
| Headings | 7: 3 Heading 1 ("Adventure Works Cycles", "Product Overview", "Ordering and Delivery") and 4 Heading 2 ("Locations and Teams", "Mountain-200", "Mountain-300", "Returns") | "Contact Us", "Delivery Options" and "Road-150" (already Arial) |
| Nested tables | 16: every paragraph in the Mountain-200 and Mountain-300 specification tables | The Road-150 table (already Arial 10, bold labels), the delivery table (not nested) |
| Body text | 6 paragraphs in Times New Roman or the default font | The two Arial 11 paragraphs, the short "Last reviewed" line, the header |

After a real run, running the app again on the same document should report "Nothing to do".

`TestDocuments/RulesTestDocument.docx` and `TestDocuments/RulesTestDocument_Stories.docx` are older mapping tests (merged cell, repeated paragraphs, multiline text, footnote, endnote, text boxes). Use them with `--dry-run --full-mapping-check` to check that every paragraph maps to the right Word range. The demo rules select different targets in them.

## Requirements

- Windows with desktop Microsoft Word installed
- .NET SDK that can build `net48` (Visual Studio 2022 or the .NET SDK with the .NET Framework targeting pack)
- A Syncfusion licence or trial key. Add this before the first DocIO call (top of `Main`):
  `Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");`
- NuGet: `Syncfusion.DocIO.WinForms` (or `.Wpf`; confirm the .NET Framework package id for your version) and `Microsoft.Office.Interop.Word`. Pin real versions in the `.csproj`; `*` is a placeholder.

## Run

```
dotnet build -c Release
bin\Release\net48\WordDocIOConsole.exe --create-sample      # creates a synthetic test document in Word, then runs
bin\Release\net48\WordDocIOConsole.exe                      # runs against the document currently active in Word
```

Options: `--dry-run` (stop after validation), `--undo-test` / `--no-undo-test` (Undo/Redo round trip; on by default only with `--create-sample`), `--full-mapping-check`, `--save-snapshot file.docx` (writes the document content to disk; delete it afterwards).

**Privacy:** all processing is local. The snapshot is held in memory only, and nothing is written to disk unless you pass `--save-snapshot`.

## How the sample checks itself

The app is built for .NET Framework 4.8 and runs against desktop Word with Syncfusion DocIO on Windows. It does not trust its own result: every run goes through these checks, and it stops or skips a target when one fails.

| Check | What it does | If it fails |
|---|---|---|
| Completeness | The paragraph count from the DocIO walk is compared with DocIO's own search and with Word's count (row-end marks removed). | Stops before any change and says which counts differ. |
| Mapping | The text of every target's Word range is compared with the model text, together with its neighbour. | The target is skipped. |
| Safety before editing | The document is unchanged since the snapshot, not protected, and has no locked content control. | Nothing is changed. |
| Result | After the edit, the text is identical, no paragraph moved, and the requested formatting is present (a second snapshot is compared with the first). | The change is rolled back with Undo. |
| Undo | One Undo step reverts the whole edit, and Redo applies it again (`--undo-test`). | The console reports the failure. |

Run `--dry-run` first. It runs all checks that happen before editing and changes nothing. The expected targets for each test document are listed under Test documents above.

## Technical notes

- Packages: `Syncfusion.DocIO.WinForms` and `Microsoft.Office.Interop.Word`. Word text is read through `Range.Text` and compared after a small normalisation (`Validator.Norm`), so fields, hidden text and special characters are handled the same way on both sides.
- Paragraph counts: Word counts one extra paragraph mark per table row. The sample removes these end-of-row marks so that the DocIO and Word lists line up.
- Fonts: a run with no explicit formatting is compared using the style's font, as DocIO reports it.

## Behaviour notes

- Tracked changes: the model text and the Word text are both taken without tracked-deleted text, so a paragraph with tracked insertions/deletions is matched and formatted like any other. Formatting revisions are ignored.
- Hidden text is part of the text on both sides (Word is asked to include it when text is read), so those paragraphs are handled normally too.
- Footnotes, endnotes, and text boxes or shapes that contain text are mapped and edited like headers and footers. DocIO and Word number them the same way, in document order (`Footnote/0`, `Endnote/0`, `TextBox/0`, ...), and a kind is used only if Word has exactly as many as DocIO found. Text boxes and shapes are ordered by where they are anchored. Limits: shapes inside a group shape are not mapped (DocIO does not expose a group's children publicly), only shapes anchored in the main text are used, and footnotes/text boxes inside headers or footers are not read.
- Headers and footers (primary, first page, even page; every section) are mapped and edited. Each header/footer is matched on its own: it is used only if Word has it and both sides count the same paragraphs, otherwise it is left unchanged and the console says why. A header/footer linked to the previous section is edited once, in the section that owns it.
- The staleness fingerprint is content end, paragraph count, revision count and a hash of the document text.
- Undo: the automatic rollback and the Undo test run only if this app opened the Undo record itself. Do not run the Undo test on a real document unless you intend to.
- For documents of 300 paragraphs or fewer the full DocIO-vs-Word text check runs automatically; above that use `--full-mapping-check`.
- `BuildIndex` costs about three COM calls per paragraph, so expect it to dominate time on large documents.
- Heading 1 is matched by style name, case-insensitive and English only.

Release COM objects (`Marshal.ReleaseComObject`) if you turn this into a long-running add-in.
