# WordDocIOConsole: design notes

This folder holds the console app. For what it does, how to build and run it, the demo rules and the test document, see the [main README](../README.md). This page lists which file does each step.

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

`Rules.cs` holds the demo rules, and `SampleDoc.cs` builds the small catalogue that `--create-sample` uses.

## Notes on the code

- **Mapping:** DocIO and Word number paragraphs in document order. Word counts one extra paragraph mark per table row, and `RangeMapper` removes these end-of-row marks so the two lists line up. Word's own `Range.Start` and `Range.End` give the positions.
- **Text comparison:** Word text is read through `Range.Text` and compared with the model after a small normalisation (`Validator.Norm`). Tracked-deleted text is removed on both sides, and hidden text is included on both sides.
- **Other stories:** headers, footers, footnotes, endnotes and text boxes are each mapped on their own (`S0/OddHeader`, `Footnote/0`, `Endnote/0`, `TextBox/0`). A story is used only if Word has it and both sides count the same paragraphs; otherwise it is left unchanged and the console says why.
- **Staleness marker:** content end, paragraph count, revision count and a hash of the document text (`Fingerprint` in `Snapshot.cs`). It is checked again just before the edit.
- **Cost:** `BuildIndex` makes about three COM calls per paragraph, so it dominates the time on large documents.
