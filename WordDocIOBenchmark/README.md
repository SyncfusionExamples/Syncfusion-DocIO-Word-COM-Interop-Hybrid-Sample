# WordDocIOBenchmark

Compares **Syncfusion DocIO**, **Open XML SDK** and **Word COM Interop** on the same made-up documents. It is separate from `WordDocIOConsole` so the sample keeps only the DocIO and Interop.Word dependencies; this project also uses `DocumentFormat.OpenXml`.

## What it measures

Each run opens a fresh copy and times four steps with a `Stopwatch`:

| Step | DocIO | Open XML SDK | Word COM |
|---|---|---|---|
| 1. Open | `new WordDocument(path)` | `WordprocessingDocument.Open` | `Documents.Open` |
| 2. Walk | every paragraph incl. table cells: text + bold flag | `Body.Descendants<Paragraph>()`: text + bold flag | `Document.Paragraphs`: `Range.Text` + `Font.Bold` |
| 3. Change | first N paragraphs: Arial + bold | same | same |
| 4. Save | `Save(path, Docx)` | `Clone(path)` | `SaveAs2(path, wdFormatXMLDocument)` |

Full cycle = 1 + 2 + 3 + 4. Each case does 1 warm-up run and then `--runs` timed runs. The table shows the median and the slowest run.

## Test documents

Generated on the fly with DocIO (made-up text only): body paragraphs, every 50th is a Heading 1, and a 3x3 table follows every 100th paragraph. Default sizes: 50 (small), 2,000 (medium) and 20,000 (large) paragraphs.

## Run

```
dotnet run -c Release -- --sizes 50,2000,20000 --runs 5 --changes 100 --out results.md
```

Options: `--skip-word` (DocIO and Open XML SDK only, no Word needed), `--skip-openxml`.

- Windows, desktop Word installed, .NET Framework 4.8 (matching a typical COM add-in host).
- Use a Release build with no debugger attached. Close other Word windows first. Word runs hidden.
- Word COM on 20,000 paragraphs can take minutes per run; lower `--runs` or `--sizes` if needed.
- Pin the Syncfusion.DocIO.WinForms version in the project file and register your license key (see `WordDocIOConsole/README.md`) before running.

## Reading the results

- DocIO and Open XML SDK work on the file in memory and do not need Word. Word COM works on the live document through another process, so each call has a cost, and its Save includes Word's own work.
- Compare the same step across engines for one size. The numbers depend on the machine, the document and the Word version, so report them together with the environment block that the tool writes at the top of `results.md`.
- Memory is not measured by the tool. Read the process working set in Task Manager during the large case if you need it.
