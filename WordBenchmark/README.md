# WordBenchmark

Times **Syncfusion DocIO**, **Open XML SDK** and **Word COM Interop** on the same document: open, walk every paragraph, table and run, and close. Every engine fills the same counters (paragraphs, tables, rows, cells, text runs, hyperlinks, pictures, characters), so you can check that all three see the same document.

This project is separate from `WordDocIOConsole`, so that sample keeps only the DocIO and Interop.Word dependencies. This one also uses `DocumentFormat.OpenXml`.

## Input

`data/Document-50.docx` (a 50-page document). It is copied next to the executable when you build, and the program reads it from there. To test another file, pass its path as the third argument.

## Run

Windows with desktop Word installed (the Word COM part needs it), .NET 8 SDK:

```
cd WordBenchmark
dotnet run -c Release                      # 10 iterations, all engines
dotnet run -c Release -- 20 docio          # 20 iterations, DocIO only
dotnet run -c Release -- 10 all "C:\path\other.docx"
```

Arguments: `[iterations] [all|docio|openxml|com] [path to another docx]`.

- Use a Release build and no debugger. Close other Word windows first.
- Iteration 1 is reported as the cold start. The others give the warm median, minimum, maximum and average.
- Put your license key in before running DocIO: `Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");`

The output ends with a `===JSON===` section: one line per engine with the cold and warm timings and the counters.
