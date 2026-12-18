using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using DocumentFormat.OpenXml.Packaging;
using OX = DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml;
using Word = Microsoft.Office.Interop.Word;

// Every library walks the whole document and fills the same Counts record.
record Counts
{
    public long Paragraphs, Tables, Rows, Cells, TextRuns, Hyperlinks, Pictures, TextChars;
    public override string ToString() =>
        $"Paragraphs={Paragraphs}, Tables={Tables}, Rows={Rows}, Cells={Cells}, TextRuns={TextRuns}, Hyperlinks={Hyperlinks}, Pictures={Pictures}, TextChars={TextChars}";
}

record Sample(double LoadMs, double TraverseMs, double CloseMs, long AllocBytes)
{
    public double Total => LoadMs + TraverseMs + CloseMs;
}

static class Program
{
    // The input document is in the data folder and is copied next to the executable on build.
    // Usage: WordBench [iterations=10] [all|docio|openxml|com] [path-to-another-docx]
    static string Path = System.IO.Path.Combine(AppContext.BaseDirectory, "data", "Document-50.docx");

    static int Main(string[] args)
    {
        int iterations = args.Length > 0 ? int.Parse(args[0]) : 10;
        string only = args.Length > 1 ? args[1] : "all";
        if (args.Length > 2) Path = System.IO.Path.GetFullPath(args[2]);
        if (!File.Exists(Path)) { Console.WriteLine("Input document not found: " + Path); return 1; }
        Console.WriteLine("Input: " + Path + " (" + new FileInfo(Path).Length / 1024 + " KB)");
        var report = new StringBuilder();

        if (only is "all" or "docio") Run("DocIO", iterations, DocIOIteration, report);
        if (only is "all" or "openxml") Run("OpenXML", iterations, OpenXmlIteration, report);
        if (only is "all" or "com") RunCom(iterations, report);

        Console.WriteLine("\n===JSON===");
        Console.WriteLine(report.ToString());
        return 0;
    }

    // ---------------- harness ----------------
    static void Run(string name, int n, Func<(Counts, Sample)> iteration, StringBuilder report)
    {
        Console.WriteLine($"--- {name} ---");
        var samples = new List<Sample>(); Counts? counts = null;
        for (int i = 0; i < n; i++)
        {
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            var (c, s) = iteration(); counts = c; samples.Add(s);
            Console.WriteLine($"  run {i + 1}: load={s.LoadMs:F1} traverse={s.TraverseMs:F1} close={s.CloseMs:F1} total={s.Total:F1} ms alloc={s.AllocBytes / 1024.0:F0} KB");
        }
        Emit(name, samples, counts!, report);
    }

    static void Emit(string name, List<Sample> samples, Counts counts, StringBuilder report)
    {
        var warm = samples.Skip(1).ToList(); if (warm.Count == 0) warm = samples;
        double Med(IEnumerable<double> v) { var a = v.OrderBy(x => x).ToArray(); return a.Length % 2 == 1 ? a[a.Length / 2] : (a[a.Length / 2 - 1] + a[a.Length / 2]) / 2; }
        Console.WriteLine($"  {name}: {counts}");
        report.AppendLine($"{name}|cold_total={samples[0].Total:F1}|cold_load={samples[0].LoadMs:F1}|cold_trav={samples[0].TraverseMs:F1}|" +
            $"warm_n={warm.Count}|warm_load_med={Med(warm.Select(s => s.LoadMs)):F1}|warm_trav_med={Med(warm.Select(s => s.TraverseMs)):F1}|warm_close_med={Med(warm.Select(s => s.CloseMs)):F1}|" +
            $"warm_total_med={Med(warm.Select(s => s.Total)):F1}|warm_total_min={warm.Min(s => s.Total):F1}|warm_total_max={warm.Max(s => s.Total):F1}|warm_total_avg={warm.Average(s => s.Total):F1}|" +
            $"alloc_kb={Med(warm.Select(s => s.AllocBytes / 1024.0)):F0}|{counts}");
    }

    // ---------------- DocIO ----------------
    static (Counts, Sample) DocIOIteration()
    {
        long a0 = GC.GetAllocatedBytesForCurrentThread();
        var sw = Stopwatch.StartNew();
        using var fs = new FileStream(Path, FileMode.Open, FileAccess.Read, FileShare.Read);
        var doc = new WordDocument(fs, FormatType.Docx);
        double load = sw.Elapsed.TotalMilliseconds; sw.Restart();

        var c = new Counts();
        foreach (WSection section in doc.Sections)
            IterateDocIO(section.Body, c);
        double trav = sw.Elapsed.TotalMilliseconds; sw.Restart();

        doc.Close();
        double close = sw.Elapsed.TotalMilliseconds;
        return (c, new Sample(load, trav, close, GC.GetAllocatedBytesForCurrentThread() - a0));
    }

    static void IterateDocIO(Entity container, Counts c)
    {
        foreach (Entity e in ((ICompositeEntity)container).ChildEntities)
        {
            switch (e.EntityType)
            {
                case EntityType.Paragraph:
                    var p = (WParagraph)e; c.Paragraphs++; c.TextChars += p.Text.Length;
                    foreach (ParagraphItem item in p.ChildEntities)
                    {
                        switch (item.EntityType)
                        {
                            case EntityType.TextRange: c.TextRuns++; break;
                            case EntityType.Picture: c.Pictures++; break;
                            case EntityType.Field:
                                if (((WField)item).FieldType == FieldType.FieldHyperlink) c.Hyperlinks++; break;
                            case EntityType.TextBox: IterateDocIO(((WTextBox)item).TextBoxBody, c); break;
                        }
                    }
                    break;
                case EntityType.Table:
                    var t = (WTable)e; c.Tables++;
                    foreach (WTableRow row in t.Rows)
                    {
                        c.Rows++;
                        foreach (WTableCell cell in row.Cells) { c.Cells++; IterateDocIO(cell, c); }
                    }
                    break;
                case EntityType.BlockContentControl:
                    IterateDocIO(((BlockContentControl)e).TextBody, c); break;
            }
        }
    }

    // ---------------- Open XML SDK ----------------
    static (Counts, Sample) OpenXmlIteration()
    {
        long a0 = GC.GetAllocatedBytesForCurrentThread();
        var sw = Stopwatch.StartNew();
        using var fs = new FileStream(Path, FileMode.Open, FileAccess.Read, FileShare.Read);
        var doc = WordprocessingDocument.Open(fs, false);
        var body = doc.MainDocumentPart!.Document!.Body!;   // forces DOM parse of document.xml
        double load = sw.Elapsed.TotalMilliseconds; sw.Restart();

        var c = new Counts();
        IterateOx(body, c);
        double trav = sw.Elapsed.TotalMilliseconds; sw.Restart();

        doc.Dispose();
        double close = sw.Elapsed.TotalMilliseconds;
        return (c, new Sample(load, trav, close, GC.GetAllocatedBytesForCurrentThread() - a0));
    }

    static void IterateOx(OpenXmlElement parent, Counts c)
    {
        foreach (var e in parent.ChildElements)
        {
            switch (e)
            {
                case OX.Paragraph p:
                    c.Paragraphs++; c.TextChars += p.InnerText.Length;
                    IterateOx(p, c); break;
                case OX.Table t:
                    c.Tables++; IterateOx(t, c); break;
                case OX.TableRow: c.Rows++; IterateOx(e, c); break;
                case OX.TableCell: c.Cells++; IterateOx(e, c); break;
                case OX.Run: c.TextRuns++; IterateOx(e, c); break;
                case OX.Hyperlink: c.Hyperlinks++; IterateOx(e, c); break;
                case OX.Drawing: c.Pictures++; IterateOx(e, c); break;
                case OX.Picture: c.Pictures++; break;
                default:
                    if (e.HasChildren) IterateOx(e, c); break;
            }
        }
    }

    // ---------------- Word COM Interop ----------------
    static void RunCom(int n, StringBuilder report)
    {
        Console.WriteLine("--- Word COM ---");
        var sw = Stopwatch.StartNew();
        var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
        double startup = sw.Elapsed.TotalMilliseconds;
        Console.WriteLine($"  Word startup: {startup:F1} ms (v{app.Version})");
        var samples = new List<Sample>(); Counts? counts = null;
        try
        {
            for (int i = 0; i < n; i++)
            {
                GC.Collect(); GC.WaitForPendingFinalizers();
                long a0 = GC.GetAllocatedBytesForCurrentThread();
                sw.Restart();
                object missing = Type.Missing; object ro = true; object noVis = false; object noConv = false;
                object file = Path;
                var doc = app.Documents.Open(ref file, ref noConv, ref ro, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref missing, ref noVis);
                double load = sw.Elapsed.TotalMilliseconds; sw.Restart();

                var c = new Counts();
                IterateCom(doc.Content, c, nested: false);
                // collect hyperlinks & pictures via the document-level collections
                c.Hyperlinks = doc.Hyperlinks.Count;
                c.Pictures = doc.InlineShapes.Count + doc.Shapes.Count;
                double trav = sw.Elapsed.TotalMilliseconds; sw.Restart();

                object saveNo = Word.WdSaveOptions.wdDoNotSaveChanges;
                doc.Close(ref saveNo, ref missing, ref missing);
                Marshal.ReleaseComObject(doc);
                double close = sw.Elapsed.TotalMilliseconds;
                var s = new Sample(load, trav, close, GC.GetAllocatedBytesForCurrentThread() - a0);
                counts = c; samples.Add(s);
                Console.WriteLine($"  run {i + 1}: load={s.LoadMs:F1} traverse={s.TraverseMs:F1} close={s.CloseMs:F1} total={s.Total:F1} ms");
            }
        }
        finally
        {
            app.Quit(false); Marshal.ReleaseComObject(app);
        }
        Emit("WordCOM", samples, counts!, report);
        report.AppendLine($"WordCOM_startup_ms={startup:F1}");
    }

    static void IterateCom(Word.Range range, Counts c, bool nested)
    {
        // Paragraphs (includes the paragraphs inside table cells)
        foreach (Word.Paragraph p in range.Paragraphs)
        {
            c.Paragraphs++;
            c.TextChars += p.Range.Text?.Length ?? 0;
        }
        // Tables (top-level; nested ones are found through cells)
        foreach (Word.Table t in range.Tables)
            IterateComTable(t, c);
    }

    static void IterateComTable(Word.Table t, Counts c)
    {
        c.Tables++;
        var rowsSeen = new HashSet<int>();
        foreach (Word.Cell cell in t.Range.Cells)
        {
            c.Cells++; rowsSeen.Add(cell.RowIndex);
            foreach (Word.Table nested in cell.Tables)
                IterateComTable(nested, c);
        }
        c.Rows += rowsSeen.Count;
    }
}
