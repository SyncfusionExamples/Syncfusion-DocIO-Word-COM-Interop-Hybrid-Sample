// Benchmark: the same operations on the same synthetic documents with DocIO, Open XML SDK and Word COM Interop.
// Operations (timed separately in every run): Open, Walk (read every paragraph), Change (format N paragraphs),
// Save (to a new DOCX). "Full cycle" is the sum of the four.
// Usage: WordDocIOBenchmark.exe [--sizes 50,2000,20000] [--runs 5] [--changes 100] [--skip-word] [--skip-openxml] [--out results.md]
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OxW = DocumentFormat.OpenXml.Wordprocessing;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOBenchmark
{
    interface IEngine
    {
        string Name { get; }
        void Open(string path);
        int Walk();                       // reads the text and bold flag of every paragraph; returns the paragraph count
        void Change(int count);           // sets Arial + bold on the first <count> paragraphs
        void Save(string path);           // saves as DOCX
        void Close();
    }

    static class Program
    {
        static int Main(string[] args)
        {
            int[] sizes = { 50, 2000, 20000 };
            int runs = 5, changes = 100;
            bool skipWord = false, skipOpenXml = false;
            string outFile = "results.md";
            for (int i = 0; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--sizes": sizes = args[++i].Split(',').Select(int.Parse).ToArray(); break;
                    case "--runs": runs = int.Parse(args[++i]); break;
                    case "--changes": changes = int.Parse(args[++i]); break;
                    case "--skip-word": skipWord = true; break;
                    case "--skip-openxml": skipOpenXml = true; break;
                    case "--out": outFile = args[++i]; break;
                }
            }

            // Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");   // see the README

            string dir = Path.Combine(Path.GetTempPath(), "DocIOBenchmark");
            Directory.CreateDirectory(dir);

            var engines = new List<Func<IEngine>> { () => new DocIOEngine() };
            if (!skipOpenXml) engines.Add(() => new OpenXmlEngine());
            Word.Application wordApp = null;
            if (!skipWord)
            {
                wordApp = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                engines.Add(() => new WordEngine(wordApp));
            }

            var sb = new StringBuilder();
            sb.AppendLine("## Environment");
            sb.AppendLine("- OS: " + Environment.OSVersion + ", CPU cores: " + Environment.ProcessorCount + ", .NET: " + Environment.Version);
            sb.AppendLine("- DocIO: " + typeof(WordDocument).Assembly.GetName().Version);
            sb.AppendLine("- Open XML SDK: " + typeof(WordprocessingDocument).Assembly.GetName().Version);
            if (wordApp != null) sb.AppendLine("- Word: " + wordApp.Version + " (build " + wordApp.Build + ")");
            sb.AppendLine("- Runs per case: 1 warm-up + " + runs + " timed (median and slowest shown); changes per run: " + changes);
            sb.AppendLine();

            try
            {
                foreach (int size in sizes)
                {
                    string source = Path.Combine(dir, "source_" + size + ".docx");
                    SyntheticDocument.Create(source, size);
                    long bytes = new FileInfo(source).Length;
                    Console.WriteLine("== {0} paragraphs ({1:N0} KB) ==", size, bytes / 1024);

                    sb.AppendLine("## " + size + " paragraphs (" + (bytes / 1024) + " KB file)");
                    sb.AppendLine();
                    sb.AppendLine("| Operation | Engine | Median (ms) | Slowest (ms) |");
                    sb.AppendLine("|---|---|---:|---:|");

                    foreach (var create in engines)
                    {
                        string name = create().Name;
                        string saved = Path.Combine(dir, "saved_" + name.Replace(' ', '_') + "_" + size + ".docx");
                        var open = new List<double>(); var walk = new List<double>();
                        var change = new List<double>(); var save = new List<double>(); var full = new List<double>();
                        int paragraphs = 0;

                        for (int run = 0; run <= runs; run++)       // run 0 = warm-up, not recorded
                        {
                            GC.Collect(); GC.WaitForPendingFinalizers();
                            IEngine e = create();
                            double tOpen = Time(() => e.Open(source));
                            double tWalk = Time(() => paragraphs = e.Walk());
                            double tChange = Time(() => e.Change(changes));
                            double tSave = Time(() => e.Save(saved));
                            e.Close();
                            if (run == 0) continue;
                            open.Add(tOpen); walk.Add(tWalk); change.Add(tChange); save.Add(tSave);
                            full.Add(tOpen + tWalk + tChange + tSave);
                            Console.Write(".");
                        }
                        Console.WriteLine(" {0}: {1} paragraphs read, full cycle median {2:F0} ms", name, paragraphs, Median(full));

                        Row(sb, "1. Open", name, open);
                        Row(sb, "2. Walk every paragraph", name, walk);
                        Row(sb, "3. Change " + changes + " paragraphs", name, change);
                        Row(sb, "4. Save as DOCX", name, save);
                        Row(sb, "5. Full cycle (1+2+3+4)", name, full);
                    }
                    sb.AppendLine();
                }
            }
            finally
            {
                if (wordApp != null)
                {
                    try { wordApp.Quit(SaveChanges: false); } catch { }
                }
            }

            File.WriteAllText(outFile, sb.ToString());
            Console.WriteLine();
            Console.WriteLine(sb.ToString());
            Console.WriteLine("Saved to " + Path.GetFullPath(outFile));
            return 0;
        }

        static double Time(Action a)
        {
            var sw = Stopwatch.StartNew();
            a();
            sw.Stop();
            return sw.Elapsed.TotalMilliseconds;
        }

        static double Median(List<double> v)
        {
            var s = v.OrderBy(x => x).ToList();
            int n = s.Count;
            return n % 2 == 1 ? s[n / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
        }

        static void Row(StringBuilder sb, string op, string engine, List<double> v)
        {
            sb.AppendLine(string.Format("| {0} | {1} | {2:F1} | {3:F1} |", op, engine, Median(v), v.Max()));
        }
    }

    // ---- DocIO ----------------------------------------------------------------------------------------------
    sealed class DocIOEngine : IEngine
    {
        WordDocument _doc;
        readonly List<WParagraph> _paras = new List<WParagraph>();

        public string Name { get { return "DocIO"; } }

        public void Open(string path) { _doc = new WordDocument(path, FormatType.Docx); }

        public int Walk()
        {
            _paras.Clear();
            foreach (WSection section in _doc.Sections) Visit(section.Body);
            return _paras.Count;
        }

        void Visit(WTextBody body)
        {
            foreach (Entity e in body.ChildEntities)
            {
                WParagraph p = e as WParagraph;
                if (p != null)
                {
                    string text = p.Text;
                    bool bold = p.BreakCharacterFormat.Bold;
                    GC.KeepAlive(text); GC.KeepAlive(bold);
                    _paras.Add(p);
                    continue;
                }
                WTable table = e as WTable;
                if (table == null) continue;
                foreach (WTableRow row in table.Rows)
                    foreach (WTableCell cell in row.Cells) Visit(cell);
            }
        }

        public void Change(int count)
        {
            foreach (WParagraph p in _paras.Take(count))
                foreach (Entity child in p.ChildEntities)
                {
                    WTextRange run = child as WTextRange;
                    if (run == null) continue;
                    run.CharacterFormat.FontName = "Arial";
                    run.CharacterFormat.Bold = true;
                }
        }

        public void Save(string path) { _doc.Save(path, FormatType.Docx); }

        public void Close() { if (_doc != null) _doc.Dispose(); _doc = null; }
    }

    // ---- Open XML SDK ---------------------------------------------------------------------------------------
    sealed class OpenXmlEngine : IEngine
    {
        WordprocessingDocument _doc;
        List<OxW.Paragraph> _paras;

        public string Name { get { return "Open XML SDK"; } }

        public void Open(string path) { _doc = WordprocessingDocument.Open(path, true); }

        public int Walk()
        {
            _paras = _doc.MainDocumentPart.Document.Body.Descendants<OxW.Paragraph>().ToList();
            foreach (OxW.Paragraph p in _paras)
            {
                string text = p.InnerText;
                OxW.Run first = p.Elements<OxW.Run>().FirstOrDefault();
                bool bold = first != null && first.RunProperties != null && first.RunProperties.Bold != null;
                GC.KeepAlive(text); GC.KeepAlive(bold);
            }
            return _paras.Count;
        }

        public void Change(int count)
        {
            foreach (OxW.Paragraph p in _paras.Take(count))
                foreach (OxW.Run run in p.Elements<OxW.Run>())
                {
                    OxW.RunProperties rp = run.RunProperties;
                    if (rp == null) { rp = new OxW.RunProperties(); run.PrependChild(rp); }
                    rp.RunFonts = new OxW.RunFonts { Ascii = "Arial", HighAnsi = "Arial" };
                    rp.Bold = new OxW.Bold();
                }
        }

        public void Save(string path)
        {
            // Clone writes the package, including the edits, to the new file.
            _doc.MainDocumentPart.Document.Save();
            using (WordprocessingDocument copy = (WordprocessingDocument)_doc.Clone(path, true)) { }
        }

        public void Close() { if (_doc != null) _doc.Dispose(); _doc = null; }
    }

    // ---- Word COM Interop -----------------------------------------------------------------------------------
    sealed class WordEngine : IEngine
    {
        readonly Word.Application _app;
        Word.Document _doc;

        public WordEngine(Word.Application app) { _app = app; }

        public string Name { get { return "Word COM"; } }

        public void Open(string path)
        {
            _doc = _app.Documents.Open(path, ReadOnly: false, AddToRecentFiles: false, Visible: false);
        }

        public int Walk()
        {
            int n = 0;
            foreach (Word.Paragraph p in _doc.Paragraphs)
            {
                Word.Range r = p.Range;
                string text = r.Text;
                int bold = r.Font.Bold;
                GC.KeepAlive(text); GC.KeepAlive(bold);
                n++;
            }
            return n;
        }

        public void Change(int count)
        {
            // Same work as the others: the first <count> paragraphs. Word also counts table cell paragraphs and end-of-row marks.
            int total = _doc.Paragraphs.Count;
            for (int i = 1; i <= Math.Min(count, total); i++)
            {
                Word.Range r = _doc.Paragraphs[i].Range;
                r.Font.Name = "Arial";
                r.Font.Bold = 1;
            }
        }

        public void Save(string path)
        {
            _doc.SaveAs2(path, FileFormat: Word.WdSaveFormat.wdFormatXMLDocument);
        }

        public void Close()
        {
            if (_doc == null) return;
            _doc.Close(SaveChanges: false);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(_doc);
            _doc = null;
        }
    }

    // ---- Synthetic test document (made-up text only) ---------------------------------------------------------
    static class SyntheticDocument
    {
        // <paragraphs> body paragraphs; every 50th is a Heading 1 and a small 3x3 table follows every 100th.
        public static void Create(string path, int paragraphs)
        {
            using (var doc = new WordDocument())
            {
                IWSection section = doc.AddSection();
                for (int i = 1; i <= paragraphs; i++)
                {
                    IWParagraph p = section.AddParagraph();
                    if (i % 50 == 1)
                    {
                        p.ApplyStyle(BuiltinStyle.Heading1);
                        p.AppendText("Section " + (i / 50 + 1));
                    }
                    else
                    {
                        p.AppendText("Paragraph " + i + ": this is made-up sample text used only for timing. "
                            + "It has about two lines of text so that opening, reading and saving have real work to do.");
                    }

                    if (i % 100 == 0)
                    {
                        IWTable table = section.AddTable();
                        table.ResetCells(3, 3);
                        for (int r = 0; r < 3; r++)
                            for (int c = 0; c < 3; c++)
                                table.Rows[r].Cells[c].AddParagraph().AppendText("R" + r + "C" + c);
                    }
                }
                doc.Save(path, FormatType.Docx);
            }
        }
    }
}
