// Program.cs  --  console walk-through of the hybrid workflow.
//
//   WordDocIOConsole.exe                  use the document that is currently active in Word
//   WordDocIOConsole.exe --create-sample  create a synthetic test document in Word first, then run
//   --dry-run                             stop after validation (nothing is modified)
//   --undo-test / --no-undo-test          run / skip the Undo/Redo round trip (default: on only with --create-sample)
//   --full-mapping-check                  compare DocIO and Word text for every paragraph (slow on big documents)
//   --save-snapshot <file.docx>           also write the snapshot to disk for inspection
//                                         (the file contains the document's content: delete it afterwards)
//
// Threading: Word COM stays on this (STA) thread. The DocIO analysis runs on a worker thread and only
// exchanges plain data (byte[] in, DocModel out).

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    public static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            bool create = args.Contains("--create-sample");
            bool dryRun = args.Contains("--dry-run");
            // The Undo/Redo round trip runs Undo and Redo on the live document, so it is on by default only for the
            // synthetic --create-sample document. For a real document pass --undo-test explicitly.
            bool undoTest = args.Contains("--undo-test") || (create && !args.Contains("--no-undo-test"));
            bool fullCheck = args.Contains("--full-mapping-check");
            string savePath = ArgValue(args, "--save-snapshot");

            try
            {
                return Run(create, dryRun, undoTest, fullCheck, savePath);
            }
            catch (COMException ex)
            {
                Console.WriteLine();
                Console.WriteLine("Word COM error: " + ex.Message);
                Console.WriteLine("Is Word running with a document open, and is no dialog (e.g. a modal prompt) blocking it?");
                return 2;
            }
            catch (Exception ex)
            {
                Console.WriteLine();
                Console.WriteLine("Error: " + ex);
                return 1;
            }
        }

        static int Run(bool create, bool dryRun, bool undoTest, bool fullCheck, string savePath)
        {
            // ---- Step 1: capture a read-only snapshot of the active Word document --------------------------------
            Header("Step 1  Capture a read-only snapshot");
            Word.Application app = GetWord(create);
            Word.Document doc = create ? SampleDoc.Create(app) : GetActiveDocument(app);
            Console.WriteLine("Document: " + doc.Name + (doc.Saved ? " (saved)" : " (has unsaved changes)"));

            var sw = Stopwatch.StartNew();
            Snapshot snap = WordSnapshot.Capture(doc, true);
            Console.WriteLine("Snapshot: {0:N0} bytes in memory, {1} ms. Word state: {2}", snap.Docx.Length, sw.ElapsedMilliseconds, snap.Fp);
            Console.WriteLine("Word enumerated {0} main-story paragraph(s) (row-end markers excluded).", snap.Index.Count);
            if (savePath != null) { File.WriteAllBytes(savePath, snap.Docx); Console.WriteLine("Snapshot also written to " + savePath); }

            // ---- Steps 2-4: DocIO analysis on a worker thread ----------------------------------------------------
            Header("Steps 2-4  Load with DocIO, extract recursively, build the model (worker thread)");
            sw.Restart();
            int docIoCount = 0;
            DocModel model = null;
            int workerThread = 0;
            Task.Run(() =>
            {
                workerThread = Thread.CurrentThread.ManagedThreadId;
                model = Analyzer.Build(snap.Docx, out docIoCount);
            }).GetAwaiter().GetResult();
            Console.WriteLine("Analysis took {0} ms on worker thread {1} (Word thread is {2}).", sw.ElapsedMilliseconds, workerThread, Thread.CurrentThread.ManagedThreadId);
            Console.WriteLine("Model: " + model.Stats());
            int walked = model.BodyParagraphs().Count() + model.HeaderFooterParagraphs().Count();
            Console.WriteLine("Completeness: tree has {0} paragraph(s); DocIO's own search found {1}. {2}",
                walked, docIoCount, walked == docIoCount ? "Match." : "Differ - check headers/footers, text boxes, content controls (see VERIFY notes).");
            Console.WriteLine();
            ModelPrinter.Print(model, 60);

            // ---- Step 5: map DocIO elements back to Word Range objects -------------------------------------------
            Header("Step 5  Map DocIO elements to Word Ranges");
            int bodyCount = model.BodyParagraphs().Count();
            if (bodyCount != snap.Index.Count)
            {
                Console.WriteLine("STOP: DocIO has {0} body paragraphs but Word enumerated {1} (Word reports {2} in Paragraphs.Count; the difference is the end-of-row markers that were removed).", bodyCount, snap.Index.Count, snap.Fp.ParaCount);
                Console.WriteLine("The ordinal mapping is not trustworthy for this document. Nothing was modified.");
                Console.WriteLine("(A difference of 1 at the tail, or row-end markers, are the usual causes: see VERIFY notes.)");
                return 3;
            }
            // Positions of headers, footers, footnotes, endnotes and text boxes are read only for stories that already hold text
            // (this never creates a header).
            var textStories = model.HeaderFooterParagraphs()
                .Where(p => !string.IsNullOrWhiteSpace(p.Text)).Select(p => p.StoryKey).Distinct().ToList();
            RangeMapper.BuildStoryIndexes(doc, snap, model, textStories);      // only stories that already hold text

            if (fullCheck || bodyCount <= 300)
            {
                List<string> bad = RangeMapper.FullMappingCheck(doc, snap, model);
                Console.WriteLine("Full mapping check ({0} paragraphs): {1} mismatch(es).", bodyCount, bad.Count);
                foreach (string s in bad.Take(8)) Console.WriteLine("  " + s);
                if (bad.Count > 0) { Console.WriteLine("Mapping differs from Word; nothing was modified."); return 3; }
            }

            // Headers, footers, footnotes, endnotes and text boxes: each one is mapped on its own. A story is used only if Word has it and both sides
            // count the same paragraphs; otherwise its paragraphs are left alone and the reason is shown.
            foreach (string key in textStories)
            {
                if (RangeMapper.IsStoryMapped(snap, model, key)) Console.WriteLine("Story {0}: mapped.", key);
                else Console.WriteLine("Story {0}: NOT mapped (not in Word, linked, or the counts differ). Left unchanged.", key);
            }

            List<Planned> plan = Rules.Plan(model);
            plan.RemoveAll(p => p.Target.StoryKey != null && !RangeMapper.IsStoryMapped(snap, model, p.Target.StoryKey));
            Console.WriteLine("Rules selected {0} target(s):", plan.Count);
            foreach (Planned p in plan)
            {
                Span sp;
                RangeMapper.TryGetSpan(snap, p.Target, out sp);
                Console.WriteLine("  {0,-18} {1,-22} -> Word Range [{2},{3})  \"{4}\"   ({5})",
                    p.Target.Id, p.Target.Path, sp.Start, sp.End, ModelPrinter.Preview(p.Target.Text, 34), p.Reason);
            }
            if (plan.Count == 0) { Console.WriteLine("Nothing to do: the document already satisfies the demo rules."); return 0; }

            // ---- Step 6: validate target ranges before modification ----------------------------------------------
            Header("Step 6  Validate target ranges before modification");
            var work = new List<WorkItem>();
            Fingerprint current = Fingerprint.Take(doc);      // once, not per target
            foreach (Planned p in plan)
            {
                Check c = Validator.Validate(doc, snap, p, current);
                Console.WriteLine("  {0,-18} {1}", p.Target.Id, c);
                if (c == Check.Ok) work.Add(new WorkItem { Plan = p, Range = RangeMapper.GetRange(doc, snap, p.Target) });
            }
            Console.WriteLine("Validation: {0} of {1} target(s) can be changed; {2} skipped.", work.Count, plan.Count, plan.Count - work.Count);
            if (dryRun) { Console.WriteLine("--dry-run: stopping here. Nothing was modified."); return 0; }
            if (work.Count == 0) { Console.WriteLine("No valid targets (see the check result on each line above). Nothing was modified."); return 0; }

            // ---- Step 7: apply formatting through COM, inside one Undo record -----------------------------------
            Header("Step 7  Apply formatting through Word COM (one Undo record)");
            var baseline = new Baseline { DocText = doc.Content.Text, Fp = Fingerprint.Take(doc), Model = model };
            sw.Restart();
            bool ownsRecord = Applier.Apply(app, work);
            if (!ownsRecord) Console.WriteLine("Note: another Undo record was already open; edits joined it. Automatic rollback and the Undo test are disabled.");
            Console.WriteLine("Applied {0} change(s) in {1} ms:", work.Count, sw.ElapsedMilliseconds);
            foreach (WorkItem w in work) Console.WriteLine("  {0,-18} {1}", w.Plan.Target.Id, w.Plan.Change);

            // ---- Step 8: verify content, formatting and Undo ----------------------------------------------------
            Header("Step 8  Verify content, formatting and Undo");
            var problems = new List<string>();

            List<string> immediate = Verifier.CheckWrite(doc, work, baseline);
            Console.WriteLine("8a  Immediate COM checks (text identical, nothing shifted, requested formatting present): " + Result(immediate));
            problems.AddRange(immediate);

            int dummy;
            DocModel afterModel = Analyzer.Build(WordSnapshot.Capture(doc, false).Docx, out dummy);
            List<string> diff = Verifier.CompareModels(model, afterModel, work.Select(w => w.Plan).ToList(), "after apply");
            Console.WriteLine("8b  Second snapshot vs first (targets changed as requested, all other paragraphs identical): " + Result(diff));
            problems.AddRange(diff);

            if (problems.Count > 0)
            {
                foreach (string s in problems.Take(10)) Console.WriteLine("    " + s);
                if (ownsRecord)
                {
                    Console.WriteLine("Verification failed: rolling back with Undo.");
                    object one = 1;
                    Console.WriteLine(doc.Undo(ref one) ? "Rolled back." : "Rollback not possible - check the document manually.");
                }
                else
                {
                    Console.WriteLine("Verification failed. Not rolling back automatically (the Undo record is shared). Check the document manually.");
                }
                return 4;
            }

            if (undoTest && ownsRecord)
            {
                List<string> undo = Verifier.UndoRoundTrip(doc, model, afterModel);
                Console.WriteLine("8c  Undo restores the original, Redo restores the change: " + Result(undo));
                foreach (string s in undo.Take(10)) Console.WriteLine("    " + s);
                if (undo.Count > 0) return 5;
            }
            else
            {
                Console.WriteLine("8c  Undo round trip skipped (not requested, or not possible). The user can press Ctrl+Z once to revert everything.");
            }

            Console.WriteLine();
            Console.WriteLine("Done. The changes are applied in Word; press Ctrl+Z once in Word to see them revert together.");
            return 0;
        }

        // ------------------------------------------------------------------------------------------------ helpers

        static Word.Application GetWord(bool startIfMissing)
        {
            try { return (Word.Application)Marshal.GetActiveObject("Word.Application"); }
            catch (COMException)
            {
                if (!startIfMissing) throw new InvalidOperationException("Word is not running. Start Word, open a document, and run again (or use --create-sample).");
                var app = new Word.Application();
                app.Visible = true;
                return app;
            }
        }

        static Word.Document GetActiveDocument(Word.Application app)
        {
            if (app.Documents.Count == 0) throw new InvalidOperationException("Word has no open document. Open one, or use --create-sample.");
            return app.ActiveDocument;
        }

        static string ArgValue(string[] args, string name)
        {
            int i = Array.IndexOf(args, name);
            return i >= 0 && i + 1 < args.Length ? args[i + 1] : null;
        }

        static string Result(List<string> problems) { return problems.Count == 0 ? "PASS" : "FAIL (" + problems.Count + ")"; }

        static void Header(string text)
        {
            Console.WriteLine();
            Console.WriteLine("== " + text + " " + new string('=', Math.Max(2, 78 - text.Length)));
        }
    }
}
