// Workflow.cs  --  the same steps as the console's Program.Run, reporting to a callback instead of the console.
// Call it on Word's UI thread. Only the first DocIO analysis runs on a worker thread.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using WordDocIOConsole;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOAddIn
{
    public static class Workflow
    {
        public static async Task RunAsync(Word.Application app, Word.Document doc, bool apply, Action<string> log)
        {
            // Step 1: read-only snapshot (Word thread).
            Snapshot snap = WordSnapshot.Capture(doc, true);

            // Steps 2-4: DocIO analysis (worker thread). The user can keep editing; step 6 detects it.
            log("Analyzing...");
            int docIoCount = 0;
            DocModel model = await Task.Run(() => Analyzer.Build(snap.Docx, out docIoCount));
            log(model.Stats());

            // No "await" below this line: validate, apply and verify run without the user editing in between,
            // so a verification failure can only be caused by our own change.

            // Step 5: map DocIO paragraphs to Word ranges.
            int bodyCount = model.BodyParagraphs().Count();
            if (bodyCount != snap.Index.Count)
            {
                log(string.Format("STOP: DocIO has {0} body paragraphs but Word has {1}. Nothing was modified.", bodyCount, snap.Index.Count));
                return;
            }
            var textStories = model.HeaderFooterParagraphs()
                .Where(p => !string.IsNullOrWhiteSpace(p.Text)).Select(p => p.StoryKey).Distinct().ToList();
            RangeMapper.BuildStoryIndexes(doc, snap, model, textStories);

            if (bodyCount <= 300)
            {
                List<string> bad = RangeMapper.FullMappingCheck(doc, snap, model);
                if (bad.Count > 0)
                {
                    log("STOP: the mapping differs from Word. Nothing was modified.");
                    foreach (string s in bad.Take(8)) log("  " + s);
                    return;
                }
            }
            foreach (string key in textStories.Where(k => !RangeMapper.IsStoryMapped(snap, model, k)))
                log(key + ": not mapped, left unchanged.");

            List<Planned> plan = Rules.Plan(model);
            plan.RemoveAll(p => p.Target.StoryKey != null && !RangeMapper.IsStoryMapped(snap, model, p.Target.StoryKey));
            if (plan.Count == 0) { log("Nothing to do: the document already satisfies the rules."); return; }

            // Step 6: validate.
            var work = new List<WorkItem>();
            Fingerprint current = Fingerprint.Take(doc);
            log("");
            log(plan.Count + " target(s):");
            foreach (Planned p in plan)
            {
                Check check = Validator.Validate(doc, snap, p, current);
                log(string.Format("  [{0}] \"{1}\" -> {2}{3}", p.Reason, ModelPrinter.Preview(p.Target.Text, 34), p.Change,
                    check == Check.Ok ? "" : "  SKIPPED: " + check));
                if (check == Check.Ok) work.Add(new WorkItem { Plan = p, Range = RangeMapper.GetRange(doc, snap, p.Target) });
            }
            log("");
            if (!apply) { log("Validation only. Nothing was modified."); return; }
            if (work.Count == 0) { log("No valid targets. Nothing was modified."); return; }

            // Step 7: apply inside one Undo record.
            var baseline = new Baseline { DocText = doc.Content.Text, Fp = Fingerprint.Take(doc), Model = model };
            bool ownsRecord = Applier.Apply(app, work);
            log("Applied " + work.Count + " change(s).");

            // Step 8: verify; roll back on failure.
            List<string> problems = Verifier.CheckWrite(doc, work, baseline);
            int unused;
            DocModel after = Analyzer.Build(WordSnapshot.Capture(doc, false).Docx, out unused);
            problems.AddRange(Verifier.CompareModels(model, after, work.Select(w => w.Plan).ToList(), "after apply"));

            if (problems.Count == 0)
            {
                log("Verification passed. Press Ctrl+Z once to revert everything.");
                return;
            }
            log("Verification FAILED:");
            foreach (string s in problems.Take(10)) log("  " + s);
            object one = 1;
            if (ownsRecord && doc.Undo(ref one)) log("Rolled back with Undo.");
            else log("Not rolled back automatically. Check the document.");
        }
    }
}
