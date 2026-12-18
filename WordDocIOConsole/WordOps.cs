// WordOps.cs  --  Steps 5-8: map DocIO elements to Word Ranges, validate, apply, verify.
// Everything in this file touches Word COM and must run on the Word (STA) thread.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    // ------------------------------------------------------------------ Step 5: map

    public static class RangeMapper
    {
        /// <summary>Main-story paragraph positions, in the same order as the DocIO body ordinals.</summary>
        public static List<Span> BuildIndex(Word.Document doc)
        {
            return BuildIndexFor(doc.Content);
        }

        /// <summary>
        /// Paragraph positions of one story. Reads only Start/End.
        /// Word's Paragraphs collection contains one extra "paragraph" per table row: the end-of-row marker.
        /// DocIO has no such paragraph, so those markers are removed here. They are found from the rows'
        /// own ranges (a row range ends exactly where its end-of-row marker ends), not from Range.Information.
        /// </summary>
        static List<Span> BuildIndexFor(Word.Range story)
        {
            var rowEnds = new HashSet<int>();       // End position of each row range = end of its end-of-row marker
            var markerStarts = new HashSet<int>();  // fallback for tables whose Rows cannot be read (vertical merges)
            CollectRowMarkers(story.Tables, rowEnds, markerStarts);

            var list = new List<Span>();
            foreach (Word.Paragraph p in story.Paragraphs)
            {
                Word.Range r = p.Range;
                int s = r.Start, e = r.End;
                if (rowEnds.Contains(e) || markerStarts.Contains(s)) continue;     // end-of-row marker
                list.Add(new Span { Start = s, End = e });
            }
            return list;
        }

        static void CollectRowMarkers(Word.Tables tables, HashSet<int> rowEnds, HashSet<int> markerStarts)
        {
            foreach (Word.Table t in tables)
            {
                try
                {
                    foreach (Word.Row row in t.Rows) rowEnds.Add(row.Range.End);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    // "Cannot access individual rows because the table has vertically merged cells."
                    // Fall back to cells: the marker starts where the last cell of a row ends.
                    Word.Cell prev = null;
                    foreach (Word.Cell c in t.Range.Cells)
                    {
                        if (c.NestingLevel != t.NestingLevel) continue;    // skip cells of nested tables
                        if (prev != null && c.RowIndex != prev.RowIndex) markerStarts.Add(prev.Range.End);
                        prev = c;
                    }
                    if (prev != null) markerStarts.Add(prev.Range.End);
                }
                if (t.Tables.Count > 0) CollectRowMarkers(t.Tables, rowEnds, markerStarts);   // nested tables
            }
        }

        /// <summary>
        /// Paragraph positions for the given header/footer stories only. Call it with the stories the DocIO model
        /// found text in: those parts already exist in the document, so reading them changes nothing.
        /// </summary>
        public static void BuildStoryIndexes(Word.Document doc, Snapshot snap, DocModel model, IEnumerable<string> storyKeys)
        {
            foreach (string key in storyKeys)
            {
                if (!CountsMatch(doc, snap, model, key)) continue;      // different number of notes/text boxes: do not guess
                Word.Range story = StoryRange(doc, snap, key);
                if (story != null) snap.StoryIndex[key] = BuildIndexFor(story);
            }
        }

        // Footnotes, endnotes and text boxes are matched by their number in document order, so Word must have
        // exactly as many as DocIO found. Otherwise the numbers would not line up and the story is left alone.
        static bool CountsMatch(Word.Document doc, Snapshot snap, DocModel model, string key)
        {
            if (key.StartsWith("Footnote/")) return doc.Footnotes.Count == model.FootnoteCount;
            if (key.StartsWith("Endnote/")) return doc.Endnotes.Count == model.EndnoteCount;
            if (key.StartsWith("TextBox/")) return GetTextFrames(doc, snap).Count == model.TextBoxCount;
            return true;
        }

        static int StoryNumber(string storyKey)
        {
            return int.Parse(storyKey.Substring(storyKey.IndexOf('/') + 1));
        }

        /// <summary>
        /// Word text boxes and shapes that contain text, in document order (sorted by where they are anchored).
        /// Only shapes anchored in the main text are used. Shapes inside a group are not included (DocIO does not
        /// expose them either), and a shape without a text frame (picture, line) is skipped.
        /// </summary>
        static List<Word.Range> GetTextFrames(Word.Document doc, Snapshot snap)
        {
            if (snap.TextFrames != null) return snap.TextFrames;

            var found = new List<KeyValuePair<int, Word.Range>>();
            foreach (Word.Shape shape in doc.Shapes)
            {
                try
                {
                    Word.Range anchor = shape.Anchor;
                    if (anchor.StoryType != Word.WdStoryType.wdMainTextStory) continue;
                    if (shape.TextFrame.HasText == 0) continue;
                    found.Add(new KeyValuePair<int, Word.Range>(anchor.Start, shape.TextFrame.TextRange));
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    // group shapes, pictures and lines have no text frame
                }
            }
            snap.TextFrames = found.OrderBy(f => f.Key).Select(f => f.Value).ToList();    // OrderBy keeps equal anchors in Word's order
            return snap.TextFrames;
        }

        /// <summary>
        /// The Word range of a story other than the main text, or null if it does not exist.
        /// Keys: "S0/OddHeader" (header/footer; null if linked to the previous section), "Footnote/2", "Endnote/0", "TextBox/1".
        /// </summary>
        public static Word.Range StoryRange(Word.Document doc, Snapshot snap, string storyKey)
        {
            if (storyKey.StartsWith("Footnote/"))
            {
                int n = StoryNumber(storyKey);
                return n >= 0 && n < doc.Footnotes.Count ? doc.Footnotes[n + 1].Range : null;      // Word is 1-based
            }
            if (storyKey.StartsWith("Endnote/"))
            {
                int n = StoryNumber(storyKey);
                return n >= 0 && n < doc.Endnotes.Count ? doc.Endnotes[n + 1].Range : null;
            }
            if (storyKey.StartsWith("TextBox/"))
            {
                List<Word.Range> frames = GetTextFrames(doc, snap);
                int n = StoryNumber(storyKey);
                return n >= 0 && n < frames.Count ? frames[n] : null;
            }

            string[] a = storyKey.Split('/');
            int section = int.Parse(a[0].Substring(1)) + 1;                  // Word sections are 1-based
            string name = a[1];
            Word.WdHeaderFooterIndex kind = name.StartsWith("Odd") ? Word.WdHeaderFooterIndex.wdHeaderFooterPrimary
                                          : name.StartsWith("Even") ? Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages
                                          : Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage;
            Word.Section sec = doc.Sections[section];
            Word.HeaderFooter hf = name.EndsWith("Header") ? sec.Headers[kind] : sec.Footers[kind];
            if (!hf.Exists) return null;
            if (section > 1 && hf.LinkToPrevious) return null;              // owned by an earlier section
            return hf.Range;
        }

        /// <summary>True if Word has this story (header/footer, footnote, endnote, text box) and it holds the same number of paragraphs as DocIO found.</summary>
        public static bool IsStoryMapped(Snapshot snap, DocModel model, string storyKey)
        {
            List<Span> list;
            if (!snap.StoryIndex.TryGetValue(storyKey, out list)) return false;
            return list.Count == model.HeaderFooterParagraphs().Count(p => p.StoryKey == storyKey);
        }

        public static bool TryGetSpan(Snapshot snap, ParaModel p, out Span span)
        {
            span = null;
            List<Span> list = snap.Index;
            int pos = p.Ordinal;
            if (p.StoryKey != null)
            {
                if (!snap.StoryIndex.TryGetValue(p.StoryKey, out list)) return false;
                pos = p.StoryOrdinal;
            }
            if (pos < 0 || pos >= list.Count) return false;
            span = list[pos];
            return true;
        }

        /// <summary>The Word range of a model paragraph (body or header/footer), or null if it cannot be located.</summary>
        public static Word.Range GetRange(Word.Document doc, Snapshot snap, ParaModel p)
        {
            Span sp;
            if (!TryGetSpan(snap, p, out sp)) return null;
            if (p.StoryKey == null) return doc.Range(sp.Start, sp.End);

            Word.Range story = StoryRange(doc, snap, p.StoryKey);
            if (story == null) return null;
            Word.Range r = story.Duplicate;       // positions inside a header/footer are relative to that story
            r.SetRange(sp.Start, sp.End);
            return r;
        }

        public static Word.Range GetRange(Word.Document doc, Snapshot snap, int bodyOrdinal)
        {
            Span sp = snap.Index[bodyOrdinal];
            return doc.Range(sp.Start, sp.End);
        }

        /// <summary>
        /// Diagnostic: compares DocIO text with Word text for every mapped paragraph and returns the mismatches.
        /// Costs a few COM calls per paragraph, so it is meant for spikes and tests, not for production use.
        /// </summary>
        public static List<string> FullMappingCheck(Word.Document doc, Snapshot snap, DocModel model)
        {
            var bad = new List<string>();
            foreach (ParaModel p in model.AllParagraphs())
            {
                if (p.StoryKey != null && !IsStoryMapped(snap, model, p.StoryKey)) continue;   // reported separately
                Word.Range r = GetRange(doc, snap, p);
                if (r == null) { bad.Add(p.Id + " has no Word paragraph"); continue; }
                string w = Validator.Norm(Validator.WordText(r));
                string d = Validator.Norm(p.Text);
                if (w != d)
                    bad.Add(string.Format("{0} {1}: DocIO \"{2}\" vs Word \"{3}\"", p.Id, p.Path,
                        ModelPrinter.Preview(d, 30), ModelPrinter.Preview(w, 30)));
            }
            return bad;
        }
    }

    // ------------------------------------------------------------------ Step 6: validate

    public enum Check { Ok, DocChanged, Protected, OutOfRange, Locked, TextMismatch, NeighbourMismatch }

    public static class Validator
    {
        static readonly Regex Ws = new Regex(@"\s+", RegexOptions.Compiled);
        static readonly Regex Ctl = new Regex(@"[\x00-\x08\x0E-\x1F]", RegexOptions.Compiled);

        // Word's Range.Text and DocIO's Paragraph.Text differ on cell/paragraph marks, line breaks, field markers.
        // Fields and special characters are compared after this normalisation; loosen it only where tests show a real difference.
        public static string Norm(string s)
        {
            if (s == null) return "";
            s = s.Replace("\a", " ");
            s = Ctl.Replace(s, "");
            return Ws.Replace(s, " ").Trim();
        }

        /// <summary>
        /// The paragraph text as the model sees it: hidden text included, field codes excluded, tracked-deleted
        /// text removed. Reading text never modifies the document.
        /// </summary>
        public static string WordText(Word.Range r)
        {
            r.TextRetrievalMode.IncludeHiddenText = true;       // hidden text is real text: DocIO includes it too
            r.TextRetrievalMode.IncludeFieldCodes = false;
            string text = r.Text ?? "";
            if (r.Revisions.Count > 0)
            {
                foreach (Word.Revision rev in r.Revisions)
                {
                    if (rev.Type != Word.WdRevisionType.wdRevisionDelete) continue;
                    string deleted = rev.Range.Text;
                    if (string.IsNullOrEmpty(deleted)) continue;
                    int at = text.IndexOf(deleted, StringComparison.Ordinal);
                    if (at >= 0) text = text.Remove(at, deleted.Length);
                }
            }
            return text;
        }

        /// <summary>Convenience overload; for several targets take the fingerprint once and use the overload below.</summary>
        public static Check Validate(Word.Document doc, Snapshot snap, Planned item)
        {
            return Validate(doc, snap, item, Fingerprint.Take(doc));
        }

        public static Check Validate(Word.Document doc, Snapshot snap, Planned item, Fingerprint current)
        {
            if (!current.SameAs(snap.Fp)) return Check.DocChanged;
            if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection) return Check.Protected;

            ParaModel target = item.Target;
            Word.Range r = RangeMapper.GetRange(doc, snap, target);
            if (r == null) return Check.OutOfRange;
            if (target.StoryKey == null)
            {
                if (r.StoryType != Word.WdStoryType.wdMainTextStory) return Check.OutOfRange;
                if (r.End > doc.Content.End) return Check.OutOfRange;
            }

            foreach (Word.ContentControl cc in r.ContentControls)
                if (cc.LockContents) return Check.Locked;

            if (Norm(WordText(r)) != Norm(target.Text)) return Check.TextMismatch;

            // Neighbour check: separates identical paragraphs that sit next to different content.
            ParaModel prev = item.Previous;
            if (prev != null)
            {
                Word.Range pr = RangeMapper.GetRange(doc, snap, prev);
                if (pr == null || Norm(WordText(pr)) != Norm(prev.Text)) return Check.NeighbourMismatch;
            }
            return Check.Ok;
        }
    }

    // ------------------------------------------------------------------ Step 7: apply

    public sealed class WorkItem
    {
        public Planned Plan;
        public Word.Range Range;
    }

    public sealed class Baseline
    {
        public string DocText;
        public Fingerprint Fp;
        public DocModel Model;
    }

    public static class Applier
    {
        /// <summary>Applies all changes inside ONE Undo record. Formatting does not shift positions, so ranges stay valid.
        /// (If you later add insert/delete operations, apply them from the end of the document backwards.)</summary>
        public static bool Apply(Word.Application app, IList<WorkItem> work)
        {
            bool started = false;
            bool oldUpdating = app.ScreenUpdating;
            app.ScreenUpdating = false;
            try
            {
                if (!app.UndoRecord.IsRecordingCustomRecord)
                {
                    app.UndoRecord.StartCustomRecord("Standardize formatting (DocIO demo)");
                    started = true;
                }
                foreach (WorkItem w in work) Write(w.Range, w.Plan.Change);
            }
            finally
            {
                if (started) app.UndoRecord.EndCustomRecord();
                app.ScreenUpdating = oldUpdating;
                app.ScreenRefresh();     // Word does not always repaint after ScreenUpdating was off, so the edits looked missing
            }
            return started;    // false: another add-in already had an open Undo record, so our edits are part of it
        }

        static void Write(Word.Range r, FormatChange c)
        {
            if (c.FontName != null) r.Font.Name = c.FontName;
            if (c.FontSize.HasValue) r.Font.Size = c.FontSize.Value;
            if (c.Bold.HasValue) r.Font.Bold = c.Bold.Value ? 1 : 0;
            if (c.SpaceAfter.HasValue) r.ParagraphFormat.SpaceAfter = c.SpaceAfter.Value;
            if (c.Align.HasValue) r.ParagraphFormat.Alignment = c.Align.Value;
            // Track Changes is the user's setting: if it is on, these edits become tracked formatting revisions.
        }
    }

    // ------------------------------------------------------------------ Step 8: verify

    public static class Verifier
    {
        static bool Near(float a, float b) { return Math.Abs(a - b) < 0.05f; }

        static bool KeepForDiff(ParaModel p) { return p.StoryKey == null || !string.IsNullOrWhiteSpace(p.Text); }

        /// <summary>Immediate checks through COM: content identical, nothing shifted, requested formatting present.</summary>
        public static List<string> CheckWrite(Word.Document doc, IList<WorkItem> work, Baseline before)
        {
            var problems = new List<string>();
            if (doc.Content.Text != before.DocText) problems.Add("Document text changed during formatting.");

            Fingerprint after = Fingerprint.Take(doc);
            if (after.ContentEnd != before.Fp.ContentEnd || after.ParaCount != before.Fp.ParaCount)
                problems.Add("Document structure shifted (" + before.Fp + " -> " + after + ").");

            foreach (WorkItem w in work)
            {
                Word.Range r = w.Range;
                FormatChange c = w.Plan.Change;
                string at = w.Plan.Target.Path;
                // Font.Bold: -1 = true, 0 = false, 9999999 = mixed
                if (c.FontName != null && r.Font.Name != c.FontName) problems.Add("Font name not applied at " + at);
                if (c.FontSize.HasValue && !Near(r.Font.Size, c.FontSize.Value)) problems.Add("Font size not applied at " + at);
                if (c.Bold.HasValue && r.Font.Bold != (c.Bold.Value ? -1 : 0)) problems.Add("Bold not applied at " + at);
                if (c.SpaceAfter.HasValue && !Near(r.ParagraphFormat.SpaceAfter, c.SpaceAfter.Value)) problems.Add("Spacing not applied at " + at);
                if (c.Align.HasValue && r.ParagraphFormat.Alignment != c.Align.Value) problems.Add("Alignment not applied at " + at);
            }
            return problems;
        }

        /// <summary>
        /// Re-snapshots the document and compares it with the model taken before the change.
        /// Targets must show the requested values; every other paragraph must be identical.
        /// </summary>
        public static List<string> CompareModels(DocModel before, DocModel after, IList<Planned> plan, string label)
        {
            var problems = new List<string>();
            // Word adds empty header/footer parts (even page, first page) to the export once they have been touched, so the
            // number of EMPTY paragraphs outside the main text can differ between two snapshots without any real change.
            // Empty paragraphs in those stories carry no content or formatting we care about, so they are left out of the diff.
            var a = before.AllParagraphs().Where(KeepForDiff).ToList();
            var b = after.AllParagraphs().Where(KeepForDiff).ToList();
            if (a.Count != b.Count)
            {
                problems.Add(label + ": paragraph count " + a.Count + " -> " + b.Count);
                return problems;
            }

            var byOrdinal = new Dictionary<string, Planned>();
            foreach (Planned p in plan) byOrdinal[p.Target.Id] = p;

            for (int i = 0; i < a.Count; i++)
            {
                ParaModel x = a[i], y = b[i];
                if (Validator.Norm(x.Text) != Validator.Norm(y.Text)) problems.Add(label + ": text changed at #" + i);
                if (x.Style != y.Style) problems.Add(label + ": style changed at #" + i);
                if (x.TableDepth != y.TableDepth) problems.Add(label + ": table depth changed at #" + i);
                if (x.ListType != y.ListType || x.ListLevel != y.ListLevel) problems.Add(label + ": list info changed at #" + i);

                Planned planned;
                if (!byOrdinal.TryGetValue(x.Id, out planned))
                {
                    // Untouched paragraph: formatting must be exactly as before.
                    if (x.FontName != y.FontName || !Near(x.FontSize, y.FontSize) || x.Bold != y.Bold || !Near(x.SpaceAfter, y.SpaceAfter))
                        problems.Add(label + ": untouched paragraph #" + i + " changed formatting (" +
                                     x.FontName + "/" + x.FontSize + "/" + x.Bold + " -> " + y.FontName + "/" + y.FontSize + "/" + y.Bold + ")");
                }
                else
                {
                    FormatChange c = planned.Change;
                    if (c.FontName != null && y.FontName != c.FontName) problems.Add(label + ": #" + i + " font is " + y.FontName + ", expected " + c.FontName);
                    if (c.FontSize.HasValue && !Near(y.FontSize, c.FontSize.Value)) problems.Add(label + ": #" + i + " size is " + y.FontSize + ", expected " + c.FontSize);
                    if (c.Bold.HasValue && y.Bold != c.Bold.Value) problems.Add(label + ": #" + i + " bold is " + y.Bold + ", expected " + c.Bold);
                    if (c.SpaceAfter.HasValue && !Near(y.SpaceAfter, c.SpaceAfter.Value)) problems.Add(label + ": #" + i + " space-after is " + y.SpaceAfter + ", expected " + c.SpaceAfter);
                }
            }
            return problems;
        }

        /// <summary>
        /// Undo round trip: one Undo must restore the original model exactly, one Redo must restore the changed model.
        /// A single doc.Undo(1) reverts the whole custom Undo record.
        /// </summary>
        public static List<string> UndoRoundTrip(Word.Document doc, DocModel original, DocModel changed)
        {
            var problems = new List<string>();
            object one = 1;
            int dummy;

            if (!doc.Undo(ref one)) { problems.Add("Word reported that Undo was not possible."); return problems; }
            DocModel afterUndo = Analyzer.Build(WordSnapshot.Capture(doc, false).Docx, out dummy);
            problems.AddRange(CompareModels(original, afterUndo, new Planned[0], "after Undo"));

            if (!doc.Redo(ref one)) { problems.Add("Word reported that Redo was not possible."); return problems; }
            DocModel afterRedo = Analyzer.Build(WordSnapshot.Capture(doc, false).Docx, out dummy);
            problems.AddRange(CompareModels(changed, afterRedo, new Planned[0], "after Redo"));
            return problems;
        }
    }
}
