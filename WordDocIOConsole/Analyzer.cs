// Analyzer.cs  --  Steps 2-4: load the snapshot with DocIO, recursively extract
// sections / paragraphs / tables / rows / cells, and build the reusable model.
// Runs on a background thread: it touches DocIO only, never Word.

using System;
using System.Collections.Generic;
using System.IO;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;

namespace WordDocIOConsole
{
    public static class Analyzer
    {
        /// <param name="independentParagraphCount">
        /// Paragraph count from DocIO's own search (FindAllItemsByProperties), for a cross-check against the walked tree.
        /// VERIFY whether that search also covers headers/footers in your DocIO version.</param>
        // State of the current Build call (footnote/text box numbering). Build runs on one thread from start to end.
        [ThreadStatic] static BuildContext _ctx;

        sealed class BuildContext
        {
            public SectionModel Section;     // section being read; footnotes/text boxes found in it are added here
            public int Footnotes, Endnotes, TextBoxes;
        }

        public static DocModel Build(byte[] docx, out int independentParagraphCount)
        {
            var model = new DocModel();
            _ctx = new BuildContext();
            using (var stream = new MemoryStream(docx))
            using (var doc = new WordDocument(stream, FormatType.Docx))
            {
                for (int s = 0; s < doc.Sections.Count; s++)
                {
                    WSection sec = doc.Sections[s];
                    var sm = new SectionModel { Index = s };
                    _ctx.Section = sm;

                    ReadBody(sec.Body, "S" + s + "/Body", "Body", 0, null, sm.Body);

                    // VERIFY these member names against your DocIO version.
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.OddHeader, "OddHeader", "Header");
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.EvenHeader, "EvenHeader", "Header");
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.FirstPageHeader, "FirstHeader", "Header");
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.OddFooter, "OddFooter", "Footer");
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.EvenFooter, "EvenFooter", "Footer");
                    ReadHeaderFooter(sm, s, sec.HeadersFooters.FirstPageFooter, "FirstFooter", "Footer");

                    model.Sections.Add(sm);
                }
                model.FootnoteCount = _ctx.Footnotes;
                model.EndnoteCount = _ctx.Endnotes;
                model.TextBoxCount = _ctx.TextBoxes;

                // null name/value ARRAYS mean "match every paragraph" (FindAllItemsByProperty would wrap nulls into arrays).
                // Returns null when nothing matches. It also covers text boxes/shapes, which the tree walk does not.
                List<Entity> found = doc.FindAllItemsByProperties(EntityType.Paragraph, null, null);
                independentParagraphCount = found == null ? 0 : found.Count;
            }
            _ctx = null;
            model.AssignOrdinals();
            return model;
        }

        // A header/footer that is linked to the previous section has no content of its own: reading it would
        // produce the same paragraphs twice, and Word edits them in the section that owns them.
        static void ReadHeaderFooter(SectionModel sm, int sectionIndex, HeaderFooter hf, string name, string story)
        {
            if (hf == null) return;
            if (sectionIndex > 0 && hf.LinkToPrevious) return;
            ReadBody(hf, "S" + sectionIndex + "/" + name, story, 0, null, sm.HeadersFooters);
        }

        // Each body is walked through its own ChildEntities, so every paragraph is visited exactly once.
        static void ReadBody(WTextBody body, string path, string story, int depth, WTableCell cell, List<Node> into)
        {
            if (body == null) return;
            for (int i = 0; i < body.ChildEntities.Count; i++)
            {
                Entity e = body.ChildEntities[i];
                string p = path + "/" + i;
                switch (e.EntityType)
                {
                    case EntityType.Paragraph:
                        into.Add(ReadParagraph((WParagraph)e, p, story, depth, cell));
                        break;
                    case EntityType.Table:
                        into.Add(ReadTable((WTable)e, p, story, depth + 1));
                        break;
                    case EntityType.BlockContentControl:
                        // Content-control children are flattened into the surrounding body.
                        ReadBody(((BlockContentControl)e).TextBody, p, story, depth, cell, into);
                        break;
                }
            }
        }

        static TableModel ReadTable(WTable table, string path, string story, int depth)
        {
            var tm = new TableModel { Path = path, Depth = depth };
            for (int r = 0; r < table.Rows.Count; r++)
            {
                WTableRow row = table.Rows[r];
                var rm = new RowModel { Path = path + "/R" + r, Index = r };
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    WTableCell cell = row.Cells[c];
                    var cm = new CellModel
                    {
                        Path = rm.Path + "/C" + c,
                        Row = r,
                        Col = c,
                        HMerge = cell.CellFormat.HorizontalMerge.ToString(),    // VERIFY
                        VMerge = cell.CellFormat.VerticalMerge.ToString()
                    };
                    // A cell is a text body: paragraphs and nested tables are found by the same recursion.
                    ReadBody(cell, cm.Path, story, depth, cell, cm.Blocks);
                    rm.Cells.Add(cm);
                }
                tm.Rows.Add(rm);
            }
            return tm;
        }

        static ParaModel ReadParagraph(WParagraph para, string path, string story, int depth, WTableCell cell)
        {
            bool lineBreak = false;
            WTextRange firstRun = null;
            foreach (Entity child in para.ChildEntities)
            {
                Break br = child as Break;
                if (br != null && br.BreakType == BreakType.LineBreak) lineBreak = true;      // VERIFY
                if (firstRun == null) firstRun = child as WTextRange;
            }

            // Tracked changes: DocIO keeps tracked-deleted text inside the paragraph text. The model holds the text
            // WITHOUT deleted runs, and the Word side removes deleted revisions the same way (Validator.WordText),
            // so both sides describe the same text. VERIFY with a paragraph that has a tracked deletion.
            string text = para.Text ?? "";
            foreach (Entity child in para.ChildEntities)
            {
                WTextRange run = child as WTextRange;
                if (run == null || !run.IsDeleteRevision || string.IsNullOrEmpty(run.Text)) continue;
                int at = text.IndexOf(run.Text, StringComparison.Ordinal);
                if (at >= 0) text = text.Remove(at, run.Text.Length);
            }

            var pm = new ParaModel
            {
                Path = path,
                Story = story,
                Text = text,
                Style = para.StyleName,
                TableDepth = depth,
                HasLineBreak = lineBreak,
                ListType = para.ListFormat.ListType.ToString(),     // Numbered | Bulleted | NoList
                ListLevel = para.ListFormat.ListLevelNumber,
                SpaceAfter = para.ParagraphFormat.AfterSpacing
            };
            if (cell != null)
            {
                pm.HMerge = cell.CellFormat.HorizontalMerge.ToString();
                pm.VMerge = cell.CellFormat.VerticalMerge.ToString();
            }
            if (firstRun != null)
            {
                // VERIFY: whether style-inherited values are returned when the run has no explicit formatting.
                pm.FontName = firstRun.CharacterFormat.FontName;
                pm.FontSize = firstRun.CharacterFormat.FontSize;
                pm.Bold = firstRun.CharacterFormat.Bold;
            }

            // Footnotes, endnotes, text boxes and shapes anchored in this paragraph (main text only).
            if (story == "Body") ReadEmbeddedStories(para);
            return pm;
        }

        // Footnotes, endnotes, text boxes and shapes with text are separate stories in Word. They are read here, in
        // document order, and numbered per kind: Footnote/0, Footnote/1, ..., Endnote/0, ..., TextBox/0, ...
        // The Word side numbers them the same way (RangeMapper.StoryRange). A paragraph inside one of them is
        // not scanned again, so nothing is read twice.
        // Shapes inside a group shape are not read: DocIO does not expose a group's children publicly.
        static void ReadEmbeddedStories(WParagraph para)
        {
            BuildContext ctx = _ctx;
            if (ctx == null) return;

            foreach (Entity child in para.ChildEntities)
            {
                switch (child.EntityType)
                {
                    case EntityType.Footnote:
                        var note = (WFootnote)child;
                        bool isEndnote = note.FootnoteType == FootnoteType.Endnote;
                        string kind = isEndnote ? "Endnote" : "Footnote";
                        int number = isEndnote ? ctx.Endnotes++ : ctx.Footnotes++;
                        ReadBody(note.TextBody, kind + "/" + number, kind, 0, null, ctx.Section.HeadersFooters);
                        break;

                    case EntityType.TextBox:
                        AddTextFrame(((WTextBox)child).TextBoxBody, ctx);
                        break;

                    case EntityType.AutoShape:
                        AddTextFrame(((Shape)child).TextBody, ctx);
                        break;
                }
            }
        }

        // Only text boxes/shapes that contain text are numbered; Word's side applies the same rule (TextFrame.HasText).
        static void AddTextFrame(WTextBody body, BuildContext ctx)
        {
            if (body == null || !ContainsText(body)) return;
            int number = ctx.TextBoxes++;
            ReadBody(body, "TextBox/" + number, "TextBox", 0, null, ctx.Section.HeadersFooters);
        }

        static bool ContainsText(WTextBody body)
        {
            foreach (Entity e in body.ChildEntities)
            {
                WParagraph p = e as WParagraph;
                if (p != null)
                {
                    if (!string.IsNullOrWhiteSpace(p.Text)) return true;
                    continue;
                }
                WTable table = e as WTable;
                if (table == null) continue;
                for (int r = 0; r < table.Rows.Count; r++)
                    for (int c = 0; c < table.Rows[r].Cells.Count; c++)
                        if (ContainsText(table.Rows[r].Cells[c])) return true;
            }
            return false;
        }
    }
}
