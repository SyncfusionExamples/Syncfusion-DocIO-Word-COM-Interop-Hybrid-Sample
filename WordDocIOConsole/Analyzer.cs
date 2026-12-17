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
        public static DocModel Build(byte[] docx, out int independentParagraphCount)
        {
            var model = new DocModel();
            using (var stream = new MemoryStream(docx))
            using (var doc = new WordDocument(stream, FormatType.Docx))
            {
                for (int s = 0; s < doc.Sections.Count; s++)
                {
                    WSection sec = doc.Sections[s];
                    var sm = new SectionModel { Index = s };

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
                // null name/value ARRAYS mean "match every paragraph" (FindAllItemsByProperty would wrap nulls into arrays).
                // Returns null when nothing matches. It also covers text boxes/shapes, which the tree walk does not.
                List<Entity> found = doc.FindAllItemsByProperties(EntityType.Paragraph, null, null);
                independentParagraphCount = found == null ? 0 : found.Count;
            }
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
            return pm;
        }
    }
}
