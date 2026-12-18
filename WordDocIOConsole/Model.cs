// Model.cs  --  Step 4: the reusable document structure model.
// Plain data only (no DocIO / Word objects), so it can be cached, compared and passed between threads.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace WordDocIOConsole
{
    public abstract class Node { public string Path; }

    public sealed class ParaModel : Node
    {
        public int Ordinal = -1;       // position in Word's main-story paragraph order; -1 for headers/footers
        public int StoryOrdinal = -1;  // header/footer paragraphs: position inside their own header/footer
        public string Story;           // Body | Header | Footer
        public string Text;
        public string Style;
        public int TableDepth;         // 0 = outside tables, 1 = in a table, 2 = in a nested table ...
        public bool HasLineBreak;      // manual line break inside the paragraph
        public string ListType;
        public int ListLevel;
        public string HMerge, VMerge;  // merge state of the enclosing cell (informational)
        public string FontName;        // first text run
        public float FontSize;
        public bool Bold;
        public float SpaceAfter;

        /// <summary>
        /// null for the main body; otherwise the story the paragraph lives in, e.g. "S0/OddHeader" (section + header/footer kind),
        /// "Footnote/2", "Endnote/0" or "TextBox/1" (the number is the position in document order).
        /// </summary>
        public string StoryKey
        {
            get
            {
                if (Story == "Body" || Path == null) return null;
                int i = Path.IndexOf('/');
                int j = i < 0 ? -1 : Path.IndexOf('/', i + 1);
                return j < 0 ? Path : Path.Substring(0, j);
            }
        }

        /// <summary>Unique, stable id of the paragraph inside one model (body ordinal, or story key + position).</summary>
        public string Id { get { return StoryKey == null ? "B#" + Ordinal : StoryKey + "#" + StoryOrdinal; } }
    }

    public sealed class CellModel : Node
    {
        public int Row, Col;
        public string HMerge, VMerge;
        public List<Node> Blocks = new List<Node>();    // ParaModel or nested TableModel
    }

    public sealed class RowModel : Node
    {
        public int Index;
        public List<CellModel> Cells = new List<CellModel>();
    }

    public sealed class TableModel : Node
    {
        public int Depth;                               // 1 = top-level table, 2 = nested ...
        public List<RowModel> Rows = new List<RowModel>();
    }

    public sealed class SectionModel
    {
        public int Index;
        public List<Node> Body = new List<Node>();
        public List<Node> HeadersFooters = new List<Node>();
    }

    public sealed class DocModel
    {
        public List<SectionModel> Sections = new List<SectionModel>();

        // How many of each were found in the main text (used to confirm that Word has the same number).
        public int FootnoteCount, EndnoteCount, TextBoxCount;

        public IEnumerable<ParaModel> BodyParagraphs()
        {
            foreach (var s in Sections)
                foreach (var p in Flatten(s.Body)) yield return p;
        }

        public IEnumerable<ParaModel> HeaderFooterParagraphs()
        {
            foreach (var s in Sections)
                foreach (var p in Flatten(s.HeadersFooters)) yield return p;
        }

        /// <summary>Body paragraphs first, then header/footer paragraphs.</summary>
        public IEnumerable<ParaModel> AllParagraphs()
        {
            foreach (var p in BodyParagraphs()) yield return p;
            foreach (var p in HeaderFooterParagraphs()) yield return p;
        }

        public IEnumerable<TableModel> Tables()
        {
            foreach (var s in Sections)
            {
                foreach (var t in FlattenTables(s.Body)) yield return t;
                foreach (var t in FlattenTables(s.HeadersFooters)) yield return t;
            }
        }

        /// <summary>Every paragraph exactly once, in reading order, including table cells and nested tables.</summary>
        public static IEnumerable<ParaModel> Flatten(IEnumerable<Node> blocks)
        {
            foreach (var n in blocks)
            {
                var p = n as ParaModel;
                if (p != null) { yield return p; continue; }
                var t = n as TableModel;
                if (t == null) continue;
                foreach (var r in t.Rows)
                    foreach (var c in r.Cells)
                        foreach (var q in Flatten(c.Blocks)) yield return q;
            }
        }

        public static IEnumerable<TableModel> FlattenTables(IEnumerable<Node> blocks)
        {
            foreach (var n in blocks)
            {
                var t = n as TableModel;
                if (t == null) continue;
                yield return t;
                foreach (var r in t.Rows)
                    foreach (var c in r.Cells)
                        foreach (var inner in FlattenTables(c.Blocks)) yield return inner;
            }
        }

        public void AssignOrdinals()
        {
            int i = 0;
            foreach (var p in BodyParagraphs()) p.Ordinal = i++;

            // Header/footer paragraphs are numbered inside their own story (S0/OddHeader, S1/FirstFooter, ...).
            var perStory = new Dictionary<string, int>();
            foreach (var p in HeaderFooterParagraphs())
            {
                int n;
                perStory.TryGetValue(p.StoryKey, out n);
                p.StoryOrdinal = n;
                perStory[p.StoryKey] = n + 1;
            }
        }

        public string Stats()
        {
            var tables = Tables().ToList();
            int rows = tables.Sum(t => t.Rows.Count);
            int cells = tables.Sum(t => t.Rows.Sum(r => r.Cells.Count));
            int maxDepth = tables.Count == 0 ? 0 : tables.Max(t => t.Depth);
            return string.Format("{0} section(s), {1} table(s) (max depth {2}), {3} row(s), {4} cell(s), " +
                                 "{5} body paragraph(s), {6} header/footer/footnote/endnote/text-box paragraph(s)",
                Sections.Count, tables.Count, maxDepth, rows, cells,
                BodyParagraphs().Count(), HeaderFooterParagraphs().Count());
        }
    }

    public static class ModelPrinter
    {
        public static string Preview(string s, int max = 48)
        {
            if (s == null) return "";
            s = s.Replace("\r", " ").Replace("\n", " ").Replace("\v", "<br>").Replace("\a", " ").Trim();
            return s.Length <= max ? s : s.Substring(0, max) + "...";
        }

        public static void Print(DocModel m, int maxLines)
        {
            int lines = 0;
            foreach (var s in m.Sections)
            {
                if (!Line(ref lines, maxLines, 0, "Section " + s.Index)) return;
                if (!Blocks(s.Body, 1, ref lines, maxLines)) return;
                if (s.HeadersFooters.Count > 0)
                {
                    if (!Line(ref lines, maxLines, 1, "(headers, footers, footnotes, endnotes, text boxes)")) return;
                    if (!Blocks(s.HeadersFooters, 2, ref lines, maxLines)) return;
                }
            }
        }

        static bool Blocks(List<Node> blocks, int indent, ref int lines, int max)
        {
            foreach (var n in blocks)
            {
                var p = n as ParaModel;
                if (p != null)
                {
                    string tag = p.Ordinal >= 0 ? "#" + p.Ordinal : p.Story;
                    string extra = (p.HasLineBreak ? " [line-break]" : "") + (p.ListType != "NoList" && p.ListType != null ? " [" + p.ListType + " L" + p.ListLevel + "]" : "");
                    if (!Line(ref lines, max, indent, string.Format("Paragraph {0} <{1}> \"{2}\"{3}", tag, p.Style, Preview(p.Text), extra))) return false;
                    continue;
                }
                var t = n as TableModel;
                if (t == null) continue;
                if (!Line(ref lines, max, indent, string.Format("Table depth {0}: {1} row(s)", t.Depth, t.Rows.Count))) return false;
                foreach (var r in t.Rows)
                {
                    if (!Line(ref lines, max, indent + 1, "Row " + r.Index + ": " + r.Cells.Count + " cell(s)")) return false;
                    foreach (var c in r.Cells)
                    {
                        string merge = (c.HMerge != null && c.HMerge != "None" ? " hmerge=" + c.HMerge : "") +
                                       (c.VMerge != null && c.VMerge != "None" ? " vmerge=" + c.VMerge : "");
                        if (!Line(ref lines, max, indent + 2, "Cell " + c.Col + merge)) return false;
                        if (!Blocks(c.Blocks, indent + 3, ref lines, max)) return false;
                    }
                }
            }
            return true;
        }

        static bool Line(ref int lines, int max, int indent, string text)
        {
            if (lines >= max) { Console.WriteLine(new string(' ', 2 * indent) + "... (truncated)"); return false; }
            Console.WriteLine(new string(' ', 2 * indent) + text);
            lines++;
            return true;
        }
    }
}
