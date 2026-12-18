// Rules.cs  --  a small demo rule layer. In a real product this is the customer-specific logic.
// DocIO supplies the physical structure; deciding "this is a heading / a specification table / body text" is done here, from the model.
//
// The demo rules standardise a product catalogue (see TestDocuments/AdventureWorks_ProductCatalog.docx):
//   1. Headings:        Heading 1 -> Arial 14, Heading 2 -> Arial 12.
//   2. Nested tables:   text in a nested specification table -> Arial 10, and the label column -> bold.
//   3. Body text:       normal paragraphs outside tables (at least 60 characters) -> Arial 11 with 6 pt space after.
// Only font name, size, bold and spacing are changed. Text, styles and layout are not touched.

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    public sealed class FormatChange
    {
        public string FontName;
        public float? FontSize;
        public bool? Bold;
        public float? SpaceAfter;
        public Word.WdParagraphAlignment? Align;

        public override string ToString()
        {
            var parts = new List<string>();
            if (FontName != null) parts.Add("font=" + FontName);
            if (FontSize.HasValue) parts.Add("size=" + FontSize);
            if (Bold.HasValue) parts.Add("bold=" + Bold);
            if (SpaceAfter.HasValue) parts.Add("spaceAfter=" + SpaceAfter);
            if (Align.HasValue) parts.Add("align=" + Align);
            return string.Join(", ", parts);
        }
    }

    public sealed class Planned
    {
        public ParaModel Target;
        public ParaModel Previous;     // optional; enables the neighbour check
        public string Reason;
        public FormatChange Change;
    }

    public static class Rules
    {
        const int MinBodyLength = 60;                       // shorter lines (dates, captions) are not body text
        static readonly Regex LastColumnRx = new Regex(@"/C(\d+)(?!.*/C\d)", RegexOptions.Compiled);

        public static List<Planned> Plan(DocModel model)
        {
            var plan = new List<Planned>();
            ParaModel prev = null;
            string currentStory = "";
            foreach (ParaModel p in model.AllParagraphs())        // body first, then headers/footers/notes/text boxes
            {
                string story = p.StoryKey ?? "";
                if (story != currentStory) { prev = null; currentStory = story; }     // neighbours stay inside one story

                string text = p.Text == null ? "" : p.Text.Trim();
                if (text.Length > 0)                              // empty paragraphs (pictures, spacing) are never changed
                {
                    Planned planned = Check(p, prev, text);
                    if (planned != null) plan.Add(planned);
                }
                prev = p;
            }
            return plan;
        }

        static Planned Check(ParaModel p, ParaModel prev, string text)
        {
            // Rule 1: headings. Heading 1 -> Arial 14, Heading 2 -> Arial 12.
            float headingSize = 0;
            if (string.Equals(p.Style, "Heading 1", StringComparison.OrdinalIgnoreCase)) headingSize = 14f;
            else if (string.Equals(p.Style, "Heading 2", StringComparison.OrdinalIgnoreCase)) headingSize = 12f;
            if (headingSize > 0)
            {
                if (p.FontName == "Arial" && p.FontSize == headingSize) return null;
                return Make(p, prev, p.Style.ToLowerInvariant(), new FormatChange { FontName = "Arial", FontSize = headingSize });
            }

            // Rule 2: nested tables (a table inside a table cell), e.g. the specification table on a product card.
            // All text -> Arial 10. The first column holds the labels (Size, Weight, Price) and is bold.
            if (p.TableDepth >= 2)
            {
                bool label = Column(p.Path) == 0;
                if (p.FontName == "Arial" && p.FontSize == 10f && (!label || p.Bold)) return null;
                var change = new FormatChange { FontName = "Arial", FontSize = 10f };
                if (label) change.Bold = true;
                return Make(p, prev, label ? "nested table label" : "nested table value", change);
            }

            // Rule 3: body text. Normal paragraphs in the main text, outside tables and lists, with real sentences.
            if (p.StoryKey == null && p.TableDepth == 0 && p.ListType == "NoList" && text.Length >= MinBodyLength &&
                string.Equals(p.Style, "Normal", StringComparison.OrdinalIgnoreCase))
            {
                if (p.FontName == "Arial" && p.FontSize == 11f && Math.Abs(p.SpaceAfter - 6f) < 0.05f) return null;
                return Make(p, prev, "body text", new FormatChange { FontName = "Arial", FontSize = 11f, SpaceAfter = 6f });
            }
            return null;
        }

        // Column index of the innermost cell, read from the model path (".../R1/C0/B2").
        static int Column(string path)
        {
            Match m = LastColumnRx.Match(path ?? "");
            return m.Success ? int.Parse(m.Groups[1].Value) : -1;
        }

        static Planned Make(ParaModel p, ParaModel prev, string reason, FormatChange change)
        {
            return new Planned { Target = p, Previous = prev, Reason = reason, Change = change };
        }
    }
}
