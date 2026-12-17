// Rules.cs  --  a tiny demo rule layer. In a real product this is the customer-specific recognition logic.
// DocIO supplies the physical structure; deciding "this is a subject line" is done here, from the model.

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
        static readonly Regex SubjectRx = new Regex(@"^\s*(subject|sub)\s*[:\-]", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static List<Planned> Plan(DocModel model)
        {
            var plan = new List<Planned>();
            ParaModel prev = null;
            string currentStory = "";
            foreach (ParaModel p in model.AllParagraphs())        // body first, then headers/footers
            {
                string story = p.StoryKey ?? "";
                if (story != currentStory) { prev = null; currentStory = story; }     // neighbours stay inside one story

                // Rule 1: subject lines (outside tables) must be Arial + bold. Handles multi-line subjects (line break).
                if (p.TableDepth == 0 && p.Text != null && SubjectRx.IsMatch(p.Text) && (p.FontName != "Arial" || !p.Bold))
                    plan.Add(new Planned { Target = p, Previous = prev, Reason = "subject line", Change = new FormatChange { FontName = "Arial", Bold = true } });

                // Rule 2: Heading 1 paragraphs must be Arial 14.
                else if (string.Equals(p.Style, "Heading 1", StringComparison.OrdinalIgnoreCase) && (p.FontName != "Arial" || p.FontSize != 14f))
                    plan.Add(new Planned { Target = p, Previous = prev, Reason = "heading 1", Change = new FormatChange { FontName = "Arial", FontSize = 14f } });

                // Rule 3: paragraphs inside a NESTED table that start with "NESTED" must be bold (shows mapping inside tables).
                else if (p.TableDepth >= 2 && p.Text != null && p.Text.TrimStart().StartsWith("NESTED") && !p.Bold)
                    plan.Add(new Planned { Target = p, Previous = prev, Reason = "nested-table cell", Change = new FormatChange { Bold = true } });

                prev = p;
            }
            return plan;
        }
    }
}
