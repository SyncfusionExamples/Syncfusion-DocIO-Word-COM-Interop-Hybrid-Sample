// SampleDoc.cs  --  builds a small synthetic, non-confidential test document in Word (use --create-sample).
// It is a short product catalogue: a title (Heading 1), body text, a Heading 2, a product table with a NESTED
// specification table, a footnote, an endnote and a header line. Fonts are set so that the demo rules have work to do.
// The document stays open and UNSAVED, exactly like a user's active document.

using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    public static class SampleDoc
    {
        public static Word.Document Create(Word.Application app)
        {
            Word.Document doc = app.Documents.Add();

            AddPara(doc, "Adventure Works Cycles", Word.WdBuiltinStyle.wdStyleHeading1, "Calibri", 18);       // not Arial 14: rule 1
            AddPara(doc, "Adventure Works Cycles is a large manufacturing company. It makes and sells bicycles to North American, European and Asian markets.",
                    Word.WdBuiltinStyle.wdStyleNormal, "Times New Roman", 12);                                  // not Arial 11: rule 3
            AddPara(doc, "Mountain-200", Word.WdBuiltinStyle.wdStyleHeading2, "Calibri", 14);                  // not Arial 12: rule 1

            // Product table (1x2) with a nested 4x2 specification table in cell (1,2)
            Word.Table card = doc.Tables.Add(doc.Paragraphs.Last.Range, 1, 2);
            card.Cell(1, 1).Range.Text = "Photo";
            Word.Range cr = card.Cell(1, 2).Range;
            cr.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            Word.Table spec = doc.Tables.Add(cr, 4, 2);
            string[,] rows = { { "Product No", "BK-M68B-38" }, { "Size", "38" }, { "Weight", "25" }, { "Price", "$2,294.99" } };
            for (int r = 0; r < 4; r++)
                for (int c = 0; c < 2; c++)
                    spec.Cell(r + 1, c + 1).Range.Text = rows[r, c];
            SetFont(spec.Range, "Times New Roman", 12);                                   // not Arial 10: rule 2

            AddPara(doc, "Orders are placed through your regional sales office. Standard delivery takes five to ten working days.",
                    Word.WdBuiltinStyle.wdStyleNormal, "Times New Roman", 12);                                  // rule 3

            // A footnote and an endnote on the intro paragraph: shows that notes are mapped too (the demo rules leave them unchanged).
            Word.Range at = doc.Paragraphs[2].Range;
            at.MoveEnd(Word.WdUnits.wdCharacter, -1);                 // before the paragraph mark
            at.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            object noMark = System.Type.Missing;                      // the PIA takes these two arguments by reference
            object footnoteText = "Prices are in US dollars and exclude tax.";
            object endnoteText = "Product data as of January 2027.";
            doc.Footnotes.Add(at, ref noMark, ref footnoteText);
            doc.Endnotes.Add(at, ref noMark, ref endnoteText);

            // A header line: shows that headers/footers are mapped too.
            Word.Range header = doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range;
            header.Text = "Adventure Works Cycles - Product Catalogue";
            return doc;
        }

        static void SetFont(Word.Range range, string name, float size)
        {
            range.Font.Name = name;
            range.Font.Size = size;
            range.Font.Bold = 0;
        }

        static void AddPara(Word.Document doc, string text, Word.WdBuiltinStyle style, string fontName, float fontSize)
        {
            doc.Content.InsertAfter(text);                 // goes into the last (empty) paragraph, before its mark
            Word.Paragraph p = doc.Paragraphs.Last;
            ((dynamic)p).Style = style;                    // late-bound: avoids PIA signature differences for Style
            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            SetFont(p.Range, fontName, fontSize);          // direct formatting, so the demo rules have something to correct
            doc.Content.InsertParagraphAfter();            // new last paragraph for the next call
            Word.Paragraph next = doc.Paragraphs.Last;
            ((dynamic)next).Style = Word.WdBuiltinStyle.wdStyleNormal;
            next.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            next.Range.Font.Reset();                       // the new paragraph starts clean
        }
    }
}
