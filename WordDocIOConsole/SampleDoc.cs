// SampleDoc.cs  --  builds a small synthetic, non-confidential test document in Word (use --create-sample).
// It contains: a reference line, a two-line subject (manual line break), headings, body text,
// a table with a NESTED table, and a table with a horizontally merged cell.
// The document stays open and UNSAVED, exactly like a user's active document.

using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    public static class SampleDoc
    {
        public static Word.Document Create(Word.Application app)
        {
            Word.Document doc = app.Documents.Add();

            AddPara(doc, "REF: 2026/045", Word.WdBuiltinStyle.wdStyleNormal, Word.WdParagraphAlignment.wdAlignParagraphRight);
            AddPara(doc, "Subject: Revision of leave policy\veffective 1 January 2027",
                    Word.WdBuiltinStyle.wdStyleNormal, Word.WdParagraphAlignment.wdAlignParagraphLeft);   // \v = manual line break
            AddPara(doc, "1. Scope", Word.WdBuiltinStyle.wdStyleHeading1, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            AddPara(doc, "This policy applies to all staff.", Word.WdBuiltinStyle.wdStyleNormal, Word.WdParagraphAlignment.wdAlignParagraphLeft);

            // Table A (2x2) with a nested 2x2 table in cell (1,2)
            Word.Table a = doc.Tables.Add(doc.Paragraphs.Last.Range, 2, 2);
            a.Cell(1, 1).Range.Text = "Outer 1";
            a.Cell(2, 1).Range.Text = "Outer 3";
            a.Cell(2, 2).Range.Text = "Outer 4";
            Word.Range cr = a.Cell(1, 2).Range;
            cr.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            Word.Table nested = doc.Tables.Add(cr, 2, 2);
            nested.Cell(1, 1).Range.Text = "NESTED-1";
            nested.Cell(1, 2).Range.Text = "NESTED-2";
            nested.Cell(2, 1).Range.Text = "NESTED-3";
            nested.Cell(2, 2).Range.Text = "NESTED-4";

            AddPara(doc, "Table B has a merged cell:", Word.WdBuiltinStyle.wdStyleNormal, Word.WdParagraphAlignment.wdAlignParagraphLeft);

            // Table B (2x2) with cells (2,1) and (2,2) merged
            Word.Table b = doc.Tables.Add(doc.Paragraphs.Last.Range, 2, 2);
            b.Cell(1, 1).Range.Text = "B1";
            b.Cell(1, 2).Range.Text = "B2";
            b.Cell(2, 1).Range.Text = "Merged";
            b.Cell(2, 1).Merge(b.Cell(2, 2));

            AddPara(doc, "2. Next steps", Word.WdBuiltinStyle.wdStyleHeading1, Word.WdParagraphAlignment.wdAlignParagraphLeft);
            doc.Paragraphs.Last.Range.InsertBefore("Thank you.");
            // A footnote and an endnote (on the "This policy applies to all staff." paragraph) that the subject rule must
            // change: shows that footnotes and endnotes are mapped and edited too.
            Word.Range at = doc.Paragraphs[4].Range;
            at.MoveEnd(Word.WdUnits.wdCharacter, -1);                 // before the paragraph mark
            at.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            object noMark = System.Type.Missing;                              // the PIA takes these two arguments by reference
            object footnoteText = "Subject: Footnote sample line";
            object endnoteText = "Subject: Endnote sample line";
            doc.Footnotes.Add(at, ref noMark, ref footnoteText);
            doc.Endnotes.Add(at, ref noMark, ref endnoteText);

            // A header line the subject rule must change: shows that headers/footers are mapped and edited too.
            Word.Range header = doc.Sections[1].Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range;
            header.Text = "Subject: Header sample line";
            header.Font.Name = "Calibri";
            header.Font.Bold = 0;
            return doc;
        }

        static void AddPara(Word.Document doc, string text, Word.WdBuiltinStyle style, Word.WdParagraphAlignment align)
        {
            doc.Content.InsertAfter(text);                 // goes into the last (empty) paragraph, before its mark
            Word.Paragraph p = doc.Paragraphs.Last;
            ((dynamic)p).Style = style;                    // late-bound: avoids PIA signature differences for Style
            p.Alignment = align;
            doc.Content.InsertParagraphAfter();            // new last paragraph for the next call
            Word.Paragraph next = doc.Paragraphs.Last;
            ((dynamic)next).Style = Word.WdBuiltinStyle.wdStyleNormal;
            next.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
        }
    }
}
