// Snapshot.cs  --  Step 1: capture a read-only snapshot of the active Word document.
// Reads the live in-memory content (including unsaved edits). Never saves, never touches Selection,
// never adds an Undo entry.

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOConsole
{
    public sealed class Span { public int Start; public int End; }

    public sealed class Fingerprint
    {
        public int ContentEnd, ParaCount, RevCount, TextHash;

        public static Fingerprint Take(Word.Document d)
        {
            return new Fingerprint
            {
                ContentEnd = d.Content.End,
                ParaCount = d.Paragraphs.Count,
                RevCount = d.Revisions.Count,
                // Catches same-length edits (replace one character, move text) that the counts cannot see.
                // One COM call; the hash is only compared inside this process.
                TextHash = (d.Content.Text ?? "").GetHashCode()
            };
        }

        public bool SameAs(Fingerprint o)
        {
            return o != null && ContentEnd == o.ContentEnd && ParaCount == o.ParaCount && RevCount == o.RevCount && TextHash == o.TextHash;
        }

        public override string ToString()
        {
            return string.Format("end={0}, paragraphs={1}, revisions={2}", ContentEnd, ParaCount, RevCount);
        }
    }

    public sealed class Snapshot
    {
        public byte[] Docx;            // input for DocIO
        public Fingerprint Fp;         // detects edits made after the snapshot
        public List<Word.Range> TextFrames;                 // Word text boxes/shapes that contain text, in document order (built on first use)
        public Dictionary<string, List<Span>> StoryIndex;   // header/footer stories: "S0/OddHeader" -> paragraph positions
        public List<Span> Index;       // main-story paragraph positions, in Word order (null if not requested)
        public DateTime TakenUtc;
    }

    public static class WordSnapshot
    {
        static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        static readonly XNamespace Ct = "http://schemas.openxmlformats.org/package/2006/content-types";

        /// <summary>Call on the Word (STA) thread.</summary>
        public static Snapshot Capture(Word.Document doc, bool buildIndex)
        {
            var fp = Fingerprint.Take(doc);
            string flatOpc = doc.Content.WordOpenXML;        // flat OPC string; reading it does not modify the document
            // Header/footer positions are NOT read here: touching a header/footer range of a section that has none
            // can make Word create it, which would change the document. They are read later, only for stories
            // that the snapshot already contains (see RangeMapper.BuildStoryIndexes).
            return new Snapshot
            {
                StoryIndex = new Dictionary<string, List<Span>>(),
                Docx = FlatOpcToDocx(flatOpc),
                Fp = fp,
                Index = buildIndex ? RangeMapper.BuildIndex(doc) : null,
                TakenUtc = DateTime.UtcNow
            };
        }

        /// <summary>Converts a flat-OPC XML string into a regular DOCX package held in memory.</summary>
        public static byte[] FlatOpcToDocx(string flatOpc)
        {
            var parts = XDocument.Parse(flatOpc).Root.Elements(Pkg + "part").ToList();

            // Content types first: the package convention is that [Content_Types].xml is the first entry.
            var types = new XElement(Ct + "Types",
                new XElement(Ct + "Default",
                    new XAttribute("Extension", "rels"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")));
            foreach (var part in parts)
            {
                string name = (string)part.Attribute(Pkg + "name");
                if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                types.Add(new XElement(Ct + "Override",
                    new XAttribute("PartName", name),
                    new XAttribute("ContentType", (string)part.Attribute(Pkg + "contentType"))));
            }

            var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            {
                var ctEntry = zip.CreateEntry("[Content_Types].xml");
                using (var cs = ctEntry.Open())
                using (var cw = new StreamWriter(cs, new System.Text.UTF8Encoding(false)))
                    cw.Write(types.ToString(SaveOptions.DisableFormatting));

                foreach (var part in parts)
                {
                    string name = (string)part.Attribute(Pkg + "name");
                    var xml = part.Element(Pkg + "xmlData");
                    var bin = part.Element(Pkg + "binaryData");
                    if (xml == null && bin == null)
                        throw new InvalidDataException("Flat OPC part '" + name + "' has neither xmlData nor binaryData.");

                    var entry = zip.CreateEntry(name.TrimStart('/'));
                    using (var s = entry.Open())
                    {
                        if (xml != null)
                        {
                            using (var w = new StreamWriter(s, new System.Text.UTF8Encoding(false)))
                                w.Write(xml.Elements().First().ToString(SaveOptions.DisableFormatting));
                        }
                        else
                        {
                            byte[] data = Convert.FromBase64String(bin.Value);
                            s.Write(data, 0, data.Length);
                        }
                    }
                }
            }
            return ms.ToArray();
        }
    }
}
