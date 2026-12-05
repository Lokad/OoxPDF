using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxFootnotesTests
{
    public static void DocxAutomaticNoteReferencesWithEqualLabelsKeepDistinctLinks()
    {
        foreach (bool superscript in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var sources = new[] { false, true }.Select(joined => ReadEqualLabelNotes(joined, superscript, mode)).ToArray();
            var references = sources[1].Paragraphs.Single(p => p.Images.Count != 0).InlineReferences;
            TestAssert.Equal(2, references.Count);
            TestAssert.True(references.All(reference => reference.DisplayText == "1") &&
                !ReferenceEquals(references[0].DisplayRun, references[1].DisplayRun),
                "Equal visible labels retain distinct generated source owners.");
            var pages = sources.Select(source => renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray()).ToArray();
            TestAssert.Equal(pages[0].Length, pages[1].Length);
            for (int page = 0; page < pages[0].Length; page++)
            {
                var a = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[0][page], true).Select(g => (g.Text, g.X, g.Y, g.Size));
                var b = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[1][page], true).Select(g => (g.Text, g.X, g.Y, g.Size));
                TestAssert.True(a.SequenceEqual(b), "Joining equal note labels retains visible content and placement.");
                TestAssert.True(pages[0][page].Annotations.SequenceEqual(pages[1][page].Annotations),
                    "Distinct automatic notes cannot share each other's link when their labels and source offsets coincide.");
            }
        }
    }

    public static void DocxAdjacentTableLinksRetainTheirOwnHitboxes()
    {
        const string neighborUri = "https://example.org/adjacent-cell";
        const string leftUri = "https://example.org/left-cell";
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string documentName = "word/document.xml";
        const string relationshipsName = "word/_rels/document.xml.rels";
        using var donor = ZipFile.OpenRead(TestFixtures.PublicCasePath("note-nav-footnote-table.docx"));
        var parts = donor.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd();
        });
        var document = XDocument.Parse(parts[documentName]);
        var properties = document.Descendants(w + "tblPr").Single();
        properties.Add(new XElement(w + "tblBorders", new XElement(w + "insideV",
                new XAttribute(w + "val", "single"), new XAttribute(w + "sz", "4"))),
            new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")),
            new XElement(w + "tblCellMar", new[] { "top", "left", "bottom", "right" }.Select(side =>
                new XElement(w + side, new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", "0")))));
        var cells = document.Descendants(w + "tc").Select(cell => cell.Element(w + "p")!).ToArray();
        var noteRuns = cells[0].Elements(w + "r").ToArray();
        noteRuns[0].Element(w + "t")!.Value = "Note";
        noteRuns[0].Element(w + "rPr")!.Element(w + "sz")!.SetAttributeValue(w + "val", "24");
        noteRuns[2].Remove();
        var indent = new XElement(w + "ind");
        cells[0].Element(w + "pPr")!.Add(indent, new XElement(w + "jc", new XAttribute(w + "val", "right")));
        var neighbor = cells[1].Element(w + "r")!;
        neighbor.Element(w + "t")!.Value = "LINK Neighbor";
        neighbor.Remove();
        cells[1].Add(new XElement(w + "hyperlink", new XAttribute(r + "id", "rIdAdjacentCell"), neighbor));
        var relationships = XDocument.Parse(parts[relationshipsName]);
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdAdjacentCell"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
            new XAttribute("Target", neighborUri), new XAttribute("TargetMode", "External")));
        parts[relationshipsName] = relationships.ToString(SaveOptions.DisableFormatting);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var edge = Render(inset: 0);
            var inside = Render(inset: 160);
            var unlinked = Render(inset: 0, linkNeighbor: false);
            var edgeNote = edge.Annotations.Single(annotation => annotation.Destination.HasValue);
            var insideNote = inside.Annotations.Single(annotation => annotation.Destination.HasValue);
            var unlinkedNote = unlinked.Annotations.Single();
            var edgeLink = edge.Annotations.Single(annotation => annotation.Uri == neighborUri);
            var insideLink = inside.Annotations.Single(annotation => annotation.Uri == neighborUri);
            var edgeInk = DocxCommentsTests.ReadEmbeddedGlyphTextShows(edge, usePageCoordinates: true).ToArray();
            var insideInk = DocxCommentsTests.ReadEmbeddedGlyphTextShows(inside, usePageCoordinates: true).ToArray();
            var marker = edgeInk.Where(show => show.Text.Trim() == "1").OrderByDescending(show => show.Y).First();
            var label = edgeInk.Single(show => show.Text.Trim() == "LINK Neighbor");
            var controlLabel = insideInk.Single(show => show.Text.Trim() == "LINK Neighbor");
            TestAssert.Equal((controlLabel.X, controlLabel.Y), (label.X, label.Y));
            TestAssert.Equal(insideNote.Destination, edgeNote.Destination);
            TestAssert.True(edgeNote.Width > 0d && edgeNote.Height > 0d && edgeNote.X <= marker.X &&
                marker.X < edgeNote.X + edgeNote.Width, "The visible note marker must retain its note destination.");
            TestAssert.True(edgeLink.Width > 0d && edgeLink.Height > 0d && edgeLink.X <= label.X &&
                label.X < edgeLink.X + edgeLink.Width, "The neighboring label must retain its URI.");
            TestAssert.True(edgeNote.X + edgeNote.Width <= edgeLink.X + 0.001d,
                "The adjacent note and hyperlink must not compete for clicks at the cell boundary.");
            TestAssert.True(insideNote.X + insideNote.Width < insideLink.X && edgeNote.Width < insideNote.Width,
                "Moving the marker inward must retain the full note hitbox and keep the links disjoint.");

            TestAssert.Equal(edgeNote.Destination, unlinkedNote.Destination);
            TestAssert.True(Math.Abs(unlinkedNote.Width - insideNote.Width) <= 0.001d &&
                unlinkedNote.X + unlinkedNote.Width > edgeNote.X + edgeNote.Width,
                "A plain neighboring cell must retain the existing padding at that same note position.");
            var plainLabel = DocxCommentsTests.ReadEmbeddedGlyphTextShows(unlinked, usePageCoordinates: true)
                .Single(show => show.Text.Trim() == "LINK Neighbor");
            TestAssert.Equal((label.X, label.Y), (plainLabel.X, plainLabel.Y));

            foreach (var pair in new[] { AdjacentCellLinks.TextLinks, AdjacentCellLinks.NoteReferences })
            {
                var near = OrderedAnnotations(Render(inset: 0, pair: pair));
                var inward = OrderedAnnotations(Render(inset: 160, pair: pair));
                TestAssert.Equal(2, near.Length);
                TestAssert.Equal(2, inward.Length);
                TestAssert.True(near[0].X + near[0].Width <= near[1].X + 0.001d,
                    "Both clickable areas stay in their own cells.");
                TestAssert.True(inward[0].X + inward[0].Width < inward[1].X && near[0].Width < inward[0].Width,
                    "Padding for a link inside its own cell stays intact.");
                TestAssert.True(near.Select(link => (link.Destination, link.Uri))
                    .SequenceEqual(inward.Select(link => (link.Destination, link.Uri))),
                    "Moving the link within its cell preserves both targets.");
                if (pair == AdjacentCellLinks.TextLinks)
                {
                    TestAssert.Equal(leftUri, near[0].Uri);
                    TestAssert.Equal(neighborUri, near[1].Uri);
                }
                else
                {
                    TestAssert.True(near.All(link => link.Destination.HasValue) &&
                        near[0].Destination != near[1].Destination, "Both notes retain their distinct destinations.");
                }
            }

            static Lokad.OoxPdf.Pdf.PdfLinkAnnotation[] OrderedAnnotations(Lokad.OoxPdf.Pdf.PdfPage page) =>
                page.Annotations.OrderBy(annotation => annotation.X).ToArray();

            Lokad.OoxPdf.Pdf.PdfPage Render(int inset, bool linkNeighbor = true, AdjacentCellLinks pair = AdjacentCellLinks.Mixed)
            {
                indent.SetAttributeValue(w + "right", inset);
                var variant = new XDocument(document);
                var variantParts = new Dictionary<string, string>(parts);
                var paragraphs = variant.Descendants(w + "tc").Select(cell => cell.Element(w + "p")!).ToArray();
                var rightLink = paragraphs[1].Element(w + "hyperlink")!;
                if (!linkNeighbor)
                {
                    rightLink.ReplaceWith(rightLink.Elements().ToArray());
                }
                if (pair == AdjacentCellLinks.TextLinks)
                {
                    var leftRuns = paragraphs[0].Elements(w + "r").ToArray();
                    leftRuns[0].Element(w + "t")!.Value = "SOURCE LEFT";
                    leftRuns[0].ReplaceWith(new XElement(w + "hyperlink", new XAttribute(r + "id", "rIdLeftCell"), leftRuns[0]));
                    leftRuns[1].Remove();
                    var rels = XDocument.Parse(parts[relationshipsName]);
                    rels.Root!.Add(new XElement(rels.Root.Name.Namespace + "Relationship",
                        new XAttribute("Id", "rIdLeftCell"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                        new XAttribute("Target", leftUri), new XAttribute("TargetMode", "External")));
                    variantParts[relationshipsName] = rels.ToString(SaveOptions.DisableFormatting);
                }
                if (pair == AdjacentCellLinks.NoteReferences)
                {
                    var second = new XElement(paragraphs[0].Elements(w + "r").Last());
                    second.Element(w + "footnoteReference")!.SetAttributeValue(w + "id", "2");
                    rightLink.ReplaceWith(second, rightLink.Elements().ToArray());
                    const string notePart = "word/footnotes.xml";
                    var notes = XDocument.Parse(parts[notePart]);
                    var note = new XElement(notes.Descendants(w + "footnote").Single(n => (string?)n.Attribute(w + "id") == "1"));
                    note.SetAttributeValue(w + "id", "2");
                    note.Descendants(w + "t").Single().Value = " Public footnote 2 destination text.";
                    notes.Root!.Add(note);
                    variantParts[notePart] = notes.ToString(SaveOptions.DisableFormatting);
                }
                variantParts[documentName] = variant.ToString(SaveOptions.DisableFormatting);
                using var input = TestFixtures.CreateZipPackage(variantParts);
                var source = DocxTests.ReadDocx(input, mode);
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    private enum AdjacentCellLinks { Mixed, TextLinks, NoteReferences }

    private static DocxDocument ReadEqualLabelNotes(bool joined, bool superscript, OoxPdfDocxMarkupMode mode)
    {
        string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "Composition", "report.docx"));
        var parts = new Dictionary<string, byte[]>();
        using (var zip = ZipFile.OpenRead(input))
            foreach (var entry in zip.Entries)
            { using var stream = entry.Open(); using var bytes = new MemoryStream(); stream.CopyTo(bytes); parts.Add(entry.FullName, bytes.ToArray()); }
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XDocument Read(string name)
        { using var bytes = new MemoryStream(parts[name]); return XDocument.Load(bytes); }
        void Write(string name, XDocument xml) => parts[name] = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
        var document = Read("word/document.xml");
        var marker = document.Descendants(w + "footnoteReference").Single();
        var first = marker.Parent!;
        first.Remove();
        var picture = document.Descendants(w + "drawing").Single().Parent!;
        picture.AddBeforeSelf(first);
        var second = new XElement(w + "r", new XElement(w + "endnoteReference", new XAttribute(w + "id", "1")));
        if (superscript)
            foreach (var run in new[] { first, second }) run.AddFirst(new XElement(w + "rPr",
                new XElement(w + "vertAlign", new XAttribute(w + "val", "superscript"))));
        if (joined) first.Add(second.Elements().Where(child => child.Name != w + "rPr").Select(child => new XElement(child)));
        else first.AddAfterSelf(second);
        document.Descendants(w + "sectPr").Single().Add(new XElement(w + "endnotePr",
            new XElement(w + "numFmt", new XAttribute(w + "val", "decimal"))));
        Write("word/document.xml", document);
        var notes = Read("word/footnotes.xml");
        foreach (var node in notes.Descendants())
            if (node.Name.Namespace == w && node.Name.LocalName.StartsWith("footnote", StringComparison.Ordinal))
                node.Name = w + node.Name.LocalName.Replace("footnote", "endnote", StringComparison.Ordinal);
        Write("word/endnotes.xml", notes);
        var relationships = Read("word/_rels/document.xml.rels");
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdEqualEndnote"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"), new XAttribute("Target", "endnotes.xml")));
        Write("word/_rels/document.xml.rels", relationships);
        var types = Read("[Content_Types].xml");
        types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override", new XAttribute("PartName", "/word/endnotes.xml"),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml")));
        Write("[Content_Types].xml", types);
        string temporary = TestFixtures.WriteTempPackage(".docx", parts);
        try { return DocxTests.ReadDocx(temporary, mode); }
        finally { File.Delete(temporary); }
    }
}
