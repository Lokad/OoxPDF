using System.IO.Compression;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class PortableRenderingTests
{
    public static void PptxPhysicalTransformOffsetsKeepGroupPictureAndCaption()
    {
        const string name = "pptx-ladder-08-grouped-picture-caption.pptx";
        const string caption = "Public caption";
        PdfPage integer = RenderPptxTextFixture(name);
        PdfPage measured = RenderPptxTextFixture(name, slide =>
        {
            XElement group = slide.Descendants(PresentationNamespace + "grpSp").Single();
            XElement groupTransform = group.Element(PresentationNamespace + "grpSpPr")!.Element(DrawingNamespace + "xfrm")!;
            SetOffset(groupTransform.Element(DrawingNamespace + "off")!, "210pt", "1.75in");
            SetOffset(groupTransform.Element(DrawingNamespace + "chOff")!, "124pt", "96pt");
            SetOffset(ChildOffset("pic"), "5.08cm", "8pc");
            SetOffset(ChildOffset("sp"), "124pt", "14pi");

            XElement ChildOffset(string localName) => group.Elements(PresentationNamespace + localName).Single()
                .Element(PresentationNamespace + "spPr")!.Element(DrawingNamespace + "xfrm")!
                .Element(DrawingNamespace + "off")!;
        });

        TestAssert.Equal(integer.Content, measured.Content);
        ReadPaintedSourceLabel(measured, caption);
        TestAssert.Contains("/" + measured.Images.Single().ResourceName + " Do", measured.Content);
        PdfContentValidator.ValidatePage(measured, 0, default);
        TestAssert.Equal(-1588L, OoxUnits.ReadCoordinateEmus("-0.125pt"));

        static void SetOffset(XElement offset, string x, string y)
        {
            offset.SetAttributeValue("x", x);
            offset.SetAttributeValue("y", y);
        }
    }

    public static void PptxPhysicalTextInsetsKeepShapeAndTableLabels()
    {
        AssertInset("pptx-ladder-03-text-flow.pptx", "bodyPr", "tIns", "182880", "14.4pt", "First", "Second");
        AssertInset("pptx-ladder-10-cell-margins.pptx", "tcPr", "marL", "355600", "28pt", "Inset");

        static void AssertInset(string fixture, string owner, string name, string emu, string physical, params string[] labels)
        {
            PdfPage before = RenderPptxTextFixture(fixture);
            PdfPage after = RenderPptxTextFixture(fixture, slide =>
            {
                XElement properties = slide.Descendants(DrawingNamespace + owner)
                    .Single(item => (string?)item.Attribute(name) == emu);
                properties.SetAttributeValue(name, physical);
            });
            TestAssert.Equal(before.Content, after.Content);
            ReadPaintedSourceLabels(after, labels);
            PdfContentValidator.ValidatePage(after, 0, default);
        }
    }

    public static void PptxPhysicalTableGridDimensionsKeepColumnsRowsAndLabels()
    {
        const string fixture = "pptx-ladder-10-cell-margins.pptx";
        PdfPage integer = RenderPptxTextFixture(fixture);
        PdfPage physical = RenderPptxTextFixture(fixture, slide =>
        {
            slide.Descendants(DrawingNamespace + "gridCol").First().SetAttributeValue("w", "288pt");
            slide.Descendants(DrawingNamespace + "tr").Single().SetAttributeValue("h", "96pt");
        });

        TestAssert.Equal(integer.Content, physical.Content);
        ReadPaintedSourceLabels(physical, ["Default", "Inset"]);
        PdfContentValidator.ValidatePage(physical, 0, default);
    }

    public static void PptxWrappedSoftHyphenPaintsOnlyAtTheChosenBreak()
    {
        const string fixture = "pptx-ladder-04-soft-hyphen.pptx";
        PdfPage wide = RenderPptxTextFixture(fixture);
        var unbroken = ReadPaintedSourceLabel(wide, "softhyphen");
        TestAssert.True(unbroken.All(glyph => glyph.Origin.Y == unbroken[0].Origin.Y),
            "The original wide box retains one line without a painted soft hyphen.");

        PdfPage wrapped = Render();
        var lines = ReadPaintedSourceLabels(wrapped, ["soft-", "hyphen"]);
        TestAssert.True(lines[0].All(glyph => glyph.Origin.Y == lines[0][0].Origin.Y) &&
            lines[1].All(glyph => glyph.Origin.Y == lines[1][0].Origin.Y) &&
            lines[0][0].Origin.Y - lines[1][0].Origin.Y > 20d,
            "A wrapped soft hyphen paints at the end of the first line.");
        var literal = ReadPaintedSourceLabels(Render("soft-"), ["soft-", "hyphen"]);
        TestAssert.True(Math.Abs(lines[0][^1].Origin.X - literal[0][^1].Origin.X) < 0.1d &&
            Math.Abs(lines[1][0].Origin.X - literal[1][0].Origin.X) < 0.1d,
            "The hyphen and continuation use the same horizontal positions as the explicit control.");

        PdfPage manual = Render("soft\u00AD");
        TestAssert.Equal(Render("soft").Content, manual.Content);
        string noWrap = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(Render(noWrap: true)).Select(show => show.Text));
        TestAssert.Contains("soft", noWrap);
        TestAssert.DoesNotContain("-", noWrap);

        PdfPage Render(string? explicitBreakPrefix = null, bool noWrap = false) => RenderPptxTextFixture(fixture, slide =>
        {
            XElement shape = slide.Descendants(PresentationNamespace + "sp").Single();
            shape.Element(PresentationNamespace + "spPr")!.Element(DrawingNamespace + "xfrm")!
                .Element(DrawingNamespace + "ext")!.SetAttributeValue("cx", 96 * 12700);
            if (noWrap)
                shape.Descendants(DrawingNamespace + "bodyPr").Single().SetAttributeValue("wrap", "none");
            if (explicitBreakPrefix is null) return;

            XElement run = shape.Descendants(DrawingNamespace + "r").Single();
            var tail = new XElement(run);
            run.Element(DrawingNamespace + "t")!.Value = explicitBreakPrefix;
            tail.Element(DrawingNamespace + "t")!.Value = "hyphen";
            run.AddAfterSelf(new XElement(DrawingNamespace + "br"), tail);
        });
    }

    public static void PptxNoWrapTokenKeepsCompleteCaptionInClippedFrame()
    {
        const string fixture = "pptx-ladder-04-square-wrap-small-plain.pptx";
        const string caption = "Small plain wrapping text inside compact frame";
        PdfPage literal = Render("none");
        PdfPage padded = Render(" \tnone\n ");
        TestAssert.Equal(literal.Content, padded.Content);
        var glyphs = ReadPaintedSourceLabel(padded, caption);
        TestAssert.True(glyphs.All(glyph => glyph.Origin.Y == glyphs[0].Origin.Y) &&
            glyphs[^1].Ink.X > 172d, "The full caption paints on one line past the right edge of its shape.");

        PdfPage square = Render("square");
        TestAssert.Equal(square.Content, Render(null).Content);
        TestAssert.Equal(square.Content, Render("\u00A0none\u00A0").Content);
        ReadPaintedSourceLabel(square, "Small plain");
        string wrappedText = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(square).Select(show => show.Text));
        TestAssert.DoesNotContain("frame", wrappedText);

        static PdfPage Render(string? wrap) => RenderPptxTextFixture(fixture, slide =>
        {
            XElement shape = slide.Descendants(PresentationNamespace + "sp").Single();
            XElement extent = shape.Element(PresentationNamespace + "spPr")!.Element(DrawingNamespace + "xfrm")!
                .Element(DrawingNamespace + "ext")!;
            extent.SetAttributeValue("cx", 100 * 12700);
            extent.SetAttributeValue("cy", 26 * 12700);
            XElement body = shape.Descendants(DrawingNamespace + "bodyPr").Single();
            body.SetAttributeValue("vertOverflow", "clip");
            body.SetAttributeValue("wrap", wrap);
        });
    }

    public static void PptxInvalidParagraphLevelsKeepShapeAndCellContent()
    {
        foreach (bool table in new[] { false, true })
        {
            string witness = table ? "$120K" : "Hello";
            var firstLevel = RenderOptionalTextAttributes(witness, table);
            TestAssert.Equal(firstLevel.Content, RenderOptionalTextAttributes(witness, table, level: "unknown").Content);
            TestAssert.Equal(firstLevel.Content, RenderOptionalTextAttributes(witness, table, level: "2147483648").Content);

            var secondLevel = RenderOptionalTextAttributes(witness, table, level: "1");
            TestAssert.True(secondLevel.StartX > firstLevel.StartX + 7f,
                "The valid second-level paragraph style still indents the painted text.");
        }
    }

    public static void PptxInvalidCharacterSpacingKeepsInheritedSpacingAndContent()
    {
        foreach (bool table in new[] { false, true })
        {
            string witness = table ? "$120K" : "Hello";
            var inherited = RenderOptionalTextAttributes(witness, table, inheritedSpacing: "200");
            TestAssert.Equal(inherited.Content,
                RenderOptionalTextAttributes(witness, table, spacing: "", inheritedSpacing: "200").Content);
            var defaultSpacing = RenderOptionalTextAttributes(witness, table);
            TestAssert.True(inherited.GlyphOriginSpan > defaultSpacing.GlyphOriginSpan + 2f,
                "Valid inherited spacing still expands the authored glyph advances.");
            TestAssert.Equal(defaultSpacing.Content, RenderOptionalTextAttributes(witness, table, inheritedSpacing: "invalid").Content);
            TestAssert.Equal(defaultSpacing.Content,
                RenderOptionalTextAttributes(witness, table, spacing: "0", inheritedSpacing: "200").Content);

            var tightened = RenderOptionalTextAttributes(witness, table, spacing: "-125", inheritedSpacing: "200");
            TestAssert.True(tightened.GlyphOriginSpan < defaultSpacing.GlyphOriginSpan - 2f,
                "Valid signed direct spacing still tightens the authored glyph advances.");
        }
    }

    private static (string Content, float StartX, float GlyphOriginSpan) RenderOptionalTextAttributes(string witness, bool table,
        string? level = null, string? spacing = null, string? inheritedSpacing = null)
    {
        string fixture = table ? "pptx-ladder-10-composite-table-port.pptx" : "pptx-ladder-02-plain-text.pptx";
        PdfPage page = RenderPptxTextFixture(fixture, slide =>
        {
            XElement run = slide.Descendants(DrawingNamespace + "r").Single(item =>
                (string?)item.Element(DrawingNamespace + "t") == witness);
            XElement paragraph = run.Parent!;
            XElement? properties = paragraph.Element(DrawingNamespace + "pPr");
            if (properties is null)
            {
                properties = new XElement(DrawingNamespace + "pPr");
                paragraph.AddFirst(properties);
            }
            properties.SetAttributeValue("lvl", level);
            if (inheritedSpacing is not null)
                properties.Add(new XElement(DrawingNamespace + "defRPr", new XAttribute("spc", inheritedSpacing)));
            run.Element(DrawingNamespace + "rPr")!.SetAttributeValue("spc", spacing);
            paragraph.Parent!.Element(DrawingNamespace + "lstStyle")!
                .Add(new XElement(DrawingNamespace + "lvl2pPr", new XAttribute("marL", "101600")));
        });
        var glyphs = ReadPaintedSourceLabel(page, witness);
        TestAssert.Equal(witness.Length, glyphs.Count);
        return (page.Content, glyphs[0].Origin.X, glyphs[^1].Origin.X - glyphs[0].Origin.X);
    }

    private static PdfPage RenderPptxTextFixture(string fixture, Action<XDocument>? edit = null)
    {
        using FileStream source = File.OpenRead(Case(fixture));
        if (edit is null)
            return Render(source);

        using var bytes = new MemoryStream();
        source.CopyTo(bytes);
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string slidePath = "ppt/slides/slide1.xml";
            ZipArchiveEntry entry = archive.GetEntry(slidePath)!;
            XDocument slide;
            using (Stream part = entry.Open())
                slide = XDocument.Load(part);
            edit(slide);
            entry.Delete();
            using Stream output = archive.CreateEntry(slidePath).Open();
            slide.Save(output);
        }

        bytes.Position = 0;
        return Render(bytes);

        static PdfPage Render(Stream input)
        {
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = new PptxRenderer(new PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default)
                .ToBlockingEnumerable().Single();
            TestAssert.Equal(0, diagnostics.Count);
            return page;
        }
    }
}
