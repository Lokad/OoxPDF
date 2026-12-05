using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Security.Cryptography;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using System.Text;
using System.Xml.Linq;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTableMathTests
{
    public static void DocxWideBodyTableReportsOnlyOffPageEquationRulePaint()
    {
        const string diagnosticId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        const OoxPdfDocxMarkupMode final = OoxPdfDocxMarkupMode.Final;
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var source = Read(final, columnBreaks: 1, withFractions: true, fixedLayout: true);
        var clipped = Render(source, final, diagnostics.Add).Single();
        var warning = diagnostics.Single(item => item.Id == diagnosticId);
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Equal("/word/document.xml", warning.PartName);
        TestAssert.Equal<int?>(1, warning.PageIndex);
        TestAssert.Equal("Clipped", warning.Fallback);
        TestAssert.Contains("equation rule outside the PDF page horizontally", warning.Message);
        TestAssert.True(HasOverhangingCellClip(clipped), "The painted cell clip extends beyond the paper.");
        AssertRules(clipped, outside: true);

        var withoutSink = Render(source, final).Single();
        TestAssert.Equal(withoutSink.Content, clipped.Content);
        TestAssert.True(withoutSink.Annotations.SequenceEqual(clipped.Annotations), "Diagnostics preserve navigation.");

        diagnostics.Clear();
        var recovered = Render(Read(final, columnBreaks: 1, withFractions: true), final, diagnostics.Add).Single();
        TestAssert.True(!HasOverhangingCellClip(recovered), "Measured AutoFit content stays on the page.");
        AssertRules(recovered, outside: false);
        string text = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(recovered,
            usePageCoordinates: true, honorActualText: true).Select(show => show.Text));
        TestAssert.Contains("Accepted relationship", text);
        TestAssert.Contains("Observed series", text);
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "The complete AutoFit row does not warn.");

        var withinPaper = Render(Read(final, columnBreaks: 1, withFractions: true, width: 5400), final).Single();
        TestAssert.Equal(withinPaper.Content,
            Render(Read(final, columnBreaks: 1, withFractions: true, fixedLayout: true, width: 5400), final).Single().Content);
        var positioned = Render(Read(final, columnBreaks: 1, withFractions: true, positioned: true), final).Single();
        TestAssert.True(HasOverhangingCellClip(positioned), "A positioned table keeps its existing fallback.");

        foreach (var (mode, breaks) in new[] { (OoxPdfDocxMarkupMode.AllMarkup, 1), (final, 2) })
        {
            diagnostics.Clear();
            var pages = Render(Read(mode, breaks, withFractions: true), mode, diagnostics.Add);
            TestAssert.Equal(breaks, pages.Length);
            AssertRules(pages[^1], outside: false);
            TestAssert.True(diagnostics.All(item => item.Id != diagnosticId),
                "A row with both fraction rules on the physical page does not warn.");
        }

        diagnostics.Clear();
        var frameOnly = Render(Read(final, columnBreaks: 1, withFractions: false, fixedLayout: true), final, diagnostics.Add).Single();
        TestAssert.True(HasOverhangingCellClip(frameOnly), "The negative control keeps the oversized cell frame.");
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "An overhanging frame alone does not warn.");

        PdfPage[] Render(DocxDocument document, OoxPdfDocxMarkupMode mode, Action<OoxPdfDiagnostic>? sink = null)
        {
            var geometry = mode == final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, sink, default).ToBlockingEnumerable().ToArray();
        }

        static DocxDocument Read(OoxPdfDocxMarkupMode mode, int columnBreaks, bool withFractions,
            bool fixedLayout = false, int? width = null, bool positioned = false) =>
            DocxInlineCompositionTests.ReadMutation("Composition/composed-static-cell-report", mode, false, false, (xml, w, m) =>
            {
                var body = xml.Root!.Element(w + "body")!;
                var (table, section) = ConfigureWideTwoColumnTable(body, w, fixedLayout, width, positioned);
                if (fixedLayout && width is null) SetWideTableLabel(table, w, "Fits.");
                var cellParagraph = table.Elements(w + "tr").Last().Elements(w + "tc").Last().Element(w + "p")!;
                var fraction = cellParagraph.Element(m + "oMath")!;
                if (withFractions) cellParagraph.ReplaceNodes(new XElement(fraction), new XElement(fraction));
                else cellParagraph.ReplaceNodes(Run("Fits."));

                // A real comment on the lead paragraph exercises the Word-compatible review scale.
                body.ReplaceNodes(new XElement(w + "p", CommentMarker("commentRangeStart"), Run("Public calculation"),
                    CommentMarker("commentRangeEnd"), new XElement(w + "r", CommentMarker("commentReference"))),
                    new XElement(w + "p", new XElement(w + "r", Enumerable.Range(0, columnBreaks)
                        .Select(_ => new XElement(w + "br", new XAttribute(w + "type", "column"))))),
                    new XElement(w + "p", Run("Column content")), table, section);

                XElement Run(string text) => new(w + "r", new XElement(w + "t", text));
                XElement CommentMarker(string name) => new(w + name, new XAttribute(w + "id", "0"));
            });

        static void AssertRules(PdfPage page, bool outside)
        {
            var rules = DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true)
                .Where(frame => frame.Block.EndsWith(" re f", StringComparison.Ordinal) && frame.Transform.M31 > 0f)
                .Select(frame =>
                {
                    var fields = frame.Block.Split(' ');
                    double left = frame.Transform.M31 + Number(fields[0]) * frame.Transform.M11;
                    double width = Number(fields[2]) * frame.Transform.M11;
                    double height = Number(fields[3]) * frame.Transform.M22;
                    return (Left: left, Width: width, Height: height);
                })
                .Where(rule => rule.Width is > 8d and < 60d && rule.Height is > 0d and < 2d)
                .ToArray();
            TestAssert.Equal(2, rules.Length);
            TestAssert.True(rules.All(rule => outside ? rule.Left > page.Width + .01d :
                rule.Left >= 0d && rule.Left + rule.Width <= page.Width + .01d),
                "Both fraction rules are painted on their expected side of the physical edge.");
        }
    }

    public static void DocxWideBodyTableReportsOnlyOffPageInlinePicturePaint()
    {
        const string diagnosticId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var source = Read("right");
        PdfPage clipped = Render(source, diagnostics.Add);
        var warning = diagnostics.Single(item => item.Id == diagnosticId);
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Equal("/word/document.xml", warning.PartName);
        TestAssert.Equal<int?>(1, warning.PageIndex);
        TestAssert.Equal("Clipped", warning.Fallback);
        TestAssert.Contains("inline picture outside the PDF page horizontally", warning.Message);
        TestAssert.True(HasOverhangingCellClip(clipped), "The fixed row keeps its authored width.");
        var clippedPicture = AssertPng(clipped);
        TestAssert.True(clippedPicture.Transform.M31 > clipped.Width + .01d,
            "The native PNG is emitted wholly past the paper's right edge.");

        PdfPage withoutSink = Render(source, null);
        TestAssert.Equal(withoutSink.Content, clipped.Content);
        TestAssert.True(withoutSink.Images.Single().Image.HasIdenticalContent(clipped.Images.Single().Image),
            "The row warning preserves the PNG bytes.");
        TestAssert.True(clipped.Annotations.Any(annotation => annotation.Uri == "https://example.org/method") &&
            withoutSink.Annotations.SequenceEqual(clipped.Annotations), "The row warning preserves the existing link.");

        diagnostics.Clear();
        PdfPage fitting = Render(Read("left"), diagnostics.Add);
        var fittingPicture = AssertPng(fitting);
        TestAssert.Equal(clippedPicture.Clip, fittingPicture.Clip);
        TestAssert.True(fittingPicture.Transform.M31 >= fittingPicture.Clip.X &&
            fittingPicture.Transform.M31 + fittingPicture.Transform.M11 <= fitting.Width,
            "The same PNG fits inside the physical page in the same overhanging cell.");
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "The fitting picture does not warn.");

        diagnostics.Clear();
        PdfPage missing = Render(Read("right", missingPicture: true), diagnostics.Add);
        TestAssert.True(HasOverhangingCellClip(missing), "The missing picture keeps the overhanging cell frame.");
        TestAssert.Equal(0, missing.Images.Count);
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "The warning requires successful PNG paint.");

        PdfPage Render(DocxDocument document, Action<OoxPdfDiagnostic>? sink) =>
            renderer.RenderPagesAsync(document, sink, default).ToBlockingEnumerable().Single();

        static DocxNoteClippingTests.PhysicalPaintFrame AssertPng(PdfPage page)
        {
            var resource = page.Images.Single();
            TestAssert.Equal(180, resource.Image.Width);
            TestAssert.Equal(90, resource.Image.Height);
            var painted = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block == "/" + resource.ResourceName + " Do");
            TestAssert.Equal(36f, painted.Transform.M11);
            TestAssert.Equal(18f, painted.Transform.M22);
            TestAssert.True(painted.Transform.M32 >= painted.Clip.Y &&
                painted.Transform.M32 + painted.Transform.M22 <= painted.Clip.Y + painted.Clip.Height,
                "The image fits vertically inside the active cell and physical page clip.");
            return painted;
        }

        static DocxDocument Read(string alignment, bool missingPicture = false) =>
            DocxInlineCompositionTests.ReadMutation("Composition/composed-static-cell-report", mode, false, false, (xml, w, _) =>
            {
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var body = xml.Root!.Element(w + "body")!;
                var (table, section) = ConfigureWideTwoColumnTable(body, w, fixedLayout: true);
                SetWideTableLabel(table, w, "Fits.");
                var picture = body.Descendants(w + "r").Single(run => run.Element(w + "drawing") is not null);
                if (missingPicture)
                    picture.Descendants(a + "blip").Single().SetAttributeValue(r + "embed", "missing-image");
                var methodLink = body.Descendants(w + "hyperlink")
                    .Single(link => (string?)link.Attribute(r + "id") == "link" && link.Value == "public method notes");
                var cell = table.Elements(w + "tr").Last().Elements(w + "tc").Last();
                cell.Elements(w + "p").Last().ReplaceNodes(
                    new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", alignment))), picture);
                body.ReplaceNodes(new XElement(w + "p", methodLink),
                    new XElement(w + "p", new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", "column")))),
                    table, section);
            });
    }

    public static void DocxWideBodyTableReportsOffPageTextPaint()
    {
        const string diagnosticId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        const string label = "Accepted relationship";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var diagnostics = new List<OoxPdfDiagnostic>();
        DocxDocument source = Read(label);
        PdfPage clipped = Render(source, diagnostics.Add);
        TestAssert.True(HasOverhangingCellClip(clipped), "The fixed cell extends beyond the page.");
        var warning = diagnostics.Single(item => item.Id == diagnosticId);
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Equal("/word/document.xml", warning.PartName);
        TestAssert.Equal<int?>(1, warning.PageIndex);
        TestAssert.Equal("Clipped", warning.Fallback);
        TestAssert.Contains("text outside the PDF page horizontally", warning.Message);
        TestAssert.Contains(label, string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(clipped,
            usePageCoordinates: true, honorActualText: true).Select(show => show.Text)));

        PdfPage withoutSink = Render(source, null);
        TestAssert.Equal(withoutSink.Content, clipped.Content);
        TestAssert.True(clipped.Annotations.Any(annotation => annotation.Uri == "https://example.org/method") &&
            withoutSink.Annotations.SequenceEqual(clipped.Annotations), "Diagnostics preserve navigation.");

        diagnostics.Clear();
        PdfPage fitting = Render(Read("Fits."), diagnostics.Add);
        TestAssert.True(HasOverhangingCellClip(fitting), "The fitting label uses the same fixed grid.");
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "Fitting ink leaves the row warning clear.");

        diagnostics.Clear();
        PdfPage automatic = Render(Read(label, fixedLayout: false), diagnostics.Add);
        TestAssert.True(!HasOverhangingCellClip(automatic), "AutoFit keeps the label on the page.");
        TestAssert.True(diagnostics.All(item => item.Id != diagnosticId), "The recovered row has no clipping warning.");

        PdfPage Render(DocxDocument document, Action<OoxPdfDiagnostic>? sink) =>
            renderer.RenderPagesAsync(document, sink, default).ToBlockingEnumerable().Single();

        static DocxDocument Read(string text, bool fixedLayout = true) =>
            DocxInlineCompositionTests.ReadMutation("Composition/composed-static-cell-report", mode, false, false, (xml, w, _) =>
            {
                var body = xml.Root!.Element(w + "body")!;
                var (table, section) = ConfigureWideTwoColumnTable(body, w, fixedLayout);
                SetWideTableLabel(table, w, text);
                var methodLink = body.Descendants(w + "hyperlink").Single(link => link.Value == "public method notes");
                var trailingCell = table.Elements(w + "tr").Last().Elements(w + "tc").Last();
                trailingCell.Elements(w + "p").Last().ReplaceNodes(new XElement(w + "r", new XElement(w + "t", "Fits.")));
                var columnBreak = new XElement(w + "p", new XElement(w + "r",
                    new XElement(w + "br", new XAttribute(w + "type", "column"))));
                body.ReplaceNodes(new XElement(w + "p", methodLink), columnBreak, table, section);
            });
    }

    private static void SetWideTableLabel(XElement table, XNamespace w, string text) =>
        table.Element(w + "tr")!.Elements(w + "tc").Last().Descendants(w + "t").Single().Value = text;

    private static (XElement Table, XElement Section) ConfigureWideTwoColumnTable(XElement body, XNamespace w,
        bool fixedLayout, int? width = null, bool positioned = false)
    {
        var section = body.Element(w + "sectPr")!;
        section.Elements().Where(element => element.Name == w + "headerReference" ||
            element.Name == w + "footerReference").Remove();
        section.Add(new XElement(w + "cols", new XAttribute(w + "num", "2"),
            new XAttribute(w + "equalWidth", "1"), new XAttribute(w + "space", "720")));

        var table = body.Element(w + "tbl")!;
        var properties = table.Element(w + "tblPr")!;
        if (width is { } value) properties.Element(w + "tblW")!.SetAttributeValue(w + "w", value);
        if (fixedLayout)
        {
            properties.Element(w + "tblLayout")?.Remove();
            properties.Add(new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")));
        }
        if (positioned) properties.AddFirst(new XElement(w + "tblpPr", new XAttribute(w + "tblpX", "100")));
        return (table, section);
    }

    private static bool HasOverhangingCellClip(PdfPage page) => page.Content.Split('\n')
        .Where(line => line.TrimEnd('\r').EndsWith(" re W n", StringComparison.Ordinal))
        .Select(line => line.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        .Any(fields => fields.Length == 7 && Number(fields[0]) > page.Width / 2d &&
            Number(fields[0]) + Number(fields[2]) > page.Width + .01d);

    private static double Number(string value) => double.Parse(value, CultureInfo.InvariantCulture);

    public static void DocxZeroDxaPreferredTableWidthPreservesComposedFooter()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        const string part = "word/footer1.xml";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var automatic = renderer.RenderPagesAsync(Read("auto", "0"), diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        var zeroDiagnostics = new List<OoxPdfDiagnostic>();
        var zero = renderer.RenderPagesAsync(Read("dxa", "0"), zeroDiagnostics.Add, default).ToBlockingEnumerable().ToArray();

        TestAssert.True(automatic.Length >= 2, "The composed report exercises repeated footer content.");
        TestAssert.Equal(automatic.Length, zero.Length);
        TestAssert.True(diagnostics.SequenceEqual(zeroDiagnostics), "Zero width preserves automatic layout diagnostics.");

        for (int pageIndex = 0; pageIndex < automatic.Length; pageIndex++)
        {
            var expected = automatic[pageIndex];
            var actual = zero[pageIndex];
            string footerMath = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual,
                usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(show => show.Y < actual.Height / 5d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("ratetimeratetime", footerMath);
            TestAssert.True(DocxNoteClippingTests.ReadPhysicalPaintFrames(actual).Any(frame =>
                frame.Block.EndsWith(" Do", StringComparison.Ordinal) &&
                frame.Transform.M11 == 36f && frame.Transform.M22 == 18f &&
                frame.Transform.M32 < actual.Height / 5d &&
                frame.Transform.M31 >= frame.Clip.X && frame.Transform.M31 + 36f <= frame.Clip.X + frame.Clip.Width &&
                frame.Transform.M32 >= frame.Clip.Y && frame.Transform.M32 + 18f <= frame.Clip.Y + frame.Clip.Height),
                "The full-size footer picture remains inside the footer table's wide clip.");
            TestAssert.Equal(expected.Content, actual.Content);
            TestAssert.Equal(expected.Images.Count, actual.Images.Count);
            TestAssert.True(expected.Annotations.SequenceEqual(actual.Annotations),
                "Zero width preserves automatic layout links on their original pages.");
        }

        AssertWidth("dxa", "0", 0d, DocxTableWidthKind.Auto, null);
        AssertWidth(null, "0", 0d, DocxTableWidthKind.Auto, null);
        AssertWidth("dxa", "9360", 468d, DocxTableWidthKind.Dxa, 468d);
        AssertWidth("dxa", "0.001pt", 0d, DocxTableWidthKind.Dxa, 0d);
        AssertWidth("pct", "0", null, DocxTableWidthKind.Auto, null);
        AssertWidth("dxa", "0.00%", null, DocxTableWidthKind.Auto, null);
        AssertWidth("pct", "0.001%", null, DocxTableWidthKind.Percent, null);
        AssertWidth("pct", "4750", null, DocxTableWidthKind.Percent, null);
        AssertWidth("pct", "invalid", null, DocxTableWidthKind.Percent, null);

        void AssertWidth(string? type, string width, double? points, DocxTableWidthKind effectiveKind, double? effectivePoints)
        {
            var sourcePart = Read(type, width).EquationParts.Single(source => source.PartName == "/" + part);
            var table = sourcePart.BodyElements.OfType<DocxTableElement>().Single().Table;
            TestAssert.Equal(type, table.PreferredWidthType);
            TestAssert.Equal(width, table.PreferredWidthValue);
            TestAssert.Equal(points, table.PreferredWidthPoints);
            TestAssert.Equal((effectiveKind, effectivePoints), table.EffectivePreferredWidth);
        }

        static DocxDocument Read(string? type, string width) => DocxInlineCompositionTests.ReadMutation(
            "Composition/composed-static-cell-report", mode, false, false, (xml, w, _) =>
            {
                var preferredWidth = xml.Descendants(w + "tblPr").Single().Element(w + "tblW")!;
                preferredWidth.SetAttributeValue(w + "type", type);
                preferredWidth.SetAttributeValue(w + "w", width);
            }, partOverride: part);
    }

    public static void DocxPercentageTableWidthSpellingsKeepFormulasOnPaper()
    {
        foreach (string owner in new[] { "table", "cell", "table-style" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var numeric = Render(owner == "cell" ? "2500" : "4750", "pct", strict: false);
            AssertFormulaPaint(numeric);

            foreach (bool strict in new[] { false, true })
            foreach (string? type in new[] { "pct", "dxa", "auto", null })
            {
                var percent = Render(owner == "cell" ? "50%" : "95%", type, strict);
                TestAssert.True(numeric.Content == percent.Content && numeric.Annotations.SequenceEqual(percent.Annotations),
                    $"A percent literal keeps the numeric control's paint and links: {owner}/{mode}/{type ?? "implicit"}/strict={strict}.");
            }

            PdfPage Render(string width, string? type, bool strict)
            {
                var source = ReadWidthProbe(owner, mode, width, type, strict);
                AssertWidthTokens(source, owner, width, type, points: null, kind: DocxTableWidthKind.Percent);
                return RenderWidthProbe(source, mode);
            }
        }
    }

    public static void DocxPhysicalPreferredWidthsMatchTwipControls()
    {
        foreach (string owner in new[] { "table", "cell", "table-style" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var numeric = Render("4320", 216d);
            AssertFormulaPaint(numeric);

            string[] literals = owner == "table" && mode == OoxPdfDocxMarkupMode.Final
                ? ["216pt", "3in", "7.62cm", "76.2mm", "18pc", "18pi"] : ["3in"];
            foreach (string literal in literals)
            {
                AssertEquivalent(numeric, Render(literal, 216d), literal);
            }

            if (owner == "table" && mode == OoxPdfDocxMarkupMode.Final)
                AssertEquivalent(Render("4321", 216.05d), Render("216.025pt", 216.05d), "half a twip");

            foreach (bool strict in new[] { false, true })
            {
                var twips = Render("2880", 144d, strict: strict);
                AssertFormulaPaint(twips);
                string text = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(twips,
                    usePageCoordinates: true).Select(show => show.Text));
                TestAssert.Contains("Accepted", text);
                TestAssert.Contains("relationship", text);
                AssertEquivalent(twips, Render("2in", 144d, type: "pct", strict: strict), $"2in with pct, strict={strict}");
            }

            PdfPage Render(string width, double points, string type = "dxa", bool strict = false)
            {
                var source = ReadWidthProbe(owner, mode, width, type, strict);
                AssertWidthTokens(source, owner, width, type, points, DocxTableWidthKind.Dxa);
                return RenderWidthProbe(source, mode);
            }

            void AssertEquivalent(PdfPage expected, PdfPage actual, string literal)
            {
                TestAssert.True(expected.Content == actual.Content && expected.Annotations.SequenceEqual(actual.Annotations),
                    $"A physical width keeps the twip control's paint and links: {owner}/{mode}/{literal}.");
            }
        }

        foreach (string malformed in new[] { "3px", "badpt", "99999999999999999999999999999in" })
        {
            TestAssert.Throws<InvalidDataException>(() =>
                ReadWidthProbe("table", OoxPdfDocxMarkupMode.Final, malformed, "dxa", strict: false));
        }
    }

    public static void DocxPhysicalTableGridMarginsIndentAndRowHeightMatchTwips()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(fonts, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var numeric = Read(false);
            var physical = Read(true);
            var table = physical.Tables.Single();
            TestAssert.Equal(156d, table.ColumnWidthsPoints[0]);
            TestAssert.Equal(-18d, table.IndentPoints);
            TestAssert.Equal("-18pt", table.IndentValue);
            TestAssert.Equal(12d, table.Rows[0].Cells[0].Margins.LeftPoints);
            TestAssert.Equal(28d, table.Rows[0].HeightPoints);
            TestAssert.Equal("28pt", table.Rows[0].HeightValue);
            var expected = renderer.RenderPagesAsync(numeric, null, default).ToBlockingEnumerable().Single();
            var actual = renderer.RenderPagesAsync(physical, null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(expected.Content, actual.Content);

            DocxDocument Read(bool useUnits) => DocxInlineCompositionTests.ReadMutation(
                "docx-tables", mode, false, false, (xml, w, _) =>
                {
                    var source = xml.Descendants(w + "tbl").Single();
                    source.Descendants(w + "gridCol").First()
                        .SetAttributeValue(w + "w", useUnits ? "156pt" : "3120");
                    source.Element(w + "tblPr")!.Add(new XElement(w + "tblInd",
                        new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", useUnits ? "-18pt" : "-360")));
                    var row = source.Element(w + "tr")!;
                    var rowProperties = row.Element(w + "trPr");
                    if (rowProperties is null)
                    {
                        rowProperties = new XElement(w + "trPr");
                        row.AddFirst(rowProperties);
                    }
                    rowProperties.Add(new XElement(w + "trHeight", new XAttribute(w + "hRule", "exact"),
                        new XAttribute(w + "val", useUnits ? "28pt" : "560")));
                    row.Element(w + "tc")!.Element(w + "tcPr")!.Add(new XElement(w + "tcMar",
                        new XElement(w + "left", new XAttribute(w + "w", useUnits ? "12pt" : "240"))));
                });
        }
    }

    private static void AssertFormulaPaint(PdfPage page)
    {
        var glyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
            honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).ToArray();
        TestAssert.True(glyphs.Length > 0 && glyphs.All(show => show.X >= 0d && show.X < page.Width),
            "The numeric control places the equation glyphs on paper.");
        TestAssert.True(page.Annotations.Any(link => link.Destination.HasValue),
            "The source fixture must retain its formula navigation.");
    }

    private static PdfPage RenderWidthProbe(DocxDocument source, OoxPdfDocxMarkupMode mode) =>
        new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
            OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
            .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();

    private static void AssertWidthTokens(DocxDocument source, string owner, string value,
        string? type, double? points, DocxTableWidthKind kind)
    {
        var table = source.Tables[0];
        if (owner == "cell")
        {
            foreach (var cell in table.Rows.SelectMany(row => row.Cells))
            {
                AssertWidth(cell.PreferredWidthValue, cell.PreferredWidthType, cell.PreferredWidthPoints);
                TestAssert.Equal(kind, cell.PreferredWidthKind);
            }
        }
        else
        {
            AssertWidth(table.PreferredWidthValue, table.PreferredWidthType, table.PreferredWidthPoints);
            TestAssert.Equal(kind, table.EffectivePreferredWidth.Kind);
        }

        void AssertWidth(string? observedValue, string? observedType, double? observedPoints)
        {
            TestAssert.Equal(value, observedValue);
            TestAssert.Equal(type, observedType);
            TestAssert.Equal(points, observedPoints);
        }
    }

    private static DocxDocument ReadWidthProbe(string owner, OoxPdfDocxMarkupMode mode, string width, string? type, bool strict)
    {
        bool cellWidth = owner == "cell";
        bool styleWidth = owner == "table-style";
        return DocxInlineCompositionTests.ReadMutation("CompositionProbes/inline-math-navigation-cell",
            mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").First();
                var properties = table.Element(w + "tblPr")!;
                if (styleWidth)
                {
                    properties.Element(w + "tblStyle")?.Remove();
                    properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", "ProbeWidth")));
                    properties.Element(w + "tblW")!.Remove();
                }
                else if (cellWidth)
                {
                    foreach (var cell in table.Descendants(w + "tc"))
                    {
                        var cellProperties = cell.Element(w + "tcPr");
                        if (cellProperties is null)
                        {
                            cellProperties = new XElement(w + "tcPr");
                            cell.AddFirst(cellProperties);
                        }
                        cellProperties.Element(w + "tcW")?.Remove();
                        cellProperties.AddFirst(Width(w, "tcW", width, type));
                    }
                }
                else
                {
                    properties.Element(w + "tblW")!.ReplaceWith(Width(w, "tblW", width, type));
                }

                var columns = table.Element(w + "tblGrid")!.Elements(w + "gridCol").ToArray();
                columns[0].SetAttributeValue(w + "w", cellWidth ? "8400" : "12000");
                columns[1].SetAttributeValue(w + "w", cellWidth ? "600" : "12000");
                if (strict) UseStrictNamespace(xml, w);
            }, packageChange: styleWidth ? zip => SetWidthStyles(zip, width, type, strict) : null);
    }

    private static XElement Width(XNamespace w, string element, string value, string? type) =>
        new(w + element, new XAttribute(w + "w", value), type is null ? null : new XAttribute(w + "type", type));

    private static void UseStrictNamespace(XDocument document, XNamespace w) => document.Root!.ReplaceWith(
        XElement.Parse(document.Root.ToString(SaveOptions.DisableFormatting).Replace(w.NamespaceName,
            "http://purl.oclc.org/ooxml/wordprocessingml/main", StringComparison.Ordinal)));

    private static void SetWidthStyles(ZipArchive zip, string width, string? type, bool strict)
    {
        var entry = zip.GetEntry("word/styles.xml")!;
        XDocument document;
        using (var input = entry.Open()) document = XDocument.Load(input);
        XNamespace w = document.Root!.Name.Namespace;
        document.Root.Add(
            new XElement(w + "style", new XAttribute(w + "type", "table"), new XAttribute(w + "styleId", "ProbeWidthBase"),
                new XElement(w + "tblPr", Width(w, "tblW", "2600", "dxa"))),
            new XElement(w + "style", new XAttribute(w + "type", "table"), new XAttribute(w + "styleId", "ProbeWidth"),
                new XElement(w + "basedOn", new XAttribute(w + "val", "ProbeWidthBase")),
                new XElement(w + "tblPr", Width(w, "tblW", width, type))));
        if (strict) UseStrictNamespace(document, w);
        entry.Delete();
        using var output = zip.CreateEntry("word/styles.xml").Open();
        document.Save(output);
    }

    public static void DocxHorizontalCellDirectionSpellingsKeepMathAndNavigation()
    {
        foreach (var (fixture, part, body) in new[]
        {
            ("inline-math-navigation-cell", "word/document.xml", true),
            ("table-math-revision-header-row-ins", "word/header1.xml", false)
        })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var baseline = Render(null);
            int glyphs = CountEquationGlyphs(baseline.Pages);
            TestAssert.True(glyphs > 0, "The source fixture must paint its formulas.");
            int destinations = baseline.Pages.Sum(page => page.Annotations.Count(a => a.Destination.HasValue));
            TestAssert.True(!body || destinations > 0, "The body fixture must publish formula destinations.");
            foreach (string token in new[] { "lrTb", "tb", "lrTbV", "tbV", "tbRl", "TB", "LRTB" })
            {
                var actual = Render(token);
                bool rotated = token is "lrTbV" or "tbV";
                bool horizontal = token is "lrTb" or "tb" || rotated;
                string context = $"{fixture}/{mode}/{token}";
                TestAssert.Equal(body && (rotated || !horizontal), actual.Diagnostics.Contains("DOCX_TABLE_TEXT_DIRECTION"));
                TestAssert.Equal(!horizontal, actual.Diagnostics.Contains("DOCX_UNSUPPORTED_EQUATION"));
                if (!horizontal)
                {
                    TestAssert.True(CountEquationGlyphs(actual.Pages) < glyphs,
                        "Vertical and malformed values retain the equation fallback: " + context);
                    continue;
                }

                TestAssert.True(actual.Diagnostics.Where(id => id != "DOCX_TABLE_TEXT_DIRECTION").SequenceEqual(baseline.Diagnostics),
                    "Equivalent horizontal flow preserves the formula diagnostics: " + context);
                TestAssert.Equal(baseline.Pages.Length, actual.Pages.Length);
                foreach (var (expected, observed) in baseline.Pages.Zip(actual.Pages))
                {
                    TestAssert.True(string.Equals(expected.Content, observed.Content, StringComparison.Ordinal),
                        "Equivalent horizontal direction preserves paint: " + context);
                    TestAssert.True(expected.Annotations.SequenceEqual(observed.Annotations),
                        "Equivalent horizontal direction preserves annotation placement: " + context);
                }
            }

            (PdfPage[] Pages, List<string> Diagnostics) Render(string? direction)
            {
                var diagnostics = new List<string>();
                void Record(Lokad.OoxPdf.Diagnostics.OoxPdfDiagnostic diagnostic) => diagnostics.Add(diagnostic.Id);
                var source = DocxInlineCompositionTests.ReadMutation("CompositionProbes/" + fixture, mode, false, false,
                    (xml, w, m) =>
                    {
                        if (direction is null) return;
                        var cell = xml.Descendants(w + "tc").First(candidate => candidate.Descendants(m + "f").Any());
                        var properties = cell.Element(w + "tcPr");
                        if (properties is null)
                        {
                            properties = new XElement(w + "tcPr");
                            cell.AddFirst(properties);
                        }
                        var value = new XElement(w + "textDirection", new XAttribute(w + "val", direction));
                        var following = properties.Elements().FirstOrDefault(child => child.Name.LocalName is
                            "tcFitText" or "vAlign" or "hideMark" or "cellIns" or "cellDel" or "cellMerge" or "tcPrChange");
                        if (following is null) properties.Add(value);
                        else following.AddBeforeSelf(value);
                    }, partOverride: part, diagnosticSink: Record);
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                    mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                return (renderer.RenderPagesAsync(source, Record, default).ToBlockingEnumerable().ToArray(), diagnostics);
            }
        }

        static int CountEquationGlyphs(IEnumerable<PdfPage> pages) => pages.Sum(page =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Sum(show => show.Text.Length));
    }

    public static void DocxStaticDeclaredFramesMapCompleteSourceAndRetainUnknownFallbacks()
    {
        const double scale = .75d;
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        foreach (bool header in new[] { true, false })
        foreach (string declaredRule in new[] { "atLeast", "exact" })
        foreach (double minimum in new[] { 0d, 8d, 20d, 40d })
        {
            if (declaredRule == "exact" && minimum == 0d) continue;
            var first = DocxTests.CreateDocxLayoutParagraph("First static row.", 10d, minimum) with
            { Spacing = DocxParagraphSpacing.Empty with { LineRuleValue = declaredRule } };
            var last = first with { Runs = [first.Runs[0] with { Text = "Last static row." }] };
            var blocks = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(first, last) };
            var document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]) with
            {
                PageSettings = DocxPageSettings.Empty with
                {
                    HeaderDistancePoints = 12d, FooterDistancePoints = 12d,
                    HeaderBodyElementsByType = header ? blocks : new Dictionary<string, IReadOnlyList<DocxBodyElement>>(),
                    FooterBodyElementsByType = header ? new Dictionary<string, IReadOnlyList<DocxBodyElement>>() : blocks
                }
            };
            DocxLayout Layout(DocxDocument source, double factor) => new DocxLayoutEngine(
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, factor).Create(source,
                    new DocxRenderer.ScaledDocxTextMeasurer(measurer, factor, factor), default, measurer);
            var design = Layout(document, 1d).Pages.Single();
            var mapped = Layout(document, scale).Pages.Single();
            TestAssert.Equal(2, mapped.StaticTextLines.Count);
            foreach (var pair in design.StaticTextLines.Zip(mapped.StaticTextLines))
            {
                TestAssert.True(pair.Second.StaticStoryUsesPhysicalY && ReferenceEquals(pair.First.SourceParagraph, pair.Second.SourceParagraph),
                    "A complete declared-height story retains its measured source owner when mapped.");
                if (minimum > 0d && declaredRule == "atLeast") // Minimum frames also own the measured strut.
                    TestAssert.True(pair.First.OccupiedLineBox is { } measured && pair.Second.OccupiedLineBox is { } placed &&
                        Math.Abs(placed.Height - measured.Height * scale) < 1e-9 &&
                        Math.Abs(placed.BaselineInset - measured.BaselineInset * scale) < 1e-9,
                        "The measured declared minimum frame is retained for footer admission and mapped once for painting.");
                TestAssert.True(Math.Abs(pair.Second.BaselineY - mapped.Height / 2d -
                    (pair.First.BaselineY - design.Height / 2d) * scale) < 1e-9 &&
                    Math.Abs(pair.Second.LineHeight!.Value - pair.First.LineHeight!.Value * scale) < 1e-9,
                    "Declared advances and baselines share the existing complete-frame transform exactly once.");
            }
            foreach (string rule in new[] { "exact", "future" })
            {
                blocks["default"] = DocxTests.CreateParagraphBlocks(first with
                {
                    LineSpacingPoints = rule == "exact" ? 0d : minimum,
                    Spacing = first.Spacing with { LineRuleValue = rule }
                });
                TestAssert.True(Layout(document, scale).Pages.Single().StaticTextLines.All(line => !line.StaticStoryUsesPhysicalY),
                    "Unresolved zero fixed-height and unknown line rules retain their coordinate fallback.");
            }
        }
    }

    public static void DocxTableMathOrderedFramesMatchIndependentBorderClearance()
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc")))
            TestAssert.Skip("Installed Cambria Math is required for the independent bordered controls.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "math-note-border-office-baselines.json")));
        foreach (var row in references.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            if (!id.EndsWith("-baseline", StringComparison.Ordinal)) continue;
            string input = Path.Combine(cases, id + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            bool review = row.GetProperty("Mode").GetString() == "all-word-compatible";
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var renderer = new DocxRenderer(null, mode, review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            (double Math, double Plain) Gaps(string path)
            {
                var table = renderer.InspectLayout(DocxTests.ReadDocx(path, mode)).Pages.Single().Items.Single(item => item.Kind == "TableRow");
                double top = table.Y + table.Height;
                return (top - table.TextLines!.Single(line => line.TextLength == 1).Y,
                    top - table.TextLines!.Single(line => line.TextLength > 1).Y);
            }
            var gap = Gaps(input);
            TestAssert.True(Math.Abs(gap.Math - row.GetProperty("MarkerBelowTop").GetDouble()) < .25d,
                $"The ordered math frame must retain Word's border clearance: {id}/{mode}/gap={gap.Math}.");
            TestAssert.True(Math.Abs(gap.Plain - row.GetProperty("PlainPeerBelowTop").GetDouble()) < .25d,
                "The ordinary peer retains its independently qualified nominal-inset conversion.");
            var superscript = Gaps(Path.Combine(cases, id.Replace("-baseline", "-superscript", StringComparison.Ordinal) + ".docx"));
            TestAssert.True(Math.Abs(superscript.Math - gap.Math) < .000001d,
                "Changing only the note script must preserve the fraction's baseline frame.");
        }
    }

    public static void DocxTableMathNaturalParagraphFramesMatchIndependentTableOrigins()
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc")))
            TestAssert.Skip("Installed Cambria Math is required for the independent mixed-flow table controls.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "table-flow-frame-office-baselines.json")));
        foreach (var row in references.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            string source = Path.Combine(cases, id + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))));
            bool review = row.GetProperty("Mode").GetString() == "all-word-compatible";
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var renderer = new DocxRenderer(null, mode, review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var page = renderer.InspectLayout(DocxTests.ReadDocx(source, mode)).Pages.Single();
            double leading = page.Items.Single(item => item.Kind == "TextLine" && item.SourceBlockIndex == 0).Y;
            var table = page.TableRows.Single();
            double delta = leading - table.Y - table.Height - row.GetProperty("LeadingToTableTop").GetDouble();
            TestAssert.True(Math.Abs(delta) < .4d,
                $"Adding natural cell paragraphs must preserve the admitted table origin: {id}/{mode} delta={delta}.");
        }
    }

    public static void DocxTableMathStandaloneMatchesIndependentCellBaselineTransitions()
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc")))
            TestAssert.Skip("Installed Cambria Math is required for the independent cell baseline controls.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "math-cell-frame-office-baselines.json")));
        foreach (var row in references.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            string source = Path.Combine(cases, id + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))));
            bool review = row.GetProperty("Mode").GetString() == "all-word-compatible";
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var renderer = new DocxRenderer(null, mode, review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var page = renderer.InspectLayout(DocxTests.ReadDocx(source, mode)).Pages.Single();
            double leading = page.Items.Single(item => item.Kind == "TextLine" && item.SourceBlockIndex == 0).Y;
            double rightCellX = page.TableRows.Single().Cells[1].X;
            double equation = page.Items.Single(item => item.Kind == "TableRow").TextLines!
                .Single(line => line.X > rightCellX && line.SourceParagraphIndex == row.GetProperty("ParagraphIndex").GetInt32()).Y;
            double delta = leading - equation - row.GetProperty("LeadingToMathBaseline").GetDouble();
            TestAssert.True(Math.Abs(delta) < .4d,
                $"An isolated equation must share the cell's baseline transition: {id}/{mode} delta={delta}.");
        }
    }

    public static void DocxTableMathCandidatesShareStandalonePolicyAndKeepUnsupportedOwners()
    {
        var (paragraph, _) = Prepared(20d);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var row = new DocxTableRow([cell], null);
        DocxDocument Document(DocxTableRow candidate) => TableDocument(candidate);
        foreach (DocxTableRow supported in new[] { row,
            row with { HeightPoints = 12d, HeightRuleValue = "exact" },
            row with { HeightPoints = 50d, HeightRuleValue = "atLeast" },
            row with { HeightPoints = 50d, HeightValue = "1000" },
            row with { HeightPoints = 0d, HeightRuleValue = "exact" } })
            TestAssert.True(ReferenceEquals(paragraph, DocxMathParagraphPolicy.EnumeratePreparationCandidates(Document(supported), CancellationToken.None)
                .Single(source => source.Equations.Count != 0)),
                "Resolved cell frames retain the same source paragraph identity as prepared math.");
        foreach (DocxTableRow unsupported in new[]
        {
            row with { HeightPoints = 12d, HeightRuleValue = "unknown" },
            row with { HeightPoints = -12d, HeightRuleValue = "exact" },
            row with { HeightPoints = double.PositiveInfinity, HeightRuleValue = "exact" },
            row with { HeightValue = "bad", HeightRuleValue = "exact" },
            row with { HeightRuleValue = "exact" },
            row with { Cells = [cell with { HasVerticalMerge = true }] },
            row with { Cells = [cell with { FitText = true }] },
            row with { Cells = [cell with { TextDirectionValue = "tbRl" }] },
            row with { Cells = [cell with { BodyElements = [new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, null, null)] }] }
        })
            TestAssert.Equal(0, DocxMathParagraphPolicy.EnumeratePreparationCandidates(Document(unsupported), CancellationToken.None)
                .Count(source => source.Equations.Count != 0));
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() =>
            DocxMathParagraphPolicy.EnumeratePreparationCandidates(Document(row), cancelled.Token).ToArray());
    }

    public static void DocxTableMathIsolatedInlineSharesStandaloneAdvanceAndSourceIdentity()
    {
        var (display, prepared) = Prepared(24d);
        DocxEquation equation = prepared.Equation with { Display = false };
        DocxParagraph paragraph = display with { Equations = [equation] };
        TestAssert.True(ReferenceEquals(equation, DocxMathParagraphPolicy.GetStandaloneRow(paragraph)) &&
            DocxMathParagraphPolicy.GetInlineRow(paragraph) is null, "A sole equation has one standalone owner.");
        foreach (DocxTextAlignment alignment in new[] { DocxTextAlignment.Left, DocxTextAlignment.Center, DocxTextAlignment.Right })
        {
            DocxParagraph source = paragraph with { Alignment = alignment };
            var cell = new DocxTableCell([source], null, null, null, null, [], DocxTableCellMargins.Empty);
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(TableDocument(new DocxTableRow([cell], null)), new DocxTests.FamilyWidthTextMeasurer(), default,
                    mathEquations: new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                    { [source.Equations.Single()] = prepared with { Equation = equation } });
            var row = layout.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            var line = row.Cells.Single().TextLines.Single();
            TestAssert.True(line.Math is { } math && ReferenceEquals(math.Equation, equation) && !math.Equation.Display &&
                !line.IsInlineMath && line.Segments.Count == 0 && line.X > row.Cells[0].X + 20d,
                "Office centers isolated inline math in the existing standalone frame, independent of paragraph alignment.");
            TestAssert.True(row.Height >= 24d, "The measured cell reserves the complete standalone advance.");
        }
        TestAssert.True(DocxMathParagraphPolicy.GetStandaloneRow(paragraph with { Equations = [equation, equation] }) is null &&
            DocxMathParagraphPolicy.GetStandaloneRow(paragraph with { Runs = [new DocxTextRun("Public", 10d, null, false, false, false, null, null)] }) is null,
            "Multiple equations and visible prose retain their separate semantic ownership.");
    }

    public static void DocxTableZeroExactHeightRetainsTheNaturalContentFrame()
    {
        foreach (bool bordered in new[] { false, true })
        {
            DocxParagraph paragraph = DocxTests.CreateDocxLayoutParagraph("Public cell.", 10d, 12d);
            var cell = new DocxTableCell([paragraph], null, null, null, null,
                bordered ? [new DocxTableCellBorder("bottom", "single", "243042", "4")] : [], DocxTableCellMargins.Empty);
            DocxLayout Layout(string rule)
            {
                DocxDocument source = TableDocument(new DocxTableRow([cell], 0d) { HeightRuleValue = rule });
                return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .Create(source, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
            }
            DocxLayout exact = Layout("exact"), minimum = Layout("atLeast");
            var exactRow = exact.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            var naturalRow = minimum.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.True(exactRow.Height >= 12d && Math.Abs(exactRow.Height - naturalRow.Height) < .000001,
                "Zero exact height uses natural content, including its visible border, rather than a one-point clip.");
            double afterExact = exact.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
            double afterNatural = minimum.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
            TestAssert.True(Math.Abs(afterExact - afterNatural) < .000001,
                "Following flow must use the same natural zero-height frame.");
        }
    }

    public static void DocxTableMathMeasurementMemoAndFollowingFlowUseOneBoxAdvance()
    {
        var (paragraph, math) = Prepared(20d);
        DocxParagraph following = DocxTests.CreateDocxLayoutParagraph("Following cell.", 10d, 10d);
        var cell = new DocxTableCell([paragraph, following], null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxDocument document = TableDocument(new DocxTableRow([cell], null));
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        DocxLayout Layout(double height) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, measurer, CancellationToken.None, mathEquations:
                new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                { [paragraph.Equations.Single()] = math with { LineHeight = height } });
        DocxLayout first = Layout(20d), expanded = Layout(30d);
        var a = first.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        var b = expanded.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.True(Math.Abs(b.Height - a.Height - 10d) < .000001,
            "The row must reserve the same extra math advance that cell placement consumes.");
        var originalLines = a.Cells.Single().TextLines;
        var expandedLines = b.Cells.Single().TextLines;
        TestAssert.True(originalLines[0].Math is { } prepared && ReferenceEquals(prepared.Box, math.Box) &&
            prepared.LineHeight == 20d && originalLines[0].Segments.Count == 0,
            "A math line carries the prepared box, not a duplicate prose encoding.");
        TestAssert.True(Math.Abs(originalLines[0].BaselineY - expandedLines[0].BaselineY) < .000001 &&
            Math.Abs(originalLines[1].BaselineY - expandedLines[1].BaselineY - 10d) < .000001,
            "Changing only occupied math height preserves its baseline and shifts following cell prose.");
        double afterA = first.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
        double afterB = expanded.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
        TestAssert.True(Math.Abs(afterA - afterB - 10d) < .000001,
            "Following body flow must observe the same measured row extent, including a fresh memo per layout.");
    }

    public static void DocxTableMathKeepEstimateUsesThePreparedFirstRowExtent()
    {
        var (paragraph, math) = Prepared(15d);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxDocument source = TableDocument(new DocxTableRow([cell], null));
        DocxParagraph filler = DocxTests.CreateDocxLayoutParagraph("Fill", 10d, 30d);
        DocxParagraph keep = DocxTests.CreateDocxLayoutParagraph("Keep", 10d, 10d,
            DocxParagraphKeepRules.Empty with { KeepNext = true });
        var table = source.BodyElements.OfType<DocxTableElement>().Single();
        DocxDocument document = source with { PageHeightPoints = 80d,
            BodyElements = [new DocxParagraphElement(filler), new DocxParagraphElement(keep), table] };
        foreach ((double height, int pages) in new[] { (15d, 1), (25d, 2) })
        {
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None,
                    mathEquations: new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                    { [paragraph.Equations.Single()] = math with { LineHeight = height } });
            TestAssert.Equal(pages, layout.Pages.Count);
            var tablePage = layout.Pages.Single(page => page.Items.OfType<DocxTableRowLayout>().Any());
            TestAssert.True(tablePage.Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "Keep"),
                "Keep-with-next and math row placement must move as the same measured block.");
        }
    }

    public static void DocxTableMathInlineMeasurementAndWrappingRetainSourceOwnership()
    {
        var (display, prepared) = Prepared(24d);
        DocxTextRun before = new("Before ", 10d, null, false, false, false, null, "TestFont");
        DocxTextRun after = before with { Text = " after public equation with more prose." };
        DocxEquation equation = prepared.Equation with { Display = false, SourceRunIndex = 1 };
        DocxParagraph paragraph = display with { Runs = [before, after], Equations = [equation] };
        var math = prepared with { Equation = equation };
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var document = TableDocument(new DocxTableRow([cell], null));
        TestAssert.True(ReferenceEquals(paragraph, DocxMathParagraphPolicy.EnumeratePreparationCandidates(document, default)
            .Single(source => source.Equations.Count != 0)), "Inline cells share the body semantic owner policy.");
        DocxLayout Layout(double height) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default, mathEquations:
                new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                { [paragraph.Equations.Single()] = math with { LineHeight = height } });
        DocxLayout initial = Layout(24d), expanded = Layout(34d);
        var a = initial.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        var b = expanded.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        var lines = a.Cells.Single().TextLines;
        TestAssert.True(lines.Count > 1 && lines.Count(line => line.Math is not null) == 1 &&
            lines[0].IsInlineMath && lines[0].InlineMathOffsetX > 0d,
            "A complete box stays at its source boundary while its following prose wraps.");
        string prose = string.Concat(lines.Select(line => line.Text));
        TestAssert.True(!prose.Contains('\u200B') && new[] { "Before", "after", "public", "equation", "with", "more", "prose." }
            .All(word => prose.Contains(word, StringComparison.Ordinal)), "Every public prose word survives without layout markers.");
        TestAssert.True(Math.Abs(b.Height - a.Height - 10d) < .000001,
            "Cell measurement reserves exactly the extra descent consumed by inline placement.");
        double afterA = initial.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
        double afterB = expanded.Pages[0].Items.OfType<DocxTextLineLayout>().Single().BaselineY;
        TestAssert.True(Math.Abs(afterA - afterB - 10d) < .000001, "Following body flow shares the measured row advance.");
        TestAssert.Equal(before.Text + after.Text, string.Concat(paragraph.Runs.Select(run => run.Text)));
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), cancelled.Token,
                mathEquations: new Dictionary<DocxEquation, DocxPreparedMathParagraph> { [paragraph.Equations.Single()] = math }));
    }

    public static void DocxTableMathInlineUnfitBoxesPreserveOrdinaryRowSplitting()
    {
        var (display, prepared) = Prepared(24d);
        DocxTextRun run = new(string.Join(" ", Enumerable.Repeat("Public prose", 20)), 10d, null, false, false, false, null, "TestFont");
        DocxEquation equation = prepared.Equation with { Display = false, SourceRunIndex = 1 };
        DocxParagraph paragraph = display with { Runs = [run], Equations = [equation] };
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxDocument source = TableDocument(new DocxTableRow([cell], 150d) { HeightRuleValue = "exact" }) with { PageHeightPoints = 100d };
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        DocxLayout plain = engine.Create(source, measurer, default);
        DocxLayout fallback = engine.Create(source, measurer, default, mathEquations:
            new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
            { [paragraph.Equations.Single()] = prepared with { Equation = equation, Box = prepared.Box with { Width = 1000d } } });
        TestAssert.Equal(plain.Pages.Count, fallback.Pages.Count);
        var ordinaryRows = plain.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
        var fallbackRows = fallback.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
        TestAssert.True(ordinaryRows.Length > 1, "This control must exercise actual row fragments across pages.");
        TestAssert.Equal(ordinaryRows.Length, fallbackRows.Length);
        for (int index = 0; index < ordinaryRows.Length; index++)
        {
            TestAssert.True(Math.Abs(ordinaryRows[index].Height - fallbackRows[index].Height) < .000001,
                "An unpainted prepared box cannot make an otherwise splittable prose row atomic.");
            TestAssert.True(fallbackRows[index].Cells.SelectMany(c => c.TextLines).All(line => line.Math is null),
                "An unfit equation retains the whole fallback.");
        }
    }

    public static void DocxStaticMathFramesSharePreparedAdvanceAndFooterBlockTranslation()
    {
        var (paragraph, math) = Prepared(20d);
        DocxParagraph following = DocxTests.CreateDocxLayoutParagraph("Following static prose.", 10d, 10d);
        var sources = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(paragraph, following) };
        foreach (bool header in new[] { true, false })
        {
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderDistancePoints = 12d, FooterDistancePoints = 12d,
                HeaderBodyElementsByType = header ? sources : new Dictionary<string, IReadOnlyList<DocxBodyElement>>(),
                FooterBodyElementsByType = header ? new Dictionary<string, IReadOnlyList<DocxBodyElement>>() : sources
            };
            DocxDocument document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]) with { PageSettings = settings };
            DocxLayout Layout(double height) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default, mathEquations:
                    new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance) { [paragraph.Equations.Single()] = math with { LineHeight = height } });
            DocxLayout initial = Layout(20d), expanded = Layout(30d);
            var a = initial.Pages.Single().StaticTextLines; var z = expanded.Pages.Single().StaticTextLines;
            TestAssert.Equal(2, a.Count); TestAssert.Equal(2, z.Count);
            TestAssert.True(a[0].Math is { } prepared && ReferenceEquals(prepared.Equation, math.Equation) && a[0].Story is not null,
                "Static math retains the original prepared source and selected story carrier.");
            if (header)
                TestAssert.True(Math.Abs(a[1].BaselineY - z[1].BaselineY - 10d) < .000001 &&
                    Math.Abs(initial.HeaderContentBottomByPage[0] - expanded.HeaderContentBottomByPage[0] - 10d) < .000001,
                    "Header math reserves the same extra advance in following prose and the body keep-out edge.");
            else
                TestAssert.True(Math.Abs(a[1].BaselineY - z[1].BaselineY) < .000001 &&
                    Math.Abs(z[0].BaselineY - a[0].BaselineY - 10d) < .000001 &&
                    Math.Abs(expanded.FooterContentTopByPage[0] - initial.FooterContentTopByPage[0] - 10d) < .000001,
                    "Footer translation anchors its following prose while growing math and the body keep-out edge upward.");
        }
    }

    public static void DocxStaticFrameMappingKeepsFooterAnchoredAndUsesOneHeaderAdvance()
    {
        const double scale = .75d;
        var (paragraph, prepared) = Prepared(20d);
        DocxParagraph following = DocxTests.CreateDocxLayoutParagraph("Following static prose.", 10d, 10d) with { LineSpacingPoints = null };
        var blocks = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(paragraph, following) };
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        foreach (bool header in new[] { true, false })
        {
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderDistancePoints = 12d, FooterDistancePoints = 12d,
                HeaderBodyElementsByType = header ? blocks : new Dictionary<string, IReadOnlyList<DocxBodyElement>>(),
                FooterBodyElementsByType = header ? new Dictionary<string, IReadOnlyList<DocxBodyElement>>() : blocks
            };
            DocxDocument document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]) with { PageSettings = settings };
            DocxLayout Layout(double height) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, scale)
                .Create(document, new DocxRenderer.ScaledDocxTextMeasurer(measurer, scale, scale), default, measurer,
                    mathEquations: new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance)
                    { [paragraph.Equations.Single()] = prepared with { LineHeight = height } });
            DocxLayout a = Layout(20d), z = Layout(30d);
            var first = a.Pages.Single().StaticTextLines; var expanded = z.Pages.Single().StaticTextLines;
            TestAssert.True(first.Count == 2 && first.All(line => line.StaticStoryUsesPhysicalY) &&
                first[0].Math is { } math && ReferenceEquals(math.Equation, prepared.Equation),
                "A complete natural static source maps one original prepared equation and its prose.");
            if (header)
                TestAssert.True(Math.Abs(first[1].BaselineY - expanded[1].BaselineY - 7.5d) < .000001 &&
                    Math.Abs(a.HeaderContentBottomByPage[0] - z.HeaderContentBottomByPage[0] - 7.5d) < .000001,
                    "The same seven-and-a-half-point growth moves following prose and the body keep-out edge.");
            else
                TestAssert.True(Math.Abs(first[1].BaselineY - expanded[1].BaselineY) < .000001 &&
                    Math.Abs(expanded[0].BaselineY - first[0].BaselineY - 7.5d) < .000001 &&
                    Math.Abs(z.FooterContentTopByPage[0] - a.FooterContentTopByPage[0] - 7.5d) < .000001,
                    "Footer growth moves upward, preserving its trailing prose and source-bound frame edge.");
        }
    }

    public static void DocxStaticFrameMappingRetainsIncompleteAndDeclaredSourceFallbacks()
    {
        var (paragraph, prepared) = Prepared(20d);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        foreach (string guard in new[] { "field", "unresolved-field", "declared", "table-first", "missing-metrics", "unprepared-math" })
        {
            DocxParagraph footer = DocxTests.CreateDocxLayoutParagraph(guard switch
            {
                "field" => "{PAGE}",
                "unresolved-field" => "Page: {PAGE}",
                _ => "Public footer."
            }, 10d, 10d);
            if (guard != "declared") footer = footer with { LineSpacingPoints = null };
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(paragraph) },
                FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(footer) }
            };
            var cell = new DocxTableCell([footer], null, null, null, null, [], DocxTableCellMargins.Empty);
            DocxDocument document = guard == "table-first" ? TableDocument(new DocxTableRow([cell], null)) :
                DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]);
            document = document with { PageSettings = settings };
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, .75d)
                .Create(document, new DocxRenderer.ScaledDocxTextMeasurer(measurer, .75d, .75d), default,
                    guard == "missing-metrics" ? null : measurer,
                    mathEquations: guard == "unprepared-math" ? null :
                        new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance) { [paragraph.Equations.Single()] = prepared });
            TestAssert.True(layout.Pages.SelectMany(page => page.StaticTextLines)
                .All(line => line.StaticStoryUsesPhysicalY == (guard switch
                {
                    "field" or "table-first" => true,
                    "unresolved-field" or "declared" => line.Story?.Kind == DocxStoryKind.Header,
                    "unprepared-math" => line.Story?.Kind == DocxStoryKind.Footer,
                    _ => false
                })),
                "Each story retains its source fallback and unresolved metrics retain the common fallback: " + guard);
            if (guard == "field")
                TestAssert.Equal("1", layout.Pages.Single().StaticTextLines.Single(line => line.Story?.Kind == DocxStoryKind.Footer).Text);
        }
    }

    public static void DocxStaticFrameMappingSeparatesAlignmentFromPlainContentOwnership()
    {
        DocxParagraph source = DocxTests.CreateDocxLayoutParagraph("Public static prose.", 10d, 10d) with { LineSpacingPoints = null };
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        var positions = new List<double>();
        foreach (DocxTextAlignment alignment in new[] { DocxTextAlignment.Left, DocxTextAlignment.Center, DocxTextAlignment.Right, DocxTextAlignment.Justified })
        {
            DocxParagraph paragraph = source with { Alignment = alignment };
            TestAssert.True(DocxPlainBodyFrame.HasPlainTextContent(paragraph), "Alignment does not change plain content ownership.");
            TestAssert.Equal(alignment == DocxTextAlignment.Left, DocxPlainBodyFrame.IsPlainParagraph(paragraph));
            DocxPageSettings settings = DocxPageSettings.Empty with
            { HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(paragraph) } };
            DocxDocument document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]) with { PageSettings = settings };
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, .75d)
                .Create(document, new DocxRenderer.ScaledDocxTextMeasurer(measurer, .75d, .75d), default, measurer);
            var line = layout.Pages.Single().StaticTextLines.Single();
            TestAssert.True(line.StaticStoryUsesPhysicalY, "Supported ordered alignment keeps the physical static source frame.");
            positions.Add(line.X);
            TestAssert.Equal(alignment, paragraph.Alignment);
        }
        TestAssert.True(positions[0] < positions[1] && positions[1] < positions[2],
            "Left/center/right placement shares one source rule while body/note eligibility remains left-only.");
        TestAssert.Equal(positions[0], positions[3]); // A final justified line keeps its natural left origin.
    }

    public static void DocxStaticTableMathAndPlainFramesMatchIndependentWordAnchors()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent anchors use installed Windows font metrics.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "math-static-cell-office-geometry.json")));
        foreach (var group in reference.RootElement.GetProperty("Rows").EnumerateArray()
            .GroupBy(row => (Id: row.GetProperty("Id").GetString()!, Mode: row.GetProperty("Mode").GetString())))
        {
            string input = Path.Combine(cases, group.Key.Id + ".docx");
            TestAssert.Equal(group.First().GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            bool review = group.Key.Mode == "all-word-compatible";
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var pages = new DocxRenderer(null, mode, review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(1, pages.Length);
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages.Single()).ToArray();
            foreach (var row in group)
            {
                string prefix = row.GetProperty("Container").GetString() + ":";
                var show = shows.Single(item => item.Text.StartsWith(prefix, StringComparison.Ordinal));
                TestAssert.True(Math.Abs(show.X - row.GetProperty("X").GetDouble()) < .2d &&
                    Math.Abs(show.Y - row.GetProperty("BaselineY").GetDouble()) < .2d,
                    "Source-backed body/cell/static placement retains the independent Word anchor: " + group.Key + "/" + prefix);
            }
        }
    }

    public static void DocxStaticTableMathCompleteReportMatchesIndependentPrintedFrames()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent anchors use installed Windows font metrics.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "Composition"));
        string input = Path.Combine(cases, "composed-static-cell-report.docx");
        using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "composed-static-cell-office-geometry.json")));
        TestAssert.Equal(reference.RootElement.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
        foreach (var group in reference.RootElement.GetProperty("Rows").EnumerateArray().GroupBy(row => row.GetProperty("Mode").GetString()))
        {
            bool review = group.Key == "all-word-compatible";
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var pages = new DocxRenderer(null, mode, review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            TestAssert.True(!DocxPageFootnoteNumberingTests.DecodeText(pages[0]).Contains("Review section 7.", StringComparison.Ordinal) &&
                DocxPageFootnoteNumberingTests.DecodeText(pages[1]).Contains("Review section 7.", StringComparison.Ordinal),
                "The independent complete report admits section seven after the footer boundary on page two.");
            foreach (var row in group)
            {
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[row.GetProperty("Page").GetInt32() - 1]);
                string prefix = row.GetProperty("Prefix").GetString()!;
                var show = shows.Where(item => item.Text.StartsWith(prefix, StringComparison.Ordinal)).MaxBy(item => item.Y);
                TestAssert.True(Math.Abs(show.X - row.GetProperty("X").GetDouble()) < .2d &&
                    Math.Abs(show.Y - row.GetProperty("BaselineY").GetDouble()) < .6d,
                    "Header/footer tables retain independent physical print anchors: " + group.Key + "/" + prefix);
            }
        }
    }

    public static void DocxStaticTableMathPreparationSharesCellEligibilityAndSourceIdentity()
    {
        var (paragraph, _) = Prepared(20d);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var row = new DocxTableRow([cell], null);
        foreach (bool header in new[] { true, false })
        foreach (string guard in new[] { "plain", "exact", "merge", "fit", "vertical", "nested", "height", "note" })
        {
            DocxTableCell source = guard switch
            {
                "merge" => cell with { HasVerticalMerge = true },
                "fit" => cell with { FitText = true },
                "vertical" => cell with { TextDirectionValue = "tbRl" },
                "nested" => cell with { BodyElements = [new DocxTableElement(new DocxTable(null, [100d], [row]))] },
                _ => cell
            };
            var table = new DocxTable(null, [100d], [row with
            {
                Cells = [source], HeightPoints = guard == "exact" ? 50d : null,
                HeightRuleValue = guard == "height" ? "unknown" : guard == "exact" ? "exact" : null
            }]);
            IReadOnlyList<DocxBodyElement> elements = [new DocxTableElement(table)];
            var stories = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = elements, ["first"] = elements };
            var settings = DocxPageSettings.Empty with
            {
                HeaderBodyElementsByType = header ? stories : new Dictionary<string, IReadOnlyList<DocxBodyElement>>(),
                FooterBodyElementsByType = header ? new Dictionary<string, IReadOnlyList<DocxBodyElement>>() : stories
            };
            var document = DocxTests.CreateLayoutTestDocument([]) with
            {
                PageSettings = guard == "note" ? DocxPageSettings.Empty : settings,
                EquationParts = [new DocxEquationPartSource(guard == "note" ? "/word/footnotes.xml" : "/word/static.xml", 1, elements)]
            };
            var candidates = DocxTests.EnumerateStaticMathCandidates(document, default).ToArray();
            TestAssert.Equal(guard is "plain" or "exact" or "nested" ? 1 : 0, candidates.Length);
            if (candidates.Length != 0)
                TestAssert.True(ReferenceEquals(paragraph, candidates[0].Paragraph) && candidates[0].HasPageInputs,
                    "Shared variants prepare one original source owner with actual page inputs.");
            using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() =>
                DocxTests.EnumerateStaticMathCandidates(document, cancelled.Token).ToArray());
        }
    }

    public static void DocxStaticTableMathOccupiedHeightUsesPreparedCellFrames()
    {
        var (paragraph, math) = Prepared(20d);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [100d], [new DocxTableRow([cell], null)]) { PreferredWidthPoints = 100d };
        var stories = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = [new DocxTableElement(table)] };
        foreach (bool header in new[] { true, false })
        {
            var document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Body.", 10d, 10d))]) with
            {
                PageSettings = DocxPageSettings.Empty with
                {
                    HeaderBodyElementsByType = header ? stories : new Dictionary<string, IReadOnlyList<DocxBodyElement>>(),
                    FooterBodyElementsByType = header ? new Dictionary<string, IReadOnlyList<DocxBodyElement>>() : stories
                }
            };
            DocxLayout Layout(double height) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default, mathEquations:
                    new Dictionary<DocxEquation, DocxPreparedMathParagraph> { [math.Equation] = math with { LineHeight = height } });
            var a = Layout(20d); var b = Layout(40d);
            var first = a.Pages.Single().StaticTableRows.Single();
            var expanded = b.Pages.Single().StaticTableRows.Single();
            TestAssert.True(first.Cells.Single().TextLines.Single().Math is { } placed &&
                ReferenceEquals(placed.Equation, math.Equation), "Static cells consume their original prepared box.");
            TestAssert.True(Math.Abs(expanded.Height - first.Height - 20d) < .000001,
                "Grid measurement and cell painting reserve the same prepared height.");
            if (!header)
            {
                TestAssert.True(Math.Abs(a.FooterContentTopByPage[0] - first.Y - first.Height) < .000001 &&
                    Math.Abs(b.FooterContentTopByPage[0] - expanded.Y - expanded.Height) < .000001,
                    "The footer keep-out is the row's top edge; its stored Y is the bottom.");
            }
        }
    }

    private static (DocxParagraph Paragraph, DocxPreparedMathParagraph Math) Prepared(double height)
    {
        var run = new DocxTextRun("A+B", 10d, null, false, false, false, null, "TestFont");
        var row = new DocxMathRow([new DocxMathRun(run, "p", null)]);
        var equation = new DocxEquation(row, 0, 0, true, null, null) { ParentFontSize = 10d };
        var font = new PdfFontResource("Eq1", PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),
            run.Text.EnumerateRunes().Select(rune => rune.Value), CancellationToken.None));
        TestAssert.True(DocxMathRowLayout.TryMeasure(row, _ => font, CancellationToken.None, out var box, out _), "Expected portable math glyphs.");
        var paragraph = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with
            { Runs = [], LineSpacingPoints = null, Equations = [equation] };
        return (paragraph, new(equation, TestAssert.NotNull(box), 12d, height));
    }

    private static DocxDocument TableDocument(DocxTableRow row)
    {
        var table = new DocxTable(null, [100d], [row]) { PreferredWidthPoints = 100d };
        return DocxTests.CreateLayoutTestDocument([new DocxTableElement(table),
            new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Following body.", 10d, 10d))]);
    }
}
