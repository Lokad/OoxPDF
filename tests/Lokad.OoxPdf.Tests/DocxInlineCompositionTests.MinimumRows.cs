using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineCompositionMinimumRowsKeepIndependentWordContent()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent row geometry uses installed Windows fonts.");
        CheckEquationRevisions(null, false, "minimum-row-placement-office.json", splitMathRuns: true);
    }

    public static void DocxInlineCompositionMinimumRowsKeepIndependentWordLabelFrames()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent row labels use installed Windows fonts.");
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var golden = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "minimum-row-placement-labels-office.json")));
        foreach (var row in golden.RootElement.GetProperty("Rows").EnumerateArray())
        {
            if (!row.GetProperty("CheckNativeLabelGeometry").GetBoolean()) continue;
            string id = row.GetProperty("Id").GetString()!;
            var document = ReadMutation("CompositionProbes/" + id, OoxPdfDocxMarkupMode.AllMarkup, false, false);
            var page = new DocxRenderer(null, OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            string label = row.GetProperty("Kind").GetString() == "ins" ? "Inserted Cells" : "Deleted Cells";
            var title = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Single(show => show.Text.Contains(label, StringComparison.Ordinal));
            TestAssert.True(Math.Abs(title.Y - row.GetProperty("LabelBaselineY").GetDouble()) < 1d,
                $"The label consumes the independently measured printed row frame: {id}/{title.Y}.");
        }
    }

    public static void DocxInlineCompositionMinimumRowsScaleAuthoredExtentOnce()
    {
        var source = ReadMutation("CompositionProbes/cell-structure-placement-tall-ins", OoxPdfDocxMarkupMode.AllMarkup, false, false);
        var sourceTable = source.Tables.Single();
        foreach (string? rule in new string?[] { null, "atLeast", "exact" })
        foreach (double scale in new[] { 1d, .75d })
        {
            var table = sourceTable with { Rows = [sourceTable.Rows.Single() with { HeightRuleValue = rule }] };
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, scale)
                .Create(document, new TrackingMeasurer(), default).Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.True(Math.Abs(row.Height - 144d * scale) < .001d && row.DeclaredHeightPoints == 144d,
                "Authored minima and exact extents enter printed space once, while source metadata remains unchanged.");
        }
    }

    public static void DocxOmittedRowHeightRuleKeepsVisibleSuccessorWithExplicitMinimum()
    {
        const string successor = "Public body successor.";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage explicitMinimum = Render("atLeast");
        PdfPage implicitMinimum = Render(null);
        var explicitTail = DocxCommentsTests.ReadEmbeddedGlyphTextShows(explicitMinimum, usePageCoordinates: true)
            .Single(show => show.Text.Trim() == successor);
        var implicitTail = DocxCommentsTests.ReadEmbeddedGlyphTextShows(implicitMinimum, usePageCoordinates: true)
            .Single(show => show.Text.Trim() == successor);
        TestAssert.True(explicitTail.Y == implicitTail.Y,
            "The implicit minimum consumes the same bottom padding before the visible body successor.");
        TestAssert.Equal(explicitMinimum.Content, implicitMinimum.Content);
        foreach (var page in new[] { explicitMinimum, implicitMinimum })
        {
            string text = DocxPageFootnoteNumberingTests.DecodeText(page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("Before formula:", text);
            TestAssert.Contains("∫∫", text);
            TestAssert.Contains("after formula.", text);
            TestAssert.Contains("Following prose.", text);
        }

        PdfPage Render(string? heightRule)
        {
            var document = ReadMutation("CompositionProbes/math-minimum-line-72-cell", mode, false, false, (xml, w, _) =>
            {
                var body = xml.Root!.Element(w + "body")!;
                var row = body.Element(w + "tbl")!.Element(w + "tr")!;
                var cell = row.Element(w + "tc")!;
                var paragraphs = cell.Elements(w + "p").ToArray();
                foreach (var paragraph in paragraphs.Skip(1).SkipLast(1)) paragraph.Remove();
                cell.Element(w + "tcPr")!.Add(new XElement(w + "tcMar",
                    new XElement(w + "bottom", new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", 960))));
                var height = new XElement(w + "trHeight", new XAttribute(w + "val", 2880));
                height.SetAttributeValue(w + "hRule", heightRule);
                row.AddFirst(new XElement(w + "trPr", height));
                body.Element(w + "p")!.Add(new XElement(w + "r", new XElement(w + "t", successor)));
            });
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void DocxOmittedRowHeightRuleKeepsAdjacentCenteredRowInk()
    {
        const string fixture = "table-mixed-height-grid-minimum-line-spacing-center";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage[] explicitMinimum = Render("atLeast");
        PdfPage[] implicitMinimum = Render(null);

        TestAssert.True(explicitMinimum.Select(page => page.Content).SequenceEqual(implicitMinimum.Select(page => page.Content)),
            "The same minimum row height must preserve the neighboring automatic row's label placement on every page.");
        string table = DocxPageFootnoteNumberingTests.DecodeText(implicitMinimum[0]);
        TestAssert.Contains("R1C1P1", table);
        TestAssert.Contains("R1C2P1", table);
        TestAssert.Contains("R2C1P1", table);
        TestAssert.Contains("R2C2P1", table);

        PdfPage[] Render(string? heightRule)
        {
            var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                xml.Descendants(w + "trHeight").Single().SetAttributeValue(w + "hRule", heightRule));
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }
}
