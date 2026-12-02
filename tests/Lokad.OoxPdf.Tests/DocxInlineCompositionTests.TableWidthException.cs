using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxFirstRowWidthExceptionPreservesComposedFooter()
    {
        const string part = "word/footer1.xml";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var ordinary = Render(Read(), out var ordinaryDiagnostics);
        var firstRow = Read("2400", (row, w) => AddWidthException(row, w, "dxa", "9360"));
        AssertWidth(firstRow, "dxa", "9360", DocxTableWidthKind.Dxa, 468d);

        var overridden = Render(firstRow, out var overriddenDiagnostics);
        TestAssert.True(ordinary.Length >= 2, "The report exercises repeated footer content.");
        AssertMathContentControlPages(ordinary, overridden);
        TestAssert.True(ordinaryDiagnostics.SequenceEqual(overriddenDiagnostics),
            "The first-row width override preserves ordinary layout diagnostics.");

        foreach (var page in overridden)
        {
            string footerMath = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(show => show.Y < page.Height / 5d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("ratetimeratetime", footerMath);
            TestAssert.True(DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Any(frame =>
                frame.Block.EndsWith(" Do", StringComparison.Ordinal) &&
                frame.Transform.M11 == 36f && frame.Transform.M22 == 18f &&
                frame.Transform.M32 < page.Height / 5d),
                "The full-size footer picture remains on its original page.");
        }

        AssertWidth(Read("2400", (row, w) =>
        {
            var laterRow = EmptyRow(w);
            AddWidthException(laterRow, w, "dxa", "9360");
            row.AddAfterSelf(laterRow);
        }), "dxa", "2400", DocxTableWidthKind.Dxa, 120d);

        AssertWidth(Read("2400", (row, w) =>
        {
            var deletedRow = EmptyRow(w);
            deletedRow.AddFirst(new XElement(w + "trPr", new XElement(w + "del",
                new XAttribute(w + "id", "10458"), new XAttribute(w + "author", "Reviewer"))));
            AddWidthException(deletedRow, w, "dxa", "9360");
            row.AddBeforeSelf(deletedRow);
            AddWidthException(row, w, "pct", "4750");
        }), "pct", "4750", DocxTableWidthKind.Percent, null);

        AssertWidth(Read("2400", (row, w) => AddWidthException(row, w, "dxa", "0")),
            "dxa", "0", DocxTableWidthKind.Auto, null);

        PdfPage[] Render(DocxDocument source, out List<OoxPdfDiagnostic> diagnostics)
        {
            diagnostics = [];
            return renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        }

        static DocxDocument Read(string? tableWidth = null, Action<XElement, XNamespace>? change = null) =>
            ReadMutation("Composition/composed-static-cell-report", mode, false, false, tableWidth is null ? null : (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                table.Element(w + "tblPr")!.Element(w + "tblW")!.SetAttributeValue(w + "w", tableWidth);
                change?.Invoke(table.Elements(w + "tr").Single(), w);
            }, partOverride: part);

        static void AssertWidth(DocxDocument document, string type, string value, DocxTableWidthKind kind, double? points)
        {
            var sourcePart = document.EquationParts.Single(source => source.PartName == "/" + part);
            var table = sourcePart.BodyElements.OfType<DocxTableElement>().Single().Table;
            TestAssert.Equal(type, table.PreferredWidthType);
            TestAssert.Equal(value, table.PreferredWidthValue);
            TestAssert.Equal((kind, points), table.EffectivePreferredWidth);
        }

        static void AddWidthException(XElement row, XNamespace w, string type, string value) =>
            row.AddFirst(new XElement(w + "tblPrEx", new XElement(w + "tblW",
                new XAttribute(w + "type", type), new XAttribute(w + "w", value))));

        static XElement EmptyRow(XNamespace w) => new(w + "tr", new XElement(w + "tc", new XElement(w + "p")));
    }
}
