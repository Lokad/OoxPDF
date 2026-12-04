using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxFirstRowIndentExceptionUsesTheSharedGrid()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-plain";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var ordinary = ReadMutation(fixture, mode, false, false);
        var firstRow = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
        {
            var table = xml.Descendants(w + "tbl").Single();
            var indent = table.Element(w + "tblPr")!.Element(w + "tblInd")!;
            indent.Remove();
            AddTableRowException(table.Elements(w + "tr").First(), w, indent);
        });
        var laterRow = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
        {
            var table = xml.Descendants(w + "tbl").Single();
            AddTableRowException(table.Elements(w + "tr").Last(), w,
                new XElement(w + "tblInd", new XAttribute(w + "type", "dxa"), new XAttribute(w + "w", "720")));
        });

        TestAssert.Equal(-36d, firstRow.Tables.Single().IndentPoints!.Value);
        var expected = Render(ordinary);
        AssertMathContentControlPages(expected, Render(firstRow));
        AssertMathContentControlPages(expected, Render(laterRow));
        foreach (string type in new[] { "auto", "pct" })
        {
            var ignored = WithFirstRowIndent(type, "2000");
            TestAssert.Equal(-36d, ignored.Tables.Single().IndentPoints!.Value);
            AssertMathContentControlPages(expected, Render(ignored));
        }

        var zero = WithFirstRowIndent("dxa", "0");
        TestAssert.Equal(0d, zero.Tables.Single().IndentPoints!.Value);
        TestAssert.True(Render(zero).Single().Content != expected.Single().Content,
            "An explicit zero indent changes the table placement.");

        static DocxDocument WithFirstRowIndent(string type, string value) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var row = xml.Descendants(w + "tr").First();
                AddTableRowException(row, w, new XElement(w + "tblInd", new XAttribute(w + "type", type), new XAttribute(w + "w", value)));
            });

        PdfPage[] Render(DocxDocument source) =>
            renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
    }

    public static void DocxFirstRowFixedLayoutExceptionUsesTheSharedGrid()
    {
        const string fixture = "AdjacentTables/autofit-merged-long";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var automatic = ReadMutation(fixture, mode, false, false);
        var fixedTable = Read(tableLayout: "fixed");
        var firstRow = Read(rowLayout: "fixed");
        var fixedPages = Render(fixedTable);
        var automaticPages = Render(automatic);

        TestAssert.Equal("fixed", firstRow.Tables.Single().LayoutValue);
        TestAssert.True(firstRow.Tables.Single().Rows.SelectMany(row => row.Cells).All(cell => cell.UsesFixedRowLayout),
            "The first selected row's fixed-layout exception applies to every row.");
        TestAssert.True(automaticPages.Single().Content != fixedPages.Single().Content,
            "The two-column witness distinguishes automatic sizing from the authored fixed grid.");
        AssertMathContentControlPages(fixedPages, Render(firstRow));
        AssertMathContentControlPages(fixedPages, Render(Read(tableLayout: "fixed", rowLayout: "autofit")));
        AssertMathContentControlPages(automaticPages, Render(Read(rowLayout: "fixed", lastRow: true)));

        static DocxDocument Read(string? tableLayout = null, string? rowLayout = null, bool lastRow = false) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                if (tableLayout is not null)
                {
                    var properties = table.Element(w + "tblPr")!;
                    properties.Elements(w + "tblLayout").Remove();
                    properties.Add(new XElement(w + "tblLayout", new XAttribute(w + "type", tableLayout)));
                }
                if (rowLayout is not null)
                {
                    var rows = table.Elements(w + "tr");
                    AddTableRowException(lastRow ? rows.Last() : rows.First(), w,
                        new XElement(w + "tblLayout", new XAttribute(w + "type", rowLayout)));
                }
            });

        PdfPage[] Render(DocxDocument source) =>
            renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
    }

    private static void AddTableRowException(XElement row, XNamespace w, XElement property)
    {
        var exceptions = row.Element(w + "tblPrEx");
        if (exceptions is null)
        {
            exceptions = new XElement(w + "tblPrEx");
            row.AddFirst(exceptions);
        }
        exceptions.Add(property);
    }
}
