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

    public static void DocxIgnoredTableIndentsKeepInheritedPlacement()
    {
        const string fixture = "TableGridOrigins/table-signed-indent-style";
        const string childId = "PublicIndentChild";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var original = ReadMutation(fixture, mode, false, false);
        var expected = Render(original);
        var inherited = Read();
        AssertInheritedIndent(inherited);
        AssertMathContentControlPages(expected, Render(inherited));

        foreach (string type in new[] { "auto", "pct" })
        {
            var direct = Read(directType: type);
            AssertInheritedIndent(direct);
            AssertMathContentControlPages(expected, Render(direct));

            var child = Read(childType: type);
            AssertInheritedIndent(child);
            AssertMathContentControlPages(expected, Render(child));
        }

        var zero = Read(directType: "dxa", directValue: "0");
        TestAssert.Equal(0d, zero.Tables.Single().IndentPoints!.Value);
        TestAssert.True(Render(zero).Single().Content != expected.Single().Content,
            "An explicit zero overrides the style indent.");

        static void AssertInheritedIndent(DocxDocument document)
        {
            DocxTable table = document.Tables.Single();
            TestAssert.Equal(-36d, table.IndentPoints!.Value);
            TestAssert.Equal("-720", table.IndentValue);
            TestAssert.Equal("dxa", table.IndentType);
        }

        static DocxDocument Read(string? directType = null, string directValue = "2000", string? childType = null) =>
            ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var properties = xml.Descendants(w + "tblPr").Single();
                properties.Elements(w + "tblInd").Remove();
                if (directType is not null)
                    properties.Element(w + "tblBorders")!.AddBeforeSelf(Indent(w, directType, directValue));
                if (childType is not null)
                    properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", childId)));
            }, packageChange: zip => EditPart(zip, "word/styles.xml", styles =>
            {
                XNamespace w = styles.Name.Namespace;
                var parent = styles.Elements(w + "style").Single(style => (string?)style.Attribute(w + "styleId") == "TableNormal");
                parent.SetAttributeValue(w + "customStyle", "1");
                parent.Element(w + "name")!.SetAttributeValue(w + "val", "Public indent ancestor");
                parent.Element(w + "tblPr")!.AddFirst(Indent(w, "dxa", "-720"));
                if (childType is not null)
                    styles.Add(new XElement(w + "style", new XAttribute(w + "type", "table"), new XAttribute(w + "styleId", childId),
                        new XElement(w + "name", new XAttribute(w + "val", "Public indent child")),
                        new XElement(w + "basedOn", new XAttribute(w + "val", "TableNormal")),
                        new XElement(w + "tblPr", Indent(w, childType, "2000"))));
            }));

        static XElement Indent(XNamespace w, string type, string value) =>
            new(w + "tblInd", new XAttribute(w + "type", type), new XAttribute(w + "w", value));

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
