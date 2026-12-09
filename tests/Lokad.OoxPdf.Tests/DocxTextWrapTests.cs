using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTextWrapTests
{
    public static void DocxParagraphLayoutPreservesSoftLineBreaks()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>Alpha</w:t><w:br/><w:t>Beta</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "AlphaBeta".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal("Alpha\nBeta", document.Paragraphs[0].Runs[0].Text);
        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("Alpha", lines[0].Text);
        TestAssert.Equal("Beta", lines[1].Text);
        TestAssert.True(lines[1].BaselineY < lines[0].BaselineY, "Soft line break should advance to a lower baseline.");
    }

    public static void DocxParagraphLayoutPreservesCarriageReturnsAsSoftLineBreaks()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>Alpha</w:t><w:cr/><w:t>Beta</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal("Alpha\nBeta", document.Paragraphs[0].Runs[0].Text);
        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("Alpha", lines[0].Text);
        TestAssert.Equal("Beta", lines[1].Text);
    }

    public static void DocxParagraphLayoutPreservesTabsAsTabAdvances()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal("A\tB", document.Paragraphs[0].Runs[0].Text);
        TestAssert.Equal("A\tB", line.Text);
        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal("A", line.Segments[0].Text);
        TestAssert.Equal("B", line.Segments[1].Text);
        TestAssert.Equal(36d, line.Segments[1].X - line.X);
        TestAssert.Equal(41d, line.Width);
    }

    public static void DocxParagraphLayoutUsesAuthoredLeftTabStopsBeforeDefaultGrid()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="left" w:pos="1440" w:leader="dot"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        DocxTabStop tabStop = document.Paragraphs[0].TabStops.Single();
        TestAssert.Equal(72d, tabStop.PositionPoints ?? 0d);
        TestAssert.Equal("1440", tabStop.PositionValue ?? string.Empty);
        TestAssert.Equal("left", tabStop.Value ?? string.Empty);
        TestAssert.Equal("dot", tabStop.LeaderValue ?? string.Empty);
        TestAssert.Equal(72d, line.Segments[1].X - line.X);
        TestAssert.Equal(77d, line.Width);
    }

    public static void DocxParagraphLayoutUsesAuthoredRightTabStops()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="right" w:pos="1440"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>BB</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal("A", line.Segments[0].Text);
        TestAssert.Equal("BB", line.Segments[1].Text);
        TestAssert.Equal(62d, line.Segments[1].X - line.X);
        TestAssert.Equal(72d, line.Width);
    }

    public static void DocxBodyTabStopsUseMarginCoordinatesAcrossLeftIndents()
    {
        foreach (int indent in new[] { 0, 440, 567 })
        {
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $"""
                    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                      <w:body>
                        <w:p><w:pPr><w:ind w:left="{indent}"/><w:tabs>
                          <w:tab w:val="left" w:pos="1100"/><w:tab w:val="right" w:leader="dot" w:pos="9060"/>
                        </w:tabs></w:pPr>
                          <w:r><w:t>2.1</w:t><w:tab/><w:t>Fixed parts</w:t><w:tab/><w:t>4</w:t></w:r>
                        </w:p>
                        <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                          <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>
                        </w:sectPr>
                      </w:body>
                    </w:document>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new DocxReader().Read(package, null, default, OoxPdfDocxMarkupMode.Final);
            var line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default)
                .Pages.Single().Items.OfType<DocxTextLineLayout>().Single();
            var label = line.Segments.Single(segment => segment.Text == "2.1");
            var title = line.Segments.Single(segment => segment.Text == "Fixed parts");
            var page = line.Segments.Single(segment => segment.Text == "4");
            TestAssert.Equal(72d + indent / 20d, label.X);
            TestAssert.Equal(127d, title.X);
            TestAssert.Equal(525d, page.X + page.Width);
            TestAssert.True(page.TabLeader is { Glyph: '.' }, "The fitting page number keeps its dot leader.");
        }
    }

    public static void DocxParagraphLayoutUsesAuthoredCenterTabStops()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="center" w:pos="1440"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t><w:tab/><w:t>BB</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal("A", line.Segments[0].Text);
        TestAssert.Equal("BB", line.Segments[1].Text);
        TestAssert.Equal(67d, line.Segments[1].X - line.X);
        TestAssert.Equal(77d, line.Width);
    }

    public static void DocxParagraphLayoutUsesAuthoredDecimalTabStops()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="decimal" w:pos="1440"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t><w:tab/><w:t>12.3</w:t></w:r>
                    </w:p>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="decimal" w:pos="1440"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t><w:tab/></w:r>
                      <w:r><w:rPr><w:spacing w:val="20"/></w:rPr><w:t>12</w:t></w:r>
                      <w:r><w:t>,3</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        var lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        var line = lines[0];
        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal("A", line.Segments[0].Text);
        TestAssert.Equal("12.3", line.Segments[1].Text);
        TestAssert.Equal(62d, line.Segments[1].X - line.X);
        TestAssert.Equal(82d, line.Width);

        var split = lines[1];
        TestAssert.Equal(3, split.Segments.Count);
        TestAssert.Equal("12", split.Segments[1].Text);
        TestAssert.Equal(",3", split.Segments[2].Text);
        TestAssert.Equal(61d, split.Segments[1].X - split.X);
        TestAssert.Equal(72d, split.Segments[2].X - split.X);
        TestAssert.Equal(82d, split.Width);
    }

    public static void DocxParagraphLayoutRightAlignsDecimalTabsWithoutDecimalSeparator()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:tabs><w:tab w:val="decimal" w:pos="1440"/></w:tabs></w:pPr>
                      <w:r><w:t>A</w:t><w:tab/><w:t>123</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal("123", line.Segments[1].Text);
        TestAssert.Equal(57d, line.Segments[1].X - line.X);
        TestAssert.Equal(72d, line.Width);
    }

    public static void DocxParagraphLayoutDoesNotUseBarOrClearTabsAsPositioningStops()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr>
                        <w:tabs>
                          <w:tab w:val="bar" w:pos="360"/>
                          <w:tab w:val="clear" w:pos="720"/>
                        </w:tabs>
                      </w:pPr>
                      <w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(2, document.Paragraphs[0].TabStops.Count);
        TestAssert.Equal("bar", document.Paragraphs[0].TabStops[0].Value ?? string.Empty);
        TestAssert.Equal("clear", document.Paragraphs[0].TabStops[1].Value ?? string.Empty);
        TestAssert.Equal(36d, line.Segments[1].X - line.X);
        TestAssert.Equal(41d, line.Width);
    }

    public static void DocxReaderPreservesParagraphExplicitHyphenTokens()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>non</w:t><w:noBreakHyphen/><w:t>break</w:t><w:softHyphen/><w:t>soft</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        TestAssert.Equal("non\u2011break\u00ADsoft", document.Paragraphs[0].Runs[0].Text);
    }

    public static void DocxParagraphLayoutKeepsNonbreakingSpacesInsideWrapTokens()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("Alpha\u00A0Beta Gamma", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            75d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("Alpha\u00A0Beta ", lines[0].Text);
        TestAssert.Equal("Gamma", lines[1].Text);
    }

    public static void DocxParagraphLayoutBreaksOverwideSoftHyphenatedTokens()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("ABC\u00ADDEFG", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            45d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("ABC\u00AD", lines[0].Text);
        TestAssert.Equal("DEFG", lines[1].Text);
        TestAssert.True(lines[0].EndsWithIntraTokenBreak, "Soft-hyphen body splits should be marked as intra-token line endings.");
    }
    public static void DocxParagraphLayoutBreaksOverlongTokenAfterHyphenWhenPrefixFits()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("AA BB-well C", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            50d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("AA BB-", lines[0].Text);
        TestAssert.Equal("well C", lines[1].Text);
        TestAssert.True(lines[0].EndsWithIntraTokenBreak, "Greedy hyphen splits should be marked as intra-token line endings.");
    }


    public static void DocxParagraphLayoutSuppressesUnbrokenSoftHyphens()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("ABC\u00ADDEFG", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            67d,
            200d,
            15d,
            15d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal("ABCDEFG", line.Text);
        TestAssert.Equal("ABCDEFG", string.Concat(line.Segments.Select(segment => segment.Text)));
        TestAssert.True(!line.EndsWithIntraTokenBreak, "A discretionary soft hyphen should stay hidden when the token fits without breaking.");
        TestAssert.True(Math.Abs(line.Width - 35d) < 0.001d, "Unbroken soft hyphens should not consume layout width.");
    }

    public static void DocxParagraphLayoutPreservesSourceOffsetsAfterHiddenSoftHyphens()
    {
        var run = new DocxTextRun("AB\u00ADCD", 10d, null, false, false, false, null, null)
        {
            SourceRunIndex = 7,
            SourceTextOffsetInRun = 0
        };
        var paragraph = new DocxParagraph(
            [run],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            75d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal("ABCD", line.Text);
        TestAssert.True(
            line.Segments.Any(segment => segment.SourceTextRunIndex == 7 && segment.SourceTextOffsetInRun == 3 && segment.Text == "CD"),
            "Hidden soft hyphens should not shift source offsets for later rendered text in the same run.");
    }

    public static void DocxParagraphLayoutBreaksAtHiddenZeroWidthSpaces()
    {
        var run = new DocxTextRun("ABC\u200BDEFG", 10d, null, false, false, false, null, null)
        {
            SourceRunIndex = 8,
            SourceTextOffsetInRun = 0
        };
        var paragraph = new DocxParagraph(
            [run],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            40d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("ABC", lines[0].Text);
        TestAssert.Equal("DEFG", lines[1].Text);
        TestAssert.True(lines[0].EndsWithIntraTokenBreak, "Zero-width spaces should be preferred hidden break opportunities inside overwide tokens.");
        TestAssert.True(
            lines[1].Segments.Any(segment => segment.SourceTextRunIndex == 8 && segment.SourceTextOffsetInRun == 4 && segment.Text == "DEFG"),
            "Hidden zero-width spaces should not shift source offsets for later rendered text in the same run.");
    }

    public static void DocxParagraphLayoutDoesNotBreakAtNoBreakHyphen()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("ABC\u2011DEFG", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            45d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(1, lines.Length);
        TestAssert.Equal("ABC\u2011DEFG", lines[0].Text);
    }

    public static void DocxEmergencyWrappingMatchesIndependentWordLineCountsAndGaps()
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "calibri.ttf")))
            TestAssert.Skip("Installed Calibri is required for independent ordinary-word frames.");
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var references = System.Text.Json.JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "overwide-word-office-lines.json")));
        foreach (var row in references.RootElement.GetProperty("Rows").EnumerateArray())
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string input = Path.Combine(cases, row.GetProperty("Id").GetString() + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(),
                Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(input))));
            var renderer = new DocxRenderer(null, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var page = renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().Single();
            var lines = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).GroupBy(show => show.Y)
                .OrderByDescending(group => group.Key).Select(group =>
                    (Baseline: group.Key, Text: string.Concat(group.Select(show => show.Text)).Trim())).ToArray();
            var expected = row.GetProperty("Lines").EnumerateArray().ToArray();
            TestAssert.Equal(expected.Length, lines.Length);
            // Existing kerning differences can choose an adjacent character at
            // a wrap boundary; retain that visual residual independently.
            string Compact(string value) => string.Concat(value.Where(character => !char.IsWhiteSpace(character)));
            TestAssert.Equal(Compact(string.Concat(expected.Select(line => line.GetProperty("Text").GetString()))),
                Compact(string.Concat(lines.Select(line => line.Text))));
            for (int index = 0; index < expected.Length; index++)
            {
                TestAssert.True(Math.Abs(lines[0].Baseline - lines[index].Baseline - expected[index].GetProperty("Gap").GetDouble()) < .15d,
                    "Emergency breaking must retain independent Word line gaps in both presets.");
            }
        }
    }

    public static void DocxEmergencyWrappingBreaksOrdinaryWordsWithoutChangingProtectedSpans()
    {
        var measurer = new ProfilingMeasurer((run, text) => text.Length);
        foreach (bool authoredCharacterWrap in new[] { false, true })
        {
            var lines = WrapSpans("ABCDEFGH", SingleSpan("ABCDEFGH"), 5d, authoredCharacterWrap, measurer, default);
            TestAssert.Equal(2, lines.Count);
            TestAssert.Equal("ABCDE", string.Concat(lines[0].Spans.Select(span => span.Text)));
            TestAssert.Equal("FGH", string.Concat(lines[1].Spans.Select(span => span.Text)));
        }
        foreach (string value in new[] { "ABC\u2011DEFG", "ABC\u00A0DEFG", "ABC\u2060DEFG" })
            TestAssert.Equal(1, WrapSpans(value, SingleSpan(value), 5d, false, measurer, default).Count);
        foreach (char joiner in new[] { '\u2060', '\uFEFF' })
        {
            string word = "ABC" + joiner + "DEFG";
            foreach (double width in new[] { 3d, 4d })
            {
                var joined = WrapSpans(word, SingleSpan(word), width, true, measurer, default);
                TestAssert.Equal("AB", joined[0].Text);
                TestAssert.True(joined[1].Text.StartsWith("C" + joiner + "D", StringComparison.Ordinal),
                    "Character wrapping keeps both neighbors of a word joiner on the same line.");
                TestAssert.Equal(word, string.Concat(joined.Select(line => line.Text)));
            }

            string hyphen = "AB-" + joiner + "CDEFG";
            var protectedHyphen = WrapSpans(hyphen, SingleSpan(hyphen), 3d, false, measurer, default);
            TestAssert.Equal(hyphen, protectedHyphen.Single().Text);

            string explicitBreak = "AB\u200B" + joiner + "CDEFG";
            var atZeroWidthSpace = WrapSpans(explicitBreak, SingleSpan(explicitBreak), 3d, false, measurer, default);
            TestAssert.Equal("AB", atZeroWidthSpace[0].Text);
            TestAssert.True(atZeroWidthSpace[1].Text.StartsWith(joiner), "An explicit zero-width space takes precedence.");

            string joinedSpace = "AB  " + joiner + "C";
            string beforeJoiner = "X " + joinedSpace;
            var joinedLines = WrapSpans(beforeJoiner, SingleSpan(beforeJoiner), 6d, false, measurer, default);
            TestAssert.True(joinedLines.Select(line => line.Text).SequenceEqual(["X ", joinedSpace]),
                "A space run before a word joiner moves with the following text.");

            string beforeSpace = "X AB" + joiner + " ";
            string afterJoiner = beforeSpace + "C";
            var separated = WrapSpans(afterJoiner, SingleSpan(afterJoiner), 6d, false, measurer, default);
            TestAssert.True(separated.Select(line => line.Text).SequenceEqual([beforeSpace, "C"]),
                "A word joiner still allows a later break after a space.");
        }
        string longWord = new('a', 20000);
        var continued = WrapSpans(longWord, SingleSpan(longWord), 10d, false, measurer, default);
        TestAssert.Equal(2000, continued.Count);
        TestAssert.Equal(longWord, string.Concat(continued.SelectMany(line => line.Spans).Select(span => span.Text)));
    }

    public static void DocxDefaultTabsCrossLineEdgeWithoutDroppingContinuationIndent()
    {
        const string firstLabel = "FIRST LABEL";
        const string secondLabel = "SECOND LABEL";
        string nineTabs = new('\t', 9);
        string fourteenTabs = new('\t', 14);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();

        foreach (var geometry in new[] { OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout,
                     OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup })
        {
            var wrapped = Layout([nineTabs, firstLabel, fourteenTabs[..5], fourteenTabs[5..], secondLabel]);
            var explicitBreak = Layout([nineTabs, firstLabel, fourteenTabs[..4], "\n", nineTabs, secondLabel]);
            TestAssert.True(wrapped.Length == 2, $"Default tabs retain two lines in {geometry}: " +
                string.Join(" | ", wrapped.Select(line => line.Text.Replace("\t", "[TAB]", StringComparison.Ordinal))));
            TestAssert.True(explicitBreak.Length == 2, $"The explicit line break retains two lines in {geometry}: " +
                string.Join(" | ", explicitBreak.Select(line => line.Text.Replace("\t", "[TAB]", StringComparison.Ordinal))));
            double leadingOrigin = Find(Layout([nineTabs, secondLabel]).Single(), secondLabel).X;
            if (geometry == OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                TestAssert.Equal(360d, leadingOrigin);
            foreach (var (index, label) in new[] { (0, firstLabel), (1, secondLabel) })
            {
                TestAssert.Equal(leadingOrigin, Find(wrapped[index], label).X);
                TestAssert.Equal(Find(explicitBreak[index], label).X, Find(wrapped[index], label).X);
                TestAssert.Equal(explicitBreak[index].BaselineY, wrapped[index].BaselineY);
            }

            var custom = Layout([nineTabs, firstLabel, fourteenTabs, secondLabel],
                [new DocxTabStop(36d, "720", "left", null)]);
            TestAssert.Equal(custom[1].X, Find(custom[1], secondLabel).X);
            var mixed = Layout([nineTabs, firstLabel, " " + fourteenTabs, secondLabel]);
            TestAssert.Equal(mixed[1].X, Find(mixed[1], secondLabel).X);

            // The nine retained tabs leave 216pt on the continuation. This
            // unbroken 300pt token fits only when the continuation starts at the left margin.
            string wideLabel = new('M', 60);
            var wide = Layout([nineTabs, firstLabel, fourteenTabs, wideLabel]);
            var wideControl = Layout([nineTabs, firstLabel, fourteenTabs[..4], "\n", wideLabel]);
            TestAssert.Equal(2, wide.Length);
            TestAssert.Equal(wide[1].X, Find(wide[1], wideLabel).X);
            TestAssert.Equal(Find(wideControl[1], wideLabel).X, Find(wide[1], wideLabel).X);
            TestAssert.Equal(wideControl[1].BaselineY, wide[1].BaselineY);

            DocxTextLineLayout[] Layout(string[] text, IReadOnlyList<DocxTabStop>? tabStops = null)
            {
                DocxParagraph paragraph = new(
                    text.Select((part, index) => new DocxTextRun(part, 10d, null, false, false, false, null, null)
                    {
                        SourceRunIndex = index
                    }).ToArray(),
                    [], null, DocxTextAlignment.Left, null, 0d, 0d, 1d, null,
                    DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null)
                {
                    TabStops = tabStops ?? []
                };
                var document = new DocxDocument(612d, 792d, 36d, 36d, 36d, 36d,
                    DocxPageSettings.Empty, [], [], [], [new DocxParagraphElement(paragraph)]);
                return new DocxLayoutEngine(geometry).Create(document, measurer, CancellationToken.None)
                    .Pages.Single().Items.OfType<DocxTextLineLayout>().ToArray();
            }
        }

        static DocxTextSegmentLayout Find(DocxTextLineLayout line, string text) =>
            line.Segments.Single(segment => segment.Text == text);
    }

    public static void DocxHanWrapKeepsFittingPrefixAtLeftTabAcrossSourceRuns()
    {
        DocxTextLineLayout[] singleRun = Layout(["[1]\t", "甲乙丙丁"], []);
        DocxTextLineLayout[] splitRuns = Layout(["[1]\t", "甲", "乙", "丙", "丁"], []);
        DocxTextLineLayout[] explicitLeft = Layout(["[1]\t", "甲", "乙", "丙", "丁"],
            [new DocxTabStop(36d, "720", "left", null)]);

        foreach (DocxTextLineLayout[] lines in new[] { singleRun, splitRuns, explicitLeft })
        {
            TestAssert.Equal(2, lines.Length);
            TestAssert.Equal("[1]\t甲乙", lines[0].Text);
            TestAssert.Equal("丙丁", lines[1].Text);
            var firstHan = lines[0].Segments.Single(segment => segment.Text.StartsWith('甲'));
            TestAssert.Equal(36d, firstHan.X - lines[0].X);
            TestAssert.Equal(lines[0].X, lines[1].Segments[0].X);
        }

        TestAssert.Equal(2, splitRuns[0].Segments.Single(segment => segment.Text == "乙").SourceTextRunIndex);
        TestAssert.Equal(3, splitRuns[1].Segments.Single(segment => segment.Text == "丙").SourceTextRunIndex);
        TestAssert.Equal(2, singleRun[1].Segments[0].SourceTextOffsetInRun);

        var paragraph = CreateParagraph(["[1]\t", "甲", "乙", "丙", "丁"], []);
        var image = new DocxInlineImage(10d, 10d, "image/png", null, "frame.png")
        {
            SourceRunIndex = paragraph.Runs.Count
        };
        paragraph = paragraph with
        {
            Images = [image],
            InlineContent = DocxInlineContent.FromPrefix(paragraph.Runs, [image], CancellationToken.None)
        };
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        TestAssert.True(DocxLayoutEngine.TryMeasureOrderedInlineContent(paragraph, null, measurer,
            10d, 47d, 47d, 10d, 12d, 1d, CancellationToken.None, out var ordered),
            "The same Han boundaries are available to ordered text beside an inline picture.");
        var orderedLines = TestAssert.NotNull(ordered);
        TestAssert.Equal(2, orderedLines.Count);
        TestAssert.Equal("[1]甲乙", OrderedText(orderedLines[0]));
        TestAssert.Equal("丙丁", OrderedText(orderedLines[1]));
        TestAssert.Equal(46d, orderedLines[0].Advance);
        TestAssert.Equal(image, orderedLines[1].Fragments.Select(fragment => fragment.Source)
            .OfType<DocxInlinePicture>().Single().Image);

        static string OrderedText(DocxMeasuredInlineLine line) =>
            string.Concat(line.Fragments.SelectMany(fragment => fragment.Text).Select(span => span.Text));

        static DocxParagraph CreateParagraph(string[] textRuns, IReadOnlyList<DocxTabStop> tabStops) =>
            new(
                textRuns.Select((text, index) => new DocxTextRun(text, 10d, null, false, false, false, null, null)
                {
                    SourceRunIndex = index
                }).ToArray(),
                [], null, DocxTextAlignment.Left, null, 0d, 0d, 1d, null,
                DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null)
            {
                TabStops = tabStops
            };

        static DocxTextLineLayout[] Layout(string[] textRuns, IReadOnlyList<DocxTabStop> tabStops)
        {
            // 47pt of line width leaves room for two 5pt glyphs after the 36pt tab.
            var document = new DocxDocument(67d, 200d, 10d, 10d, 10d, 10d,
                DocxPageSettings.Empty, [], [], [], [new DocxParagraphElement(CreateParagraph(textRuns, tabStops))]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTextLineLayout>().ToArray();
        }
    }

    public static void DocxHanWrapKeepsProtectedBoundaries()
    {
        var measurer = new ProfilingMeasurer((_, text) =>
            text.Count(character => !OoxTextBreakRules.IsWordJoiner(character)) * 5d);

        // Only one glyph fits after the tab. Neither neighbor of WJ/GL can break away.
        AssertLines("甲\u2060乙丙", 42d, "[1]\t", "甲\u2060乙丙");
        AssertLines("甲\u00A0乙丙", 42d, "[1]\t", "甲\u00A0乙丙");
        AssertLines("ABCD", 47d, "[1]\t", "ABCD");
        AssertLines("1234", 47d, "[1]\t", "1234");
        AssertLines("甲乙ABCD", 47d, "[1]\t甲乙", "ABCD");
        AssertLines("12甲乙丙", 47d, "[1]\t12", "甲乙丙");
        // The apparent two-glyph fit would leave a closing mark at the next line's start.
        AssertLines("甲乙）丙", 47d, "[1]\t甲", "乙）丙");
        AssertLines("甲乙，12", 47d, "[1]\t甲", "乙，12");
        AssertLines("甲乙，12", 52d, "[1]\t甲乙，", "12");
        // After the opening mark is an illegal boundary, even when it would fit.
        AssertLines("甲乙（丙", 52d, "[1]\t甲乙", "（丙");

        void AssertLines(string suffix, double width, params string[] expected)
        {
            string text = "[1]\t" + suffix;
            var lines = WrapSpans(text, SingleSpan(text), width, false, measurer, CancellationToken.None);
            TestAssert.True(lines.Select(line => line.Text).SequenceEqual(expected),
                $"Wrapped lines changed the protected boundary in {suffix}.");
        }
    }

    public static void DocxKanaWrapKeepsSmallKanaWithThePrecedingCharacter()
    {
        const string text = "甲あカっ乙い丁";
        var measurer = new ProfilingMeasurer((_, value) => value.Length * 5d);
        var run = SingleSpan(text)[0];
        foreach (DocxTextSpan[] spans in new[]
        {
            SingleSpan(text),
            new[] { run with { Text = "甲あカ" }, run with { Text = "っ乙い丁", SourceTextOffsetInRun = 3 } }
        })
        {
            var lines = WrapSpans(text, spans, 15d, false, measurer, CancellationToken.None);
            TestAssert.True(lines.Select(line => line.Text).SequenceEqual(["甲あ", "カっ乙", "い丁"]),
                "The next line should keep a small kana with the preceding kana across run boundaries.");
        }
    }

    public static void DocxHangulWrapUsesTheFittingSyllablesAcrossRuns()
    {
        const string prefix = "제목 ";
        const string word = "보관한다";
        const string text = prefix + word;
        var measurer = new ProfilingMeasurer((_, value) => value.Length * 5d);
        var run = SingleSpan(text)[0];
        foreach (DocxTextSpan[] spans in new[]
        {
            SingleSpan(text),
            new[] { run with { Text = prefix + "보" }, run with { Text = "관한다", SourceTextOffsetInRun = prefix.Length + 1 } }
        })
        {
            var lines = WrapSpans(text, spans, 25d, false, measurer, CancellationToken.None);
            TestAssert.Equal(2, lines.Count);
            TestAssert.Equal(prefix + "보관", lines[0].Text);
            TestAssert.Equal("한다", lines[1].Text);
        }
    }

    public static void DocxOrdinaryHangingTabUsesContinuationOriginUnlessSuppressed()
    {
        const string text = "甲乙丙丁戊己庚辛壬";
        const string disabled = "<w:noTabHangInd/>";
        const string explicitOff = "<w:noTabHangInd w:val=\"0\"/>";
        const string authoredStop = "<w:tabs><w:tab w:val=\"left\" w:pos=\"480\" w:leader=\"dot\"/></w:tabs>";
        var measurer = new DocxTests.FamilyWidthTextMeasurer();

        foreach (var (compatibility, tabs, suppressed, firstAdvance, firstCount) in new[]
        {
            ("", "", false, 24d, 6),
            (explicitOff, "", false, 24d, 6),
            (disabled, "", true, 36d, 3),
            ("", authoredStop, false, 24d, 6),
            (disabled, authoredStop, true, 24d, 6)
        })
        {
            var document = ReadOrdinaryHangingTab(compatibility, tabs, text);
            var paragraph = document.Paragraphs.Single();
            TestAssert.Equal(suppressed, document.Settings.SuppressHangingIndentTab);
            TestAssert.Equal(suppressed, paragraph.SuppressHangingIndentTab);
            TestAssert.Equal(tabs.Length == 0 ? 0 : 1, paragraph.TabStops.Count);
            if (tabs.Length != 0)
                TestAssert.Equal("dot", paragraph.TabStops.Single().LeaderValue);

            var lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, measurer, CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTextLineLayout>().ToArray();
            TestAssert.Equal(2, lines.Length);
            TestAssert.Equal("A\t" + text[..firstCount], lines[0].Text);
            TestAssert.Equal(text[firstCount..], lines[1].Text);
            TestAssert.Equal(firstAdvance, lines[0].Segments.Single(segment => segment.Text.StartsWith('甲')).X - lines[0].X);
            TestAssert.Equal(24d, lines[1].X - lines[0].X);
        }
    }

    public static void DocxOrdinaryHangingTabAgreesWithOrderedPictureMeasurement()
    {
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        foreach (var (compatibility, advance) in new[] { ("", 24d), ("<w:noTabHangInd/>", 36d) })
        {
            var paragraph = ReadOrdinaryHangingTab(compatibility, "", "B").Paragraphs.Single();
            var image = new DocxInlineImage(10d, 10d, "image/png", null, "frame.png")
            {
                SourceRunIndex = paragraph.Runs.Max(run => run.SourceRunIndex) + 1
            };
            paragraph = paragraph with
            {
                Images = [image],
                InlineContent = DocxInlineContent.FromPrefix(paragraph.Runs, [image], CancellationToken.None)
            };
            TestAssert.True(DocxLayoutEngine.TryMeasureOrderedInlineContent(paragraph, null, measurer,
                10d, 54d, 30d, 10d, 12d, 1d, CancellationToken.None, out var ordered),
                "The left tab and following picture fit on one ordered line.");
            var line = TestAssert.NotNull(ordered).Single();
            TestAssert.Equal(advance + 5d + image.WidthPoints, line.Advance);
            TestAssert.Equal("AB", string.Concat(line.Fragments.SelectMany(fragment => fragment.Text).Select(span => span.Text)));
            TestAssert.Equal(image, line.Fragments.Select(fragment => fragment.Source).OfType<DocxInlinePicture>().Single().Image);
        }
    }

    private static DocxDocument ReadOrdinaryHangingTab(string compatibility, string tabs, string text)
    {
        const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var stream = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] =
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                "<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>" +
                "</Types>",
            ["_rels/.rels"] =
                $"<Relationships xmlns=\"{rel}\"><Relationship Id=\"main\" Type=\"{r}/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
            ["word/_rels/document.xml.rels"] =
                $"<Relationships xmlns=\"{rel}\"><Relationship Id=\"settings\" Type=\"{r}/settings\" Target=\"settings.xml\"/></Relationships>",
            ["word/settings.xml"] = $"<w:settings xmlns:w=\"{w}\"><w:compat>{compatibility}</w:compat></w:settings>",
            ["word/document.xml"] = $"""
                <w:document xmlns:w="{w}"><w:body>
                  <w:p>
                    <w:pPr>{tabs}<w:ind w:left="480" w:hanging="480"/></w:pPr>
                    <w:r><w:t>A</w:t><w:tab/><w:t>{text}</w:t></w:r>
                  </w:p>
                  <w:sectPr><w:pgSz w:w="1480" w:h="4000"/>
                    <w:pgMar w:left="200" w:right="200" w:top="200" w:bottom="200"/>
                  </w:sectPr>
                </w:body></w:document>
                """
        });
        using var package = OoxPackage.Open(stream, CancellationToken.None);
        return new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
    }

    public static void DocxParagraphLayoutWordWrapOffBreaksOverwideLatinTokens()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("ABCDEFGH", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null)
        {
            WordWrap = false,
            WordWrapValue = "0"
        };
        var document = new DocxDocument(
            45d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("ABCDE", lines[0].Text);
        TestAssert.Equal("FGH", lines[1].Text);
        TestAssert.True(lines[0].EndsWithIntraTokenBreak, "wordWrap off should permit safe character-level line breaks for overwide Latin tokens.");
    }

    public static void DocxParagraphLayoutKeepsLineWithOverflowingTerminalSpace()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:pPr><w:ind w:left="3950" w:right="3950"/></w:pPr>
                      <w:r><w:t xml:space="preserve">aaaa bbbb cccc </w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .ToArray();

        // Word measures terminal spaces but does not wrap for them (width probe 2026-09-06: a 99.3pt token stays on one 100pt line despite its 2.03pt terminal space).
        // RV06 row-end matrix: Office keeps one row-end space beyond authored trailing.
        TestAssert.Equal(1, lines.Length);
        TestAssert.Equal("aaaa bbbb cccc  ", lines[0].Text);
    }

    // Unit advances make measurement counts and break positions independent of installed fonts.
    public static void EmergencyWrapLongUnbrokenTokenBoundsWork()
    {
        AssertWrapScaling(new string((char)97, 128), 200, new[] { 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 10, 8 });
        AssertWrapScaling(new string((char)97, 256), 400, null);
        AssertWrapScaling(new string((char)97, 512), 800, null);
    }

    public static void EmergencyWrapHyphenatedTokenBoundsWork()
    {
        var token = new System.Text.StringBuilder();
        for (int i = 0; i < 512; i++)
        {
            token.Append(i % 8 == 7 ? (char)45 : (char)98);
        }

        // 64 eight-char hyphen groups break at group ends; counts must not regress.
        AssertWrapScaling(token.ToString(), 2080, null);
    }

    public static void EmergencyWrapSoftHyphenTokenKeepsStarts()
    {
        var token = new System.Text.StringBuilder();
        for (int i = 0; i < 256; i++)
        {
            token.Append(i % 16 == 15 ? (char)0xAD : (char)99);
        }

        IReadOnlyList<DocxWrappedTextLine> lines = WrapWithCounting(token.ToString(), 10d, true, out int calls);
        TestAssert.True(calls <= 14000, $"Soft-hyphen token must stay bounded, saw {calls} measures.");
        // Each 16-character period breaks into two lines. The final soft hyphen stays hidden.
        TestAssert.Equal(32, lines.Count);
        for (int i = 0; i < lines.Count; i++)
        {
            string expected = i % 2 == 0 ? "cccccccccc" : i == 31 ? "ccccc" : "ccccc\u00AD";
            TestAssert.Equal(expected, lines[i].Text);
        }
    }

    public static void EmergencyWrapMultiRunTokenKeepsStarts()
    {
        string first = new string((char)97, 100);
        string second = new string((char)98, 100);
        string third = new string((char)99, 100);
        var run1 = new DocxTextRun(first, 11d, null, false, false, false, null, "A");
        var run2 = new DocxTextRun(second, 11d, null, false, false, false, null, "B");
        var run3 = new DocxTextRun(third, 11d, null, false, false, false, null, "C");
        var spans = new[]
        {
            new DocxTextSpan(first, run1, 0, 0),
            new DocxTextSpan(second, run2, 1, 0),
            new DocxTextSpan(third, run3, 2, 0),
        };
        string token = first + second + third;
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithCounting(token, spans, 10d, true, out int calls);
        AssertPreservesSourceText(token, lines);
        TestAssert.Equal(30, lines.Count);
        foreach (DocxWrappedTextLine line in lines)
        {
            TestAssert.Equal(10, line.Text.Length);
        }

        TestAssert.True(calls <= 8600, $"Multi-run token must stay bounded, saw {calls} measures.");
    }

    public static void EmergencyWrapUnicodeBoundariesAreSafe()
    {
        // Surrogate pairs and combining marks must never split across lines.
        string token = "ab\U0001F600cdef" + new string('a', 60);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapWithCounting(token, 10d, true, out _);
        AssertPreservesSourceText(token, lines);
        foreach (DocxWrappedTextLine line in lines)
        {
            TestAssert.True(!char.IsLowSurrogate(line.Text[0]), "Line must not start inside a surrogate pair.");
            TestAssert.True(!char.IsHighSurrogate(line.Text[^1]), "Line must not end inside a surrogate pair.");
        }

        foreach (string mark in new[] { "\u0301", "\U0001E000" })
        {
            string marked = "abc" + mark + "defgh";
            var wrapped = WrapWithCounting(marked, 3d, true, out _);
            TestAssert.Equal("ab", wrapped[0].Text);
            TestAssert.True(wrapped[1].Text.StartsWith("c" + mark, StringComparison.Ordinal),
                "An emergency break keeps the combining mark with its base.");
            AssertPreservesSourceText(marked, wrapped);
        }
    }

    public static void EmergencyWrapUnfittingGlyphPreservesSource()
    {
        // No proper prefix fits: the existing overwide-token fallback must keep
        // the source, rather than failing after an arbitrary number of probes.
        string token = new string('H', 10) + new string('a', 15000);
        var measurer = new ProfilingMeasurer((run, text) => text.Sum(c => c == 'H' ? 100d : 0.01d));
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), _ => 10d, true, measurer);
        AssertPreservesSourceText(token, lines);
        TestAssert.Equal(1, lines.Count);
        TestAssert.Equal(token, lines[0].Text);
    }

    public static void EmergencyWrapMixedWidthGrowUsesFittingPrefix()
    {
        AssertMixedWidthGrow(preferred: false);
    }

    public static void PreferredWrapMixedWidthGrowUsesFittingPrefix()
    {
        AssertMixedWidthGrow(preferred: true);
    }

    private static void AssertMixedWidthGrow(bool preferred)
    {
        string head = preferred ? string.Concat(Enumerable.Repeat("i-", 350)) : new string('i', 700);
        string token = head + new string('W', 700);
        static double Width(DocxTextRun? run, string text) => text.Sum(c => c == 'W' ? 4d : 1d);
        var measurer = new ProfilingMeasurer(Width);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), _ => 700d, true, measurer);
        AssertPreservesSourceText(token, lines);
        AssertAllLinesFit(lines, _ => 700d, Width);
        TestAssert.Equal(head, lines[0].Text);
    }

    public static void EmergencyWrapCancellationDuringLongGrowThrows()
    {
        using var cancelled = new CancellationTokenSource();
        int calls = 0;
        var measurer = new ProfilingMeasurer((run, text) =>
        {
            if (++calls == 150)
            {
                cancelled.Cancel();
            }
            return text.Sum(c => c == 'W' ? 4d : 1d);
        });
        string token = new string('i', 700) + new string('W', 700);
        OperationCanceledException thrown = TestAssert.Throws<OperationCanceledException>(() =>
            WrapSpansWithWidths(token, SingleSpan(token), _ => 700d, true, measurer, cancelled.Token));
        TestAssert.Equal(cancelled.Token, thrown.CancellationToken);
    }

    public static void EmergencyWrapCancelledTokenThrows()
    {
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        var measurer = new ProfilingMeasurer(UnitWidth);
        string token = new string((char)97, 512);
        var run = new DocxTextRun(token, 11d, null, false, false, false, null, "Test");
        var spans = new[] { new DocxTextSpan(token, run, 0, 0) };
        TestAssert.Throws<OperationCanceledException>(() => WrapSpans(token, spans, 10d, true, measurer, cancelled.Token));
    }

    // Count both calls and measured characters to distinguish probe overhead from probe length.
    internal sealed class ProfilingMeasurer(Func<DocxTextRun?, string, double> width) : IDocxTextMeasurer
    {
        public int MeasureCalls;
        public long CharsMeasured;
        public double MeasureText(DocxTextRun? run, string text, double fontSize)
        {
            MeasureCalls++;
            CharsMeasured += text.Length;
            return width(run, text);
        }
    }

    private static double UnitWidth(DocxTextRun? run, string text) => text.Length;
    // Strongly uneven advances: narrow stems with very wide rounds defeat the
    // average-width fit estimate, exercising grow/shrink search depth.
    private static double AlternatingWidth(DocxTextRun? run, string text)
    {
        double width = 0d;
        foreach (char c in text)
        {
            width += c == (char)97 ? 0.5d : 8d;
        }
        return width;
    }
    // Negative tracking on AV pairs makes longer prefixes measure smaller, so prefix
    // widths are not monotonic and the shorter-safe-break fallback runs.
    private static double KernedWidth(DocxTextRun? run, string text)
    {
        double width = text.Length * 1d;
        int index = 0;
        while ((index = text.IndexOf("AV", index, StringComparison.Ordinal)) >= 0)
        {
            width -= 0.9d;
            index += 2;
        }
        return width;
    }
    // Run-varying advances for many-short-run scaling (run count varies at fixed length).
    private static double FamilyWidth(DocxTextRun? run, string text)
    {
        return text.Length * (run?.FontFamily == "Wide" ? 8d : 0.5d);
    }
    // R07.1: alternating 0.5/8.0 advances at 10pt capacity (383 calls / 17,022 chars
    // measured 2026-09-23). Bounds pin current work volume; fit plus coverage pin the
    // line contract under adversarial widths.
    public static void EmergencyWrapUnevenAdvancesBoundsWork()
    {
        var token = new System.Text.StringBuilder();
        for (int i = 0; i < 256; i++)
        {
            token.Append(i % 2 == 0 ? (char)97 : (char)98);
        }
        var measurer = new ProfilingMeasurer(AlternatingWidth);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token.ToString(), SingleSpan(token.ToString()), _ => 10d, true, measurer);
        TestAssert.True(measurer.MeasureCalls <= 1200, string.Format("Uneven advances must stay bounded, saw {0} measures.", measurer.MeasureCalls));
        TestAssert.True(measurer.CharsMeasured <= 60000, string.Format("Uneven advances must bound measured characters, saw {0}.", measurer.CharsMeasured));
        AssertPreservesSourceText(token.ToString(), lines);
        AssertAllLinesFit(lines, _ => 10d, AlternatingWidth);
    }
    // R07.1: AV-kerning makes prefix widths non-monotonic at 10pt capacity (43 calls /
    // 2,468 chars measured 2026-09-23).
    public static void EmergencyWrapNegativeTrackingBoundsWork()
    {
        var token = new System.Text.StringBuilder();
        for (int i = 0; i < 128; i++)
        {
            token.Append("AV");
        }
        var measurer = new ProfilingMeasurer(KernedWidth);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token.ToString(), SingleSpan(token.ToString()), _ => 10d, true, measurer);
        TestAssert.True(measurer.MeasureCalls <= 200, string.Format("Negative tracking must stay bounded, saw {0} measures.", measurer.MeasureCalls));
        TestAssert.True(measurer.CharsMeasured <= 10000, string.Format("Negative tracking must bound measured characters, saw {0}.", measurer.CharsMeasured));
        AssertPreservesSourceText(token.ToString(), lines);
        AssertAllLinesFit(lines, _ => 10d, KernedWidth);
    }
    // R07.1: run count varies independently at fixed 256-char length (8/16/32 runs).
    public static void EmergencyWrapManyShortRunsBoundsWork()
    {
        int calls8 = WrapFamilyRuns(8);
        int calls16 = WrapFamilyRuns(16);
        int calls32 = WrapFamilyRuns(32);
        TestAssert.True(calls16 <= 3 * calls8, string.Format("Doubling runs must scale calls linearly, saw {0} then {1}.", calls8, calls16));
        TestAssert.True(calls32 <= 3 * calls16, string.Format("Doubling runs must scale calls linearly, saw {0} then {1}.", calls16, calls32));
    }
    // R07.1: line capacity varies independently on one 256-char uniform token.
    public static void EmergencyWrapCapacityScalingBoundsWork()
    {
        string token = new string((char)97, 256);
        int calls10 = WrapUniformWithWidths(token, _ => 10d, out IReadOnlyList<DocxWrappedTextLine> lines10);
        int calls20 = WrapUniformWithWidths(token, _ => 20d, out IReadOnlyList<DocxWrappedTextLine> lines20);
        int calls40 = WrapUniformWithWidths(token, _ => 40d, out _);
        TestAssert.True(calls20 <= calls10, string.Format("Doubling capacity must not add work, saw {0} then {1}.", calls10, calls20));
        TestAssert.True(calls40 <= calls20, string.Format("Doubling capacity must not add work, saw {0} then {1}.", calls20, calls40));
        AssertPreservesSourceText(token, lines10);
        AssertPreservesSourceText(token, lines20);
    }
    // R07.1: N/2N/4N allocation evidence above fixed setup costs. GC bytes are exact
    // (not sampled), so ratios pin the growth shape deterministically.
    public static void EmergencyWrapAllocationScalesLinearly()
    {
        MeasureUniformWrap(128);
        long alloc128 = MeasureUniformWrap(128).AllocatedBytes;
        long alloc256 = MeasureUniformWrap(256).AllocatedBytes;
        long alloc512 = MeasureUniformWrap(512).AllocatedBytes;
        TestAssert.True(alloc256 - alloc128 > 0, "Growth must be observable above setup.");
        TestAssert.True(alloc512 - alloc256 <= (long)(2.5d * (alloc256 - alloc128)), string.Format("Allocations must scale linearly, saw deltas {0} then {1}.", alloc256 - alloc128, alloc512 - alloc256));
    }
    // The same layout supplies both work-volume and allocation measurements.
    public static void EmergencyWrapLargeInputsScaleLinearly()
    {
        MeasureUniformWrap(128);
        var (alloc2048, chars2048) = MeasureUniformWrap(2048);
        var (alloc4096, chars4096) = MeasureUniformWrap(4096);
        var (alloc8192, chars8192) = MeasureUniformWrap(8192);
        TestAssert.True(chars4096 <= 3L * chars2048, $"Measured characters must scale linearly, saw {chars2048} then {chars4096}.");
        TestAssert.True(chars8192 <= 3L * chars4096, $"Measured characters must scale linearly, saw {chars4096} then {chars8192}.");
        TestAssert.True(alloc2048 > 0, "Growth must be observable above setup.");
        TestAssert.True(alloc4096 <= (long)(3.5d * alloc2048), $"Allocations must scale linearly, saw {alloc2048} then {alloc4096}.");
        TestAssert.True(alloc8192 <= (long)(3.5d * alloc4096), $"Allocations must scale linearly, saw {alloc4096} then {alloc8192}.");
    }

    // RV13: wide head characters with a narrow tail defeat the chain-average
    // fit estimate, exercising the fitting-tail confirmation.
    private static double HeadWideTailNarrowWidth(DocxTextRun? run, string text)
    {
        double width = 0d;
        foreach (char c in text)
        {
            width += c == (char)72 ? 10d : c == (char)45 ? 5d : 1d;
        }
        return width;
    }

    // RV13: a mixed-width chain whose narrow tail fits must not be broken when
    // the chain-average estimate overflows. Wide head characters inflate the
    // recorded average, but the fitting emergency tail needs no break.
    public static void EmergencyWrapMixedWidthFittingTailNeedsNoBreak()
    {
        string token = new string((char)72, 10) + new string((char)108, 10);
        var measurer = new ProfilingMeasurer(HeadWideTailNarrowWidth);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), _ => 10d, true, measurer);
        AssertPreservesSourceText(token, lines);
        TestAssert.Equal(11, lines.Count);
        TestAssert.Equal(new string((char)108, 10), lines[10].Text);
        AssertAllLinesFit(lines, _ => 10d, HeadWideTailNarrowWidth);
    }

    // RV13: same fitting-tail requirement through preferred (hyphen) breaks.
    public static void PreferredWrapMixedWidthFittingTailNeedsNoBreak()
    {
        string token = new string((char)72, 10) + "-" + new string((char)108, 10);
        var measurer = new ProfilingMeasurer(HeadWideTailNarrowWidth);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), _ => 15d, true, measurer);
        AssertPreservesSourceText(token, lines);
        TestAssert.Equal(11, lines.Count);
        TestAssert.Equal("H-", lines[9].Text);
        TestAssert.Equal(new string((char)108, 10), lines[10].Text);
        AssertAllLinesFit(lines, _ => 15d, HeadWideTailNarrowWidth);
    }

    public static void PreferredWrapKeepsDiscretionaryHyphensHiddenWithinFitTolerance()
    {
        const string word = "ab\u00ADc\u00ADd";
        var measurer = new ProfilingMeasurer((_, text) => text.Sum(character => character == '\u00AD' ? 1.5d : 1d));
        foreach (bool allowOverwide in new[] { false, true })
        foreach (string prefix in new[] { "", "x " })
        {
            // The prefix forces the word to be measured against the shorter
            // remaining width before it is retried on an empty line.
            string text = prefix + word;
            var spans = SingleSpan(text);
            int wordLine = prefix.Length == 0 ? 0 : 1;
            foreach (double width in new[] { 4d, 4d - 5e-8 })
            {
                var fitting = WrapSpansWithWidths(text, spans, _ => width, allowOverwide, measurer);
                TestAssert.Equal(wordLine + 1, fitting.Count);
                if (wordLine > 0) TestAssert.Equal(prefix, fitting[0].Text);
                TestAssert.Equal("abcd", fitting[wordLine].Text);
                TestAssert.Equal(prefix.Length, fitting[wordLine].SourceTextStart);
                TestAssert.True(!fitting[wordLine].EndsWithIntraTokenBreak, "A fitting word must keep both discretionary hyphens hidden.");
            }

            var narrow = WrapSpansWithWidths(text, spans, _ => 4d - 2e-7, allowOverwide, measurer);
            TestAssert.Equal(wordLine + 2, narrow.Count);
            TestAssert.Equal("ab\u00AD", narrow[wordLine].Text);
            TestAssert.True(narrow[wordLine].EndsWithIntraTokenBreak, "An overwide word must retain its fitting discretionary break.");
            TestAssert.Equal("cd", narrow[wordLine + 1].Text);
            TestAssert.Equal(prefix.Length + 3, narrow[wordLine + 1].SourceTextStart);
        }
    }

    // R07.1: first-line (6pt) versus continuation (10pt) widths pin distinct break
    // offsets, including the ragged tail; R07.2 must preserve both widths.
    public static void WrapFirstContinuationWidthsPinStarts()
    {
        string token = new string((char)97, 128);
        var measurer = new ProfilingMeasurer((run, text) => text.Length * 1d);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), lineIndex => lineIndex == 0 ? 6d : 10d, true, measurer);
        AssertPreservesSourceText(token, lines);
        TestAssert.Equal(6, lines[0].Text.Length);
        for (int i = 1; i < lines.Count - 1; i++)
        {
            TestAssert.Equal(10, lines[i].Text.Length);
        }
        TestAssert.Equal(2, lines[lines.Count - 1].Text.Length);
        TestAssert.Equal(14, lines.Count);
    }
    // R07.1: justification stretches lines but must not re-break them: a justified
    // paragraph pins the same break offsets as its left-aligned twin.
    public static void JustifiedParagraphLineStartsArePinned()
    {
        string[] justified = LayoutLineTexts(justified: true);
        string[] plain = LayoutLineTexts(justified: false);
        TestAssert.Equal(plain.Length, justified.Length);
        TestAssert.True(justified.Length > 1, "Case must wrap to several lines.");
        for (int i = 0; i < justified.Length; i++)
        {
            TestAssert.Equal(plain[i], justified[i]);
        }
    }

    public static void Mode15JustifiedBodyFitsWholeWordsWithinBothSpaceContractionLimits()
    {
        const string prefix = "AA AA AA AA AA AA AA AA AA";
        const string longWord = "TERMINAL";
        const string shortWord = "Z";
        const int spaceCount = 9;
        const double leftMargin = 36d;
        const double rightMargin = 36d;
        const double textIndent = 36d;
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        double spaceWidth = measurer.MeasureText(null, " ", 12d);
        double spaceLimit = spaceCount * spaceWidth / 4d;
        double longWordLimit = FinalWordLimit(longWord);
        double shortWordLimit = FinalWordLimit(shortWord);
        TestAssert.True(shortWordLimit < spaceLimit && spaceLimit < longWordLimit,
            "The two inputs must exercise different contraction limits.");

        double excess = spaceLimit - 0.25d;
        var fitted = CheckFit(longWord, excess, expectedFit: true);
        CheckFit(longWord, spaceLimit + 0.25d, expectedFit: false);
        CheckFit(shortWord, shortWordLimit - 0.25d, expectedFit: true);
        CheckFit(shortWord, shortWordLimit + 0.25d, expectedFit: false);

        CheckFit(longWord, excess, expectedFit: false, compatibilityMode: 14);
        CheckFit(longWord, excess, expectedFit: false, alignment: "left");
        var split = CheckFit(longWord, excess, expectedFit: true, splitRun: true);
        var natural = CheckFit(longWord, -1d, expectedFit: true);
        var unnumbered = CheckFit(longWord, excess, expectedFit: true, numbered: false);

        TestAssert.Equal(natural.Segments[0].X, fitted.Segments[0].X);
        TestAssert.Equal(natural.Segments[0].Width, fitted.Segments[0].Width);
        TestAssert.Equal(natural.Segments[1].X, fitted.Segments[1].X);
        TestAssert.Equal(natural.Segments[2].X, fitted.Segments[2].X);
        TestAssert.True(Math.Abs(RightEdge(split) - RightEdge(fitted)) < 0.05d,
            "Splitting equally formatted source text must keep the same fitted line edge.");
        TestAssert.True(Math.Abs(RightEdge(fitted) - RightEdge(unnumbered) - textIndent) < 0.05d,
            "A generated list prefix must not consume any of the body text's contraction allowance.");

        double FinalWordLimit(string word) =>
            measurer.MeasureText(null, " " + word, 12d) * spaceCount / (3d * spaceCount - 2d);

        static double RightEdge(DocxTextLineLayout line) =>
            line.Segments.Max(segment => segment.X + segment.Width);

        DocxTextLineLayout CheckFit(string word, double overflow, bool expectedFit,
            int compatibilityMode = 15, string alignment = "both", bool splitRun = false, bool numbered = true)
        {
            string text = $"{prefix} {word}";
            double naturalWidth = measurer.MeasureText(null, text, 12d);
            int pageWidthTwips = (int)Math.Round((leftMargin + rightMargin +
                (numbered ? textIndent : 0d) + naturalWidth - overflow) * 20d);
            string runs = splitRun ? JustificationTestRun(text[..1]) + JustificationTestRun(text[1..]) : JustificationTestRun(text);
            string numbering = numbered ? """
                <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
                <w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs>
                """ : string.Empty;
            var lines = LayoutJustificationTestParagraph(numbering, runs, alignment, pageWidthTwips, measurer, compatibilityMode);

            TestAssert.True(lines.Length == (expectedFit ? 1 : 2),
                $"Mode {compatibilityMode}, {alignment}, word {word}, overflow {overflow:F2}pt should yield {(expectedFit ? 1 : 2)} line(s), saw {lines.Length}.");
            string leader = numbered ? "1.\t" : string.Empty;
            TestAssert.Equal(leader + (expectedFit ? text : prefix), lines[0].Text.TrimEnd());
            if (expectedFit)
            {
                double frameRight = pageWidthTwips / 20d - rightMargin;
                TestAssert.True(RightEdge(lines[0]) <= frameRight + 0.05d,
                    "The accepted word must fit in the rendered geometry.");
            }
            else
            {
                TestAssert.Equal(word, lines[1].Text);
            }
            return lines[0];
        }
    }

    public static void Mode15JustifiedBodyContractsOnlyAfterTheLastLeftTab()
    {
        const string prefix = "AA AA AA";
        const string middle = "BB BB BB";
        const string suffix = "CC CC CC CC CC CC";
        const string lastWord = "TERMINAL";
        const double leftMargin = 36d;
        const double rightMargin = 36d;
        const double firstTabStop = 60d;
        const double lastTabStop = 120d;
        const string tabs = """
            <w:tabs><w:tab w:val="left" w:pos="1200"/><w:tab w:val="left" w:pos="2400"/></w:tabs>
            """;
        const string tabRun = "<w:r><w:tab/></w:r>";
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        string finalField = $"{suffix} {lastWord}";
        string source = $"{prefix}\t{middle}\t{finalField}";
        string runs = JustificationTestRun(prefix) + tabRun + JustificationTestRun(middle) + tabRun + JustificationTestRun(finalField);
        double lastFieldWidth = measurer.MeasureText(null, finalField, 12d);
        double suffixLimit = finalField.Count(c => c == ' ') * measurer.MeasureText(null, " ", 12d) / 4d;

        var roomy = Layout(-1d).Single();
        double acceptedOverflow = suffixLimit - 0.25d;
        var fittedLines = Layout(acceptedOverflow);
        var wrapped = Layout(suffixLimit + 0.25d);

        TestAssert.True(fittedLines.Length == 1, "The final field can fit its whole word using its own spaces.");
        var fitted = fittedLines[0];
        TestAssert.Equal(source, fitted.Text);
        TestAssert.True(wrapped.Length == 2, "Spaces before the last tab cannot help fit the final word.");
        TestAssert.Equal($"{prefix}\t{middle}\t{suffix}", wrapped[0].Text.TrimEnd());
        TestAssert.Equal(lastWord, wrapped[1].Text);
        double middleX = leftMargin + firstTabStop;
        double suffixX = leftMargin + lastTabStop;
        var roomyPrefix = PrefixGeometry(roomy).ToArray();
        foreach (var line in new[] { roomy, fitted, wrapped[0] })
        {
            TestAssert.True(roomyPrefix.SequenceEqual(PrefixGeometry(line)),
                "Contraction must preserve every painted advance before the last tab.");
            TestAssert.Equal(leftMargin, line.Segments.First(segment => segment.Text.StartsWith('A')).X);
            TestAssert.Equal(middleX, line.Segments.First(segment => segment.Text.StartsWith('B')).X);
            TestAssert.Equal(suffixX, line.Segments.First(segment => segment.Text.StartsWith('C')).X);
        }
        double frameRight = leftMargin + lastTabStop + lastFieldWidth - acceptedOverflow;
        TestAssert.True(Math.Abs(fitted.Segments.Max(segment => segment.X + segment.Width) - frameRight) < 0.05d,
            "The complete last word must occupy the contracted final field inside the right margin.");

        int centerPosition = (int)Math.Round((lastTabStop + lastFieldWidth / 2d) * 20d);
        string centeredTabs = FormattableString.Invariant($"""
            <w:tabs><w:tab w:val="left" w:pos="1200"/><w:tab w:val="center" w:pos="{centerPosition}"/></w:tabs>
            """);
        var centered = Layout(acceptedOverflow, centeredTabs);
        TestAssert.True(centered.Length == 2, "A center tab preserves its field alignment and the ordinary wrap.");
        TestAssert.Equal(lastWord, centered[1].Text);

        IEnumerable<(string Text, double X, double Width)> PrefixGeometry(DocxTextLineLayout line) =>
            line.Segments.Where(segment => segment.X < leftMargin + lastTabStop)
                .Select(segment => (segment.Text, segment.X, segment.Width));

        DocxTextLineLayout[] Layout(double overflow, string tabProperties = tabs)
        {
            int widthTwips = (int)Math.Round((leftMargin + rightMargin + lastTabStop + lastFieldWidth - overflow) * 20d);
            return LayoutJustificationTestParagraph(tabProperties, runs, "both", widthTwips, measurer);
        }
    }

    private static string JustificationTestRun(string text) =>
        $"""<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    private static DocxTextLineLayout[] LayoutJustificationTestParagraph(string paragraphProperties, string runs,
        string alignment, int pageWidthTwips, IDocxTextMeasurer measurer, int compatibilityMode = 15)
    {
        using var stream = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", """
                <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
                <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
                </Types>
                """, StringComparison.Ordinal),
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                  <Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
                </Relationships>
                """,
            ["word/settings.xml"] = FormattableString.Invariant($"""
                <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{compatibilityMode}"/></w:compat>
                </w:settings>
                """),
            ["word/numbering.xml"] = """
                <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:abstractNum w:abstractNumId="0">
                    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="tab"/><w:lvlText w:val="%1."/>
                      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
                    </w:lvl>
                  </w:abstractNum>
                  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
                </w:numbering>
                """,
            ["word/document.xml"] = FormattableString.Invariant($"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:pPr>{paragraphProperties}<w:jc w:val="{alignment}"/></w:pPr>{runs}</w:p>
                    <w:sectPr><w:pgSz w:w="{pageWidthTwips}" w:h="15840"/>
                      <w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/>
                    </w:sectPr>
                  </w:body>
                </w:document>
                """)
        });
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        TestAssert.Equal<int?>(compatibilityMode, document.Settings.CompatibilityMode);
        return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, measurer, CancellationToken.None)
            .Pages.Single().Items.OfType<DocxTextLineLayout>().ToArray();
    }

    private static int WrapFamilyRuns(int runs)
    {
        int partLength = 256 / runs;
        var text = new System.Text.StringBuilder();
        var spans = new List<DocxTextSpan>();
        for (int i = 0; i < runs; i++)
        {
            string part = new string(i % 2 == 0 ? (char)97 : (char)98, partLength);
            text.Append(part);
            var run = new DocxTextRun(part, 11d, null, false, false, false, null, i % 2 == 0 ? "Narrow" : "Wide");
            spans.Add(new DocxTextSpan(part, run, i, 0));
        }
        var measurer = new ProfilingMeasurer(FamilyWidth);
        string token = text.ToString();
        var lines = WrapSpansWithWidths(token, spans.ToArray(), _ => 10d, true, measurer);
        AssertPreservesSourceText(token, lines);
        AssertAllLinesFit(lines, _ => 10d, FamilyWidth);
        return measurer.MeasureCalls;
    }

    private static int WrapUniformWithWidths(string token, Func<int, double> widths, out IReadOnlyList<DocxWrappedTextLine> lines)
    {
        var measurer = new ProfilingMeasurer(UnitWidth);
        lines = WrapSpansWithWidths(token, SingleSpan(token), widths, true, measurer);
        AssertAllLinesFit(lines, widths, UnitWidth);
        return measurer.MeasureCalls;
    }

    private static (long AllocatedBytes, long MeasuredCharacters) MeasureUniformWrap(int length)
    {
        string token = new('a', length);
        var spans = SingleSpan(token);
        var measurer = new ProfilingMeasurer(UnitWidth);
        Func<int, double> widths = static _ => 10d;
        long before = GC.GetAllocatedBytesForCurrentThread();
        var lines = WrapSpansWithWidths(token, spans, widths, true, measurer);
        long bytes = GC.GetAllocatedBytesForCurrentThread() - before;
        AssertPreservesSourceText(token, lines);
        AssertAllLinesFit(lines, widths, UnitWidth);
        return (bytes, measurer.CharsMeasured);
    }

    // RV13: the opportunity index must preserve exact break decisions on mixed
    // opportunity shapes (dense hyphens, long gaps, terminal runs).
    public static void EmergencyWrapOpportunityIndexPreservesBreaks()
    {
        var builder = new System.Text.StringBuilder();
        builder.Append((char)97, 300);
        for (int i = 0; i < 8; i++)
        {
            builder.Append((char)45);
            builder.Append((char)97, 60);
        }
        builder.Append((char)97, 200);
        string token = builder.ToString();
        var measurer = new ProfilingMeasurer((run, text) => text.Length * 1d);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpansWithWidths(token, SingleSpan(token), _ => 10d, true, measurer);
        AssertPreservesSourceText(token, lines);
        AssertAllLinesFit(lines, _ => 10d, (run, text) => text.Length * 1d);
        TestAssert.Equal(106, lines.Count);
        TestAssert.Equal(token.Substring(0, 10), lines[0].Text);
        TestAssert.Equal("-", lines[30].Text);
        TestAssert.Equal(token.Substring(token.Length - 10, 10), lines[105].Text);
    }


    private static DocxTextSpan[] SingleSpan(string token)
    {
        var run = new DocxTextRun(token, 11d, null, false, false, false, null, "Test");
        return new[] { new DocxTextSpan(token, run, 0, 0) };
    }

    private static void AssertPreservesSourceText(string token, IReadOnlyList<DocxWrappedTextLine> lines)
    {
        int offset = 0;
        foreach (DocxWrappedTextLine line in lines)
        {
            TestAssert.True(line.Text.Length > 0, "No empty lines.");
            TestAssert.True(token.AsSpan(offset).StartsWith(line.Text, StringComparison.Ordinal),
                $"Wrapped text differs from source at the line starting at offset {offset}.");
            offset += line.Text.Length;
        }
        TestAssert.Equal(token.Length, offset);
    }

    private static void AssertAllLinesFit(IReadOnlyList<DocxWrappedTextLine> lines, Func<int, double> widths, Func<DocxTextRun?, string, double> width)
    {
        for (int i = 0; i < lines.Count; i++)
        {
            double lineWidth = 0d;
            foreach (DocxTextSpan span in lines[i].Spans)
            {
                lineWidth += width(span.StyleRun, span.Text);
            }
            TestAssert.True(lineWidth <= widths(i) + 1e-9, string.Format("Line {0} must fit: {1} exceeds {2}.", i, lineWidth, widths(i)));
        }
    }
    private static void AssertWrapScaling(string token, int maxCalls, int[]? goldenLengths)
    {
        IReadOnlyList<DocxWrappedTextLine> lines = WrapWithCounting(token, 10d, true, out int calls);
        TestAssert.True(calls <= maxCalls, $"Token length {token.Length} must stay within {maxCalls} measures, saw {calls}.");
        if (goldenLengths is not null)
        {
            TestAssert.Equal(goldenLengths.Length, lines.Count);
            for (int i = 0; i < goldenLengths.Length; i++)
            {
                TestAssert.Equal(goldenLengths[i], lines[i].Text.Length);
            }
        }

        AssertPreservesSourceText(token, lines);
    }

    private static IReadOnlyList<DocxWrappedTextLine> WrapWithCounting(string token, double width, bool allowOverwide, out int calls)
    {
        var run = new DocxTextRun(token, 11d, null, false, false, false, null, "Test");
        var spans = new[] { new DocxTextSpan(token, run, 0, 0) };
        return WrapSpansWithCounting(token, spans, width, allowOverwide, out calls);
    }

    private static IReadOnlyList<DocxWrappedTextLine> WrapSpansWithCounting(string token, DocxTextSpan[] spans, double width, bool allowOverwide, out int calls)
    {
        var measurer = new ProfilingMeasurer(UnitWidth);
        IReadOnlyList<DocxWrappedTextLine> lines = WrapSpans(token, spans, width, allowOverwide, measurer, CancellationToken.None);
        calls = measurer.MeasureCalls;
        return lines;
    }

    private static string[] LayoutLineTexts(bool justified)
    {
        string alignment = justified ? "<w:jc w:val=\"both\"/>" : string.Empty;
        string body = "<w:p><w:pPr>" + alignment + "<w:ind w:left=\"5000\" w:right=\"5000\"/></w:pPr>"
            + "<w:r><w:t xml:space=\"preserve\">alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu</w:t></w:r></w:p>";
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + "</Types>",
            ["_rels/.rels"] = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
                + "</Relationships>",
            ["word/document.xml"] = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
                + "<w:body>" + body + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr>" + "</w:body></w:document>",
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Select(line => line.Text)
            .ToArray();
    }
    private static IReadOnlyList<DocxWrappedTextLine> WrapSpans(string token, DocxTextSpan[] spans, double width, bool allowOverwide, IDocxTextMeasurer measurer, CancellationToken cancellationToken)
    {
        return WrapSpansWithWidths(token, spans, _ => width, allowOverwide, measurer, cancellationToken);
    }
    private static IReadOnlyList<DocxWrappedTextLine> WrapSpansWithWidths(string token, DocxTextSpan[] spans, Func<int, double> widths, bool allowOverwide, IDocxTextMeasurer measurer, CancellationToken cancellationToken = default)
    {
        MethodInfo wrap = typeof(DocxLayoutEngine).GetMethod("WrapWords", BindingFlags.NonPublic | BindingFlags.Static)
            ?? throw new InvalidOperationException("Expected WrapWords.");
        try
        {
            object? result = wrap.Invoke(null, [token, spans, 0, token.Length, widths, 11d, measurer,
                Array.Empty<DocxTabStop>(), 36d, allowOverwide, null, cancellationToken, null, null, false, 1, 0, true, null, false, false]);
            return ((System.Collections.IEnumerable)result!).Cast<DocxWrappedTextLine>().ToArray();
        }
        catch (TargetInvocationException ex)
        {
            throw ex.InnerException ?? ex;
        }
    }
}
