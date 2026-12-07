using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxFontRenderingTests
{
    public static void DocxStructureSnapshotUsesBodyElementInventoryAsCanonicalSource()
    {
        DocxParagraph cellParagraph = DocxTests.CreateDocxLayoutParagraph("Cell", fontSize: 9d, lineSpacingPoints: 10d) with
        {
            StyleId = "CellStyle"
        };
        var table = new DocxTable(
            null,
            [40d],
            [new DocxTableRow([new DocxTableCell([cellParagraph], null, null, null, null, [], DocxTableCellMargins.Empty)], null)]) with {StyleId = "TableStyle" };
        var document = new DocxDocument(
            200d,
            200d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxStructureSnapshot snapshot = DocxStructureSnapshot.FromDocument(document);

        TestAssert.Equal(1, snapshot.TableBlockCount);
        TestAssert.True(snapshot.StyleUsages.Any(usage => usage.Kind == "Table" && usage.StyleId == "TableStyle" && usage.TableCount == 1), "Table style usage should come from the body block stream.");
        TestAssert.True(snapshot.StyleUsages.Any(usage => usage.Kind == "Paragraph" && usage.StyleId == "CellStyle" && usage.ParagraphCount == 1), "Cell paragraph style usage should come from the body block stream.");
    }

    public static void DocxFontPlanTextMeasurerUsesResolvedFontFace()
    {
        (FontFaceResolution Resolution, OpenTypeFont Font)? font = DocxTests.FindUsableInstalledFont();
        if (font is null)
        {
            TestAssert.Skip("Environmental precondition not met: (font is null)");
        }

        string text = "Office metrics";
        var run = new DocxTextRun(text, 12d, null, font.Value.Resolution.Bold, font.Value.Resolution.Italic, false, null, font.Value.Resolution.FamilyName)
        {
            Fonts = new DocxRunFonts(font.Value.Resolution.FamilyName, null, null, null, null, null, null, null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(run, new DocxFontCatalog([], DocxThemeFonts.Empty));
        var resolver = new DocxTests.SingleResolutionFontResolver(font.Value.Resolution);
        DocxFontPlan plan = DocxFontPlan.Create(document, resolver, CancellationToken.None);

        double measured = DocxFontPlanTextMeasurer.CreateAsync(plan, null, CancellationToken.None).GetAwaiter().GetResult().MeasureText(run, text, run.FontSize);
        double expected = DocxTests.MeasureOpenTypeText(font.Value.Font, text, run.FontSize);

        TestAssert.True(Math.Abs(measured - expected) < 0.000001d, "Font-plan measurement should use the resolved OpenType face, including TTC face index, instead of a hard-coded font.");
    }

    public static void DocxLayoutStagePositionsMixedRunSegmentsWithRunAwareMeasurer()
    {
        var narrowRun = new DocxTextRun("A", 12d, null, false, false, false, null, "Narrow");
        var wideRun = new DocxTextRun("B", 12d, null, false, false, false, null, "Wide");
        var paragraph = new DocxParagraph(
            [narrowRun, wideRun],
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
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal(5d, line.Segments[0].Width);
        TestAssert.Equal(40d, line.Segments[1].Width);
        TestAssert.Equal(line.Segments[0].X + line.Segments[0].Width, line.Segments[1].X);
    }

    public static void DocxLayoutStageIncludesRunCharacterSpacingBetweenSegments()
    {
        var firstRun = new DocxTextRun("A", 12d, null, false, false, false, null, "Narrow", 3d);
        var secondRun = new DocxTextRun("B", 12d, null, false, false, false, null, "Narrow");
        var paragraph = new DocxParagraph(
            [firstRun, secondRun],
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

        TestAssert.Equal(2, line.Segments.Count);
        TestAssert.Equal(line.Segments[0].X + line.Segments[0].Width + 3d, line.Segments[1].X);
    }

    public static void DocxLayoutStageSplitsPreservedLeadingSpaceFromFollowingWord()
    {
        var firstRun = new DocxTextRun("A", 12d, null, false, false, false, null, "Narrow");
        var secondRun = new DocxTextRun(" B", 12d, null, false, false, false, null, "Wide");
        var paragraph = new DocxParagraph(
            [firstRun, secondRun],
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
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxParagraphElement(paragraph)]);

        DocxTextLineLayout line = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTextLineLayout>()
            .Single();

        TestAssert.Equal(3, line.Segments.Count);
        TestAssert.Equal("A", line.Segments[0].Text);
        TestAssert.Equal(" ", line.Segments[1].Text);
        TestAssert.Equal("B", line.Segments[2].Text);
        TestAssert.Equal(line.Segments[1].X + line.Segments[1].Width, line.Segments[2].X);
        TestAssert.Equal("Wide", line.Segments[1].StyleRun.FontFamily ?? string.Empty);
        TestAssert.Equal("Wide", line.Segments[2].StyleRun.FontFamily ?? string.Empty);
    }

    public static void DocxLayoutStageJustifiesWrappedNonFinalLines()
    {
        var run = new DocxTextRun("A B C D E F", 12d, null, false, false, false, null, "Narrow");
        var paragraph = new DocxParagraph(
            [run],
            [],
            null,
            DocxTextAlignment.Justified,
            "both",
            0d,
            0d,
            1d,
            12d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var document = new DocxDocument(
            72d,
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
        DocxTextLineLayout firstLine = lines[0];
        TestAssert.Equal("A B C D E", string.Concat(firstLine.Segments.Select(segment => segment.Text)));
        DocxTextSegmentLayout[] words = firstLine.Segments
            .Where(segment => segment.Role == DocxTextSegmentRole.Text).ToArray();
        TestAssert.Equal("ABCDE", string.Concat(words.Select(word => word.Text)));
        TestAssert.True(firstLine.Segments.Where(segment => segment.Role == DocxTextSegmentRole.JustificationSpace)
            .All(segment => segment.Width == 0d), "Authored spaces must not add another advance to the measured gaps.");
        TestAssert.True(Math.Abs(firstLine.Width - 52d) < 0.001d, "Expected justified line inspection to expose the full paragraph width.");
        TestAssert.True(Math.Abs(words[^1].X + words[^1].Width - 62d) < 0.001d, "Expected non-final justified DOCX lines to stretch to the paragraph edge while excluding trailing wrap spaces.");
        TestAssert.True(lines[1].Width < firstLine.Width, "Expected the final line to keep its natural width instead of being justified.");
    }

    public static void DocxLayoutStageWrapsMixedRunTextWithRunAwareWidths()
    {
        var narrowRun = new DocxTextRun("A", 12d, null, false, false, false, null, "Narrow");
        var wideRun = new DocxTextRun(" B", 12d, null, false, false, false, null, "Wide");
        var paragraph = new DocxParagraph(
            [narrowRun, wideRun],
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
            60d,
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
        TestAssert.Equal("A ", lines[0].Text);
        TestAssert.Equal("B", lines[1].Text);
        TestAssert.Equal("Wide", lines[1].Segments.Single().StyleRun.FontFamily ?? string.Empty);
    }

    private const string SelectedFace = "Selection Test Face";
    private const string FallbackFace = "Selection Fallback Face";

    public static void DocxRendererUsesThemeTypefaceForThemeOnlyDefaultRun()
    {
        string opaqueFontScheme = $$"""
            <a:extLst><a:ext uri="urn:vendor:theme-options">
              <v:themeOptions xmlns:v="urn:vendor:theme-options">
                <a:fontScheme name="Saved Theme Fonts">
                  <a:majorFont><a:latin typeface="{{FallbackFace}}"/></a:majorFont>
                  <a:minorFont><a:latin typeface="{{FallbackFace}}"/></a:minorFont>
                </a:fontScheme>
              </v:themeOptions>
            </a:ext></a:extLst>
            """;
        foreach (string extension in new[] { string.Empty, opaqueFontScheme })
        {
            AssertSelectedFontPaint("<w:r><w:t>Theme default</w:t></w:r>", "Theme default",
                ("styles", "styles.xml", "wordprocessingml.styles",
                    """
                    <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                      <w:docDefaults>
                        <w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault>
                      </w:docDefaults>
                    </w:styles>
                    """),
                ("theme", "theme/theme1.xml", "theme",
                    $$"""
                    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Theme">
                      <a:themeElements>
                        <a:clrScheme name="Theme Colors">{{extension}}</a:clrScheme>
                        <a:fontScheme name="Theme Fonts">
                          <a:majorFont><a:latin typeface="{{FallbackFace}}"/></a:majorFont>
                          <a:minorFont><a:latin typeface="{{SelectedFace}}"/></a:minorFont>
                        </a:fontScheme>
                      </a:themeElements>
                    </a:theme>
                    """));
        }
    }

    public static void DocxRendererUsesFontCatalogAlternateBeforeResolverFallback()
    {
        AssertSelectedFontPaint("""
            <w:r><w:rPr><w:rFonts w:ascii="Unavailable Corporate Face" w:hAnsi="Unavailable Corporate Face"/></w:rPr><w:t>Alternate font</w:t></w:r>
            """, "Alternate font",
            ("fontTable", "fontTable.xml", "wordprocessingml.fontTable",
                $$"""
                <w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:font w:name="Unavailable Corporate Face"><w:altName w:val="{{SelectedFace}}"/></w:font>
                </w:fonts>
                """));
    }

    public static void DocxRendererKeepsLaterThemeOverLiteralInSameFontSlot()
    {
        const string text = "Theme owner";
        const string alias = "Declared alternate";
        const string missing = "Unavailable literal";
        const string minor = """w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" """;
        const string major = """w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" """;
        const string unknown = """w:asciiTheme="unknown" w:hAnsiTheme="unknown" """;

        Check("LowerLiteral", minor, SelectedFace);
        Check("DerivedTheme", null, SelectedFace);
        Check("LowerTheme", Literal(FallbackFace), FallbackFace);
        Check("LowerTheme", Literal(missing), SelectedFace);
        Check("LowerTheme", Literal(FallbackFace) + " " + minor, FallbackFace);
        Check("LowerAlias", unknown, SelectedFace);
        Check("LowerAlias", major, SelectedFace);
        Check("LowerLiteral", major, FallbackFace, majorFamily: "");
        Check("LowerMissing", major, FallbackFace, missing);

        var slots = (DocxRunFonts.Empty with { Ascii = FallbackFace, HighAnsi = FallbackFace, HighAnsiTheme = "minorHAnsi" })
            .Merge(DocxRunFonts.Empty with { AsciiTheme = "minorHAnsi" });
        TestAssert.True(!DocxFontResolver.SameTypefaceSelection(slots, FallbackFace, DocxFontSlot.Ascii, DocxFontSlot.HighAnsi),
            "The later ASCII theme must not alter or share the high-ANSI choice.");

        void Check(string style, string? fonts, string family, string? lastResortRequest = null,
            string majorFamily = "Unavailable theme")
        {
            string directFonts = fonts is null ? "" : $"<w:rFonts {fonts}/>";
            AssertFontPaint($"""<w:r><w:rPr><w:rStyle w:val="{style}"/>{directFonts}</w:rPr><w:t>{text}</w:t></w:r>""",
                text, family, lastResortRequest,
                ("styles", "styles.xml", "wordprocessingml.styles",
                    $$"""
                    <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                      {{Style("LowerLiteral", Literal(FallbackFace))}}
                      {{Style("DerivedTheme", minor, "LowerLiteral")}}
                      {{Style("LowerTheme", minor)}}
                      {{Style("LowerAlias", Literal(alias))}}
                      {{Style("LowerMissing", Literal(missing))}}
                    </w:styles>
                    """),
                ("theme", "theme/theme1.xml", "theme",
                    $$"""
                    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Theme">
                      <a:themeElements>
                        <a:fontScheme name="Theme Fonts">
                          <a:majorFont><a:latin typeface="{{majorFamily}}"/></a:majorFont>
                          <a:minorFont><a:latin typeface="{{SelectedFace}}"/></a:minorFont>
                        </a:fontScheme>
                      </a:themeElements>
                    </a:theme>
                    """),
                ("fontTable", "fontTable.xml", "wordprocessingml.fontTable",
                    $$"""
                    <w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                      <w:font w:name="{{alias}}"><w:altName w:val="{{SelectedFace}}"/></w:font>
                    </w:fonts>
                    """));
        }

        static string Literal(string name) => $"""w:ascii="{name}" w:hAnsi="{name}" """;

        static string Style(string name, string fonts, string? basedOn = null)
        {
            string inheritance = basedOn is null ? "" : $"""<w:basedOn w:val="{basedOn}"/>""";
            return $"""<w:style w:type="character" w:styleId="{name}">{inheritance}<w:rPr><w:rFonts {fonts}/></w:rPr></w:style>""";
        }
    }

    private static void AssertSelectedFontPaint(string run, string text,
        params (string Relationship, string Target, string ContentType, string Xml)[] parts) =>
        AssertFontPaint(run, text, SelectedFace, null, parts);

    private static void AssertFontPaint(string run, string text, string family, string? lastResortRequest,
        params (string Relationship, string Target, string ContentType, string Xml)[] parts)
    {
        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", string.Concat(parts.Select(part =>
                $"""<Override PartName="/word/{part.Target}" ContentType="application/vnd.openxmlformats-officedocument.{part.ContentType}+xml"/>""")) + "</Types>"),
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = $$"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                {{string.Concat(parts.Select(part => $"""<Relationship Id="{part.Relationship}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{part.Relationship}" Target="{part.Target}"/>"""))}}
                </Relationships>
                """,
            ["word/document.xml"] = $$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>{{run}}</w:p>
                    <w:p><w:r><w:rPr><w:rFonts w:ascii="{{SelectedFace}}" w:hAnsi="{{SelectedFace}}"/></w:rPr><w:t>Independent face</w:t></w:r></w:p>
                    <w:p><w:r><w:rPr><w:rFonts w:ascii="{{FallbackFace}}" w:hAnsi="{{FallbackFace}}"/></w:rPr><w:t>Fallback control</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        };
        foreach (var part in parts)
            entries.Add("word/" + part.Target, part.Xml);

        using var stream = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(stream, CancellationToken.None);
        var document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        var resolver = new FontTests.FamilyFontResolver(new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase)
        {
            [SelectedFace] = TestFontBuilder.CreateFontWithFamilyNames((0x0409, SelectedFace)),
            [FallbackFace] = TestFontBuilder.CreateFontWithFamilyNames((0x0409, FallbackFace))
        }, FallbackFace);
        if (lastResortRequest is not null)
        {
            var resolution = DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Single(item => item.Run.Text == text);
            TestAssert.Equal(DocxTypefaceResolutionSource.ResolverFallback, resolution.Source);
            TestAssert.Equal(lastResortRequest, resolution.RequestedFamily);
        }
        var page = new DocxRenderer(resolver, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
        var rows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
            .Where(show => show.Text.Length != 0).GroupBy(show => show.Y).ToArray();
        (string Text, string Family)[] expected = [(text, family), ("Independent face", SelectedFace), ("Fallback control", FallbackFace)];
        TestAssert.Equal(expected.Length, rows.Length);
        for (int i = 0; i < rows.Length; i++)
        {
            TestAssert.Equal(expected[i].Text, string.Concat(rows[i].Select(show => show.Text)).TrimEnd(' '));
            TestAssert.True(rows[i].All(show => show.Font.Font.FamilyName == expected[i].Family),
                $"'{expected[i].Text}' must paint with the embedded {expected[i].Family}.");
        }
    }

    public static void DocxRendererEmbedsResolvedTrueTypeCollectionFace()
    {
        string fontsDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (!Directory.Exists(fontsDirectory))
        {
            TestAssert.Skip("Environmental precondition not met: (!Directory.Exists(fontsDirectory))");
        }

        var resolver = new WindowsFontResolver(fontsDirectory);
        (FontFaceResolution Resolution, string FirstFamily)? collectionFace = resolver.GetDiscoveredFonts()
            .Where(f => f.FontFaceIndex > 0 && f.Source is FileFontProgramSource && Regex.IsMatch(f.FamilyName, @"^[A-Za-z0-9 ._-]+$"))
            .Select(f => DocxTests.TryLoadCollectionFace(f))
            .Where(item => item is not null)
            .Select(item => item!.Value)
            .FirstOrDefault(item => !item.Resolution.FamilyName.Equals(item.FirstFamily, StringComparison.OrdinalIgnoreCase) &&
                !PdfEmbeddedFont.SanitizeName(item.Resolution.FamilyName).StartsWith(PdfEmbeddedFont.SanitizeName(item.FirstFamily), StringComparison.Ordinal) &&
                !PdfEmbeddedFont.SanitizeName(item.FirstFamily).StartsWith(PdfEmbeddedFont.SanitizeName(item.Resolution.FamilyName), StringComparison.Ordinal));
        if (collectionFace is null)
        {
            TestAssert.Skip("Environmental precondition not met: (collectionFace is null)");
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
            ["word/document.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:r>
                        <w:rPr><w:rFonts w:ascii="{{collectionFace.Value.Resolution.FamilyName}}" w:hAnsi="{{collectionFace.Value.Resolution.FamilyName}}"/></w:rPr>
                        <w:t>Collection face</w:t>
                      </w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = resolver });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        string expected = "+" + PdfEmbeddedFont.SanitizeName(collectionFace.Value.Resolution.FamilyName);
        string firstFace = "+" + PdfEmbeddedFont.SanitizeName(collectionFace.Value.FirstFamily);
        TestAssert.Contains("/BaseFont /", pdf); TestAssert.Contains(expected, pdf);
        TestAssert.True(!pdf.Contains(firstFace, StringComparison.Ordinal), "Expected DOCX embedding to honor the resolved TrueType collection face index.");
    }

    public static void DocxRendererEmitsDistinctResourcesForResolvedRunTypefaces()
    {
        string fontsDirectory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (!Directory.Exists(fontsDirectory))
        {
            TestAssert.Skip("Environmental precondition not met: (!Directory.Exists(fontsDirectory))");
        }

        (FontFaceResolution Resolution, OpenTypeFont Font)? first = DocxTests.FindUsableInstalledFont();
        if (first is null)
        {
            TestAssert.Skip("Environmental precondition not met: (first is null)");
        }

        (FontFaceResolution Resolution, OpenTypeFont Font)? second = DocxTests.FindUsableInstalledFontExcept(first.Value.Resolution.FamilyName);
        if (second is null ||
            string.Equals(first.Value.Resolution.Source.StableId, second.Value.Resolution.Source.StableId, StringComparison.OrdinalIgnoreCase) &&
            first.Value.Resolution.FontFaceIndex == second.Value.Resolution.FontFaceIndex)
        {
            TestAssert.Skip("Environmental precondition not met: (second is null || string.Equals(first.Value.Resolution.Source.StableId, second.Value.Resolution.Source.StableId, StringComparison.OrdinalIgnoreCase) && first.Value.Resolution.FontFaceIndex == second.Value.Resolution.FontFaceIndex)");
        }

        string firstFamily = System.Security.SecurityElement.Escape(first.Value.Resolution.FamilyName) ?? first.Value.Resolution.FamilyName;
        string secondFamily = System.Security.SecurityElement.Escape(second.Value.Resolution.FamilyName) ?? second.Value.Resolution.FamilyName;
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
            ["word/document.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:r>
                        <w:rPr><w:rFonts w:ascii="{{firstFamily}}" w:hAnsi="{{firstFamily}}"/></w:rPr>
                        <w:t>First face</w:t>
                      </w:r>
                      <w:r>
                        <w:rPr><w:rFonts w:ascii="{{secondFamily}}" w:hAnsi="{{secondFamily}}"/></w:rPr>
                        <w:t>Second face</w:t>
                      </w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = new WindowsFontResolver(fontsDirectory) });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 ", pdf);
        TestAssert.Contains("/F2 ", pdf);
        TestAssert.Contains("/BaseFont /", pdf); TestAssert.Contains("+" + PdfEmbeddedFont.SanitizeName(first.Value.Resolution.FamilyName), pdf);
        TestAssert.Contains("/BaseFont /", pdf); TestAssert.Contains("+" + PdfEmbeddedFont.SanitizeName(second.Value.Resolution.FamilyName), pdf);
    }

    public static void DocxRendererDoesNotSynthesizeBoldWhenResolvedFaceIsBold()
    {
        (FontFaceResolution Resolution, OpenTypeFont Font)? font = DocxTests.FindUsableInstalledFont();
        if (font is null)
        {
            TestAssert.Skip("Environmental precondition not met: (font is null)");
        }

        string family = System.Security.SecurityElement.Escape(font.Value.Resolution.FamilyName) ?? font.Value.Resolution.FamilyName;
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
            ["word/document.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p>
                      <w:r>
                        <w:rPr><w:b/><w:rFonts w:ascii="{{family}}" w:hAnsi="{{family}}"/></w:rPr>
                        <w:t>Resolved bold face</w:t>
                      </w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var resolver = new DocxTests.SingleResolutionFontResolver(font.Value.Resolution);

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = resolver });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(2, DocxTests.CountPdfTextShows(pdf));
    }

    public static void DocxRendererDoesNotSynthesizeBoldForImplicitDefaultBoldFace()
    {
        (FontFaceResolution Resolution, OpenTypeFont Font)? font = DocxTests.FindUsableInstalledFont();
        if (font is null)
        {
            TestAssert.Skip("Environmental precondition not met: (font is null)");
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
                    <w:p>
                      <w:r>
                        <w:rPr><w:b/></w:rPr>
                        <w:t>Default bold face</w:t>
                      </w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var resolver = new DocxTests.SingleResolutionFontResolver(font.Value.Resolution);

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = resolver });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(2, DocxTests.CountPdfTextShows(pdf));
    }

    public static void DocxCffSubstitutionMatchesTrueTypeRendering()
    {
        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffFamily");
        byte[] fallbackBytes = TestFontBuilder.CreateTestFont();
        var run = new DocxTextRun("Hello", 12d, null, false, false, false, null, "CffFamily")
        {
            Fonts = new DocxRunFonts("CffFamily", null, null, null, null, null, null, null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(run, new DocxFontCatalog([], DocxThemeFonts.Empty));
        var cffDiagnostics = new List<OoxPdfDiagnostic>();
        PdfPage cffPage = new DocxRenderer(new DocxTests.CffPrimaryFontResolver(cffBytes, fallbackBytes), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(document, cffDiagnostics.Add, CancellationToken.None).ToBlockingEnumerable()
            .Single();
        var ttDiagnostics = new List<OoxPdfDiagnostic>();
        PdfPage ttPage = new DocxRenderer(new DocxTests.CffPrimaryFontResolver(cffBytes, fallbackBytes, emitCff: false), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(document, ttDiagnostics.Add, CancellationToken.None).ToBlockingEnumerable()
            .Single();

        TestAssert.Equal(ttPage.Content, cffPage.Content);
        TestAssert.True(!ttDiagnostics.Any(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"), "TrueType rendering must not report a substitution.");
        var fallback = cffPage.Fonts.Single();
        TestAssert.True(fallback.Font.Font.HasTrueTypeOutlines, "Emitted font must be embeddable.");
        TestAssert.Contains("TestFont", fallback.Font.BaseFontName);
        TestAssert.DoesNotContain("CffFamily", fallback.Font.BaseFontName);
        var glyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(cffPage, usePageCoordinates: false,
            fontResourceFilter: name => name == fallback.ResourceName);
        TestAssert.Equal("Hello", string.Concat(glyphs.Select(show => show.Text)).TrimEnd(' '));

        var warning = cffDiagnostics.Single(diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES");
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Contains("CffFamily", warning.Message);
        TestAssert.Equal("Document fallback typeface", warning.Fallback);
    }

    public static void DocxCffFallbackCandidateSkipsWithDiagnostic()
    {
        string fontsDirectory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows),
            "Fonts");
        string arial = Path.Combine(fontsDirectory, "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met.");
        }

        byte[] arialBytes = File.ReadAllBytes(arial);
        if (OpenTypeFont.Load(arialBytes).MapCodePoint(0x1F600) != 0)
        {
            TestAssert.Skip("Environmental precondition not met.");
        }

        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffSymbol");
        byte[] fallbackBytes = TestFontBuilder.CreateTestFont();
        var resolver = new CffCandidateFontResolver(arialBytes, cffBytes, fallbackBytes);
        var run = new DocxTextRun("A\U0001F600", 12d, null, false, false, false, null, "Arial")
        {
            Fonts = new DocxRunFonts("Arial", null, null, null, null, null, null, null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(
            run,
            new DocxFontCatalog([], DocxThemeFonts.Empty));
        var diagnostics = new List<OoxPdfDiagnostic>();
        List<PdfPage> pages = new DocxRenderer(
                resolver,
                OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().ToList();

        TestAssert.Equal(1, pages.Count);
        PdfPage page = pages[0];
        TestAssert.True(
            page.Fonts.All(font => !font.Font.BaseFontName.Contains(
                "CffSymbol",
                StringComparison.Ordinal)),
            "CFF candidate must not be embedded.");
        TestAssert.True(
            DocxTests.CountPdfTextShows(page.Content) >= 2,
            "Fallback-covered text must be painted.");
        OoxPdfDiagnostic warning = TestAssert.NotNull(
            diagnostics.SingleOrDefault(
                diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"));
        TestAssert.Contains("CffSymbol", warning.Message);
    }


    public static void DocxCffOnlyResolverRendersWithoutThrowing()
    {
        byte[] cffBytes = TestFontBuilder.CreateCffKindFont("CffOnly");
        var resolver = new CffOnlyFontResolver(cffBytes);
        var run = new DocxTextRun("Hello", 12d, null, false, false, false, null, "Anything")
        {
            Fonts = new DocxRunFonts("Anything", null, null, null, null, null, null, null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(
            run,
            new DocxFontCatalog([], DocxThemeFonts.Empty));
        var diagnostics = new List<OoxPdfDiagnostic>();
        List<PdfPage> pages = new DocxRenderer(
                resolver,
                OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().ToList();

        TestAssert.Equal(1, pages.Count);
        TestAssert.True(
            diagnostics.Any(
                diagnostic => diagnostic.Id == "FONT_UNSUPPORTED_OUTLINES"),
            "CFF-only rendering must report the substitution.");
    }

    internal sealed class CffCandidateFontResolver(
        byte[] arialBytes,
        byte[] cffBytes,
        byte[] fallbackBytes) : IFontResolver
    {
        public FontFaceResolution Resolve(FontRequest request)
        {
            bool cff = request.FamilyName.Equals(
                "Symbol",
                StringComparison.OrdinalIgnoreCase);
            bool arial = request.FamilyName.Equals(
                "Arial",
                StringComparison.OrdinalIgnoreCase);
            byte[] bytes = cff ? cffBytes : arial ? arialBytes : fallbackBytes;
            string stableId = cff ? "cff-test" : arial ? "arial-test" : "tt-test";
            string family = cff ? "CffSymbol" : arial ? "Arial" : "FallbackFamily";
            var source = new MemoryFontProgramSource(stableId, bytes);
            return new FontFaceResolution(
                request.FamilyName,
                family,
                new FontStyleKey(
                    request.Bold,
                    request.Italic,
                    request.Bold ? 700 : 400,
                    0,
                    false),
                source,
                IsFallback: false);
        }
    }

    internal sealed class CffOnlyFontResolver(byte[] cffBytes) : IFontResolver
    {
        public FontFaceResolution Resolve(FontRequest request)
        {
            var source = new MemoryFontProgramSource("cff-only-test", cffBytes);
            return new FontFaceResolution(
                request.FamilyName,
                "CffOnly",
                new FontStyleKey(
                    request.Bold,
                    request.Italic,
                    request.Bold ? 700 : 400,
                    0,
                    false),
                source,
                IsFallback: false);
        }
    }
}
