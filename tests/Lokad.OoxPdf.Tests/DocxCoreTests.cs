using System.Globalization;
using System.IO.Compression;
using System.Numerics;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxCoreTests
{
    public static void DocxReaderDocumentDefaultOwnerControlsUnspecifiedLineSpacing()
    {
        foreach (string scope in new[] { "bare", "defaults", "normal-unset", "normal-278", "paragraph-defaults", "paragraph-defaults-empty", "normal-278-paragraph-defaults" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
                "CompositionProbes", "line-spacing-owner-" + scope + ".docx"));
            var document = DocxTests.ReadDocx(path, mode);
            double expected = scope is "paragraph-defaults" or "paragraph-defaults-empty" ? 1d : 278d / 240d;
            TestAssert.Equal(6, document.Paragraphs.Count);
            TestAssert.True(document.Paragraphs.All(paragraph => paragraph.LineSpacingFactor == expected),
                "Declared document defaults, including an empty owner, supply single spacing; inherited explicit line values and implicit Normal retain their own spacing.");
        }
    }

    public static void DocxReaderDefaultOwnerSuppliesParagraphAfterFallback()
    {
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "CompositionProbes", "line-spacing-owner-paragraph-defaults-empty.docx"));
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        foreach (var (owner, expected) in new (string, double)[]
        {
            ("absent", DocxDefaults.DefaultParagraphAfterSpacingPoints), ("empty-wrapper", 0d),
            ("empty-properties", 0d), ("explicit-properties", 5d)
        })
        {
            using var package = new MemoryStream();
            using (var source = File.OpenRead(path)) source.CopyTo(package);
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
            {
                Update("word/styles.xml", styles =>
                {
                    XElement wrapper = styles.Root!.Element(w + "docDefaults")!.Element(w + "pPrDefault")!;
                    switch (owner)
                    {
                        case "absent": wrapper.Remove(); break;
                        case "empty-wrapper": wrapper.RemoveNodes(); break;
                        case "explicit-properties":
                            wrapper.Element(w + "pPr")!.Add(new XElement(w + "spacing", new XAttribute(w + "after", "100")));
                            break;
                    }
                });
                Update("word/document.xml", document =>
                {
                    var spacing = document.Root!.Element(w + "body")!.Elements(w + "p")
                        .Select(p => p.Element(w + "pPr")!.Element(w + "spacing")!).ToArray();
                    spacing[0].Attribute(w + "after")!.Remove();
                    spacing[2].SetAttributeValue(w + "afterLines", "100");
                    spacing[3].SetAttributeValue(w + "afterLines", "100");
                    spacing[3].SetAttributeValue(w + "afterAutospacing", "1");
                });

                void Update(string part, Action<XDocument> edit)
                {
                    using var stream = archive.GetEntry(part)!.Open();
                    XDocument xml = XDocument.Load(stream);
                    edit(xml);
                    stream.SetLength(0);
                    stream.Position = 0;
                    xml.Save(stream);
                }
            }

            foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
            {
                package.Position = 0;
                var paragraphs = DocxTests.ReadDocx(package, mode).Paragraphs;
                TestAssert.Equal(owner == "absent" ? 278d / 240d : 1d, paragraphs[0].LineSpacingFactor);
                TestAssert.Equal(expected, paragraphs[0].SpacingAfterPoints);
                TestAssert.Equal(0d, paragraphs[1].SpacingAfterPoints);
                double lineHeight = paragraphs[2].Runs.Max(run => run.FontSize) * paragraphs[2].LineSpacingFactor;
                TestAssert.True(Math.Abs(lineHeight - paragraphs[2].SpacingAfterPoints) < 0.000001d,
                    "One authored line of after spacing keeps the resolved paragraph line height.");
                TestAssert.Equal(14d, paragraphs[3].SpacingAfterPoints);
            }
        }
    }

    public static void DocxReaderExplicitTextWrappingBreakPreservesSourceMeaning()
    {
        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>
                """,
            ["_rels/.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="document" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
                """,
            ["word/document.xml"] = """
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                  <w:p><w:r><w:t>Alpha</w:t><w:br/><w:t>Beta</w:t></w:r></w:p>
                  <w:p><w:r><w:t>Alpha</w:t><w:br w:type="textWrapping"/><w:t>Beta</w:t></w:r></w:p>
                  <w:p><w:r><w:t>Alpha</w:t><w:cr/><w:t>Beta</w:t></w:r></w:p>
                  <w:p><w:sdt><w:sdtPr><w:tag w:val="line-break"/></w:sdtPr><w:sdtContent>
                    <w:r><w:t>Alpha</w:t></w:r><w:r><w:br w:type="textWrapping"/></w:r><w:r><w:t>Beta</w:t></w:r>
                  </w:sdtContent></w:sdt></w:p>
                </w:body></w:document>
                """
        };
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            using var input = TestFixtures.CreateZipPackage(entries);
            var document = new DocxReader().Read(OoxPackage.Open(input, default), null, default, markupMode: mode);
            TestAssert.Equal(4, document.Paragraphs.Count);
            foreach (var paragraph in document.Paragraphs)
            {
                TestAssert.Equal("Alpha\nBeta", string.Concat(paragraph.Runs.Select(run => run.Text)));
            }
        }
    }

    public static void DocxReaderTextWhitespaceMatchesOffice()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>  alpha  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t xml:space="preserve">  alpha  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p xml:space="preserve"><w:r><w:t>  alpha  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r xml:space="preserve"><w:t>  alpha  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p xml:space="preserve"><w:r><w:t xml:space="default">  alpha  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t>alpha</w:t></w:r><w:r><w:t>  </w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t>alpha  beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t>&#160;alpha&#160;</w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t>&#9;alpha&#10;</w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:r><w:t xml:space="preserve">&#9;alpha&#10;</w:t></w:r><w:r><w:t>beta</w:t></w:r></w:p>
                    <w:p><w:del w:id="1"><w:r><w:delText>  old  </w:delText></w:r></w:del></w:p>
                    <w:p><w:del w:id="2"><w:r><w:delText xml:space="preserve">  old  </w:delText></w:r></w:del></w:p>
                    <w:p><w:r><w:t>alpha</w:t><w:tab/><w:t>beta</w:t><w:br/><w:t>gamma</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.AllMarkup);
        string[] expected = ["alphabeta", "  alpha  beta", "alphabeta", "alphabeta", "alphabeta", "alphabeta", "alpha  beta", "\u00A0alpha\u00A0beta", "alphabeta", " alpha beta", "old", "  old  ", "alpha\tbeta\ngamma"];
        TestAssert.Equal(expected.Length, document.Paragraphs.Count);
        for (int i = 0; i < expected.Length; i++)
        {
            TestAssert.Equal(expected[i], string.Concat(document.Paragraphs[i].Runs.Select(run => run.Text)));
        }
    }

    public static void DocxStoryIdPreservesLegacySpellings()
    {
        // T03: every layout story kind renders the exact string the layout
        // strings previously carried, so inspection snapshots stay byte-identical.
        TestAssert.Equal("Body", DocxStoryId.Body().ToKindString());
        TestAssert.Equal("TableCell", DocxStoryId.TableCell().ToKindString());
        TestAssert.Equal("Header", DocxStoryId.Header("default").ToKindString());
        TestAssert.Equal("Footer", DocxStoryId.Footer("even").ToKindString());
        TestAssert.Equal("Comment", DocxStoryId.Related(DocxRelatedStoryKind.Comment).ToKindString());
        TestAssert.Equal("Footnote", DocxStoryId.Related(DocxRelatedStoryKind.Footnote).ToKindString());
        TestAssert.Equal("Endnote", DocxStoryId.Related(DocxRelatedStoryKind.Endnote).ToKindString());
        TestAssert.Equal("TextBox", DocxStoryId.Related(DocxRelatedStoryKind.TextBox).ToKindString());
        TestAssert.Equal("first", DocxStoryId.HeaderOrFooter(true, "first").VariantType);
        TestAssert.Equal(DocxStoryKind.Footer, DocxStoryId.HeaderOrFooter(false, null).Kind);
    }

    public static void DocxReaderParsesOnOffRunProperties()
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
                      <w:r><w:rPr><w:b w:val="on"/><w:i w:val="off"/></w:rPr><w:t>OnOff</w:t></w:r>
                      <w:r><w:rPr><w:b w:val="off"/><w:i w:val="on"/></w:rPr><w:t>OffOn</w:t></w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxParagraph paragraph = document.Paragraphs[0];
        TestAssert.True(paragraph.Runs[0].Bold, "Expected w:b w:val=\"on\" to enable bold.");
        TestAssert.True(paragraph.Runs[0].Italic == false, "Expected w:i w:val=\"off\" to disable italic.");
        TestAssert.True(paragraph.Runs[1].Bold == false, "Expected w:b w:val=\"off\" to disable bold.");
        TestAssert.True(paragraph.Runs[1].Italic, "Expected w:i w:val=\"on\" to enable italic.");
    }

    public static void DocxReaderParsesRunCharacterSpacing()
    {
        foreach (var (wide, tight) in new[] { ("40", "-20"), ("2pt", "-1pt") })
        {
            DocxParagraph paragraph = ReadSpacingProbe($$"""
                <w:p>
                  <w:r><w:rPr><w:spacing w:val="{{wide}}"/></w:rPr><w:t>Wide</w:t></w:r>
                  <w:r><w:rPr><w:spacing w:val="{{tight}}"/></w:rPr><w:t>Tight</w:t></w:r>
                </w:p>
                """).Paragraphs.Single();
            TestAssert.Equal(2d, paragraph.Runs[0].CharacterSpacingPoints);
            TestAssert.Equal(-1d, paragraph.Runs[1].CharacterSpacingPoints);
        }
    }

    public static void DocxReaderKeepsPhysicalRunSizesByScriptSlot()
    {
        var paragraphs = ReadSpacingProbe("""
            <w:p>
              <w:r><w:rPr><w:sz w:val="13.125pt"/><w:szCs w:val="1.125pc"/><w:spacing w:val="0.125pt"/></w:rPr><w:t>A</w:t></w:r>
              <w:r><w:rPr><w:cs/><w:sz w:val="13.125pt"/><w:szCs w:val="1.125pc"/></w:rPr><w:t>&#x05D0;</w:t></w:r>
            </w:p>
            <w:p><w:r><w:rPr><w:cs/><w:sz w:val="26"/><w:szCs w:val="-15pt"/><w:spacing w:val="+0.125pt"/></w:rPr>
              <w:t>&#x05D0;</w:t></w:r></w:p>
            """).Paragraphs;
        var runs = paragraphs[0].Runs;
        TestAssert.Equal(2, runs.Count);
        TestAssert.Equal(13.125d, runs[0].FontSize);
        TestAssert.Equal(13.5d, runs[1].FontSize);
        TestAssert.Equal(0.125d, runs[0].CharacterSpacingPoints);
        var fallback = paragraphs[1].Runs.Single();
        TestAssert.Equal(13d, fallback.FontSize);
        TestAssert.Equal(0d, fallback.CharacterSpacingPoints);
    }

    public static void DocxRendererEmitsRunCharacterSpacingAsPositionedGlyphs()
    {
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var unspaced = Paint("0");
        var spaced = Paint("40");
        TestAssert.Equal(spaced, Paint("2pt"));
        TestAssert.Equal(Paint("-20"), Paint("-1pt"));
        TestAssert.Equal(unspaced.First, spaced.First);
        TestAssert.Equal(unspaced.Second.Y, spaced.Second.Y);
        TestAssert.True(Math.Abs(spaced.Second.X - unspaced.Second.X - 2d) < .002d,
            "The second painted glyph moves two points while the first glyph keeps its origin.");

        (Vector2 First, Vector2 Second) Paint(string spacing)
        {
            var document = ReadSpacingProbe($$"""
                <w:p>
                  <w:r><w:rPr><w:sz w:val="24"/><w:spacing w:val="{{spacing}}"/></w:rPr><w:t>AB</w:t></w:r>
                </w:p>
                """);
            var page = renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "AB");
            TestAssert.Equal(2, glyphs.Count);
            return (glyphs[0].Origin, glyphs[1].Origin);
        }
    }

    public static void DocxMissingGlyphReplacementKeepsPhysicalAdvanceAcrossRunSplits()
    {
        const string period = "\u3002";
        const string bracket = "\uFF09";
        const string paintedText = "P??H";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var literal = Render(paintedText);
            TestAssert.Equal(0, literal.Diagnostics.Count);
            var expected = PortableRenderingTests.ReadPaintedSourceLabel(literal.Page, paintedText);

            var whole = Render("P" + period + bracket + "H");
            var split = Render("P" + period, bracket, "H");
            TestAssert.Equal(whole.Diagnostics.Single(), split.Diagnostics.Single());
            foreach (var variant in new[] { whole, split })
            {
                var warning = variant.Diagnostics.Single();
                TestAssert.Equal("FONT_MISSING_GLYPHS", warning.Id);
                TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                TestAssert.Contains("U+3002, U+FF09", warning.Message);
                var actual = PortableRenderingTests.ReadPaintedSourceLabel(variant.Page, paintedText);
                TestAssert.True(expected.Zip(actual).All(pair => Vector2.Distance(pair.First.Origin, pair.Second.Origin) < .01f),
                    "Both painted replacements and the following marker must stay at the literal question-mark positions.");
            }

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(params string[] texts)
            {
                string runs = string.Concat(texts.Select(text => $"<w:r><w:rPr><w:sz w:val=\"24\"/></w:rPr><w:t>{text}</w:t></w:r>"));
                var document = ReadSpacingProbe($"<w:p>{runs}</w:p>", mode);
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = renderer.RenderPagesAsync(document, diagnostics.Add, CancellationToken.None)
                    .ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    private static DocxDocument ReadSpacingProbe(string paragraphs, OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final)
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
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
                    {{paragraphs}}
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        return DocxTests.ReadDocx(input, mode);
    }

    public static void OfficePdfTextProfileExposesWordNumberedListCharacterSpacing()
    {
        TestAssert.Equal(0.048d, OfficePdfTextEmissionProfile.ObservedWordNumberedListTextStateCharacterSpacing(12d));
        TestAssert.Equal(0.044d, OfficePdfTextEmissionProfile.ObservedWordNumberedListTextStateCharacterSpacing(11d));
    }

    public static void DocxTextEmissionPlannerOwnsListLabelTextStateTarget()
    {
        var decimalLabel = new DocxListLabel("1", "decimal", "%1.", "tab", "7", 0, DocxNumberingIndent.Empty, DocxTextRunStyle.Empty);
        var bulletLabel = new DocxListLabel("*", "bullet", "\uF0B7", "tab", "7", 0, DocxNumberingIndent.Empty, DocxTextRunStyle.Empty);
        var decimalRun = new DocxTextRun("1", 12d, null, false, false, false, null, null);
        var bulletRun = new DocxTextRun("*", 12d, null, false, false, false, null, null);
        DocxTextStateCharacterSpacingTarget decimalTarget = DocxTextEmissionPlanner.TextStateCharacterSpacingTargetForListLabel(decimalLabel, 12d);
        DocxTextStateCharacterSpacingTarget bulletTarget = DocxTextEmissionPlanner.TextStateCharacterSpacingTargetForListLabel(bulletLabel, 12d);
        DocxTextEmissionPlan decimalPlan = DocxTextEmissionPlanner.CreateForListLabel(decimalRun, decimalLabel);
        DocxTextEmissionPlan bulletPlan = DocxTextEmissionPlanner.CreateForListLabel(bulletRun, bulletLabel);

        TestAssert.Equal(0.048d, DocxTextEmissionPlanner.TextStateCharacterSpacingTargetForListLabel(decimalLabel, 12d).CharacterSpacing);
        TestAssert.Equal(0d, DocxTextEmissionPlanner.TextStateCharacterSpacingTargetForListLabel(bulletLabel, 12d).CharacterSpacing);
        TestAssert.Equal(0.048d, decimalTarget.CharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.ListLabel, decimalTarget.Source);
        TestAssert.Equal(0d, bulletTarget.CharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.ListLabel, bulletTarget.Source);
        TestAssert.Equal(0.048d, decimalPlan.PdfCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.ListLabel, decimalPlan.PdfCharacterSpacingSource);
        TestAssert.True(!decimalPlan.CompensatePdfCharacterSpacing, "List-label PDF text state should be emitted, not folded into layout positioning.");
        TestAssert.Equal(0d, bulletPlan.PdfCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.ListLabel, bulletPlan.PdfCharacterSpacingSource);
    }

    public static void DocxTextEmissionPlannerOwnsPdfTextStateAndPositioningSpacing()
    {
        var run = new DocxTextRun("Tracked", 11d, null, false, false, false, null, null, 0.25d);

        DocxTextEmissionPlan plan = DocxTextEmissionPlanner.Create(run, 11d, pdfCharacterSpacing: 0.05d, compensatePdfCharacterSpacing: true, source: DocxTextStateCharacterSpacingSource.None);

        TestAssert.Equal(11.04d, plan.PdfFontSize);
        TestAssert.Equal(0.05d, plan.PdfCharacterSpacing);
        TestAssert.Equal(0.20d, plan.PositioningCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.Explicit, plan.PdfCharacterSpacingSource);
        TestAssert.True(plan.CompensatePdfCharacterSpacing, "Planner should record that positioned glyph advances compensate PDF Tc.");
    }

    public static void DocxTextEmissionPlannerKeepsNumberedLabelTcOutOfPositioning()
    {
        var run = new DocxTextRun("1", 12d, null, false, false, false, null, null);
        double numberedTc = OfficePdfTextEmissionProfile.ObservedWordNumberedListTextStateCharacterSpacing(12d);

        DocxTextEmissionPlan plan = DocxTextEmissionPlanner.Create(run, 12d, numberedTc, compensatePdfCharacterSpacing: false, source: DocxTextStateCharacterSpacingSource.None);

        TestAssert.Equal(12d, plan.PdfFontSize);
        TestAssert.Equal(numberedTc, plan.PdfCharacterSpacing);
        TestAssert.Equal(0d, plan.PositioningCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.Explicit, plan.PdfCharacterSpacingSource);
        TestAssert.True(!plan.CompensatePdfCharacterSpacing, "Numbered labels use PDF Tc as emitted text state, not as a compensated layout offset.");
    }

    public static void DocxTextEmissionPlannerOwnsTerminalSegmentPlanOverride()
    {
        var run = new DocxTextRun("Body", 11d, null, false, false, false, null, null, 0.25d);

        DocxTextEmissionPlan textPlan = DocxTextEmissionPlanner.CreateForEmissionSegment(
            run,
            11d,
            pdfCharacterSpacing: 0.05d,
            DocxTextStateCharacterSpacingSource.AdvanceTarget,
            compensatePdfCharacterSpacing: false,
            isTerminalLineSpace: false);
        DocxTextEmissionPlan terminalPlan = DocxTextEmissionPlanner.CreateForEmissionSegment(
            run,
            11d,
            pdfCharacterSpacing: 0.05d,
            DocxTextStateCharacterSpacingSource.AdvanceTarget,
            compensatePdfCharacterSpacing: false,
            isTerminalLineSpace: true);

        TestAssert.Equal(0.05d, textPlan.PdfCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.AdvanceTarget, textPlan.PdfCharacterSpacingSource);
        TestAssert.True(!textPlan.CompensatePdfCharacterSpacing, "Non-terminal segments should preserve the caller's compensation mode.");
        TestAssert.Equal(11.04d, terminalPlan.PdfFontSize);
        TestAssert.Equal(0d, terminalPlan.PdfCharacterSpacing);
        TestAssert.Equal(DocxTextStateCharacterSpacingSource.TerminalLineSpace, terminalPlan.PdfCharacterSpacingSource);
        TestAssert.True(terminalPlan.CompensatePdfCharacterSpacing, "Terminal spaces should always be planned through the neutral terminal-space path.");
        TestAssert.Equal(0.25d, terminalPlan.PositioningCharacterSpacing);
    }

    public static void DocxTextEmissionPlannerSplitsDashPunctuationIntoOperationParts()
    {
        var run = new DocxTextRun("Alpha-Beta", 10d, null, false, false, false, null, null);
        var segment = new DocxTextSegmentLayout("Alpha-Beta", run, 20d, 100d, null, 0d, 0d, DocxTextStateCharacterSpacingSource.None, true, -1, 0, DocxTextSegmentRole.Text);

        IReadOnlyList<DocxTextEmissionPart> parts = DocxTextEmissionPlanner.SplitOfficeTextOperationParts(segment, 10d, new DocxTests.FontSizeWidthTextMeasurer());

        TestAssert.Equal(3, parts.Count);
        TestAssert.Equal("Alpha", parts[0].Text);
        TestAssert.Equal("-", parts[1].Text);
        TestAssert.Equal("Beta", parts[2].Text);
        TestAssert.Equal(20d, parts[0].X);
        TestAssert.Equal(70d, parts[1].X);
        TestAssert.Equal(80d, parts[2].X);
        TestAssert.Equal(40d, parts[2].Width);
    }

    public static void DocxTextEmissionPlannerKeepsWholeOperationWithoutMeasurer()
    {
        var run = new DocxTextRun("Alpha-Beta", 10d, null, false, false, false, null, null);
        var segment = new DocxTextSegmentLayout("Alpha-Beta", run, 20d, 50d, null, 0d, 0d, DocxTextStateCharacterSpacingSource.None, true, -1, 0, DocxTextSegmentRole.Text);

        IReadOnlyList<DocxTextEmissionPart> parts = DocxTextEmissionPlanner.SplitOfficeTextOperationParts(segment, 10d, null);

        TestAssert.Equal(1, parts.Count);
        TestAssert.Equal("Alpha-Beta", parts[0].Text);
        TestAssert.Equal(20d, parts[0].X);
        TestAssert.Equal(50d, parts[0].Width);
    }

    public static void DocxTextEmissionPlannerSkipsEmptyOperationParts()
    {
        var run = new DocxTextRun(string.Empty, 10d, null, false, false, false, null, null);
        var segment = new DocxTextSegmentLayout(string.Empty, run, 20d, 0d, null, 0d, 0d, DocxTextStateCharacterSpacingSource.None, true, -1, 0, DocxTextSegmentRole.Text);

        IReadOnlyList<DocxTextEmissionPart> parts = DocxTextEmissionPlanner.SplitOfficeTextOperationParts(segment, 10d, new DocxTests.FontSizeWidthTextMeasurer());

        TestAssert.Equal(0, parts.Count);
    }

    public static void DocxTextEmissionPlannerClassifiesTextWithoutExposingIt()
    {
        DocxTextEmissionCharacterProfile profile = DocxTextEmissionPlanner.ClassifyText("A9 -+");

        TestAssert.Equal(1, profile.LetterCount);
        TestAssert.Equal(1, profile.DigitCount);
        TestAssert.Equal(1, profile.WhitespaceCount);
        TestAssert.Equal(1, profile.PunctuationCount);
        TestAssert.Equal(1, profile.SymbolCount);
        TestAssert.Equal(0, profile.OtherCount);
    }

    public static void DocxReaderPreservesDocumentSettingsCompatibilityFacts()
    {
        const string compatibilityMode = """<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>""";
        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/_rels/document.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                </Relationships>
                """,
            ["word/settings.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:defaultTabStop w:val="720"/>
                  <w:characterSpacingControl w:val="doNotCompress"/>
                  <w:revisionView w:markup="1" w:comments="0" w:insDel="1" w:formatting="0"/>
                  <w:mirrorMargins/>
                  <w:footnotePr>
                    <w:pos w:val="pageBottom"/>
                    <w:numFmt w:val="lowerRoman"/>
                    <w:numStart w:val="4"/>
                    <w:numRestart w:val="continuous"/>
                  </w:footnotePr>
                  <w:endnotePr>
                    <w:pos w:val="docEnd"/>
                    <w:numFmt w:val="upperLetter"/>
                    <w:numStart w:val="2"/>
                  </w:endnotePr>
                  <w:compat>
                    {{compatibilityMode}}
                  </w:compat>
                </w:settings>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>Settings</w:t><w:commentReference w:id="1"/></w:r></w:p>
                    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Grid</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        };

        var diagnostics = new List<OoxPdfDiagnostic>();
        DocxDocument document = Read(diagnostics.Add);

        TestAssert.True(!diagnostics.Any(diagnostic => diagnostic.Feature == "comments"),
            "Resolved document settings suppress comment printing and its warning even in an AllMarkup request.");

        TestAssert.Equal(36d, document.Settings.DefaultTabStopPoints ?? 0d);
        TestAssert.True(document.Settings.RevisionViewSettings.ShowMarkup == true, "revisionView markup=1 should opt in.");
        TestAssert.True(document.Settings.RevisionViewSettings.ShowComments == false, "revisionView comments=0 should opt out.");
        TestAssert.True(document.Settings.RevisionViewSettings.ShowInsertionsAndDeletions == true, "revisionView insDel=1 should opt in.");
        TestAssert.True(document.Settings.RevisionViewSettings.ShowFormatting == false, "revisionView formatting=0 should opt out.");
        TestAssert.True(document.Settings.MirrorMargins == true, "Empty mirrorMargins should opt in.");
        TestAssert.True(document.Settings.MirrorMarginsValue is null, "Val-less mirrorMargins should keep a null source token.");
        TestAssert.Equal("pageBottom", document.Settings.FootnoteReferenceSettings.PositionValue ?? string.Empty);
        TestAssert.Equal("lowerRoman", document.Settings.FootnoteReferenceSettings.NumberFormatValue ?? string.Empty);
        TestAssert.Equal(4, document.Settings.FootnoteReferenceSettings.NumberStart ?? 0);
        TestAssert.Equal("continuous", document.Settings.FootnoteReferenceSettings.NumberRestartValue ?? string.Empty);
        TestAssert.Equal("docEnd", document.Settings.EndnoteReferenceSettings.PositionValue ?? string.Empty);
        TestAssert.Equal("upperLetter", document.Settings.EndnoteReferenceSettings.NumberFormatValue ?? string.Empty);
        TestAssert.Equal(2, document.Settings.EndnoteReferenceSettings.NumberStart ?? 0);
        CheckTableGrid(document, true);

        const string nameOnly = """<w:compatSetting w:name="compatibilityMode"/>""";
        string originalSettings = entries["word/settings.xml"];
        foreach (var (setting, expectLegacyGrid) in new[]
        {
            (string.Empty, false),
            ("""<w:compatSetting w:name="CompatibilityMode" w:val="15"/>""", false),
            (nameOnly, true),
            ("""<w:compatSetting w:name="compatibilityMode" w:uri="urn:alternate" w:val="unknown"/>""" + nameOnly, true)
        })
        {
            entries["word/settings.xml"] = originalSettings.Replace(compatibilityMode, setting, StringComparison.Ordinal);
            CheckTableGrid(Read(), expectLegacyGrid);
        }

        DocxDocument Read(Action<OoxPdfDiagnostic>? sink = null)
        {
            using MemoryStream stream = TestFixtures.CreateZipPackage(entries);
            using OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            return new DocxReader().Read(package, sink, CancellationToken.None, OoxPdfDocxMarkupMode.AllMarkup);
        }

        static void CheckTableGrid(DocxDocument document, bool expectLegacyGrid)
        {
            TestAssert.Equal(expectLegacyGrid, document.Settings.HasCompatibilityMode);
            TestAssert.Equal(expectLegacyGrid, document.BodyElements.OfType<DocxTableElement>().Single().Table.UseLegacyTableGrid);
        }
    }

    public static void DocxReaderAppliesAutoLineSpacingAsTwoHundredFortieths()
    {
        DocxParagraph paragraph = ReadSpacingProbe("""
            <w:p>
              <w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>Auto line spacing</w:t></w:r>
            </w:p>
            """).Paragraphs.Single();
        TestAssert.Equal(1.15d, paragraph.LineSpacingFactor);
    }

    public static void DocxReaderUsesWordDefaultAutoLineSpacingWhenLineTokenIsAbsent()
    {
        DocxDocument document = ReadSpacingProbe("""
            <w:p>
              <w:pPr><w:spacing w:before="36" w:after="0"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>Missing line token</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>No spacing token</w:t></w:r>
            </w:p>
            """);

        TestAssert.Equal(2, document.Paragraphs.Count);
        // Office default auto spacing is 278/240 (w15-w20 pitch probes: style-less 11pt Arial body pitches 14.64 with after 0, so factor about 1.1573 on single 12.65; Normal styles resolve 278/240 exactly).
        TestAssert.Equal(278d / 240d, document.Paragraphs[0].LineSpacingFactor);
        TestAssert.Equal(278d / 240d, document.Paragraphs[1].LineSpacingFactor);
    }

    public static void DocxReaderPreservesRunFontTokens()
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
                      <w:r>
                        <w:rPr>
                          <w:rFonts w:ascii="Corporate Sans" w:hAnsi="Corporate Sans" w:eastAsia="Yu Gothic" w:cs="Arial"
                            w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:csTheme="minorBidi"/>
                        </w:rPr>
                        <w:t>Font tokens</w:t>
                      </w:r>
                    </w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        DocxRunFonts fonts = document.Paragraphs.Single().Runs.Single().Fonts;
        TestAssert.Equal("Corporate Sans", fonts.Ascii ?? string.Empty);
        TestAssert.Equal("Corporate Sans", fonts.HighAnsi ?? string.Empty);
        TestAssert.Equal("Yu Gothic", fonts.EastAsia ?? string.Empty);
        TestAssert.Equal("Arial", fonts.ComplexScript ?? string.Empty);
        TestAssert.Equal("minorHAnsi", fonts.AsciiTheme ?? string.Empty);
        TestAssert.Equal("minorHAnsi", fonts.HighAnsiTheme ?? string.Empty);
        TestAssert.Equal("minorEastAsia", fonts.EastAsiaTheme ?? string.Empty);
        TestAssert.Equal("minorBidi", fonts.ComplexScriptTheme ?? string.Empty);
    }

    public static void DocxFontResolverBuildsLatinTypefaceCandidatesFromCatalogAndTheme()
    {
        var catalog = new DocxFontCatalog(
            [new DocxFontTableEntry("Corporate Sans", "Aptos", null)],
            new DocxThemeFonts("Aptos Display", "Aptos", null, null, null, null));
        var run = new DocxTextRun("Text", 11d, null, false, false, false, null, "Corporate Sans")
        {
            Fonts = new DocxRunFonts(
                Ascii: "Corporate Sans",
                HighAnsi: null,
                EastAsia: null,
                ComplexScript: null,
                AsciiTheme: "minorHAnsi",
                HighAnsiTheme: null,
                EastAsiaTheme: null,
                ComplexScriptTheme: null)
        };

        DocxTypefaceCandidates candidates = DocxFontResolver.ResolveTypeface(run, catalog);

        TestAssert.Equal("Corporate Sans", candidates.Primary ?? string.Empty);
        TestAssert.Equal("Aptos", candidates.Alternate ?? string.Empty);
        TestAssert.Equal("Aptos", candidates.Theme ?? string.Empty);
    }

    public static void DocxFontResolverBuildsEastAsianTypefaceCandidatesFromCatalogAndTheme()
    {
        var catalog = new DocxFontCatalog(
            [new DocxFontTableEntry("Corporate East", "Installed East", "80")],
            new DocxThemeFonts(
                "Theme Display",
                "Theme Sans",
                MajorComplexScriptTypeface: null, MinorComplexScriptTypeface: null, MajorEastAsiaTypeface: "Theme East Display",
                MinorEastAsiaTypeface: "Theme East"));
        var run = new DocxTextRun("\u6f22\u5b57", 11d, null, false, false, false, null, "Latin Sans")
        {
            Fonts = new DocxRunFonts(
                Ascii: "Latin Sans",
                HighAnsi: null,
                EastAsia: "Corporate East",
                ComplexScript: null,
                AsciiTheme: "majorHAnsi",
                HighAnsiTheme: null,
                EastAsiaTheme: "minorEastAsia",
                ComplexScriptTheme: null)
        };

        DocxTypefaceCandidates candidates = DocxFontResolver.ResolveTypeface(run, catalog);

        TestAssert.Equal("Corporate East", candidates.Primary ?? string.Empty);
        TestAssert.Equal("Installed East", candidates.Alternate ?? string.Empty);
        TestAssert.Equal("Theme East", candidates.Theme ?? string.Empty);
    }

    public static void DocxFontPlanResolvesEastAsianAndComplexScriptThemeTypefaces()
    {
        var eastAsianRun = new DocxTextRun("\u6f22\u5b57", 11d, null, false, false, false, null, "Latin Sans")
        {
            Fonts = new DocxRunFonts(
                Ascii: "Latin Sans",
                HighAnsi: null,
                EastAsia: "Corporate East",
                ComplexScript: null,
                AsciiTheme: null,
                HighAnsiTheme: null,
                EastAsiaTheme: "minorEastAsia",
                ComplexScriptTheme: null)
        };
        var complexScriptRun = new DocxTextRun("\u0633\u0644\u0627\u0645", 11d, null, false, false, false, null, "Latin Sans")
        {
            Fonts = new DocxRunFonts(
                Ascii: "Latin Sans",
                HighAnsi: null,
                EastAsia: null,
                ComplexScript: "Corporate Bidi",
                AsciiTheme: null,
                HighAnsiTheme: null,
                EastAsiaTheme: null,
                ComplexScriptTheme: "minorBidi")
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(
            [eastAsianRun, complexScriptRun],
            new DocxFontCatalog(
                [
                    new DocxFontTableEntry("Corporate East", "Installed East", "80"),
                    new DocxFontTableEntry("Corporate Bidi", "Installed Bidi", "B2")
                ],
                new DocxThemeFonts(
                    "Theme Display",
                    "Theme Sans",
                    MajorComplexScriptTypeface: null, MajorEastAsiaTypeface: null, MinorComplexScriptTypeface: "Theme Bidi",
                    MinorEastAsiaTypeface: "Theme East")));
        var resolver = new MapFontResolver(["Theme East", "Theme Bidi"], "Resolver Fallback");
        DocxFontPlan fontPlan = DocxFontPlan.Create(document, resolver, CancellationToken.None);

        DocxResolvedRunTypeface eastAsian = fontPlan.Runs.Single(run => run.Run.Text == "\u6f22\u5b57");
        DocxResolvedRunTypeface complexScript = fontPlan.Runs.Single(run => run.Run.Text == "\u0633\u0644\u0627\u0645");

        TestAssert.Equal(DocxTypefaceResolutionSource.Theme, eastAsian.Source);
        TestAssert.Equal("Theme East", eastAsian.RequestedFamily ?? string.Empty);
        TestAssert.Equal("Corporate East|Installed East|Theme East", string.Join("|", eastAsian.CandidateFamilies));
        TestAssert.Equal(DocxTypefaceResolutionSource.Theme, complexScript.Source);
        TestAssert.Equal("Theme Bidi", complexScript.RequestedFamily ?? string.Empty);
        TestAssert.Equal("Corporate Bidi|Installed Bidi|Theme Bidi", string.Join("|", complexScript.CandidateFamilies));
    }

    public static void DocxFontPlanSkipsBlankThemeAndAlternateFamilies()
    {
        const string han = "漢字";
        const string forced = "Forced script";
        const string latin = "Latin";
        var eastAsian = new DocxTextRun(han, 11d, null, false, false, false, null, null)
        {
            Fonts = DocxRunFonts.Empty with { EastAsiaTheme = "minorEastAsia" }
        };
        var forcedBidi = new DocxTextRun(forced, 11d, null, false, false, false, null, "Latin Primary")
        {
            Fonts = DocxRunFonts.Empty with { ComplexScriptTheme = "minorBidi" },
            ForceComplexScript = true
        };
        var latinWithAlternate = new DocxTextRun(latin, 11d, null, false, false, false, null, "Missing Primary")
        {
            Fonts = DocxRunFonts.Empty with { AsciiTheme = "minorHAnsi" }
        };

        var resolver = new NonblankFontPlanResolver();
        var theme = new DocxThemeFonts(null, "Theme Latin", null, "   ", null, "");
        var catalog = new DocxFontCatalog([new DocxFontTableEntry("Missing Primary", " ", null)], theme);
        var document = DocxTests.CreateFontPlanDocument([eastAsian, forcedBidi, latinWithAlternate], catalog);
        var plan = DocxFontPlan.Create(document, resolver, default);

        AssertPlan(plan, han, "", "Times New Roman", DocxTypefaceResolutionSource.ResolverFallback);
        AssertPlan(plan, forced, "Latin Primary", "Latin Primary", DocxTypefaceResolutionSource.Primary);
        AssertPlan(plan, latin, "Missing Primary|Theme Latin", "Theme Latin", DocxTypefaceResolutionSource.Theme);

        var declared = catalog with
        {
            Entries = [new DocxFontTableEntry("Missing Primary", "Alternate Latin", null)],
            ThemeFonts = theme with { MinorComplexScriptTypeface = "Theme Bidi", MinorEastAsiaTypeface = "Theme East" }
        };
        var nonblank = DocxTests.CreateFontPlanDocument([eastAsian, forcedBidi, latinWithAlternate], declared);
        var nonblankPlan = DocxFontPlan.Create(nonblank, resolver, default);

        AssertPlan(nonblankPlan, han, "Theme East", "Theme East", DocxTypefaceResolutionSource.Theme);
        AssertPlan(nonblankPlan, forced, "Theme Bidi", "Theme Bidi", DocxTypefaceResolutionSource.Theme);
        AssertPlan(nonblankPlan, latin, "Missing Primary|Alternate Latin|Theme Latin",
            "Alternate Latin", DocxTypefaceResolutionSource.FontTableAlternate);

        static void AssertPlan(DocxFontPlan plan, string text, string candidates, string selected, DocxTypefaceResolutionSource source)
        {
            var run = plan.Runs.Single(item => item.Run.Text == text);
            TestAssert.Equal(candidates, string.Join("|", run.CandidateFamilies));
            TestAssert.Equal(selected, run.ResolvedFamily);
            TestAssert.Equal(source, run.Source);
        }
    }

    private sealed class NonblankFontPlanResolver : IFontResolver
    {
        private readonly MapFontResolver inner = new(
            ["Times New Roman", "Latin Primary", "Theme Latin", "Theme Bidi", "Theme East", "Alternate Latin"], "Resolver Fallback");

        public FontFaceResolution Resolve(FontRequest request)
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(request.FamilyName);
            return inner.Resolve(request);
        }
    }

    public static void DocxFontPlanKeepsPrimaryBeforeAlternateAndTheme()
    {
        var run = new DocxTextRun("Text", 11d, null, true, true, false, null, "Corporate Sans")
        {
            Fonts = new DocxRunFonts(
                Ascii: "Corporate Sans",
                HighAnsi: null,
                EastAsia: null,
                ComplexScript: null,
                AsciiTheme: "majorHAnsi",
                HighAnsiTheme: null,
                EastAsiaTheme: null,
                ComplexScriptTheme: null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(
            run,
            new DocxFontCatalog(
                [new DocxFontTableEntry("Corporate Sans", "Installed Sans", null)],
                new DocxThemeFonts("Theme Display", "Theme Sans", null, null, null, null)));
        var resolver = new MapFontResolver(["Corporate Sans", "Installed Sans", "Theme Display"], "Resolver Fallback");

        DocxResolvedRunTypeface resolved = DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Single();

        TestAssert.Equal(DocxTypefaceResolutionSource.Primary, resolved.Source);
        TestAssert.Equal("Corporate Sans", resolved.RequestedFamily ?? string.Empty);
        TestAssert.Equal("Corporate Sans", resolved.ResolvedFamily ?? string.Empty);
        TestAssert.True(resolved.Resolution?.Bold == true && resolved.Resolution?.Italic == true, "Expected run style to flow into the font request.");
    }

    public static void DocxFontPlanUsesWordClassicTypefaceBeforeModernFallbacks()
    {
        var run = new DocxTextRun("Undeclared Latin", 11d, null, true, true, false, null, null);
        DocxDocument document = DocxTests.CreateFontPlanDocument(run, DocxFontCatalog.Empty);
        var resolver = new MapFontResolver(["Times New Roman", "Aptos", "Calibri", "Arial"], "Resolver Fallback");
        DocxResolvedRunTypeface resolved = DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Single();
        TestAssert.Equal("Times New Roman", resolved.ResolvedFamily ?? string.Empty);
        TestAssert.True(resolved.Resolution?.Bold == true && resolved.Resolution?.Italic == true,
            "The undeclared family fallback preserves the requested face style.");

        resolver = new MapFontResolver([DocxRenderer.DefaultDocumentTypefaceRequest, "Times New Roman", "Aptos"], "Resolver Fallback");
        resolved = DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Single();
        TestAssert.Equal(DocxRenderer.DefaultDocumentTypefaceRequest, resolved.ResolvedFamily ?? string.Empty);
    }

    public static void DocxFontPlanPrefersOfficeBodyFontForImplicitDefaultTypeface()
    {
        var run = new DocxTextRun("Office default", 11d, null, true, false, false, null, null);
        DocxDocument document = DocxTests.CreateFontPlanDocument(run, DocxFontCatalog.Empty);
        var resolver = new MapFontResolver(["Aptos", "Calibri", "Arial"], "Resolver Fallback");

        DocxResolvedRunTypeface resolved = DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Single();

        TestAssert.Equal(DocxTypefaceResolutionSource.ResolverFallback, resolved.Source);
        TestAssert.Equal(DocxRenderer.DefaultDocumentTypefaceRequest, resolved.RequestedFamily ?? string.Empty);
        TestAssert.Equal("Aptos", resolved.ResolvedFamily ?? string.Empty);
        TestAssert.True(resolved.Resolution?.Bold == true, "Implicit default runs should preserve requested style when resolving the Office body fallback.");
    }

    public static void DocxFontPlanUsesBodyElementInventoryAsCanonicalSource()
    {
        var bodyRun = new DocxTextRun("Body", 11d, null, false, false, false, null, "Body Sans")
        {
            Fonts = new DocxRunFonts("Body Sans", null, null, null, null, null, null, null)
        };
        DocxParagraph bodyParagraph = DocxTests.CreateFontPlanParagraph(bodyRun);
        var cellRun = new DocxTextRun("Cell", 11d, null, false, false, false, null, "Cell Sans")
        {
            Fonts = new DocxRunFonts("Cell Sans", null, null, null, null, null, null, null)
        };
        DocxParagraph cellParagraph = DocxTests.CreateFontPlanParagraph(cellRun);
        var table = new DocxTable(
            null,
            [40d],
            [new DocxTableRow([new DocxTableCell([cellParagraph], null, null, null, null, [], DocxTableCellMargins.Empty)], null)]);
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
            [new DocxParagraphElement(bodyParagraph), new DocxTableElement(table)]);
        var resolver = new MapFontResolver(["Body Sans", "Cell Sans"], "Resolver Fallback");

        string plannedTexts = string.Join("|", DocxFontPlan.Create(document, resolver, CancellationToken.None).Runs.Select(run => run.Run.Text).Order(StringComparer.Ordinal));

        TestAssert.Equal("Body|Cell", plannedTexts);
    }

    public static void DocxBlockTraversalNormalizesStaticStoryBodyFallbacks()
    {
        DocxParagraph legacyFallback = DocxTests.CreateDocxLayoutParagraph("Legacy", 12d, 12d);
        DocxParagraph bodyParagraph = DocxTests.CreateDocxLayoutParagraph("BodyMap", 12d, 12d);
        var bodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
        {
            ["default"] = [new DocxParagraphElement(bodyParagraph)],
            ["even"] = []
        };
        IReadOnlyList<DocxParagraph> referenced = DocxBlockTraversal
            .EnumerateReferencedStaticStoryParagraphs(bodyElementsByType, [legacyFallback]).ToArray();
        DocxDocument legacyOnly = DocxTests.CreateLayoutTestDocument([]) with { HeaderParagraphs = [legacyFallback] };
        DocxDocument withBlocks = legacyOnly with { HeaderBodyElementsByType = bodyElementsByType };
        DocxLayoutEngine.BuildEffectiveSectionSettings(withBlocks, out var selected);
        DocxLayoutEngine.BuildEffectiveSectionSettings(legacyOnly, out var fallback);

        TestAssert.Equal("BodyMap", referenced.Single().Runs.Single().Text);
        TestAssert.Equal("BodyMap", DocxBlockTraversal.EnumerateDirectParagraphs(
            selected.PageSettings.HeaderBodyElementsByType["default"]).Single().Runs.Single().Text);
        TestAssert.Equal(0, selected.PageSettings.HeaderBodyElementsByType["even"].Count);
        TestAssert.True(!selected.PageSettings.HeaderBodyElementsByType.ContainsKey("first"),
            "An undefined variant has no story owner.");
        TestAssert.Equal("Legacy", DocxBlockTraversal.EnumerateDirectParagraphs(
            fallback.PageSettings.HeaderBodyElementsByType["default"]).Single().Runs.Single().Text);
    }

    public static void DocxDocumentCompatibilityInventoriesDeriveFromBodyElements()
    {
        DocxParagraph bodyParagraph = DocxTests.CreateDocxLayoutParagraph("Body", 12d, 12d);
        DocxParagraph nestedParagraph = DocxTests.CreateDocxLayoutParagraph("Nested", 12d, 12d);
        var nestedTable = new DocxTable(
            null,
            [40d],
            [new DocxTableRow([new DocxTableCell([nestedParagraph], null, null, null, null, [], DocxTableCellMargins.Empty)], 20d)]);
        DocxTableCell cell = new([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxTableElement(nestedTable)]
        };
        var bodyTable = new DocxTable(null, [60d], [new DocxTableRow([cell], 30d)]);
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
            [new DocxParagraphElement(bodyParagraph), new DocxTableElement(bodyTable)]);

        TestAssert.Equal("Body", document.Paragraphs.Single().Runs.Single().Text);
        TestAssert.Equal("Body|Nested", string.Join("|", DocxBlockTraversal.EnumerateBodyParagraphs(document).Select(paragraph => paragraph.Runs.Single().Text)));
        TestAssert.Equal("Body", string.Join("|", DocxBlockTraversal.EnumerateDirectParagraphs(document.BodyElements).Select(paragraph => paragraph.Runs.Single().Text)));
        TestAssert.Equal(2, document.Tables.Count);
    }

    public static void DocxRelatedStoryCompatibilityInventoriesDeriveFromBodyElements()
    {
        DocxParagraph bodyParagraph = DocxTests.CreateDocxLayoutParagraph("Story", 12d, 12d);
        DocxParagraph nestedParagraph = DocxTests.CreateDocxLayoutParagraph("Nested", 12d, 12d);
        var nestedTable = new DocxTable(
            null,
            [40d],
            [new DocxTableRow([new DocxTableCell([nestedParagraph], null, null, null, null, [], DocxTableCellMargins.Empty)], 20d)]);
        DocxTableCell cell = new([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxTableElement(nestedTable)]
        };
        var storyTable = new DocxTable(null, [60d], [new DocxTableRow([cell], 30d)]);
        var story = new DocxRelatedStory(
            DocxRelatedStoryKind.Comment,
            "/word/comments.xml",
            "1",
            [new DocxParagraphElement(bodyParagraph), new DocxTableElement(storyTable)], null);

        TestAssert.Equal("Story", story.Paragraphs.Single().Runs.Single().Text);
        TestAssert.Equal("Story|Nested", string.Join("|", DocxBlockTraversal.EnumerateBodyParagraphs(story).Select(paragraph => paragraph.Runs.Single().Text)));
        TestAssert.Equal("Story", string.Join("|", DocxBlockTraversal.EnumerateDirectParagraphs(story.BodyElements).Select(paragraph => paragraph.Runs.Single().Text)));
        TestAssert.Equal(2, story.Tables.Count);
    }

    public static void DocxFontPlanSnapshotReportsPrivateSafeCounts()
    {
        var primaryRun = new DocxTextRun("Primary", 11d, null, false, false, false, null, "Primary Sans")
        {
            Fonts = new DocxRunFonts("Primary Sans", null, null, null, null, null, null, null)
        };
        var alternateRun = new DocxTextRun("Alternate", 11d, null, false, false, false, null, "Corporate Sans")
        {
            Fonts = new DocxRunFonts("Corporate Sans", null, null, null, null, null, null, null)
        };
        var fallbackRun = new DocxTextRun("Fallback", 11d, null, false, false, false, null, null);
        DocxDocument document = DocxTests.CreateFontPlanDocument(
            [primaryRun, alternateRun, primaryRun with { Text = "Repeated primary" }, fallbackRun],
            new DocxFontCatalog(
                [new DocxFontTableEntry("Corporate Sans", "Installed Sans", null)],
                DocxThemeFonts.Empty));
        var resolver = new MapFontResolver(["Primary Sans", "Installed Sans"], "Resolver Fallback");

        DocxFontPlanSnapshot snapshot = new DocxRenderer(resolver, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).InspectFontPlan(document);

        TestAssert.Equal(4, snapshot.RunCount);
        TestAssert.Equal(2, snapshot.PrimaryCount);
        TestAssert.Equal(1, snapshot.FontTableAlternateCount);
        TestAssert.Equal(0, snapshot.ThemeCount);
        TestAssert.Equal(1, snapshot.ResolverFallbackCount);
        TestAssert.Equal(0, snapshot.MissingCount);
        TestAssert.Equal(3, snapshot.DistinctCandidateFamilyCount);
        TestAssert.Equal(3, snapshot.DistinctResolvedFamilyCount);
        TestAssert.Equal(3, snapshot.MetricBuckets.Count);
        TestAssert.Equal(("Primary", 2), (snapshot.MetricBuckets[0].Source, snapshot.MetricBuckets[0].RunCount));
    }

    public static void DocxFontPlanSnapshotReportsPrivateSafeOpenTypeMetrics()
    {
        (FontFaceResolution Resolution, OpenTypeFont Font)? font = DocxTests.FindUsableInstalledFont();
        if (font is null)
        {
            TestAssert.Skip("Environmental precondition not met: (font is null)");
        }

        var run = new DocxTextRun("Metric probe", 10d, null, false, false, false, null, font.Value.Resolution.FamilyName)
        {
            Fonts = new DocxRunFonts(font.Value.Resolution.FamilyName, null, null, null, null, null, null, null)
        };
        DocxDocument document = DocxTests.CreateFontPlanDocument(run, new DocxFontCatalog([], DocxThemeFonts.Empty));

        DocxFontPlanSnapshot snapshot = new DocxRenderer(new DocxTests.SingleResolutionFontResolver(font.Value.Resolution), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).InspectFontPlan(document);

        DocxFontMetricBucketSnapshot bucket = snapshot.MetricBuckets.Single();
        TestAssert.Equal(DocxTypefaceResolutionSource.Primary.ToString(), bucket.Source);
        TestAssert.Equal(10d, bucket.FontSize);
        TestAssert.Equal(1, bucket.RunCount);
        TestAssert.Equal(12, bucket.ResolvedFamilyHash?.Length ?? 0);
        TestAssert.Equal(font.Value.Font.UnitsPerEm, bucket.UnitsPerEm ?? 0);
        TestAssert.Equal(font.Value.Font.Os2.TypographicAscender, bucket.TypographicAscender ?? 0);
        TestAssert.Equal(font.Value.Font.Os2.TypographicDescender, bucket.TypographicDescender ?? 0);
        TestAssert.Equal(font.Value.Font.Os2.TypographicLineGap, bucket.TypographicLineGap ?? 0);
        TestAssert.Equal(font.Value.Font.Os2.WindowsAscender, bucket.WindowsAscender ?? 0);
        TestAssert.Equal(font.Value.Font.Os2.WindowsDescender, bucket.WindowsDescender ?? 0);
        TestAssert.Equal(DocxLineMetrics.MeasureOpenTypeSingleLineHeight(font.Value.Font, 10d), bucket.SingleLineHeightPoints ?? 0d);
        TestAssert.Equal(DocxLineMetrics.MeasureWindowsAscender(font.Value.Font, 10d), bucket.WindowsAscenderPoints ?? 0d);
        TestAssert.Equal(DocxLineMetrics.MeasureWindowsDescender(font.Value.Font, 10d), bucket.WindowsDescenderPoints ?? 0d);
    }
    public static void DocxReaderSizesUnresolvableRunsAtTwelvePoints()
    {
        // Office A/B 2026-09-07 (probe-labsize bodysize): styles-less and styles-without-size-or-defaults
        // emit 12pt bodies at unsized runs while sized runs keep direct size.
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            ["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/document.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Plain</w:t></w:r></w:p><w:p><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>Sized</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>""",
        });
        DocxDocument document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
        TestAssert.Equal(12d, document.Paragraphs[0].Runs.Single().FontSize);
        TestAssert.Equal(9d, document.Paragraphs[1].Runs.Single().FontSize);
    }
    public static void DocxReaderResolvesUnstyledRunsThroughNormalStyle()
    {
        // Office A/B 2026-09-07 (probe-labsize bodysize-normal11): Normal-11pt unsized runs resolve 11pt.
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>""",
            ["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/_rels/document.xml.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>""",
            ["word/styles.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style></w:styles>""",
            ["word/document.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Plain</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>""",
        });
        DocxDocument document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
        TestAssert.Equal(11d, document.Paragraphs.Single().Runs.Single().FontSize);
    }
    public static void DocxReaderAlwaysEmitsParagraphMarkRunForEmptyParagraphs()
    {
        // Structural invariant: images derive from runs and the mark block backfills empty paragraphs,
        // so reader paragraphs always carry at least one run (the 11pt paragraph-size fallbacks never fire).
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            ["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/document.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>""",
        });
        DocxDocument document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
        TestAssert.Equal(2, document.Paragraphs.Count);
        foreach (DocxParagraph paragraph in document.Paragraphs)
        {
            TestAssert.True(paragraph.Runs.Count >= 1, "Reader paragraphs must always carry at least one run.");
        }
    }
}
