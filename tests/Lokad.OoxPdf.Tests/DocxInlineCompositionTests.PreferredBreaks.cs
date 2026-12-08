using System.Globalization;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineCompositionPreferredBreakKeepsTailInsideExactCell()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var control = Paint(hardBreak: true, split: false);
            var wrapped = Paint(hardBreak: false, split: false);
            var split = Paint(hardBreak: false, split: true);
            var prefix = PortableRenderingTests.ReadPaintedSourceLabel(control, "scope-");
            var tail = PortableRenderingTests.ReadPaintedSourceLabel(control, "schedule followup");
            TestAssert.True(prefix[0].Origin.Y > tail[0].Origin.Y, "The hard break reserves the second line for the complete tail.");
            foreach (var actual in new[] { wrapped, split })
            {
                TestAssert.True(prefix.Select(glyph => glyph.Origin).SequenceEqual(
                    PortableRenderingTests.ReadPaintedSourceLabel(actual, "scope-").Select(glyph => glyph.Origin)),
                    "The hyphenated prefix paints at the end of the occupied line.");
                TestAssert.True(tail.Select(glyph => glyph.Origin).SequenceEqual(
                    PortableRenderingTests.ReadPaintedSourceLabel(actual, "schedule followup").Select(glyph => glyph.Origin)),
                    "The complete tail paints inside the same second-line frame as the control.");
                TestAssert.Equal(control.Images.Single().Image.ResourceKey, actual.Images.Single().Image.ResourceKey);
                TestAssert.Equal(PortableRenderingTests.ReadPaintedSourceLabel(control, "Following body.")[0].Origin,
                    PortableRenderingTests.ReadPaintedSourceLabel(actual, "Following body.")[0].Origin);
            }

            PdfPage Paint(bool hardBreak, bool split)
            {
                var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, _) =>
                {
                    var (paragraph, drawing) = CreateExactPictureCell(xml, w, 2360, 600, 280, "Following body.");
                    XElement Run(params object[] content) => PictureCellRun(w, content);
                    XElement Text(string value) => PictureCellText(w, value);
                    paragraph.Add(Run(Text("Review "), drawing, Text(" ")));
                    if (hardBreak)
                        paragraph.Add(Run(Text("scope-"), new XElement(w + "br"), Text("schedule followup")));
                    else if (split)
                        paragraph.Add(Run(Text("scope")), Run(Text("-schedule followup")));
                    else
                        paragraph.Add(Run(Text("scope-schedule followup")));
                });
                return renderer.RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxHangingContinuationKeepsPrecedingFractionAndPicture()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            PdfPage manual = Paint(authoredSplit: true);
            PdfPage wrapped = Paint(authoredSplit: false);
            foreach (var (label, mathOnly) in new[] { ("437", true), ("293", true), ("RENDERINGORDER", false), ("After table.", false) })
            {
                var expected = PortableRenderingTests.ReadPaintedSourceLabel(manual, label, mathOnly);
                var actual = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, label, mathOnly);
                TestAssert.True(expected.SequenceEqual(actual), "Complete glyph ink matches authored placement for " + label);
            }
            var continuation = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, "RENDERINGORDER");
            TestAssert.True(continuation[0].Origin.Y > continuation[^1].Origin.Y,
                "The word wraps inside the narrower continuation rather than rejecting the preceding math.");
            TestAssert.Equal(ReadPaintedPictureFrame(manual), ReadPaintedPictureFrame(wrapped));
            TestAssert.Equal(manual.Images.Single().Image.ResourceKey, wrapped.Images.Single().Image.ResourceKey);
            TestAssert.Equal(ReadPictureFractionRule(manual), ReadPictureFractionRule(wrapped));

            PdfPage Paint(bool authoredSplit)
            {
                var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, m) =>
                {
                    var (paragraph, drawing) = CreateExactPictureCell(xml, w, 2800, 1320, 320, "After table.");
                    var properties = paragraph.Element(w + "pPr")!;
                    properties.AddFirst(new XElement(w + "wordWrap", new XAttribute(w + "val", "0")));
                    properties.Add(new XElement(w + "ind", new XAttribute(w + "left", "1340"), new XAttribute(w + "hanging", "1340")));
                    AddPictureFractionLabel(paragraph, drawing, w, m);
                    paragraph.Add(PictureCellRun(w, new XElement(w + "br")));
                    if (authoredSplit)
                        paragraph.Add(PictureCellRun(w, PictureCellText(w, "RENDERING"), new XElement(w + "br")),
                            PictureCellRun(w, PictureCellText(w, "ORDER")));
                    else
                        paragraph.Add(PictureCellRun(w, PictureCellText(w, "RENDERINGORDER")));
                });
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = new DocxRenderer(resolver, mode, CachedMathGeometry(mode))
                    .RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION") &&
                    diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"), "The original fraction is placed.");
                return page;
            }
        }
    }

    public static void DocxFittingDecimalTabsRetainMathPicturesAndNumericAnchors()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage right = PaintPictureTabField(renderer, mode, "right", ["123"]);
            PdfPage integer = PaintPictureTabField(renderer, mode, "decimal", ["123"]);
            TestAssert.Equal(right.Content, integer.Content);
            TestAssert.Equal(3, PortableRenderingTests.ReadPaintedSourceLabel(integer, "123").Count);
            PdfRectangle rule = ReadPictureFractionRule(right);

            foreach (var (number, parts) in new[] { ("12.34", new[] { "12.34" }), ("12,34", new[] { "12", ",34" }) })
            {
                PdfPage page = PaintPictureTabField(renderer, mode, "decimal", parts);
                var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, number);
                var label = PortableRenderingTests.ReadPaintedSourceLabel(page, "Evidence");
                TestAssert.Equal(5, glyphs.Count);
                TestAssert.True(Math.Abs(glyphs[2].Origin.X - label[0].Origin.X - 132d) < .02d,
                    "The decimal separator paints at the authored 132pt tab stop.");
                foreach (string value in new[] { "437", "293" })
                    TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(right, value, mathOnly: true).SequenceEqual(
                        PortableRenderingTests.ReadPaintedSourceLabel(page, value, mathOnly: true)),
                        "Decimal positioning must preserve the preceding fraction's complete glyph paint.");
                TestAssert.Equal(ReadPaintedPictureFrame(right), ReadPaintedPictureFrame(page));
                TestAssert.Equal(right.Images.Single().Image.ResourceKey, page.Images.Single().Image.ResourceKey);
                TestAssert.Equal(rule, ReadPictureFractionRule(page));
            }
        }
    }

    public static void DocxInlineCompositionAlignedTabsContinueWithBothFractions()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string id in new[] { "math-tabs-right108-body", "math-tabs-right108-cell", "math-tabs-center108-footer" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var manual = MathPaint(authoredBreak: true);
            var wrapped = MathPaint(authoredBreak: false);
            TestAssert.Equal("ratetimeratetime", string.Concat(wrapped.Select(glyph => glyph.Text)).Normalize(NormalizationForm.FormKC));
            TestAssert.Equal(16, wrapped.Length);
            TestAssert.True(manual.SequenceEqual(wrapped),
                "Both complete fractions retain the authored continuation's glyph positions in " + id + "/" + mode);
            TestAssert.True(wrapped[0].Y > wrapped[8].Y,
                "The second fraction moves to the continuation before the aligned field can overlap preceding content.");

            (string Text, double X, double Y)[] MathPaint(bool authoredBreak)
            {
                var document = ReadMutation("CompositionProbes/" + id, mode, false, false, (xml, w, m) =>
                {
                    XElement paragraph = xml.Descendants(w + "p").Single(p => p.Elements(m + "oMath").Any());
                    // With the pinned font, the complete field fits within this
                    // stop only when it starts on a fresh line.
                    paragraph.Element(w + "pPr")!.Element(w + "tabs")!.Elements(w + "tab").First()
                        .SetAttributeValue(w + "pos", "1440");
                    if (authoredBreak)
                        paragraph.Elements(w + "r").First(run => run.Element(w + "tab") is not null)
                            .AddBeforeSelf(new XElement(w + "r", new XElement(w + "br")));
                }, partOverride: id.EndsWith("footer", StringComparison.Ordinal) ? "word/math-tabs-footer.xml" : null);
                var diagnostics = new List<OoxPdfDiagnostic>();
                PdfPage page = new DocxRenderer(resolver, mode, CachedMathGeometry(mode))
                    .RenderPagesAsync(document, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().Single();
                TestAssert.True(diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                    $"A fitting continuation must preserve both equations in {id}/{mode} (authored break: {authoredBreak}).");
                var fonts = page.Fonts.Where(resource => resource.ResourceName.StartsWith("Eq", StringComparison.Ordinal))
                    .Select(resource => resource.Font).ToHashSet();
                return DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .Where(glyph => fonts.Contains(glyph.Font)).Select(glyph => (glyph.Text, VisibleTextStartX(glyph), glyph.Y)).ToArray();
            }
        }
    }

    public static void DocxLogicalTabsPreserveComposedFractionsAndFieldPlacement()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            foreach (bool body in new[] { false, true })
            foreach (var (physical, logical) in new[] { ("left", "start"), ("right", "end") })
            {
                PdfPage control = PaintPictureTabField(renderer, mode, physical, ["123"], body);
                PdfPage aliased = PaintPictureTabField(renderer, mode, logical, ["123"], body);
                TestAssert.Equal(control.Content, aliased.Content);
                TestAssert.Equal(3, PortableRenderingTests.ReadPaintedSourceLabel(aliased, "123").Count);
                TestAssert.Equal(ReadPictureFractionRule(control), ReadPictureFractionRule(aliased));
                TestAssert.Equal(ReadPaintedPictureFrame(control), ReadPaintedPictureFrame(aliased));
                TestAssert.Equal(control.Images.Single().Image.ResourceKey, aliased.Images.Single().Image.ResourceKey);
            }

            PdfPage plainRight = PaintPictureTabField(renderer, mode, "right", ["123"], body: true, composed: false);
            PdfPage plainEnd = PaintPictureTabField(renderer, mode, "end", ["123"], body: true, composed: false);
            PdfPage plainLeft = PaintPictureTabField(renderer, mode, "left", ["123"], body: true, composed: false);
            var rightNumber = PortableRenderingTests.ReadPaintedSourceLabel(plainRight, "123");
            var leftNumber = PortableRenderingTests.ReadPaintedSourceLabel(plainLeft, "123");
            TestAssert.True(rightNumber.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(plainEnd, "123")),
                "The plain end tab uses the right-aligned numeric field geometry.");
            TestAssert.True(rightNumber[0].Origin.X < leftNumber[0].Origin.X,
                "The plain field moves left of the same stop when end-aligned.");
        }
    }

    public static void DocxTabLeadersPreserveComposedFields()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            foreach (var (alignment, body, leaders) in new[]
            {
                ("left", true, new[] { "dot" }),
                ("center", false, new[] { "hyphen" }),
                ("right", true, new[] { "underscore" }),
                ("decimal", false, new[] { "heavy", "middleDot" })
            })
            {
                PdfPage control = PaintPictureTabField(renderer, mode, alignment, ["12.34"], body);
                var field = PortableRenderingTests.ReadPaintedSourceLabel(control, "12.34");
                TestAssert.Equal(5, field.Count);
                PdfRectangle rule = ReadPictureFractionRule(control);
                var picture = ReadPaintedPictureFrame(control);
                foreach (string leader in leaders)
                {
                    PdfPage actual = PaintPictureTabField(renderer, mode, alignment, ["12.34"], body, leader: leader);
                    string paint = actual.Content;
                    if (leader == "dot")
                    {
                        const string dottedStroke = @"(?m)^q\r?\n[0-9. ]+ (?:G|RG)\r?\n1 J\r?\n[0-9.]+ w\r?\n\[[0-9. ]+\] 0 d\r?\n[-0-9. ]+ m\r?\n[-0-9. ]+ l\r?\nS\r?\nQ\r?\n";
                        var stroke = Regex.Matches(paint, dottedStroke).Cast<Match>().Single();
                        paint = paint.Remove(stroke.Index, stroke.Length);
                    }
                    TestAssert.Equal(control.Content, paint);
                    TestAssert.Equal(rule, ReadPictureFractionRule(actual));
                    TestAssert.Equal(picture, ReadPaintedPictureFrame(actual));
                }
            }
        }
    }

    public static void DocxImplicitDecimalCellTabsMatchExplicitFieldPlacement()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            foreach (var (composed, breaks) in new[] { (false, false), (false, true), (true, false) })
            {
                PdfPage explicitTab = Paint(authored: true);
                PdfPage implicitTab = Paint(authored: false);
                PdfPage withBar = Paint(authored: false, hasBar: true);
                var number = PortableRenderingTests.ReadPaintedSourceLabel(implicitTab, "12.34");
                var following = PortableRenderingTests.ReadPaintedSourceLabel(implicitTab, "After table.");
                TestAssert.True(Math.Abs(number[2].Origin.X - following[0].Origin.X - 145d) < .02d,
                    "The implicit leading field places its decimal separator at the cell's authored stop.");
                TestAssert.True(number.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(explicitTab, "12.34")),
                    "The whole implicit numeric field uses the explicit field's geometry.");
                TestAssert.True(following.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(explicitTab, "After table.")),
                    "The fitting tab keeps the following paragraph in its original flow.");
                TestAssert.Equal(implicitTab.Content, withBar.Content);
                if (breaks)
                {
                    var continuation = PortableRenderingTests.ReadPaintedSourceLabel(implicitTab, "Second line.");
                    TestAssert.True(continuation.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(explicitTab, "Second line.")),
                        "Only the leading field consumes the implicit stop.");
                }
                if (composed)
                {
                    TestAssert.Equal(ReadPictureFractionRule(explicitTab), ReadPictureFractionRule(implicitTab));
                    TestAssert.Equal(ReadPictureBounds(explicitTab).Single(), ReadPictureBounds(implicitTab).Single());
                    TestAssert.Equal(explicitTab.Images.Single().Image.ResourceKey, implicitTab.Images.Single().Image.ResourceKey);
                }

                PdfPage Paint(bool authored, bool hasBar = false)
                {
                    var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, m) =>
                    {
                        var (paragraph, drawing) = CreateExactPictureCell(xml, w, 3600, 1320, 320, "After table.");
                        var stops = new XElement(w + "tabs", new XElement(w + "tab",
                            new XAttribute(w + "val", "decimal"), new XAttribute(w + "pos", "2900")));
                        if (hasBar)
                            stops.Add(new XElement(w + "tab", new XAttribute(w + "val", "bar"), new XAttribute(w + "pos", "360")));
                        paragraph.Element(w + "pPr")!.AddFirst(stops);
                        if (authored) paragraph.Add(PictureCellRun(w, new XElement(w + "tab")));
                        if (composed) AddPictureFractionLabel(paragraph, drawing, w, m);
                        paragraph.Add(PictureCellRun(w, PictureCellText(w, "12.34")));
                        if (breaks)
                            paragraph.Add(PictureCellRun(w, new XElement(w + "br"), PictureCellText(w, "Second line.")));
                    });
                    return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
                }
            }
        }
    }

    public static void DocxLogicalParagraphEdgesMatchPhysicalAlignment()
    {
        const string styleId = "LogicalParagraphTest";
        XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool body in new[] { false, true })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            PdfPage left = Paint("left");
            PdfPage right = Paint("right");
            foreach (var (control, logical) in new[] { (left, "start"), (right, "end") })
            {
                PdfPage actual = Paint(logical);
                TestAssert.Equal(control.Content, actual.Content);
                TestAssert.Equal(ReadPictureFractionRule(control), ReadPictureFractionRule(actual));
                TestAssert.Equal(ReadPictureBounds(control).Single(), ReadPictureBounds(actual).Single());
                TestAssert.Equal(control.Images.Single().Image.ResourceKey, actual.Images.Single().Image.ResourceKey);
                TestAssert.Equal(3, PortableRenderingTests.ReadPaintedSourceLabel(actual, "123").Count);
            }
            var before = PortableRenderingTests.ReadPaintedSourceLabel(left, "Evidence");
            var after = PortableRenderingTests.ReadPaintedSourceLabel(right, "Evidence");
            TestAssert.True(after[0].Origin.X > before[0].Origin.X + 10d,
                "The right-edge source moves complete paint within its owning paragraph frame.");

            PdfPage Paint(string alignment)
            {
                var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, m) =>
                {
                    var (paragraph, drawing) = CreateExactPictureCell(xml, w, 3600, 1320, 320, "After table.");
                    var properties = paragraph.Element(w + "pPr")!;
                    AddPictureFractionLabel(paragraph, drawing, w, m);
                    paragraph.Add(PictureCellRun(w, PictureCellText(w, "123")));
                    if (body)
                    {
                        properties.Add(Justification(alignment));
                        MovePictureParagraphToBody(paragraph, w);
                    }
                    else
                        properties.AddFirst(new XElement(w + "pStyle", new XAttribute(w + "val", styleId)));
                }, packageChange: body ? null : zip =>
                {
                    var entry = zip.GetEntry("word/styles.xml")!;
                    XDocument styles;
                    using (var stream = entry.Open()) styles = XDocument.Load(stream);
                    styles.Root!.Add(new XElement(word + "style", new XAttribute(word + "type", "paragraph"),
                        new XAttribute(word + "styleId", styleId), new XElement(word + "name", new XAttribute(word + "val", styleId)),
                        new XElement(word + "pPr", Justification(alignment))));
                    entry.Delete();
                    using var output = zip.CreateEntry("word/styles.xml").Open();
                    styles.Save(output);
                });
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }

        XElement Justification(string value) => new(word + "jc", new XAttribute(word + "val", value));
    }

    public static void DocxTabbedWidePictureWrapsAtItsAuthoredWidth()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string owner in new[] { "body", "cell", "box" })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var fitting = Paint(420);
            var wide = Paint(480);
            var fittingPicture = ReadPictureBounds(fitting).Single();
            var widePicture = ReadPictureBounds(wide).Single();
            TestAssert.Equal(480d, widePicture.Bounds.Width);
            TestAssert.Equal(fittingPicture.Bounds.X, widePicture.Bounds.X);
            TestAssert.Equal(fittingPicture.Bounds.Y, widePicture.Bounds.Y);
            TestAssert.Equal(fittingPicture.Bounds.Height, widePicture.Bounds.Height);
            TestAssert.Equal(fittingPicture.Clip.X, widePicture.Clip.X);
            TestAssert.Equal(fittingPicture.Clip.Width, widePicture.Clip.Width);
            TestAssert.Equal(fittingPicture.Clip.Y + fittingPicture.Clip.Height, widePicture.Clip.Y + widePicture.Clip.Height);
            TestAssert.Equal(owner != "body", widePicture.Bounds.X + widePicture.Bounds.Width > widePicture.Clip.X + widePicture.Clip.Width);
            var afterFitting = PortableRenderingTests.ReadPaintedSourceLabel(fitting, "After picture.").First().Origin;
            var afterWide = PortableRenderingTests.ReadPaintedSourceLabel(wide, "After picture.").First().Origin;
            TestAssert.Equal(afterFitting.X, afterWide.X);
            TestAssert.True(afterWide.Y < afterFitting.Y,
                "The trailing tab moves below the full authored-width picture before the following paragraph.");
            if (owner == "body")
                TestAssert.True(ReadPictureBounds(Paint(570)).Single().Bounds.Width < 570d,
                    "An image that would exceed the physical sheet retains the existing fallback.");
            if (owner == "box")
            {
                TestAssert.True(ReadPictureBounds(Paint(480, "normAutofit")).Single().Bounds.Width < 480d,
                    "Text autofit keeps its existing fallback.");
                var standalone = ReadPictureBounds(Paint(480, includeTabs: false)).Single();
                TestAssert.Equal(480d, standalone.Bounds.Width);
                TestAssert.Equal(30d, standalone.Bounds.Height);
                TestAssert.Equal(468d, standalone.Clip.Width);
                TestAssert.True(standalone.Bounds.X + standalone.Bounds.Width > standalone.Clip.X + standalone.Clip.Width,
                    "The fixed textbox clips the standalone picture at its authored extent.");
                TestAssert.True(ReadPictureBounds(Paint(480, "normAutofit", includeTabs: false)).Single().Bounds.Width < 480d,
                    "A standalone picture in a textbox with text autofit still fits its viewport.");
            }

            PdfPage Paint(int imageWidth, string autofit = "noAutofit", bool includeTabs = true)
            {
                var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, _) =>
                {
                    var (paragraph, drawing) = CreateExactPictureCell(xml, w, 9360, 1320, 320, "After picture.");
                    var section = xml.Root!.Element(w + "body")!.Element(w + "sectPr")!;
                    var page = section.Element(w + "pgSz")!;
                    page.SetAttributeValue(w + "w", 12240);
                    var margins = section.Element(w + "pgMar")!;
                    margins.SetAttributeValue(w + "left", 1440);
                    margins.SetAttributeValue(w + "right", 1440);
                    paragraph.Ancestors(w + "tr").Single().Element(w + "trPr")!.Remove();
                    var properties = paragraph.Element(w + "pPr")!;
                    properties.Element(w + "spacing")!.ReplaceWith(new XElement(w + "spacing",
                        new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0")));
                    if (includeTabs)
                        properties.Add(new XElement(w + "tabs",
                            new XElement(w + "tab", new XAttribute(w + "val", "left"), new XAttribute(w + "pos", "1660")),
                            new XElement(w + "tab", new XAttribute(w + "val", "center"), new XAttribute(w + "pos", "4025"))));
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                    foreach (var extent in drawing.Descendants(wp + "extent").Concat(
                        drawing.Descendants(a + "xfrm").Elements(a + "ext")))
                    {
                        extent.SetAttributeValue("cx", imageWidth * 12700);
                        extent.SetAttributeValue("cy", 381000);
                    }
                    if (includeTabs) paragraph.Add(PictureCellRun(w, new XElement(w + "tab")));
                    paragraph.Add(PictureCellRun(w, drawing));
                    if (includeTabs)
                        paragraph.Add(PictureCellRun(w, new XElement(w + "tab")), PictureCellRun(w, PictureCellText(w, " ")));
                    if (owner == "body") MovePictureParagraphToBody(paragraph, w);
                    if (owner == "box") MoveIntoFixedTextBox(paragraph, w, wp, a, autofit);
                });
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxFixedTextBoxSoftBreakPictureKeepsExtentAndSignedIndent()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var original = Paint(0);
            var indented = Paint(-200);
            var (originalBounds, originalClip) = ReadPictureBounds(original).Single();
            var (indentedBounds, indentedClip) = ReadPictureBounds(indented).Single();
            TestAssert.Equal(480d, originalBounds.Width);
            TestAssert.Equal(30d, originalBounds.Height);
            TestAssert.Equal(originalBounds with { X = originalBounds.X - 10d }, indentedBounds);
            TestAssert.Equal(468d, originalClip.Width);
            TestAssert.Equal(originalClip, indentedClip);
            foreach (string text in new[] { "Before picture.", "After picture." })
            {
                var before = PortableRenderingTests.ReadPaintedSourceLabel(original, text);
                var after = PortableRenderingTests.ReadPaintedSourceLabel(indented, text);
                TestAssert.True(before.Count > 0 && before.SequenceEqual(after),
                    $"The signed picture inset must preserve the layout of {text}");
            }
            TestAssert.True(ReadPictureBounds(Paint(0, softBreak: false)).Single().Bounds.Width < 480d,
                "A picture sharing its source line with prose keeps the fit behavior.");
            TestAssert.True(ReadPictureBounds(Paint(0, "normAutofit")).Single().Bounds.Width < 480d,
                "A textbox with text autofit keeps the fit behavior.");

            foreach (var (horizontal, vertical) in new (string?, string?)[]
                     { ("overflow", null), (null, "overflow"), ("overflow", "overflow") })
            {
                var defaults = Paint(-200, horizontalOverflow: horizontal, verticalOverflow: vertical);
                TestAssert.Equal((indentedBounds, indentedClip), ReadPictureBounds(defaults).Single());
                foreach (string text in new[] { "Before picture.", "After picture." })
                {
                    TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(indented, text)
                            .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(defaults, text)),
                        $"Explicit default overflow must preserve the layout of {text}.");
                }
            }

            TestAssert.True(ReadPictureBounds(Paint(0, horizontalOverflow: "clip")).Single().Bounds.Width < 480d,
                "Explicit horizontal clipping keeps the fit behavior.");
            foreach (string vertical in new[] { "clip", "ellipsis", "invalid" })
            {
                TestAssert.True(ReadPictureBounds(Paint(0, verticalOverflow: vertical)).Single().Bounds.Width < 480d,
                    $"Vertical overflow '{vertical}' keeps the fit behavior.");
            }

            PdfPage Paint(int leftIndent, string autofit = "noAutofit", bool softBreak = true,
                string? horizontalOverflow = null, string? verticalOverflow = null)
            {
                var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, _) =>
                {
                    var (paragraph, drawing) = CreateExactPictureCell(xml, w, 9360, 1320, 320, "After picture.");
                    var section = xml.Root!.Element(w + "body")!.Element(w + "sectPr")!;
                    section.Element(w + "pgSz")!.SetAttributeValue(w + "w", 12240);
                    var margins = section.Element(w + "pgMar")!;
                    margins.SetAttributeValue(w + "left", 1440);
                    margins.SetAttributeValue(w + "right", 1440);
                    var properties = paragraph.Element(w + "pPr")!;
                    properties.Element(w + "spacing")!.ReplaceWith(new XElement(w + "spacing",
                        new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0")));
                    properties.Add(new XElement(w + "ind", new XAttribute(w + "left", leftIndent)));
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                    foreach (var extent in drawing.Descendants(wp + "extent").Concat(
                        drawing.Descendants(a + "xfrm").Elements(a + "ext")))
                    {
                        extent.SetAttributeValue("cx", 6096000);
                        extent.SetAttributeValue("cy", 381000);
                    }
                    paragraph.Add(PictureCellRun(w, PictureCellText(w, "Before picture.")));
                    if (softBreak) paragraph.Add(PictureCellRun(w, new XElement(w + "br"), drawing));
                    else paragraph.Add(PictureCellRun(w, drawing));
                    MoveIntoFixedTextBox(paragraph, w, wp, a, autofit);
                    XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
                    var bodyProperties = xml.Descendants(wps + "bodyPr").Single();
                    bodyProperties.SetAttributeValue("horzOverflow", horizontalOverflow);
                    bodyProperties.SetAttributeValue("vertOverflow", verticalOverflow);
                });
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    private static void MoveIntoFixedTextBox(XElement paragraph, XNamespace w, XNamespace wp, XNamespace a, string autofit)
    {
        var table = paragraph.Ancestors(w + "tbl").Single();
        var following = table.ElementsAfterSelf(w + "p").Single();
        paragraph.Remove();
        following.Remove();
        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        var anchor = XElement.Parse($$"""
            <wp:anchor xmlns:wp="{{wp}}" xmlns:a="{{a}}" xmlns:wps="{{wps}}" distT="0" distB="0" distL="0" distR="0"
                relativeHeight="1" behindDoc="0" layoutInCell="1" allowOverlap="1">
              <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>
              <wp:extent cx="5943600" cy="1524000"/><wp:wrapNone/><wp:docPr id="2" name="Fixed text box"/>
              <a:graphic><a:graphicData uri="{{wps}}"><wps:wsp><wps:cNvSpPr txBox="1"/>
                <wps:spPr><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                <wps:txbx/><wps:bodyPr vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t">
                  <a:{{autofit}}/>
                </wps:bodyPr>
              </wps:wsp></a:graphicData></a:graphic>
            </wp:anchor>
            """);
        anchor.Descendants(wps + "txbx").Single().Add(new XElement(w + "txbxContent", paragraph, following));
        table.ReplaceWith(new XElement(w + "p", PictureCellRun(w, new XElement(w + "drawing", anchor))));
    }

    private static PdfPage PaintPictureTabField(DocxRenderer renderer, OoxPdfDocxMarkupMode mode,
        string alignment, IReadOnlyList<string> number, bool body = false, bool composed = true, string? leader = null)
    {
        var document = ReadMutation("docx-run-picture-visible", mode, false, false, (xml, w, m) =>
        {
            var (paragraph, drawing) = CreateExactPictureCell(xml, w, 3600, 1320, 320, "After table.");
            var tab = new XElement(w + "tab", new XAttribute(w + "val", alignment), new XAttribute(w + "pos", "2640"));
            tab.SetAttributeValue(w + "leader", leader);
            paragraph.Element(w + "pPr")!.AddFirst(new XElement(w + "tabs", tab));
            if (composed) AddPictureFractionLabel(paragraph, drawing, w, m);
            paragraph.Add(PictureCellRun(w, new XElement(w + "tab")));
            foreach (string part in number)
                paragraph.Add(PictureCellRun(w, PictureCellText(w, part)));
            if (body) MovePictureParagraphToBody(paragraph, w);
        });
        var diagnostics = new List<OoxPdfDiagnostic>();
        var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
        if (composed)
        {
            var equation = diagnostics.Single(d => d.Feature == "equation");
            TestAssert.True(equation.Id == "DOCX_APPROXIMATED_EQUATION",
                $"The {alignment} stop keeps the fraction beside {string.Concat(number)} in {mode}. {equation.Message}");
        }
        return page;
    }

    private static void MovePictureParagraphToBody(XElement paragraph, XNamespace word)
    {
        var table = paragraph.Ancestors(word + "tbl").Single();
        paragraph.Remove();
        table.ReplaceWith(paragraph);
    }

    private static PdfRectangle ReadPictureFractionRule(PdfPage page)
    {
        var numerator = PortableRenderingTests.ReadPaintedSourceLabel(page, "437", mathOnly: true);
        var denominator = PortableRenderingTests.ReadPaintedSourceLabel(page, "293", mathOnly: true);
        return ReadVisibleFractionRule(ReadVisibleFilledRectangles(page), numerator[0].Origin, numerator[^1].Origin,
            denominator[0].Origin, denominator[^1].Origin);
    }

    private static PdfRectangle ReadVisibleFractionRule(IEnumerable<PdfRectangle> rectangles,
        Vector2 numeratorStart, Vector2 numeratorEnd, Vector2 denominatorStart, Vector2 denominatorEnd)
    {
        var rules = rectangles.Where(rectangle =>
            rectangle.X <= Math.Min(numeratorStart.X, denominatorStart.X) &&
            rectangle.X + rectangle.Width > Math.Max(numeratorEnd.X, denominatorEnd.X) &&
            rectangle.Y > denominatorStart.Y && rectangle.Y + rectangle.Height < numeratorStart.Y).ToArray();
        TestAssert.True(rules.Length == 1, "The fraction paints one complete visible rule between its arguments.");
        return rules[0];
    }

    private static IEnumerable<PdfRectangle> ReadVisibleFilledRectangles(PdfPage page)
    {
        foreach (var (block, clip, transform) in DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true))
        {
            if (!block.EndsWith(" re f", StringComparison.Ordinal)) continue;
            string[] tokens = block.Split(' ');
            float Number(int index) => float.Parse(tokens[index], CultureInfo.InvariantCulture);
            var start = Vector2.Transform(new Vector2(Number(0), Number(1)), transform);
            var end = Vector2.Transform(new Vector2(Number(0) + Number(2), Number(1) + Number(3)), transform);
            if (start.X >= clip.X && end.X <= clip.X + clip.Width &&
                start.Y >= clip.Y && end.Y <= clip.Y + clip.Height &&
                end.Y > start.Y && end.X > start.X)
                yield return new PdfRectangle(start.X, start.Y, end.X - start.X, end.Y - start.Y);
        }
    }

    private static void AddPictureFractionLabel(XElement paragraph, XElement drawing, XNamespace w, XNamespace m)
    {
        XElement FractionPart(string kind, string value) =>
            new(m + kind, new XElement(m + "r", new XElement(m + "t", value)));
        paragraph.Add(PictureCellRun(w, PictureCellText(w, "Evidence ")), PictureCellRun(w, drawing),
            new XElement(m + "oMath", new XElement(m + "f", FractionPart("num", "437"), FractionPart("den", "293"))));
    }

    private static (XElement Paragraph, XElement Drawing) CreateExactPictureCell(XDocument xml, XNamespace w,
        int width, int height, int lineSpacing, string followingText)
    {
        var body = xml.Root!.Element(w + "body")!;
        var section = body.Element(w + "sectPr")!;
        var drawing = body.Descendants(w + "drawing").Single();
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var extent in drawing.Descendants(wp + "extent").Concat(drawing.Descendants(a + "ext")
            .Where(e => e.Parent?.Name == a + "xfrm")))
        {
            extent.SetAttributeValue("cx", 279400);
            extent.SetAttributeValue("cy", 139700);
        }
        var table = XElement.Parse($$"""
            <w:tbl xmlns:w="{{w}}">
              <w:tblPr><w:tblW w:w="{{width}}" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>
                  <w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="{{width}}"/></w:tblGrid>
              <w:tr><w:trPr><w:trHeight w:val="{{height}}" w:hRule="exact"/></w:trPr>
                <w:tc><w:tcPr><w:tcW w:w="{{width}}" w:type="dxa"/></w:tcPr>
                  <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{{lineSpacing}}" w:lineRule="exact"/></w:pPr></w:p>
                </w:tc>
              </w:tr>
            </w:tbl>
            """);
        body.ReplaceNodes(table, new XElement(w + "p", PictureCellRun(w, PictureCellText(w, followingText))), section);
        return (table.Descendants(w + "p").Single(), drawing);
    }

    private static XElement PictureCellRun(XNamespace w, params object[] content) => new(w + "r",
        new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", "24"))), content);

    private static XElement PictureCellText(XNamespace w, string value) =>
        new(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value);
}
