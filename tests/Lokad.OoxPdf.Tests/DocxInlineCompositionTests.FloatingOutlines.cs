using System.Globalization;
using System.IO.Compression;
using System.Numerics;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxAnchoredHeaderBitmapBackingHonorsFillRectangle()
    {
        const string fixture = "InlineBoxMath/static-inline-ordinary-header-box";
        const string part = "word/static-inline-ordinary-header-box.xml";
        const string bitmapPath = "word/media/sibling-frame.png";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var bitmapDonor = ZipFile.OpenRead(TestFixtures.PublicCasePath("InlineBoxMath/inline-sibling-mixed.docx"));

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            PdfPage full = Render(0);
            PdfPage inset = Render(50000);
            var fullFrame = ReadBitmapPaint(full);
            var insetFrame = ReadBitmapPaint(inset);
            if (mode == OoxPdfDocxMarkupMode.Final)
                TestAssert.Equal(216d, fullFrame.Width);
            TestAssert.True(Math.Abs(fullFrame.Width / 2d - insetFrame.Width) < .002d,
                "A 50 percent right inset leaves half of the anchored bitmap's visible width.");
            TestAssert.True(Math.Abs(fullFrame.X - insetFrame.X) < .002d &&
                Math.Abs(fullFrame.Y - insetFrame.Y) < .002d && Math.Abs(fullFrame.Height - insetFrame.Height) < .002d,
                "The inset preserves the bitmap's other three physical edges.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(full, "Inline box content.")
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(inset, "Inline box content.")),
                "The complete header box label keeps its painted position on the single physical page.");

            PdfPage Render(int rightInset)
            {
                var source = ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                {
                    var box = xml.Descendants(wp + "inline").Single();
                    box.Name = wp + "anchor";
                    foreach (string flag in new[] { "simplePos", "relativeHeight", "behindDoc", "locked" }) box.SetAttributeValue(flag, "0");
                    box.SetAttributeValue("layoutInCell", "1");
                    box.SetAttributeValue("allowOverlap", "1");
                    var extent = box.Element(wp + "extent")!;
                    extent.AddBeforeSelf(new XElement(wp + "simplePos", new XAttribute("x", "0"), new XAttribute("y", "0")),
                        Position("positionH", 914400), Position("positionV", 3175000));
                    extent.AddAfterSelf(new XElement(wp + "wrapNone"));
                    box.Descendants(wps + "spPr").Single().Element(a + "ln")!.AddBeforeSelf(new XElement(a + "blipFill",
                        new XElement(a + "blip", new XAttribute(r + "embed", "rAnchorBitmap")),
                        new XElement(a + "stretch", new XElement(a + "fillRect", new XAttribute("r", rightInset)))));
                }, partOverride: part, packageChange: AddBitmap);
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }

        XElement Position(string name, int offset) => new(wp + name, new XAttribute("relativeFrom", "page"),
            new XElement(wp + "posOffset", offset));

        void AddBitmap(ZipArchive zip)
        {
            using (var input = bitmapDonor.GetEntry(bitmapPath)!.Open())
            using (var output = zip.CreateEntry(bitmapPath).Open()) input.CopyTo(output);
            EditPart(zip, "word/_rels/static-inline-ordinary-header-box.xml.rels", root => root.Add(
                new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rAnchorBitmap"),
                    new XAttribute("Type", r.NamespaceName + "/image"), new XAttribute("Target", "media/sibling-frame.png"))));
            EditPart(zip, "[Content_Types].xml", root =>
            {
                XName defaultType = root.Name.Namespace + "Default";
                if (!root.Elements(defaultType).Any(element => (string?)element.Attribute("Extension") == "png"))
                    root.Add(new XElement(defaultType, new XAttribute("Extension", "png"), new XAttribute("ContentType", "image/png")));
            });
        }

        static PdfRectangle ReadBitmapPaint(PdfPage page)
        {
            string bitmapOperation = "/" + page.Images.Single().ResourceName + " Do";
            var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block == bitmapOperation);
            var origin = Vector2.Transform(Vector2.Zero, paint.Transform);
            var opposite = Vector2.Transform(Vector2.One, paint.Transform);
            double left = Math.Max(Math.Min(origin.X, opposite.X), paint.Clip.X);
            double bottom = Math.Max(Math.Min(origin.Y, opposite.Y), paint.Clip.Y);
            double right = Math.Min(Math.Max(origin.X, opposite.X), paint.Clip.X + paint.Clip.Width);
            double top = Math.Min(Math.Max(origin.Y, opposite.Y), paint.Clip.Y + paint.Clip.Height);
            TestAssert.True(right > left && top > bottom, "The bitmap paints inside its effective physical clip.");
            return new(left, bottom, right - left, top - bottom);
        }
    }

    public static void DocxRectangularTextBoxBackingsPaintBeforeOutlinesAndChildren()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        string fillCommand = "0.2 0.4 0.6 rg" + Environment.NewLine;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            PdfPage absent = Render(alpha: null);
            PdfPage opaque = Render(alpha: "100000");
            PdfPage translucent = Render(alpha: "60000");
            TestAssert.Equal(absent.Content, Render(alpha: "0").Content);
            TestAssert.Equal(absent.Content, Render(alpha: "100000", preset: "ellipse").Content);
            TestAssert.Equal(opaque.Content, Render(alpha: "100000", preset: " \trect\r\n").Content);
            TestAssert.True(translucent.ExtGStates.Any(state => state.FillAlpha == .6d && state.StrokeAlpha == 1d),
                "The translucent frame keeps fill opacity independent of its outline.");
            // This source nests an inline box in the anchored box's table.
            foreach (var page in new[] { opaque, translucent })
            {
                var operations = DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true).ToArray();
                var backings = operations.Where(frame => frame.Block.EndsWith(" re f", StringComparison.Ordinal) &&
                    page.Content.AsSpan(0, frame.ContentOffset).EndsWith(fillCommand, StringComparison.Ordinal)).ToArray();
                TestAssert.Equal(2, backings.Length);
                foreach (var fill in backings)
                {
                    var stroke = operations.Single(frame => frame.Block == fill.Block[..^1] + "S");
                    TestAssert.Equal(stroke.Transform, fill.Transform);
                    TestAssert.True(fill.ContentOffset < stroke.ContentOffset,
                        "A box backing must use its placed outline frame and paint before the outline.");
                }
                AssertSourceLabelsPaint(page, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH", "INNER BOX LABEL"],
                    "solid box backing");
            }

            PdfPage Render(string? alpha, string? preset = null)
            {
                var source = ReadMutation("TableGridOrigins/Containers/floating-cell-inline-box", mode, false, false,
                    (xml, w, _) =>
                    {
                        foreach (var shape in xml.Descendants(wps + "spPr"))
                        {
                            if (preset is not null) shape.Element(a + "prstGeom")!.SetAttributeValue("prst", preset);
                            XElement fill = alpha is null
                                ? new XElement(a + "noFill")
                                : new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "336699"),
                                    new XElement(a + "alpha", new XAttribute("val", alpha))));
                            shape.Element(a + "ln")!.AddBeforeSelf(fill);
                        }
                        foreach (var run in xml.Descendants(w + "r").Where(run =>
                                     run.Element(w + "t") is not null && run.Ancestors(wps + "txbx").Any()))
                        {
                            var properties = run.Element(w + "rPr") ?? new XElement(w + "rPr");
                            if (properties.Parent is null) run.AddFirst(properties);
                            properties.SetElementValue(w + "color", null);
                            properties.Add(new XElement(w + "color", new XAttribute(w + "val", "FFFFFF")));
                        }
                    });
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxAnchoredRectangularTextBoxPaintsOpaqueLinearGradientBehindLabels()
    {
        const string fixture = "TableGridOrigins/Containers/floating-table-ordered";
        const string themeName = "theme/theme1.xml";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            var unbacked = Render(new XElement(a + "noFill"));
            var literal = Render(Gradient("srgbClr", "4472C4"));
            var themed = Render(Gradient("schemeClr", "accent1"));
            var resource = themed.Shadings.Single();
            var axial = (PdfAxialShading)resource.Shading;
            TestAssert.Equal(literal.Content, themed.Content);
            TestAssert.True(literal.Shadings.Single().Shading.Stops.SequenceEqual(axial.Stops),
                "The theme stop resolves to the same color as the literal stop.");
            TestAssert.True(axial.Stops.SequenceEqual(
                new[] { new PdfShadingStop(0d, 68, 114, 196), new PdfShadingStop(1d, 237, 125, 49) }),
                "Both authored endpoint colors survive in the PDF shading.");

            var zeroInsets = new XElement(a + "tileRect", new XAttribute("l", "0"), new XAttribute("t", "+0"),
                new XAttribute("r", "-0"), new XAttribute("b", "0.0%"));
            var explicitDefaults = Render(Gradient("schemeClr", "accent1", tileRectangle: zeroInsets));
            TestAssert.Equal(themed.Content, explicitDefaults.Content);
            var explicitAxial = (PdfAxialShading)explicitDefaults.Shadings.Single().Shading;
            TestAssert.Equal((axial.X0, axial.Y0, axial.X1, axial.Y1),
                (explicitAxial.X0, explicitAxial.Y0, explicitAxial.X1, explicitAxial.Y1));
            TestAssert.True(axial.Stops.SequenceEqual(explicitAxial.Stops),
                "Explicit zero tile insets preserve the gradient behind the white labels.");

            var (bounds, outlineOffset) = DocxNoteClippingTests.ReadPhysicalPaintFrames(themed)
                .Where(frame => frame.Block.EndsWith(" re S", StringComparison.Ordinal))
                .Select(frame => (Bounds: frame.Block.Split(' ').Take(4)
                    .Select(number => double.Parse(number, CultureInfo.InvariantCulture)).ToArray(), frame.ContentOffset))
                .Single(frame => Math.Abs(frame.Bounds[2] / 216d - frame.Bounds[3] / 60d) < .001d);
            double centerX = bounds[0] + bounds[2] / 2d;
            TestAssert.True(Math.Abs(axial.X0 - centerX) < .002d && Math.Abs(axial.X1 - centerX) < .002d &&
                Math.Abs(axial.Y0 - (bounds[1] + bounds[3])) < .002d && Math.Abs(axial.Y1 - bounds[1]) < .002d,
                "The gradient runs from the top of the backing to the bottom of the placed frame.");
            int shadingOffset = themed.Content.IndexOf("/" + resource.ResourceName + " sh", StringComparison.Ordinal);
            TestAssert.True(shadingOffset >= 0 && shadingOffset < outlineOffset,
                "The shading must paint behind the box outline.");
            foreach (string label in new[] { "BOX TABLE NORTH", "BOX TABLE SOUTH" })
            {
                var painted = PortableRenderingTests.ReadPaintedSourceLabel(themed, label);
                TestAssert.True(painted.Count > 0 && painted.SequenceEqual(
                    PortableRenderingTests.ReadPaintedSourceLabel(unbacked, label)),
                    "The backing leaves the complete label in its original physical position.");
            }
            TestAssert.True(unbacked.Annotations.SequenceEqual(themed.Annotations),
                "Painting the backing leaves annotations unchanged.");
            TestAssert.Equal(unbacked.Content, Render(Gradient("schemeClr", "phClr")).Content);
            TestAssert.Equal(unbacked.Content, Render(Gradient("schemeClr", "accent1", linear: false)).Content);
            foreach (var inset in new[]
            {
                new XAttribute("l", "25000"), new XAttribute("l", "0.000000000000000000000000000000001%"),
                new XAttribute("l", "invalid"), new XAttribute("unknown", "0"), new XAttribute(a + "l", "0")
            })
            {
                var fallback = Render(Gradient("schemeClr", "accent1", tileRectangle: new XElement(a + "tileRect", inset)));
                TestAssert.Equal(0, fallback.Shadings.Count);
                TestAssert.Equal(unbacked.Content, fallback.Content);
            }

            PdfPage Render(XElement fill)
            {
                var source = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    xml.Descendants(wps + "spPr").Single().Element(a + "ln")!.AddBeforeSelf(fill);
                    foreach (var run in xml.Descendants(wps + "txbx").Single().Descendants(w + "r"))
                    {
                        if (run.Element(w + "rPr") is not { } properties || run.Element(w + "t") is null) continue;
                        properties.Element(w + "color")?.Remove();
                        properties.Add(new XElement(w + "color", new XAttribute(w + "val", "FFFFFF")));
                    }
                }, packageChange: AddTheme);
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }

        XElement Gradient(string declaration, string color, bool linear = true, XElement? tileRectangle = null) => new(a + "gradFill",
            new XElement(a + "gsLst",
                new XElement(a + "gs", new XAttribute("pos", "0"), new XElement(a + declaration, new XAttribute("val", color))),
                new XElement(a + "gs", new XAttribute("pos", "100000"),
                    new XElement(a + "srgbClr", new XAttribute("val", "ED7D31")))),
            linear ? new XElement(a + "lin", new XAttribute("ang", "5400000"), new XAttribute("scaled", "0"))
                : new XElement(a + "path", new XAttribute("path", "shape")),
            tileRectangle ?? new XElement(a + "tileRect"));

        void AddTheme(ZipArchive zip)
        {
            using (var stream = zip.CreateEntry("word/" + themeName).Open())
                new XElement(a + "theme", new XElement(a + "themeElements", new XElement(a + "clrScheme",
                    new XAttribute("name", "Cover"), new XElement(a + "accent1",
                        new XElement(a + "srgbClr", new XAttribute("val", "4472C4")))))).Save(stream);
            EditPart(zip, "word/_rels/document.xml.rels", root => root.Add(
                new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rGradientTheme"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"),
                    new XAttribute("Target", themeName))));
            EditPart(zip, "[Content_Types].xml", root => root.Add(
                new XElement(root.Name.Namespace + "Override", new XAttribute("PartName", "/word/" + themeName),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.theme+xml"))));
        }
    }

    public static void DocxPresetBoxOutlinesMatchNumericPaintInFinalAndReview()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            PdfPage numeric = Render(new XElement(a + "srgbClr", new XAttribute("val", "00008B")));
            PdfPage preset = Render(new XElement(a + "prstClr", new XAttribute("val", "dkBlue")));
            TestAssert.Equal(2, numeric.Content.AsSpan().Count("0 0 0.545 RG"));
            TestAssert.Equal(numeric.Content, preset.Content);
            AssertSourceLabelsPaint(preset, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH", "INNER BOX LABEL"], "preset outline");

            PdfPage green = Render(new XElement(a + "srgbClr", new XAttribute("val", "00FF00")));
            var linearGreen = new XElement(a + "scrgbClr",
                new XAttribute("r", "0"), new XAttribute("g", "100000"), new XAttribute("b", "0"));
            var hslGreen = new XElement(a + "hslClr",
                new XAttribute("hue", "7200000"), new XAttribute("sat", "100000"), new XAttribute("lum", "50000"));
            TestAssert.Equal(2, green.Content.AsSpan().Count("0 1 0 RG"));
            TestAssert.Equal(green.Content, Render(linearGreen).Content);
            TestAssert.Equal(green.Content, Render(hslGreen).Content);

            var transformed = new XElement(linearGreen);
            transformed.Add(new XElement(a + "alpha", new XAttribute("val", "0")));
            PdfPage unsupported = Render(new XElement(a + "schemeClr", new XAttribute("val", "accent1")));
            TestAssert.Equal(unsupported.Content, Render(transformed).Content);

            PdfPage Render(XElement stroke)
            {
                var source = ReadFloatingOutlineSource("floating-cell-inline-box", mode, explicitInsets: true, omitOutline: false, stroke);
                return new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                    .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxFloatingBoxOutlinesKeepCompleteStrokesOutsideContentInsets()
    {
        // Retained Word floating-table-ordered PDF: all four .5pt edges paint
        // at the authored 216x60pt frame. Before the fix every edge was clipped
        // away by the default content insets despite complete table-label text.
        foreach (string fixture in new[] { "floating-table-ordered", "floating-cell-inline-box" })
        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
        foreach (bool explicitInsets in new[] { false, true })
        {
            var source = ReadFloatingOutlineSource(fixture, mode, explicitInsets, omitOutline: false);
            var page = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            AssertSourceLabelsPaint(page, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH"], fixture);
            double height = fixture == "floating-table-ordered" ? 60d : 120d;
            var (bounds, clip) = ReadFloatingOutline(page, height).Single();
            const double halfStroke = .25d;
            TestAssert.True(bounds[0] - halfStroke >= clip.X - .001d &&
                bounds[1] - halfStroke >= clip.Y - .001d &&
                bounds[0] + bounds[2] + halfStroke <= clip.X + clip.Width + .001d &&
                bounds[1] + bounds[3] + halfStroke <= clip.Y + clip.Height + .001d,
                "Every edge of the authored floating frame must survive its ancestor clips: " + fixture + "/" + mode);
        }
    }

    public static void DocxFloatingBoxOutlinesKeepNoStrokeAndChildClipOwnership()
    {
        foreach (bool omitOutline in new[] { false, true })
        {
            var source = ReadFloatingOutlineSource("floating-cell-inline-box", OoxPdfDocxMarkupMode.Final,
                explicitInsets: true, omitOutline);
            var drawing = source.FloatingDrawings.Single();
            TestAssert.Equal("152400", drawing.TextBoxInsetLeftValue ?? string.Empty);
            TestAssert.Equal("38100", drawing.TextBoxInsetTopValue ?? string.Empty);
            TestAssert.Equal(omitOutline ? string.Empty : "6350", drawing.TextBoxStrokeWidthEmuValue ?? string.Empty);
            TestAssert.Equal(omitOutline ? string.Empty : "000000", drawing.TextBoxStrokeColorHex ?? string.Empty);
            var page = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            AssertSourceLabelsPaint(page, OoxPdfDocxMarkupMode.Final,
                ["BOX TABLE NORTH", "BOX TABLE SOUTH", "INNER BOX LABEL"], "outline=" + !omitOutline);
            TestAssert.Equal(omitOutline ? 0 : 1, ReadFloatingOutline(page, 120d).Count());
            // Painting the outside frame must not enlarge the children's inset
            // viewport. The retained nested inline outline lives inside it.
            var inner = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block.EndsWith("120 30 re S", StringComparison.Ordinal));
            double inset = omitOutline ? 0d : .25d;
            TestAssert.True(Math.Abs(inner.Clip.X - (72d + 12d + inset)) < .001d &&
                inner.Clip.Width <= 216d - 18d - 2d * inset + .001d && inner.Clip.Height < 120d,
                "Descendants keep their original inset and table-cell clips.");
        }
    }

    public static void DocxFloatingBoxOutlinesDefaultWidthForDirectSolidPaint()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(fonts, mode, CachedMathGeometry(mode));
            PdfPage explicitWidth = Render("9525");
            PdfPage defaultWidth = Render(null);
            TestAssert.Equal(2, explicitWidth.Content.AsSpan().Count("0 1 0 RG"));
            TestAssert.Equal(explicitWidth.Content, defaultWidth.Content);
            TestAssert.True(explicitWidth.Annotations.SequenceEqual(defaultWidth.Annotations),
                "The default width must place child links inside the same frames as the explicit width.");
            AssertSourceLabelsPaint(defaultWidth, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH", "INNER BOX LABEL"],
                "default outline width");
            TestAssert.Equal(0, Render(null, hasLineReference: true).Content.AsSpan().Count("0 1 0 RG"));
            TestAssert.Equal(0, Render(null, transparent: true).Content.AsSpan().Count("0 1 0 RG"));

            PdfPage Render(string? width, bool hasLineReference = false, bool transparent = false)
            {
                var source = ReadMutation("TableGridOrigins/Containers/floating-cell-inline-box", mode, false, false,
                    (xml, _, _) =>
                    {
                        foreach (var shape in xml.Descendants(wps + "spPr"))
                        {
                            var outline = shape.Element(a + "ln")!;
                            outline.SetAttributeValue("w", width);
                            var color = new XElement(a + "srgbClr", new XAttribute("val", "00FF00"));
                            if (transparent)
                            {
                                color.Add(new XElement(a + "alpha", new XAttribute("val", "0")));
                            }
                            outline.ReplaceNodes(new XElement(a + "solidFill", color));
                            if (hasLineReference)
                            {
                                shape.AddAfterSelf(new XElement(wps + "style", new XElement(a + "lnRef", new XAttribute("idx", "1"))));
                            }
                        }
                    });
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxDisabledBoxOutlineWidthKeepsChildInkAndLinks()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = CachedMathGeometry(mode);
            var renderer = new DocxRenderer(fonts, mode, geometry);
            var original = Render(useNoFill: false, null);
            var control = Render(useNoFill: true, null);
            var storedWidth = Render(useNoFill: true, "406400");

            AssertSourceLabelsPaint(control.Page, mode, ["BOX TABLE NORTH", "BOX TABLE SOUTH"], "widthless no-fill outline");
            TestAssert.True(control.Page.Content == storedWidth.Page.Content,
                "A dormant outline width must preserve the complete child paint and clip.");
            TestAssert.Equal(2, control.Page.Annotations.Count);
            TestAssert.True(control.Page.Annotations.SequenceEqual(storedWidth.Page.Annotations),
                "A dormant outline width leaves both the internal and external navigation frames exact.");
            TestAssert.True(control.Diagnostics.SequenceEqual(storedWidth.Diagnostics),
                "A dormant outline width does not change diagnostics.");
            if (mode == OoxPdfDocxMarkupMode.Final)
            {
                TestAssert.Equal(1, ReadFloatingOutline(original.Page, 60d).Count());
                TestAssert.Equal(0, ReadFloatingOutline(control.Page, 60d).Count());
            }

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(bool useNoFill, string? width)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadMutation("TableGridOrigins/Containers/floating-table-ordered", mode, false, false,
                    (xml, _, _) =>
                    {
                        if (!useNoFill) return;
                        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                        var outline = xml.Descendants(a + "ln").Single();
                        outline.ReplaceNodes(new XElement(a + "noFill"));
                        outline.SetAttributeValue("w", width);
                    }, diagnosticSink: diagnostics.Add);
                var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    public static void DocxFloatingBoxReviewOutlinesShareThePrintedFrameWithTheirChildren()
    {
        foreach (string fixture in new[] { "floating-table-ordered", "floating-cell-inline-box" })
        foreach (bool omitOutline in new[] { false, true })
        {
            var finalSource = ReadFloatingOutlineSource(fixture, OoxPdfDocxMarkupMode.Final, false, omitOutline);
            var reviewSource = ReadFloatingOutlineSource(fixture, OoxPdfDocxMarkupMode.AllMarkup, false, omitOutline);
            var final = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(finalSource, null, default).ToBlockingEnumerable().Single();
            var review = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
                .RenderPagesAsync(reviewSource, null, default).ToBlockingEnumerable().Single();
            AssertSourceLabelsPaint(review, OoxPdfDocxMarkupMode.AllMarkup,
                ["BOX TABLE NORTH", "BOX TABLE SOUTH"], fixture + "/review outline");
            var finalLabel = DocxCommentsTests.ReadEmbeddedGlyphTextShows(final)
                .First(show => show.Text.Contains("BOX TABLE NORTH", StringComparison.Ordinal));
            var reviewLabel = DocxCommentsTests.ReadEmbeddedGlyphTextShows(review)
                .First(show => show.Text.Contains("BOX TABLE NORTH", StringComparison.Ordinal));
            double scale = reviewLabel.Size / finalLabel.Size;
            TestAssert.True(scale > 0d && scale < 1d, "The real comment requires scaled Review painting.");
            double height = fixture == "floating-table-ordered" ? 60d : 120d;
            // Text size and graphics numbers round independently to .001pt.
            // This .02pt numerical envelope is not an Office visual threshold.
            var frames = ReadFloatingOutline(review, height * scale, 216d * scale, .02d).ToArray();
            TestAssert.Equal(omitOutline ? 0 : 1, frames.Length);
            if (omitOutline) continue;
            var (bounds, clip) = frames[0];
            double halfStroke = .25d * scale;
            TestAssert.True(bounds[0] - halfStroke >= clip.X - .001d &&
                bounds[1] - halfStroke >= clip.Y - .001d &&
                bounds[0] + bounds[2] + halfStroke <= clip.X + clip.Width + .001d &&
                bounds[1] + bounds[3] + halfStroke <= clip.Y + clip.Height + .001d,
                "All four scaled frame strokes survive independently of the child content clip.");
            var original = ReadFloatingOutline(final, height).Single().Bounds;
            TestAssert.True(Math.Abs((reviewLabel.X - bounds[0]) - (finalLabel.X - original[0]) * scale) < .02d &&
                Math.Abs((bounds[1] + bounds[3] - reviewLabel.Y) -
                    (original[1] + original[3] - finalLabel.Y) * scale) < .02d,
                "The outline and its child baseline retain the same inset and printed scale. Absolute Review anchor residuals remain separate.");
        }
    }

    public static void DocxFloatingBoxParagraphTopMatchesItsPrintedParagraphBackground()
    {
        foreach (string fixture in new[] { "floating-table-ordered", "floating-cell-inline-box" })
        foreach (int offset in new[] { 0, 18, -6 })
        {
            Action<XDocument, XNamespace, XNamespace> edit = (xml, w, _) =>
                {
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    var anchor = xml.Descendants(wp + "anchor").Single();
                    anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value =
                        (offset * 12700).ToString(CultureInfo.InvariantCulture);
                    var paragraph = anchor.Ancestors(w + "p").First();
                    var properties = paragraph.Element(w + "pPr") ?? new XElement(w + "pPr");
                    if (properties.Parent is null) paragraph.AddFirst(properties);
                    properties.Element(w + "shd")?.Remove();
                    properties.Add(new XElement(w + "shd", new XAttribute(w + "val", "clear"), new XAttribute(w + "fill", "DDEECC")));
                };
            var source = ReadMutation("TableGridOrigins/Containers/" + fixture, OoxPdfDocxMarkupMode.AllMarkup, false, false, edit);
            var finalSource = ReadMutation("TableGridOrigins/Containers/" + fixture, OoxPdfDocxMarkupMode.Final, false, false, edit);
            var page = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.AllMarkup,
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            var fills = Regex.Matches(page.Content, @"0\.867 0\.933 0\.8 rg\s+(?<x>[-\d.]+) (?<y>[-\d.]+) (?<w>[\d.]+) (?<h>[\d.]+) re f");
            TestAssert.True(fills.Count == 1, "The authored paragraph background must paint once; actual=" + fills.Count);
            var fill = fills[0];
            double top = double.Parse(fill.Groups["y"].Value, CultureInfo.InvariantCulture) +
                double.Parse(fill.Groups["h"].Value, CultureInfo.InvariantCulture);
            var label = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page)
                .First(show => show.Text.Contains("BOX TABLE NORTH", StringComparison.Ordinal));
            var final = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(finalSource, null, default).ToBlockingEnumerable().Single();
            var finalLabel = DocxCommentsTests.ReadEmbeddedGlyphTextShows(final)
                .First(show => show.Text.Contains("BOX TABLE NORTH", StringComparison.Ordinal));
            double scale = label.Size / finalLabel.Size;
            double height = fixture == "floating-table-ordered" ? 60d : 120d;
            var outlines = ReadFloatingOutline(page, height * scale, 216d * scale, .02d).ToArray();
            TestAssert.True(outlines.Length == 1, "The measured caption scale binds one outer frame; actual=" + outlines.Length);
            var outline = outlines[0].Bounds;
            TestAssert.True(Math.Abs(outline[1] + outline[3] - (top - offset * scale)) < .003d,
                "A paragraph-relative floating frame retains the authored offset from its printed paragraph background.");
        }
    }

    public static void DocxFloatingTextBoxKeepsOpeningParagraphRuleAndChildClip()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            PdfPage before = Render(hasRule: false);
            PdfPage ruled = Render(hasRule: true);
            const string rule = "70.56 647 182.88 0.96 re f";
            const string clip = "72 558 180 90 re W n";
            int ruleIndex = ruled.Content.IndexOf(rule, StringComparison.Ordinal);
            TestAssert.True(ruleIndex >= 0 && ruleIndex < ruled.Content.IndexOf(clip, StringComparison.Ordinal),
                "The rule extends past both sides of the text while its children keep the original viewport.");
            TestAssert.Equal(1, ruled.Content.AsSpan().Count(rule));
            TestAssert.Equal(ruled.Content, Render(hasRule: true, explicitNoAutofit: false).Content);
            TestAssert.Equal(ruled.Content, Render(hasRule: true, stored: true).Content);
            TestAssert.Equal(Render(hasRule: false, topInset: 38100).Content, Render(hasRule: true, topInset: 38100).Content);

            var control = DocxCommentsTests.ReadEmbeddedGlyphTextShows(before);
            var actual = DocxCommentsTests.ReadEmbeddedGlyphTextShows(ruled);
            TestAssert.Equal(control.Single(s => s.Text == "BODY").Y, actual.Single(s => s.Text == "BODY").Y);
            foreach (string text in new[] { "OPEN", "AFTER" })
            {
                var previous = control.Single(s => s.Text == text);
                var selected = actual.Single(s => s.Text == text);
                TestAssert.Equal(previous.X, selected.X);
                TestAssert.True(Math.Abs(previous.Y - selected.Y - 12d) <= .001d,
                    "The complete textbox story moves below the nominal one-point rule and its eleven-point gap.");
            }

            PdfPage Render(bool hasRule, bool explicitNoAutofit = true, int topInset = 0, bool stored = false)
            {
                string border = hasRule ? """<w:pBdr><w:top w:val="single" w:sz="8" w:space="11" w:color="FF0000"/></w:pBdr>""" : "";
                string opening = $"""
                    <w:p><w:pPr>{border}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>OPEN</w:t></w:r></w:p>
                    """;
                if (stored) opening = $"""<w:customXml w:element="paragraph">{opening}</w:customXml>""";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                          <w:body>
                            <w:p><w:r><w:t>BODY</w:t><w:drawing><wp:anchor>
                              <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
                              <wp:positionV relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionV>
                              <wp:extent cx="2286000" cy="1143000"/><wp:wrapNone/>
                              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                <wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                                <wps:txbx><w:txbxContent>
                                  {{opening}}
                                  <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr><w:r><w:t>AFTER</w:t></w:r></w:p>
                                </w:txbxContent></wps:txbx>
                                <wps:bodyPr lIns="0" tIns="{{topInset.ToString(CultureInfo.InvariantCulture)}}" rIns="0" bIns="0">{{(explicitNoAutofit ? "<a:noAutofit/>" : "")}}</wps:bodyPr></wps:wsp>
                              </a:graphicData></a:graphic>
                            </wp:anchor></w:drawing></w:r></w:p>
                            <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
                          </w:body>
                        </w:document>
                        """
                });
                using var package = OoxPackage.Open(input, default);
                var source = new DocxReader().Read(package, null, default, markupMode: mode);
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxFloatingBoxFollowsPrintedBodyCellOwner()
    {
        const int offset = 16;
        const string owner = "BODY CELL OWNER";
        const string north = "BOX TABLE NORTH";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.AllMarkup;
        const OoxPdfDocxMarkupGeometryMode geometry = OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
        foreach (bool nested in new[] { false, true })
        {
            var source = ReadMutation("TableGridOrigins/Containers/floating-table-ordered", mode, false, false, (xml, w, _) =>
            {
                XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                var anchor = xml.Descendants(wp + "anchor").Single();
                anchor.SetAttributeValue("layoutInCell", "0");
                anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(offset * 12700);
                var paragraph = anchor.Ancestors(w + "p").First();
                var properties = paragraph.Element(w + "pPr") ?? new XElement(w + "pPr");
                if (properties.Parent is null) paragraph.AddFirst(properties);
                properties.Add(new XElement(w + "shd", new XAttribute(w + "val", "clear"), new XAttribute(w + "fill", "DDEECC")));
                properties.AddAfterSelf(new XElement(w + "r", new XElement(w + "t", owner)));

                var table = Table(5000, new XElement(paragraph));
                paragraph.ReplaceWith(nested ? Table(6000,
                    new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "PRECEDING NESTED PARAGRAPH"))),
                    table, new XElement(w + "p")) : table);

                XElement Table(int width, params XElement[] blocks) => new(w + "tbl",
                    new XElement(w + "tblPr", new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", width))),
                    new XElement(w + "tr", new XElement(w + "tc", new XElement(w + "tcPr",
                        new XElement(w + "tcW", new XAttribute(w + "w", width), new XAttribute(w + "type", "dxa"))), blocks)));
            });
            double scale = DocxRenderer.ResolveWordCompatiblePrintScale(source, DocxMarkupContext.FromMode(mode, geometry));
            TestAssert.True(scale is > 0d and < .99d, "The authored comment triggers scaled Review print.");
            var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            string context = nested ? "nested body cell" : "body cell";
            AssertSourceLabelsPaint(page, mode, [owner, north, "BOX TABLE SOUTH"], context);
            // One shaded strip can be emitted for each measured paragraph line.
            double paragraphTop = DocxParagraphShadingTests.ReadRectangles(page.Content)
                .Where(rect => rect.Color == "DDEECC").Max(rect => rect.Y + rect.Height);
            var outline = ReadFloatingOutline(page, 60d * scale, 216d * scale, .02d).Single().Bounds;
            double residual = outline[1] + outline[3] - (paragraphTop - offset * scale);
            TestAssert.True(Math.Abs(residual) < .003d, $"The box follows its printed {context} paragraph. Residual: {residual} pt.");
            var target = page.Annotations.Single(link => link.Destination.HasValue).Destination!.Value;
            TestAssert.Equal(0, target.PageIndex);
            double inkY = PortableRenderingTests.ReadPaintedSourceLabel(page, north)[0].Origin.Y;
            TestAssert.True(target.Top > inkY && target.Top < inkY + 30d, "The jump reaches the painted row inside the box.");
        }
    }

    private static DocxDocument ReadFloatingOutlineSource(string fixture, OoxPdfDocxMarkupMode mode,
        bool explicitInsets, bool omitOutline, XElement? stroke = null) =>
        ReadMutation("TableGridOrigins/Containers/" + fixture, mode, false, false, (xml, _, _) =>
        {
            XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var shape = xml.Descendants(wps + "wsp").First();
            if (explicitInsets)
            {
                var body = shape.Element(wps + "bodyPr")!;
                foreach (var (name, points) in new[] { ("lIns", 12), ("rIns", 6), ("tIns", 3), ("bIns", 5) })
                    body.SetAttributeValue(name, points * 12700);
            }
            if (omitOutline) shape.Element(wps + "spPr")!.Element(a + "ln")!.Remove();
            if (stroke is not null)
            {
                var outlines = xml.Descendants(wps + "wsp")
                    .Select(box => box.Element(wps + "spPr")!.Element(a + "ln")!.Element(a + "solidFill")!)
                    .ToArray();
                TestAssert.Equal(2, outlines.Length);
                foreach (var fill in outlines)
                    fill.ReplaceNodes(new XElement(stroke));
            }
        });

    internal static IEnumerable<(double[] Bounds, PdfRectangle Clip)> ReadFloatingOutline(PdfPage page, double height,
        double width = 216d, double tolerance = .001d)
    {
        foreach (var frame in DocxNoteClippingTests.ReadPhysicalPaintFrames(page))
        {
            if (!frame.Block.EndsWith(" re S", StringComparison.Ordinal)) continue;
            var bounds = frame.Block.Split(' ').Take(4).Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray();
            if (Math.Abs(bounds[2] - width) > tolerance || Math.Abs(bounds[3] - height) > tolerance) continue;
            TestAssert.Equal(Matrix3x2.Identity, frame.Transform);
            yield return (bounds, frame.Clip);
        }
    }
}
