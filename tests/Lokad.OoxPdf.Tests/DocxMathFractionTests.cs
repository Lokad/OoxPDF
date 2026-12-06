using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxMathFractionTests
{
    public static void MathFontDefaultBorderAndHiddenPhantomKeepCompleteRow()
    {
        byte[] constants = Constants();
        foreach (var metric in new[] { OpenTypeMathConstant.OverbarVerticalGap, OpenTypeMathConstant.UnderbarVerticalGap })
            BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(18 + (int)metric * 4), 100);
        var resource = Resource(TestFontBuilder.CreateMathFont(constants));
        string Text(string value) => $"<m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>{value}</m:t></m:r>";
        string border = $"<m:borderBox><m:e>{Text("B+C")}<m:sSup><m:e>{Text("B")}</m:e><m:sup>{Text("C")}</m:sup></m:sSup></m:e></m:borderBox>";
        string phantom = $"<m:phant><m:phantPr><m:show m:val='0'/></m:phantPr><m:e>{Text("CCC")}</m:e></m:phant>";
        DocxEquation Equation(string frame, string gap) => Fraction() with { Content = DocxMathParser.Read(XElement.Parse(
            "<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'>" +
            $"<m:box><m:e>{Text("A")}</m:e></m:box>{frame}{Text("B")}{gap}{Text("A")}</m:oMath>"),
            (_, text) => new(text, 12d, null, false, false, false, null, "TestFont"), default) };

        var source = Equation(border, phantom);
        TestAssert.True(DocxMathLayout.TryGetRuns(source, default, out var runs), "The complete compound row is admitted.");
        TestAssert.Equal("AB+CBCBCCCA", string.Concat(runs.Select(item => item.Run.Text.Text)));
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, default, out var measured, out var fallback),
            fallback ?? "The border and full-metric phantom compose inside the row.");
        var box = TestAssert.NotNull(measured);
        TestAssert.Equal("AB+CBCBA", string.Concat(box.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        TestAssert.True(box.Glyphs[5].FontSize < box.Glyphs[4].FontSize, "The framed exponent retains the ordinary script tier.");
        TestAssert.Equal(4, box.Rules.Count);
        var (top, bottom, left, right) = (box.Rules[0], box.Rules[1], box.Rules[2], box.Rules[3]);
        TestAssert.True(top.Width == bottom.Width && left.Thickness == right.Thickness &&
            left.X == top.X && Math.Abs(right.X + right.Width - (top.X + top.Width)) < 1e-9 &&
            left.Y == bottom.Y && Math.Abs(top.Y + top.Thickness - (left.Y + left.Thickness)) < 1e-9 &&
            left.X + left.Width < box.Glyphs[1].X &&
            box.Glyphs[5].X < right.X && right.X + right.Width <= box.Glyphs[6].X,
            "The four painted sides enclose the framed child, leaving adjacent ink outside.");

        TestAssert.True(DocxMathLayout.TryMeasure(Equation(border, string.Empty), _ => resource, default, out var noPhantom, out _),
            "The same row with the phantom removed provides an advance control.");
        var control = TestAssert.NotNull(noPhantom);
        TestAssert.True(DocxMathRowLayout.TryMeasure(Row("CCC"), _ => resource, default, out var literal, out _,
            neighbors: new(After: DocxMathRowLayout.AtomKind.Ordinary)), "The phantom's text has a measurable literal advance.");
        TestAssert.True(Math.Abs(box.Glyphs[^1].X - control.Glyphs[^1].X - TestAssert.NotNull(literal).AdvanceWidth) < 1e-9,
            "The hidden triple occupies its full advance without emitting paint.");
        var hidden = new DocxMathHiddenPhantom(Row("CCC"));
        TestAssert.True(DocxMathLayout.TryMeasure(source with { Content = new([hidden]) }, _ => resource, default,
            out var hiddenMetrics, out _), "The literal phantom has its own measurable box.");
        var hiddenBox = TestAssert.NotNull(hiddenMetrics);
        TestAssert.Equal(TestAssert.NotNull(literal).AboveBaseline, hiddenBox.AboveBaseline);
        TestAssert.Equal(TestAssert.NotNull(literal).BelowBaseline, hiddenBox.BelowBaseline);
        TestAssert.Equal(0, hiddenBox.Glyphs.Count);

        foreach (var unsupported in new[]
        {
            Equation(border.Replace("<m:borderBox>", "<m:borderBox><m:borderBoxPr><m:hideTop/></m:borderBoxPr>"), phantom),
            Equation(border, phantom.Replace("</m:phantPr>", "<m:zeroWid/></m:phantPr>")),
            Equation($"<m:borderBox><m:e>{border}</m:e></m:borderBox>", phantom),
        })
            TestAssert.True(!DocxMathLayout.TryGetRuns(unsupported, default, out _) &&
                !DocxMathLayout.TryMeasure(unsupported, _ => resource, default, out var rejected, out _) && rejected is null,
                "Custom sides, zeroed phantoms and deeper enclosures keep whole-equation fallback.");
    }

    public static void MathFontDisplayFractionRadicalNumeratorKeepsBothRulesAndScriptInk()
    {
        var resource = RadicalResource();
        var radical = (DocxMathRadical)RadicalEquation(12d).Content.Children[0];
        var superscript = new DocxMathScripts(Row("B"), null, Row("C"));
        var root = radical with { Radicand = new([superscript, Row("+B")]) };
        DocxEquation EquationWith(DocxMathRadical child) => Fraction() with
        {
            Content = new([Row("B+"), new DocxMathFraction(new([Row("C+"), child]), Row("C"), null)])
        };
        var equation = EquationWith(root);
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs), "The compound numerator keeps all source operands.");
        TestAssert.Equal("B+C+BC+BC", string.Concat(runs.Select(r => r.Run.Text.Text)));
        TestAssert.True(runs.Any(r => ReferenceEquals(r.ControlOwner, root)) && runs.Count(r => r.ScriptLevel == 1) == 1,
            "The radical retains its glyph owner and the exponent retains the ordinary script role.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var output, out var reason),
            reason ?? "Expected the supported numerator box.");
        var box = TestAssert.NotNull(output);
        TestAssert.Equal("B+C+√BC+BC", string.Concat(box.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        var standalone = equation with { Content = new([root]) };
        TestAssert.True(DocxMathLayout.TryMeasure(standalone, _ => resource, default, out var standaloneRoot, out _),
            "Expected the same independently supported radical.");
        var radicand = TestAssert.NotNull(standaloneRoot).Glyphs;
        TestAssert.True(box.Glyphs[6].FontSize < box.Glyphs[5].FontSize && Math.Abs(
            (box.Glyphs[6].BaselineY - box.Glyphs[5].BaselineY) - (radicand[2].BaselineY - radicand[1].BaselineY)) < 1e-9,
            "The numerator retains the size and baseline separation of the existing cramped script.");
        TestAssert.Equal(2, box.Rules.Count);
        var fractionRule = box.Rules[0];
        var vinculum = box.Rules[1];
        TestAssert.True(vinculum.Y > fractionRule.Y + fractionRule.Thickness && vinculum.X > fractionRule.X &&
            vinculum.X + vinculum.Width <= fractionRule.X + fractionRule.Width + 1e-9,
            "The radical and fraction rules occupy independent translated bands.");

        var inline = equation with { Display = false };
        TestAssert.True(DocxMathLayout.TryGetRuns(inline, default, out var inlineRuns),
            "The same bounded numerator is supported in reduced inline math.");
        TestAssert.Equal("0,1,1,2,1,1", string.Join(',', inlineRuns.Select(r => r.ScriptLevel)));
        TestAssert.True(DocxMathLayout.TryMeasure(inline, _ => resource, default, out var inlineOutput, out reason),
            reason ?? "The original font sizes must be available to each script tier.");
        var inlineBox = TestAssert.NotNull(inlineOutput);
        TestAssert.Equal("B+C+√BC+BC", string.Concat(inlineBox.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        var font = resource.Font.Font;
        TestAssert.True(DocxMathArgumentMetrics.TryGetScriptFontSize(font, 12d, 1, out double operandSize),
            "The synthetic face supplies script metrics.");
        TestAssert.True(DocxMathArgumentMetrics.TryGetScriptFontSize(font, 12d, 2, out double exponentSize),
            "The synthetic face supplies script-script metrics.");
        TestAssert.True(inlineBox.Glyphs.Take(2).All(g => g.FontSize == 12d) &&
            inlineBox.Glyphs.Skip(2).Where((_, i) => i != 4).All(g => g.FontSize == operandSize) &&
            inlineBox.Glyphs[6].FontSize == exponentSize, "The outer row, operands and exponent retain distinct font tiers.");
        TestAssert.Equal(2, inlineBox.Rules.Count);
        TestAssert.Equal(fractionRule.Thickness, inlineBox.Rules[0].Thickness);
        TestAssert.True(inlineBox.Rules[1].Thickness < vinculum.Thickness,
            "The radical rule shrinks with its own geometry while the outer fraction rule keeps the nominal size.");

        var unsupportedRoot = root with { Radicand = new([new DocxMathFraction(Row("B"), Row("C"), null)]) };
        var indexedRoot = root with { DegreeHidden = false, Degree = Row("C") };
        foreach (var unsupported in new[] { EquationWith(unsupportedRoot), EquationWith(unsupportedRoot) with { Display = false },
            EquationWith(indexedRoot) with { Display = false } })
            TestAssert.True(!DocxMathLayout.TryGetRuns(unsupported, default, out _) &&
                !DocxMathLayout.TryMeasure(unsupported, _ => resource, default, out var absent, out _) && absent is null,
                "Unqualified nesting and an indexed radical in an inline numerator retain whole-equation fallback.");
    }

    public static void MathFontDisplayPrescriptsAndNestedSuperscriptsRetainCompleteOrderAndRoles()
    {
        byte[] constants = Constants();
        BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(12), 60);
        BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(18 + (int)OpenTypeMathConstant.SuperscriptShiftUp * 4), 450);
        BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(18 + (int)OpenTypeMathConstant.SubscriptShiftDown * 4), 350);
        var resource = Resource(TestFontBuilder.CreateMathFont(constants));
        string Text(string value) => $"<m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>{value}</m:t></m:r>";
        string Post(string basis, string sup) => $"<m:sSup><m:e>{basis}</m:e><m:sup>{sup}</m:sup></m:sSup>";
        string Pre(string basis, string sub, string sup) =>
            $"<m:sPre><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{basis}</m:e></m:sPre>";
        DocxEquation EquationFrom(string xml) => Fraction() with { Content = DocxMathParser.Read(XElement.Parse(
            "<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'>" + xml + "</m:oMath>"),
            (_, text) => new(text, 12d, null, false, false, false, null, "TestFont"), default) };
        string nested = Post(Text("C"), Text("B"));
        string leading = Post(Text("A"), Text("B"));
        var equation = EquationFrom(leading + Text("+") + Pre(Text("A"), Text("B"), Text("C")) +
            Text("+") + Post(Text("A"), nested));
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs), "The compound row must prepare all of its literal operands.");
        TestAssert.Equal("AB+ABC+ACB", string.Concat(runs.Select(r => r.Run.Text.Text)));
        TestAssert.Equal("0,1,0,0,1,1,0,0,1,2", string.Join(',', runs.Select(r => r.ScriptLevel)));
        TestAssert.True(runs.Where(r => r.UseCanonicalGlyphs).SequenceEqual(runs.Skip(4).Take(2)),
            "The prescript alone uses canonical glyphs at a smaller script size.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var result, out var reason),
            reason ?? "Expected the supported leading and nested script boxes.");
        var box = TestAssert.NotNull(result);
        TestAssert.Equal("AB+ABC+ACB", string.Concat(box.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        var prescript = box.Glyphs.Skip(3).Take(3).ToArray();
        var exponent = box.Glyphs.Skip(7).ToArray();
        TestAssert.True(prescript[1].X < prescript[0].X && prescript[2].X < prescript[0].X &&
            prescript[1].BaselineY < prescript[0].BaselineY && prescript[2].BaselineY > prescript[0].BaselineY,
            "The authored scripts precede their own base and straddle its baseline.");
        TestAssert.True(exponent[0].X < exponent[1].X && exponent[1].X < exponent[2].X &&
            exponent[0].BaselineY < exponent[1].BaselineY && exponent[1].BaselineY < exponent[2].BaselineY &&
            exponent[0].FontSize > exponent[1].FontSize && exponent[1].FontSize > exponent[2].FontSize,
            "A nested exponent uses two distinct upward attachments and the second script style.");
        var existing = EquationFrom(leading);
        TestAssert.True(DocxMathLayout.TryMeasure(existing, _ => resource, default, out var ordinary, out _) &&
            TestAssert.NotNull(ordinary).Glyphs.SequenceEqual(box.Glyphs.Take(2)), "The existing post-script sibling keeps its geometry.");
        foreach (var unsupported in new[] { EquationFrom(Pre(Text("AC"), Text("B"), Text("C"))),
            EquationFrom(leading + Post(Text("A"), Post(Text("A"), nested))), equation with { Display = false } })
            TestAssert.True(!DocxMathLayout.TryMeasure(unsupported, _ => resource, default, out var absent, out _) && absent is null,
                "Unqualified prescript geometry, deeper script roles and inline roles retain complete fallback.");
    }

    public static void MathFontNestedDisplayRadicalsRetainOrderedRootOwnersAndBars()
    {
        var resource = RadicalResource();
        var source = RadicalEquation(12d);
        var template = (DocxMathRadical)source.Content.Children[0];
        var inner = template with { Radicand = Row("C") };
        DocxMathRadical Enclose(DocxMathRadical child) =>
            template with { Radicand = new([Row("B+").Children[0], child]) };
        var middle = Enclose(inner);
        var outer = Enclose(middle);
        var equation = source with { Content = new([outer]) };
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs), "The nested radicand keeps its literal operands.");
        TestAssert.Equal("B+B+C", string.Concat(runs.Select(r => r.Run.Text.Text)));
        TestAssert.True(runs.SelectMany(r => r.ControlOwners).SequenceEqual(new[] { outer, middle, inner }),
            "The root variants must be requested from their own typed controls in source order.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var result, out var reason),
            reason ?? "Expected all root boxes to compose.");
        var box = TestAssert.NotNull(result);
        TestAssert.Equal("√B+√B+√C", string.Concat(box.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        TestAssert.Equal(3, box.Rules.Count);
        for (int i = 1; i < box.Rules.Count; i++)
        {
            var parent = box.Rules[i - 1];
            var child = box.Rules[i];
            TestAssert.True(child.Y + child.Thickness < parent.Y && child.X > parent.X &&
                child.X + child.Width <= parent.X + parent.Width + 1e-9,
                "Each left-inset bar follows its radicand and stays under the enclosing rule.");
        }
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(box, graphics, 20d, 70d, default);
        TestAssert.Equal(3, graphics.ToString().Split(" re f", StringSplitOptions.None).Length - 1);
        foreach (var unsupported in new[] { source with { Content = new([Enclose(outer)]) },
            source with { Content = new([Enclose(inner with { HasUnsupportedProperties = true })]) },
            equation with { Display = false } })
        {
            TestAssert.True(!DocxMathLayout.TryGetRuns(unsupported, default, out _) &&
                !DocxMathLayout.TryMeasure(unsupported, _ => resource, default, out var absent, out _) && absent is null,
                "Invalid or deeper source roles cannot emit an incomplete stack of root signs or rules.");
        }
    }

    public static void MathFontContinuedDisplayFractionsKeepAllOperandInkAndRules()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        var leaf = new DocxMathFraction(Row("B"), Row("C"), "bar");
        DocxMathFraction Continue(DocxMathFraction child) =>
            new(Row("B"), new([Row("B+").Children[0], child]), null);
        var continued = Continue(Continue(leaf));
        DocxEquation Equation(DocxMathFraction fraction) => Fraction() with { Content = new([fraction]) };
        var equation = Equation(continued);
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs),
            "The continued display fraction retains its authored operand rows.");
        TestAssert.Equal("BB+BB+BC", string.Concat(runs.Select(source => source.Run.Text.Text)));
        TestAssert.True(runs.All(source => source.ScriptLevel == 0), "The authored display operands keep their nominal size.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var measured, out var reason),
            reason ?? "Expected a complete continued fraction box.");
        var box = TestAssert.NotNull(measured);
        TestAssert.Equal(8, box.Glyphs.Count);
        TestAssert.True(box.Glyphs.All(glyph => glyph.FontSize == 12d), "Every nested operand paints at the authored size.");
        TestAssert.Equal(3, box.Rules.Count);
        for (int i = 1; i < box.Rules.Count; i++)
        {
            var parent = box.Rules[i - 1];
            var child = box.Rules[i];
            TestAssert.True(child.Y + child.Thickness < parent.Y && child.X > parent.X &&
                child.X + child.Width <= parent.X + parent.Width + 1e-9,
                "Each translated rule stays inside its parent's width and occupies a distinct band below it.");
        }
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(box, graphics, 20d, 70d, default);
        TestAssert.Equal(3, graphics.ToString().Split(" re f", StringSplitOptions.None).Length - 1);

        foreach (var unsupported in new[] { Equation(Continue(continued)), Equation(Continue(leaf with { TypeValue = "noBar" })),
            Equation(Continue(leaf with { HasUnsupportedProperties = true })), equation with { Display = false } })
        {
            TestAssert.True(!DocxMathLayout.TryGetRuns(unsupported, default, out _) &&
                !DocxMathLayout.TryMeasure(unsupported, _ => resource, default, out var rejected, out _) && rejected is null,
                "Unqualified nested roles retain complete fallback without painting part of the expression.");
        }
        using var canceled = new CancellationTokenSource(); canceled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryGetRuns(equation, canceled.Token, out _));
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(equation, _ => resource, canceled.Token, out _, out _));
    }

    public static void MathFontStructuredSequencesKeepExplicitRowSizeOwner()
    {
        var resource = RadicalResource(); var font = resource.Font.Font;
        var matrix = new DocxMathMatrix([new([Row("B"), Row("C")])]);
        var content = new DocxMathRow([Row("B+").Children[0], matrix, Row("+C").Children[0]]);
        DocxMathBox Measure(double sourceSize, double? ownerSize)
        {
            var equation = new DocxEquation(content, 0, 0, false, null, null) { ParentFontSize = sourceSize };
            TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var box, out var reason,
                resolveControlMetrics: _ => font, rowControlSize: ownerSize), reason ?? "Expected a bounded mixed matrix row.");
            return TestAssert.NotNull(box);
        }
        foreach (double owner in new[] { 12d, 20d })
        {
            var expected = Measure(12d, owner);
            foreach (double source in new[] { 11d, 14d })
            {
                var actual = Measure(source, owner);
                TestAssert.Equal(expected.AdvanceWidth, actual.AdvanceWidth);
                TestAssert.Equal(expected.AboveBaseline, actual.AboveBaseline);
                TestAssert.Equal(expected.BelowBaseline, actual.BelowBaseline);
                TestAssert.True(expected.Glyphs.SequenceEqual(actual.Glyphs) && expected.Rules.SequenceEqual(actual.Rules),
                    "The explicit row owner keeps child geometry and semantic spacing independent of paragraph nominal size.");
                TestAssert.Equal(owner, actual.ParentMetrics!.Size);
            }
        }
        TestAssert.Equal(11d, Measure(11d, null).ParentMetrics!.Size);
        TestAssert.Equal(12d, Measure(12d, null).ParentMetrics!.Size);
    }

    public static void MathFontMixedBoxArgumentsKeepSourceOrderAndCompleteBoundedFallbacks()
    {
        var resource = RadicalResource(); var font = resource.Font.Font;
        var leading = (DocxMathRun)Row("B+").Children[0];
        var trailing = (DocxMathRun)Row("+C").Children[0];
        var fraction = new DocxMathFraction(Row("B"), Row("C"), "bar");
        var template = RadicalEquation(12d) with { Display = false };
        var radical = (DocxMathRadical)template.Content.Children[0];
        DocxEquation Wrap(DocxMathNode child) => template with { Content = new([radical with
            { Radicand = new([leading, child, trailing]) }]) };
        var equation = Wrap(fraction);
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs) && runs.Count == 4 &&
            ReferenceEquals(runs[0].Run, leading) && ReferenceEquals(runs[^1].Run, trailing) &&
            runs[0].ScriptLevel == 0 && runs[1].ScriptLevel == 1 && runs[2].ScriptLevel == 1 && runs[^1].ScriptLevel == 0,
            "Mixed arguments preserve literal neighbors and the fraction's source script roles in order.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var measured, out var reason,
            resolveControlMetrics: _ => font), reason ?? "Expected the existing row composer inside a bounded radical.");
        var box = TestAssert.NotNull(measured);
        TestAssert.Equal(7, box.Glyphs.Count);
        TestAssert.Equal(2, box.Rules.Count);
        foreach (DocxMathNode child in new DocxMathNode[] { radical,
            fraction with { Numerator = new([fraction]) }, fraction with { HasUnsupportedProperties = true },
            new DocxMathMatrix([new([new([radical])])]) })
        {
            var invalid = Wrap(child);
            TestAssert.True(!DocxMathLayout.TryGetRuns(invalid, default, out _) &&
                !DocxMathLayout.TryMeasure(invalid, _ => resource, default, out var absent, out _, resolveControlMetrics: _ => font) && absent is null,
                "Unknown or deeper container/cell roles retain complete fallback, including literal neighbors.");
        }
        var missing = new PdfFontResource("MissingTail", PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[] { (font.MapCodePoint('B'), (int)'B'), (font.MapCodePoint('+'), (int)'+'), ((ushort)130, 0x221A), ((ushort)128, 0x221A) }, default));
        TestAssert.True(!DocxMathLayout.TryMeasure(equation, run => ReferenceEquals(run, trailing) ? missing : resource,
            default, out var partial, out _, resolveControlMetrics: _ => font) && partial is null,
            "A late missing CID cannot publish the root, earlier fraction or literal prefix.");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryGetRuns(equation, cancelled.Token, out _));
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(equation, _ => resource, cancelled.Token, out _, out _));
    }

    public static void MathFontFractionArgumentScriptsKeepStylesCancellationAndWorkBounds()
    {
        byte[] constants = Constants();
        BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(12), 60);
        var resource = Resource(TestFontBuilder.CreateMathFont(constants));
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children.Single();
        var script = new DocxMathScripts(Row("B"), Row("C"), Row("B"));
        var missingScale = Resource(TestFontBuilder.CreateMathFont(Constants()));
        var inline = source with { Display = false, Content = new([fraction with { Numerator = new([script]) }]) };
        TestAssert.True(!DocxMathLayout.TryMeasure(inline, _ => missingScale, default, out var missing, out _) && missing is null,
            "A missing required script-script scale retains whole-box fallback.");
        foreach (bool display in new[] { true, false })
        {
            var equation = source with { Display = display,
                Content = new([fraction with { Numerator = new([script]) }]) };
            TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var box, out var reason),
                reason ?? "Literal script arguments compose through the existing MATH boxes.");
            var measured = TestAssert.NotNull(box);
            TestAssert.Equal(1, measured.Rules.Count);
            TestAssert.Equal(4, measured.Glyphs.Count);
            TestAssert.True(measured.Glyphs[1].FontSize == measured.Glyphs[2].FontSize &&
                measured.Glyphs[1].FontSize < measured.Glyphs[0].FontSize &&
                measured.Glyphs[1].BaselineY < measured.Glyphs[2].BaselineY,
                "Authored nominal size is uniform while semantic child styles own their emitted sizes and baselines.");
            using var canceled = new CancellationTokenSource(); canceled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(equation, _ => resource, canceled.Token, out _, out _));
        }
    }

    public static void MathFontDelimiterFractionsKeepCompositeHeightRulesAndCompleteFallback()
    {
        var font = OpenTypeFont.Load(DelimiterFontBytes(separator: true));
        var mappings = new[] { ((ushort)9, 40), ((ushort)10, 41), ((ushort)93, 124), ((ushort)128, 40), ((ushort)127, 41), ((ushort)126, 124),
            (font.MapCodePoint('B'), (int)'B'), (font.MapCodePoint('C'), (int)'C') };
        var resource = new PdfFontResource("Fractions", PdfEmbeddedFont.CreateForGlyphMappings(font, mappings, CancellationToken.None));
        DocxMathRow Literal(string text) => new([new DocxMathRun(new(text, 12d, "0000FF", false, false, false, null, "TestFont"), "p", null)]);
        foreach (bool display in new[] { false, true })
        foreach (bool stack in new[] { false, true })
        {
            var fraction = new DocxMathFraction(Literal("B"), Literal("C"), stack ? "noBar" : "bar");
            var delimiter = new DocxMathDelimiter([new([fraction]), Literal("B")])
                { GrowValue = false, ControlText = new("", 12d, "008000", false, false, false, null, "TestFont") };
            var equation = new DocxEquation(new([delimiter]), 0, 0, display, null, null) { ParentFontSize = 12d };
            TestAssert.True(DocxMathLayout.TryGetRuns(equation, CancellationToken.None, out var sources) && sources.Count == 3 &&
                sources[0].ScriptLevel == (display ? 0 : 1) && sources[1].ScriptLevel == sources[0].ScriptLevel &&
                sources[2].ScriptLevel == 0 && ReferenceEquals(sources[0].ControlOwner, delimiter),
                "Composite and literal arguments retain separate source levels and one delimiter control owner.");
            TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, CancellationToken.None, out var box, out var reason),
                reason ?? "Expected bounded fixed composite arguments.");
            var measured = TestAssert.NotNull(box);
            TestAssert.Equal("(BC|B)", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
            TestAssert.True(measured.Rules.Count == (stack ? 0 : 1) && measured.Rules.All(r => r.X >= measured.Glyphs[0].Advance && r.Color?.Blue == 255),
                "An inner bar translates with its fraction and retains child paint independently of the delimiter control.");
            TestAssert.True(measured.Glyphs.Where(g => g.SourceCodePoint is '(' or ')' or '|').All(g => g.Color?.Green == 128),
                "Both outer marks and the separator retain their control color.");
            var missing = new PdfFontResource("MissingEnd", PdfEmbeddedFont.CreateForGlyphMappings(font, mappings.Where(m => m.Item1 != 10), CancellationToken.None));
            TestAssert.True(!DocxMathLayout.TryMeasure(equation, _ => missing, CancellationToken.None, out var absent, out _) && absent is null,
                "A missing closing encoding cannot publish a fraction bar or partial argument list.");
            var deeper = equation with { Content = new([delimiter with { Arguments = [new([fraction with { Numerator = new([delimiter]) }])] }]) };
            TestAssert.True(!DocxMathLayout.TryGetRuns(deeper, CancellationToken.None, out _), "Fraction children remain literal and discovery does not expand arbitrary nesting.");
        }
        var growing = new DocxEquation(new([new DocxMathDelimiter([new([new DocxMathFraction(Literal("B"), Literal("C"), "bar")])])]),
            0, 0, true, null, null) { ParentFontSize = 12d };
        TestAssert.True(DocxMathLayout.TryMeasure(growing, _ => resource, CancellationToken.None, out var grown, out var growthReason) &&
            TestAssert.NotNull(grown).Glyphs[0].OriginalGlyph == 128,
            growthReason ?? "A fraction's complete enclosure height must fit its ready-made variant without an extra symmetric-axis expansion.");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(growing, _ => resource, cancelled.Token, out _, out _));
    }

    public static void MathFontMixedDelimiterRowsKeepControlOwnersGrowthAndCompleteFallback()
    {
        var font = OpenTypeFont.Load(DelimiterFontBytes());
        var mappings = new[] { ((ushort)9, 40), ((ushort)10, 41), ((ushort)128, 40), ((ushort)127, 41),
            (font.MapCodePoint('B'), (int)'B'), (font.MapCodePoint('C'), (int)'C'), (font.MapCodePoint('+'), (int)'+'), (font.MapCodePoint('='), (int)'=') };
        var resource = new PdfFontResource("Mixed", PdfEmbeddedFont.CreateForGlyphMappings(font, mappings, CancellationToken.None));
        DocxMathRow Child(string text, double size = 12d) => new([new DocxMathRun(new(text, size, "0000FF", false, false, false, null, "TestFont"), "p", null)]);
        var first = new DocxMathDelimiter([Child("B", 20d)]) { ControlText = new("", 12d, "008000", false, false, false, null, "TestFont") };
        var second = first with { Arguments = [Child("C", 20d)], GrowValue = false };
        var equation = new DocxEquation(new([Child("B+"), first, Child("+"), second, Child("=C")]), 0, 0, true, null, null) { ParentFontSize = 12d };
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, CancellationToken.None, out var sources) && sources.Count == 5 &&
            sources.Count(s => s.ControlOwner is not null) == 2 && sources.Any(s => ReferenceEquals(s.ControlOwner, first)) &&
            sources.Any(s => ReferenceEquals(s.ControlOwner, second)), "Each delimiter retains its own source control inside one bounded row.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, CancellationToken.None, out var box, out var reason), reason ?? "Expected mixed delimiter composition.");
        var measured = TestAssert.NotNull(box);
        TestAssert.Equal("B+(B)+(C)=C", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        var openings = measured.Glyphs.Where(g => g.SourceCodePoint == '(').ToArray();
        TestAssert.True(openings.Length == 2 && openings[0].OriginalGlyph == 128 && openings[1].OriginalGlyph == 9 && openings.All(g => g.Color?.Green == 128),
            "Growing and fixed controls retain distinct selected glyphs and shared control color within a row.");
        TestAssert.True(measured.Glyphs.Count(g => Math.Abs(g.FontSize - 20.04d) < 1e-9) == 2 && measured.ParentMetrics?.Size == 12d,
            "Larger child glyphs keep independent size while controls own the parent line frame.");
        var missing = new PdfFontResource("MissingLater", PdfEmbeddedFont.CreateForGlyphMappings(font,
            mappings.Where(m => m.Item1 != 9), CancellationToken.None));
        TestAssert.True(!DocxMathLayout.TryMeasure(equation, _ => missing, CancellationToken.None, out var absent, out _) && absent is null,
            "A missing later fixed-control CID cannot publish the preceding literal or growing delimiter.");
        foreach (var invalid in new[] { second with { ShapeValue = "match" }, second with { Arguments = [new([first])] } })
            TestAssert.True(!DocxMathLayout.TryGetRuns(equation with { Content = new([Child("B+"), first, Child("+"), invalid]) },
                CancellationToken.None, out _), "Standalone and mixed rows share the same unsupported shape/argument fallback.");
    }

    public static void MathFontDelimiterArgumentsShareHeightAndPreserveSeparatorsSourceOrderAndGrowth()
    {
        var font=OpenTypeFont.Load(DelimiterFontBytes(separator:true));
        var resource=new PdfFontResource("Arguments",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{((ushort)9,40),((ushort)10,41),((ushort)93,124),((ushort)128,40),((ushort)127,41),((ushort)126,124),
                (font.MapCodePoint('B'),(int)'B'),(font.MapCodePoint('C'),(int)'C')},CancellationToken.None));
        DocxMathRow Child(string text,double size,string color)=>new([new DocxMathRun(new(text,size,color,false,false,false,null,"TestFont"),"p",null)]);
        foreach(bool fixedSize in new[]{true,false})
        foreach(bool empty in new[]{true,false})
        {
            var delimiter=new DocxMathDelimiter([Child("B",12d,"FF0000"),Child("C",20d,"0000FF")])
                { GrowValue=!fixedSize,SeparatorCharacterValue=empty?"":"|",ControlText=new("",12d,"008000",false,false,false,null,"TestFont") };
            var equation=new DocxEquation(new([delimiter]),0,0,true,null,null) { ParentFontSize=12d };
            TestAssert.True(DocxMathLayout.TryGetRuns(equation,CancellationToken.None,out var sources) && sources.Count==2 &&
                ReferenceEquals(sources[0].ControlOwner,delimiter) && sources[1].ControlOwner is null,
                "One control owner covers all independently measured literal argument rows.");
            TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),reason??"Expected supported literal argument composition.");
            var measured=TestAssert.NotNull(box);
            TestAssert.Equal(empty?"(BC)":"(B|C)",string.Concat(measured.Glyphs.Select(g=>char.ConvertFromUtf32(g.SourceCodePoint))));
            var first=measured.Glyphs.Single(g=>g.SourceCodePoint=='B');var second=measured.Glyphs.Single(g=>g.SourceCodePoint=='C');
            TestAssert.True(first.FontSize==12d && Math.Abs(second.FontSize-20.04d)<1e-9 && first.Color?.Red==255 && second.Color?.Blue==255,
                "Argument font sizes and colors retain independent ownership.");
            TestAssert.True(measured.Glyphs[0].OriginalGlyph==(fixedSize?9:128) && measured.Glyphs[^1].OriginalGlyph==(fixedSize?10:127),
                "Both outer characters use the common argument height or their authored fixed glyphs.");
            if(empty)TestAssert.True(Math.Abs(second.X-first.X-first.Advance)<1e-9,"An empty separator adds no synthetic glyph or advance.");
            else TestAssert.True(measured.Glyphs.Single(g=>g.SourceCodePoint=='|') is { Color.Green:128 } separator &&
                separator.OriginalGlyph==(fixedSize?93:126),"The separator shares control color, height and growth semantics.");
            var missing=new PdfFontResource("MissingSeparator",PdfEmbeddedFont.CreateForGlyphMappings(font,
                new[]{((ushort)9,40),((ushort)10,41),((ushort)128,40),((ushort)127,41),
                    (font.MapCodePoint('B'),(int)'B'),(font.MapCodePoint('C'),(int)'C')},CancellationToken.None));
            if(!empty)TestAssert.True(!DocxMathLayout.TryMeasure(equation,_=>missing,CancellationToken.None,out var absent,out _) && absent is null,
                "A missing separator CID cannot publish a partial collection of arguments.");
        }
    }

    public static void MathFontMixedGrowthControlsPrepareCanonicalAndVariantGlyphsInEitherOrder()
    {
        XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace m="http://schemas.openxmlformats.org/officeDocument/2006/math";
        foreach(bool fixedFirst in new[]{true,false})
        foreach(bool noVariants in new[]{false,true})
        {
            if(noVariants && !fixedFirst)continue;
            string fixture=Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,"..","..","..","Cases","docx-omml-delimiter-display-parentheses.docx"));
            using ZipArchive archive=ZipFile.OpenRead(fixture);var parts=new Dictionary<string,byte[]>();
            foreach(var entry in archive.Entries){using var input=entry.Open();using var data=new MemoryStream();input.CopyTo(data);parts.Add(entry.FullName,data.ToArray());}
            XElement document=XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
            XElement delimiter=document.Descendants(m+"d").Single();XElement run=delimiter.Element(m+"e")!.Element(m+"r")!;
            run.Element(m+"t")!.Value="B+C";run.Element(m+"rPr")?.Remove();
            run.AddFirst(new XElement(m+"rPr",new XElement(m+"sty",new XAttribute(m+"val","p"))));
            XElement wordProperties=run.Element(w+"rPr")??new XElement(w+"rPr");if(wordProperties.Parent is null)run.AddFirst(wordProperties);
            wordProperties.Element(w+"sz")?.Remove();wordProperties.Add(new XElement(w+"sz",new XAttribute(w+"val","40")));
            XElement paragraph=delimiter.Ancestors(w+"p").First();XElement second=new(paragraph);
            XElement fixedDelimiter=fixedFirst?delimiter:second.Descendants(m+"d").Single();
            fixedDelimiter.AddFirst(new XElement(m+"dPr",new XElement(m+"grow",new XAttribute(m+"val","0"))));
            if(!noVariants)paragraph.AddAfterSelf(second);
            parts["word/document.xml"]=System.Text.Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));
            string path=TestFixtures.WriteTempPackage(".docx",parts);
            try
            {
                var source=DocxTests.ReadDocx(path,OoxPdfDocxMarkupMode.Final);
                var renderer=new DocxRenderer(new RadicalFontResolver(noVariants?TestFontBuilder.CreateMathFont(Constants()):DelimiterFontBytes()),
                    OoxPdfDocxMarkupMode.Final,OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
                string text=string.Concat(renderer.RenderPagesAsync(source,null,CancellationToken.None).ToBlockingEnumerable().Select(DocxPageFootnoteNumberingTests.DecodeText));
                TestAssert.Equal(noVariants?1:2,text.Split("(B+C)",StringSplitOptions.None).Length-1);
            }
            finally{File.Delete(path);}
        }
    }

    public static void MathFontFixedDelimitersKeepCanonicalGlyphsLargeChildInkAndEncodingFallback()
    {
        var font=OpenTypeFont.Load(DelimiterFontBytes());
        var resource=new PdfFontResource("Fixed",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{((ushort)9,40),((ushort)10,41),((ushort)128,40),((ushort)127,41),(font.MapCodePoint('B'),(int)'B')},CancellationToken.None));
        DocxMathDelimiter Delimiter(double size)=>new([new([new DocxMathRun(new("B",size,null,false,false,false,null,"TestFont"),"p",null)])])
            { GrowValue=false,ControlText=new("",12d,null,false,false,false,null,"TestFont") };
        foreach(double size in new[]{20d,100d})
        {
            var delimiter=Delimiter(size);var equation=new DocxEquation(new([delimiter]),0,0,true,null,null) { ParentFontSize=12d };
            TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),
                reason??"A non-growing character does not request an assembly around a larger authored child.");
            var measured=TestAssert.NotNull(box);
            TestAssert.True(measured.Glyphs[0].OriginalGlyph==9 && measured.Glyphs[^1].OriginalGlyph==10 &&
                measured.Glyphs[0].FontSize==12d && Math.Abs(measured.Glyphs[1].FontSize-OfficePdfTextEmissionProfile.FontSize(size))<1e-9,
                "Growth-off keeps canonical delimiter glyphs/control size while preserving the child's independent size.");
            TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint('B'),out var bounds) &&
                measured.AboveBaseline>=bounds.YMax*measured.Glyphs[1].FontSize/font.UnitsPerEm-1e-9,
                "Fixed delimiters cannot shrink the occupied child ink frame.");
            if(size==20d)
            {
                TestAssert.True(DocxMathLayout.TryMeasure(equation with { Content=new([delimiter with { GrowValue=true }]) },_=>resource,
                    CancellationToken.None,out var growing,out _) && TestAssert.NotNull(growing).Glyphs[0].OriginalGlyph==128,
                    "The same content retains the independently qualified growing variant path.");
                var missing=new PdfFontResource("MissingCanonical",PdfEmbeddedFont.CreateForGlyphMappings(font,
                    new[]{((ushort)128,40),((ushort)127,41),(font.MapCodePoint('B'),(int)'B')},CancellationToken.None));
                TestAssert.True(!DocxMathLayout.TryMeasure(equation,_=>missing,CancellationToken.None,out var absent,out _) && absent is null,
                    "An available larger variant cannot substitute for a missing authored canonical CID.");
            }
        }
    }

    public static void MathFontDelimiterParentOwnsBaselineFloorWhileLargerChildrenKeepInk()
    {
        var parent=OpenTypeFont.Load(DelimiterFontBytes());
        var resource=new PdfFontResource("Parent",PdfEmbeddedFont.CreateForGlyphMappings(parent,
            new[]{((ushort)9,40),((ushort)10,41),((ushort)128,40),((ushort)127,41),(parent.MapCodePoint('B'),(int)'B')},CancellationToken.None));
        var child=new DocxMathRow([new DocxMathRun(new("B",20d,null,false,false,false,null,"TestFont"),"p",null)]);
        var delimiter=new DocxMathDelimiter([child]) { ControlText=new("",12d,null,false,false,false,null,"TestFont") };
        var equation=new DocxEquation(new([delimiter]),0,0,true,null,null) { ParentFontSize=12d };
        TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),reason??"Expected a larger independently sized child.");
        var measured=TestAssert.NotNull(box);
        TestAssert.True(DocxMathLayout.TryGetLineMetrics(measured,CancellationToken.None,out double above,out _),"Expected a valid owned line frame.");
        TestAssert.True(Math.Abs(above-measured.AboveBaseline-120d*12d/1000d)<1e-9,
            "The parent baseline floor plus one parent leading term encloses the actual child ink without adding a larger child's typographic line gap.");
        TestAssert.True(parent.TryGetGlyphBounds(parent.MapCodePoint('B'),out var bounds) &&
            Math.Abs(measured.Glyphs[1].FontSize-20.04d)<1e-9 && measured.AboveBaseline>=bounds.YMax*measured.Glyphs[1].FontSize/parent.UnitsPerEm-1e-9,
            "Parent frame ownership must not shrink or discard independently authored large child ink.");
    }

    public static void MathFontDelimiterBoxesKeepPerNodeFontsEmptySidesAndCompleteFallback()
    {
        var font=OpenTypeFont.Load(DelimiterFontBytes());
        var parent=new PdfFontResource("Delimiter",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{((ushort)9,40),((ushort)10,41),((ushort)128,40),((ushort)127,41)},CancellationToken.None));
        var text=new PdfFontResource("Child",PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),"B+C".Select(c=>(int)c),CancellationToken.None));
        var child=new DocxMathRow([new DocxMathRun(new("B+C",12d,"FF0000",false,false,false,null,"TestFont"),null,null) { NormalTextValue=true }]);
        var delimiter=new DocxMathDelimiter([child]) { ControlText=new("",12d,"008000",false,false,false,null,"TestFont") };
        var equation=new DocxEquation(new([delimiter]),0,0,true,null,null) { ParentFontSize=12d };
        TestAssert.True(DocxMathLayout.TryGetRuns(equation,CancellationToken.None,out var runs) && ReferenceEquals(runs[0].ControlOwner,delimiter),
            "The first child discovers its own implicit operator owner without taking over child text fonts.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>text,CancellationToken.None,out var box,out var reason,resolveControlFont:_=>parent),
            reason??"Expected independent delimiter glyph and child text resources.");
        var measured=TestAssert.NotNull(box);
        TestAssert.Equal("(B+C)",string.Concat(measured.Glyphs.Select(g=>char.ConvertFromUtf32(g.SourceCodePoint))));
        TestAssert.True(measured.Glyphs[0].Font==parent && measured.Glyphs[^1].Font==parent &&
            measured.Glyphs.Skip(1).Take(3).All(g=>g.Font==text && g.Color?.Red==255),"Child faces and colors remain independently owned.");
        TestAssert.True(measured.Glyphs[0].Color?.Green==128 && measured.Rules.Count==0,"Delimiter control color does not add a root/fraction rule.");
        var oneSided=delimiter with { EndCharacterValue="" };
        TestAssert.True(DocxMathLayout.TryMeasure(equation with { Content=new([oneSided]) },_=>text,CancellationToken.None,out var one,out _,
            resolveControlFont:_=>parent) && TestAssert.NotNull(one).Glyphs.Count==4,"An explicitly empty side emits no placeholder glyph or extra advance.");
        var missing=new PdfFontResource("Missing",PdfEmbeddedFont.CreateForGlyphMappings(font,new[]{((ushort)9,40),((ushort)128,40)},CancellationToken.None));
        TestAssert.True(!DocxMathLayout.TryMeasure(equation,_=>text,CancellationToken.None,out var absent,out _,resolveControlFont:_=>missing) && absent is null,
            "A missing closing CID cannot publish an opening-only box.");
        foreach(var invalid in new[]{delimiter with { HasUnsupportedProperties=true },delimiter with { ShapeValue="match" },
            delimiter with { Arguments=[new([new DocxMathFraction(new([delimiter]),child,"bar")])] },delimiter with { Arguments=[new([delimiter])] }})
            TestAssert.True(!DocxMathLayout.TryMeasure(equation with { Content=new([invalid]) },_=>text,CancellationToken.None,out var rejected,out _,
                resolveControlFont:_=>parent) && rejected is null,"Unsupported properties, shapes and deeper argument roles retain complete fallback.");
        var graphics=new PdfGraphicsBuilder();DocxMathBoxPainter.Paint(measured,graphics,20d,50d,CancellationToken.None);
        using var output=new MemoryStream();PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d,150d,graphics.ToString(),[parent,text])]), new OoxConversionLimits(), diagnosticSink: null,CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length>0,"Delimiter resources and encoding remain valid native PDF content.");
    }

    public static void MathFontDelimiterAliasesKeepAuthoredUnicodeInEitherSourceOrder()
    {
        XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace m="http://schemas.openxmlformats.org/officeDocument/2006/math";
        foreach(bool fixedSize in new[]{false,true})
        foreach(bool delimiterFirst in new[]{true,false})
        {
            string fixture=Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,"..","..","..","Cases","docx-omml-delimiter-display-parentheses.docx"));
            using ZipArchive archive=ZipFile.OpenRead(fixture);var parts=new Dictionary<string,byte[]>();
            foreach(var entry in archive.Entries){using var input=entry.Open();using var data=new MemoryStream();input.CopyTo(data);parts.Add(entry.FullName,data.ToArray());}
            XElement document=XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
            XElement delimiter=document.Descendants(m+"d").Single();XElement run=delimiter.Element(m+"e")!.Element(m+"r")!;
            if(fixedSize)delimiter.AddFirst(new XElement(m+"dPr",new XElement(m+"grow",new XAttribute(m+"val","0"))));
            run.Element(m+"t")!.Value="B+C";run.Element(m+"rPr")?.Remove();
            run.AddFirst(new XElement(m+"rPr",new XElement(m+"sty",new XAttribute(m+"val","p"))));
            XElement wordProperties=run.Element(w+"rPr")??new XElement(w+"rPr");if(wordProperties.Parent is null)run.AddFirst(wordProperties);
            wordProperties.Element(w+"sz")?.Remove();wordProperties.Add(new XElement(w+"sz",new XAttribute(w+"val","40")));
            XElement paragraph=delimiter.Ancestors(w+"p").First();
            XElement alias=new(w+"p",new XElement(m+"oMathPara",new XElement(m+"oMath",new XElement(m+"r",
                new XElement(m+"rPr",new XElement(m+"sty",new XAttribute(m+"val","p"))),new XElement(m+"t","\u009F")))));
            if(delimiterFirst)paragraph.AddAfterSelf(alias);else paragraph.AddBeforeSelf(alias);
            parts["word/document.xml"]=System.Text.Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));
            string path=TestFixtures.WriteTempPackage(".docx",parts);
            try
            {
                var source=DocxTests.ReadDocx(path,OoxPdfDocxMarkupMode.Final);
                var renderer=new DocxRenderer(new RadicalFontResolver(DelimiterFontBytes()),OoxPdfDocxMarkupMode.Final,OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
                string text=string.Concat(renderer.RenderPagesAsync(source,null,CancellationToken.None).ToBlockingEnumerable().Select(DocxPageFootnoteNumberingTests.DecodeText));
                TestAssert.True(text.Contains('\u009F'),"Deferred publication preserves authored Unicode in either source order.");
                TestAssert.True(fixedSize?text.Contains("(B+C)",StringComparison.Ordinal):!text.Contains('('),
                    "A fixed delimiter uses its canonical glyph; only the growing control needs fallback for an authored variant alias.");
            }
            finally{File.Delete(path);}
        }
    }

    private static byte[] DelimiterFontBytes(bool separator = false)
    {
        if (separator)
        {
            byte[] combined=Constants();Array.Resize(ref combined,286);
            void Put(int at,ushort value)=>BinaryPrimitives.WriteUInt16BigEndian(combined.AsSpan(at),value);
            Put(8,224);Put(226,16);Put(230,3);Put(234,26);Put(236,38);Put(238,50);
            Put(240,1);Put(242,3);Put(244,9);Put(246,10);Put(248,93);
            for(int i=0;i<3;i++)
            {
                int at=250+i*12;Put(at+2,2);Put(at+4,(ushort)(i==0?9:i==1?10:93));Put(at+6,1000);
                Put(at+8,(ushort)(128-i));Put(at+10,2000);
            }
            return TestFontBuilder.CreateMathFont(combined);
        }
        byte[] math=Constants();Array.Resize(ref math,268);
        void Set(int at,ushort value)=>BinaryPrimitives.WriteUInt16BigEndian(math.AsSpan(at),value);
        Set(8,224);Set(226,14);Set(230,2);Set(234,22);Set(236,34);
        Set(238,1);Set(240,2);Set(242,9);Set(244,10);
        Set(248,2);Set(250,9);Set(252,1000);Set(254,128);Set(256,2000);
        Set(258,0);Set(260,2);Set(262,10);Set(264,1000);Set(266,127);
        Array.Resize(ref math,270);Set(268,2000);
        return TestFontBuilder.CreateMathFont(math);
    }

    public static void MathFontRadicalScriptArgumentsReuseCrampedBoxesAndSeparateEnclosureDescent()
    {
        byte[] bytes=RadicalFontBytes();var range=TestFontBuilder.GetTableRange(bytes,"MATH");
        byte[] math=bytes.AsSpan(range.Offset,range.Length).ToArray();
        void Set(OpenTypeMathConstant field,short value)=>BinaryPrimitives.WriteInt16BigEndian(math.AsSpan(18+(int)field*4),value);
        Set(OpenTypeMathConstant.SuperscriptShiftUp,700);Set(OpenTypeMathConstant.SuperscriptShiftUpCramped,400);
        Set(OpenTypeMathConstant.SubscriptShiftDown,300);Set(OpenTypeMathConstant.SubscriptTopMax,400);
        bytes=TestFontBuilder.ReplaceTable(bytes,"MATH",math);var font=OpenTypeFont.Load(bytes);
        var resource=new PdfFontResource("ScriptRoot",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{(font.MapCodePoint('B'),(int)'B'),(font.MapCodePoint('+'),(int)'+'),(font.MapCodePoint('C'),(int)'C'),((ushort)130,0x221A),((ushort)128,0x221A)},CancellationToken.None));
        foreach(bool sub in new[]{true,false})
        {
            var scripts=new DocxMathScripts(Row("B"),sub?Row("C"):null,sub?null:Row("C"));
            var child=RadicalEquation(12d) with { Content=new([scripts]),Cramped=true };
            TestAssert.True(DocxMathLayout.TryMeasure(child,_=>resource,CancellationToken.None,out var childBox,out _),"Expected a bounded cramped script child.");
            var root=(DocxMathRadical)RadicalEquation(12d).Content.Children[0];
            TestAssert.True(DocxMathLayout.TryMeasure(child with { Cramped=false,Content=new([root with { Radicand=child.Content }]) },
                _=>resource,CancellationToken.None,out var box,out var reason),reason??"The radical must measure its script in cramped context.");
            var measured=TestAssert.NotNull(box);var original=TestAssert.NotNull(childBox);
            for(int i=0;i<original.Glyphs.Count;i++)
                TestAssert.True(measured.Glyphs[i+1].BaselineY==original.Glyphs[i].BaselineY &&
                    measured.Glyphs[i+1].OriginalGlyph==original.Glyphs[i].OriginalGlyph,
                    "Enclosing the script preserves its independently measured cramped glyphs and baselines.");
            if(sub)TestAssert.True(original.EnclosureBelowBaseline>original.BelowBaseline,
                "Nominal script descent survives independently of the non-descending argument's ink frame.");
            else TestAssert.True(original.EnclosureBelowBaseline is null && Math.Abs(original.Glyphs[1].BaselineY-4.8d)<1e-9,
                "A superscript uses the font's cramped shift without inventing a subscript frame.");
            var deeper=scripts with { Base=new([scripts]) };
            TestAssert.True(!DocxMathLayout.TryGetRuns(child with { Content=new([root with { Radicand=new([deeper]) }]) },CancellationToken.None,out _),
                "Shared discovery cannot recursively expand a script within its own base role.");
        }
    }

    public static void MathFontRadicalNormalFractionChildrenKeepIndependentFontAndRuleColors()
    {
        var parent=RadicalResource();
        var text=new PdfFontResource("Text",PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),"B+C".Select(c=>(int)c),CancellationToken.None));
        DocxMathRow Child(string value)=>new([new DocxMathRun(new(value,8d,"FF0000",false,false,false,null,"TestFont"),null,null) { NormalTextValue=true }]);
        var fraction=new DocxMathFraction(Child("B+C"),Child("C"),"bar");
        var root=new DocxMathRadical(new([fraction]),new([]),true) { ControlText=new("",12d,"000000",false,false,false,null,"TestFont") };
        var equation=new DocxEquation(new([root]),0,0,false,null,null) { ParentFontSize=12d };
        TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>text,CancellationToken.None,out var box,out var reason,
            resolveControlFont:_=>parent),reason??"The root supplies existing fraction parent metrics without adopting its child text face.");
        var measured=TestAssert.NotNull(box);
        TestAssert.True(measured.Glyphs[0].Font==parent && measured.Glyphs.Skip(1).All(g=>g.Font==text),
            "Normal fraction children retain their independently encoded physical face.");
        TestAssert.True(measured.Rules.Count==2 && measured.Rules[0].Color==default(Lokad.OoxPdf.Pptx.RgbColor) && measured.Rules[1].Color?.Red==255,
            "The root overbar and child fraction rule retain their independently authored color owners.");
        var graphics=new PdfGraphicsBuilder();DocxMathBoxPainter.Paint(measured,graphics,20d,50d,CancellationToken.None);
        using var output=new MemoryStream();PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d,150d,graphics.ToString(),[parent,text])]), new OoxConversionLimits(), diagnosticSink: null,CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length>0,"The composed resources and nested rules remain valid PDF content.");
    }

    public static void MathFontRadicalFractionArgumentsRetainChildBoxesRulesAndBoundedDiscovery()
    {
        var resource=RadicalResource();
        DocxMathRow Child(string value)=>new([new DocxMathRun(new(value,8d,null,false,false,false,null,"TestFont"),"p",null)]);
        foreach(bool display in new[]{true,false})
        foreach(string kind in new[]{"bar","noBar"})
        {
            var fraction=new DocxMathFraction(Child("B+C"),Child("C"),kind);
            DocxEquation child=RadicalEquation(8d) with { Display=display,Content=new([fraction]) };
            var root=(DocxMathRadical)RadicalEquation(8d).Content.Children[0];
            var equation=child with { Content=new([root with { Radicand=child.Content }]) };
            TestAssert.True(DocxMathLayout.TryGetRuns(equation,CancellationToken.None,out var runs) && runs.Count==2 &&
                runs.All(r=>r.ScriptLevel==(display?0:1)),"Root fraction children share the existing argument-role discovery.");
            TestAssert.True(DocxMathLayout.TryMeasure(child,_=>resource,CancellationToken.None,out var childBox,out _),"Expected existing fraction/stack child.");
            TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),reason??"Expected a ready-made root enclosing the child box.");
            var measured=TestAssert.NotNull(box);var original=TestAssert.NotNull(childBox);
            TestAssert.Equal(original.Rules.Count+1,measured.Rules.Count);
            for(int i=0;i<original.Glyphs.Count;i++)
            {
                var expected=original.Glyphs[i];var actual=measured.Glyphs[i+1];
                TestAssert.True(actual.OriginalGlyph==expected.OriginalGlyph && actual.FontSize==expected.FontSize &&
                    actual.BaselineY==expected.BaselineY && Math.Abs(actual.X-expected.X-measured.Rules[0].X)<1e-9,
                    "Enclosing a box cannot recompute its glyphs, script style or baseline offsets.");
            }
            if(kind=="bar")TestAssert.True(measured.Rules[1].Y==original.Rules[0].Y &&
                measured.Rules[1].Width==original.Rules[0].Width && measured.Rules[1].X==original.Rules[0].X+measured.Rules[0].X,
                "The child's fraction rule moves with its box and keeps its own geometry.");
            var deeper=fraction with { Numerator=new([fraction]) };
            TestAssert.True(!DocxMathLayout.TryGetRuns(equation with { Content=new([root with { Radicand=new([deeper]) }]) },
                CancellationToken.None,out _),"This bounded child role cannot recurse into arbitrary nested fractions.");
        }
    }

    public static void MathFontRadicalMatrixArgumentsKeepOrderedOwnersBoxesAndBoundedFallbacks()
    {
        var resource = RadicalResource();
        var font = resource.Font.Font;
        foreach (bool indexed in new[] { false, true })
        foreach (double controlSize in new[] { 12d, 20d })
        {
            var matrix = new DocxMathMatrix([new([Row("B"), Row("C")])])
            { ControlText = new("", controlSize, null, false, false, false, null, "TestFont") };
            var source = RadicalEquation(12d);
            var radical = (DocxMathRadical)source.Content.Children[0];
            radical = radical with { Radicand = new([matrix]), DegreeHidden = !indexed, Degree = indexed ? Row("B") : new([]) };
            var equation = source with { Content = new([radical]) };
            TestAssert.True(DocxMathLayout.TryGetRuns(equation, default, out var runs) && runs.Count == (indexed ? 3 : 2) &&
                runs[0].ControlOwners.Count == 2 && ReferenceEquals(runs[0].ControlOwners[0], radical) &&
                ReferenceEquals(runs[0].ControlOwners[1], matrix) && runs[1].ControlOwners.Count == 0 &&
                (!indexed || runs[2].ScriptLevel == 2 && runs[2].ControlOwners.Count == 0),
                "A bounded matrix keeps both ordered control owners and the degree's separate script-script role.");
            TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, default, out var measured, out var reason,
                resolveControlMetrics: _ => font), reason ?? "Expected a bounded radical/matrix box.");
            TestAssert.True(DocxMathLayout.TryMeasure(source with { Content = new([matrix]), Cramped = true }, _ => resource,
                default, out var inner, out reason, resolveControlMetrics: _ => font, rowControlSize: 12d),
                reason ?? "Expected the existing context-owned matrix frame.");
            var box = TestAssert.NotNull(measured); var child = TestAssert.NotNull(inner);
            TestAssert.Equal(indexed ? 4 : 3, box.Glyphs.Count);
            TestAssert.Equal(1, box.Rules.Count);
            double x = box.Glyphs[1].X - child.Glyphs[0].X;
            TestAssert.True(child.Glyphs.Select((glyph, index) => (glyph, index)).All(item =>
                box.Glyphs[item.index + 1].X == item.glyph.X + x && box.Glyphs[item.index + 1].BaselineY == item.glyph.BaselineY &&
                box.Glyphs[item.index + 1].FontSize == item.glyph.FontSize) &&
                box.Rules[0].X == x && box.Rules[0].Width == child.AdvanceWidth,
                "The shared measured matrix moves as a whole beneath the radical's owned overbar.");
            foreach (DocxMathNode nested in new DocxMathNode[] { matrix, radical })
            {
                var deeper = matrix with { Rows = [new([new([nested]), Row("C")])] };
                var invalid = equation with { Content = new([radical with { Radicand = new([deeper]) }]) };
                TestAssert.True(!DocxMathLayout.TryGetRuns(invalid, default, out _) &&
                    !DocxMathLayout.TryMeasure(invalid, _ => resource, default, out var absent, out _, resolveControlMetrics: _ => font) && absent is null,
                    "Another matrix or radical inside a matrix cell retains complete bounded fallback.");
            }
            TestAssert.True(!DocxMathLayout.TryMeasure(equation, _ => resource, default, out var missing, out _,
                resolveControlMetrics: owner => ReferenceEquals(owner, matrix) ? null : font) && missing is null,
                "A missing inner metric owner cannot publish the radical or a partial matrix.");
            using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryGetRuns(equation, cancelled.Token, out _));
        }
    }

    public static void MathFontRadicalDegreeSignedOverlapKeepsGroupOriginNonnegative()
    {
        byte[] bytes = RadicalFontBytes();
        var range = TestFontBuilder.GetTableRange(bytes, "MATH");
        byte[] math = bytes.AsSpan(range.Offset, range.Length).ToArray();
        BinaryPrimitives.WriteInt16BigEndian(math.AsSpan(18 + (int)OpenTypeMathConstant.RadicalKernBeforeDegree * 4), 100);
        BinaryPrimitives.WriteInt16BigEndian(math.AsSpan(18 + (int)OpenTypeMathConstant.RadicalKernAfterDegree * 4), -500);
        var font = OpenTypeFont.Load(TestFontBuilder.ReplaceTable(bytes, "MATH", math));
        var resource = new PdfFontResource("DegreeOverlap", PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[] { (font.MapCodePoint('B'), (int)'B'), (font.MapCodePoint('+'), (int)'+'),
                (font.MapCodePoint('C'), (int)'C'), ((ushort)130, 0x221A), ((ushort)128, 0x221A) }, default));
        var source = RadicalEquation(12d);
        var root = (DocxMathRadical)source.Content.Children[0];
        foreach (string text in new[] { "B", "B+C" })
        {
            TestAssert.True(DocxMathLayout.TryMeasure(source with { Content = new([root with { DegreeHidden = false, Degree = Row(text) }]) },
                _ => resource, default, out var box, out var fallback), fallback ?? "Signed degree overlap retains a measured box.");
            var measured = TestAssert.NotNull(box);
            var degree = measured.Glyphs.Skip(4).ToArray();
            TestAssert.True(measured.Glyphs.All(glyph => glyph.X >= 0d) && measured.AdvanceWidth > 0d,
                "The complete group retains nonnegative origins and positive advance.");
            TestAssert.True(text.Length == 1 ? degree[0].X - measured.Glyphs[0].X > 1e-6d : measured.Glyphs[0].X - degree[0].X > 1e-6d,
                "A narrow degree can overlap past the root origin; a wider degree retains its leading space.");
            TestAssert.True(measured.Rules[0].X == measured.Glyphs[1].X,
                "The root, radicand and overbar retain shared translation.");
        }
    }

    public static void MathFontRadicalDegreesUseRoleSizingKernsAndInkExtents()
    {
        byte[] bytes=RadicalFontBytes();
        var range=TestFontBuilder.GetTableRange(bytes,"MATH");
        byte[] math=bytes.AsSpan(range.Offset,range.Length).ToArray();
        BinaryPrimitives.WriteInt16BigEndian(math.AsSpan(18+(int)OpenTypeMathConstant.RadicalKernBeforeDegree*4),100);
        BinaryPrimitives.WriteInt16BigEndian(math.AsSpan(18+(int)OpenTypeMathConstant.RadicalKernAfterDegree*4),-250);
        bytes=TestFontBuilder.ReplaceTable(bytes,"MATH",math);
        OpenTypeFont font=OpenTypeFont.Load(bytes);
        var resource=new PdfFontResource("Degree",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{(font.MapCodePoint('B'),(int)'B'),(font.MapCodePoint('+'),(int)'+'),(font.MapCodePoint('C'),(int)'C'),((ushort)130,0x221A),((ushort)128,0x221A)},CancellationToken.None));
        DocxEquation source=RadicalEquation(12d);
        var root=(DocxMathRadical)source.Content.Children[0];
        foreach(bool? visible in new bool?[]{false,null})
        {
            var radical=root with { DegreeHidden=visible,Degree=Row("B+C") };
            var equation=source with { Content=new([radical]) };
            TestAssert.True(DocxMathLayout.TryGetRuns(equation,CancellationToken.None,out var runs) &&
                runs.Count==2 && runs[0].ScriptLevel==0 && ReferenceEquals(runs[0].ControlOwner,radical) && runs[1].ScriptLevel==2,
                "The degree has script-script role sizing while the radicand retains the implicit root owner.");
            TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),
                reason??"A literal visible degree must compose with the owned root.");
            DocxMathBox measured=TestAssert.NotNull(box);
            var degree=measured.Glyphs.Skip(4).ToArray();
            TestAssert.True(degree.Length==3 && degree.All(g=>g.FontSize==6d),
                "The synthetic font's50% script-script constant owns degree size independently of its73% script scale.");
            TestAssert.True(degree.All(g=>g.BaselineY>measured.Glyphs[0].BaselineY) &&
                measured.AboveBaseline>=degree.Max(g=>g.BaselineY+700d*g.FontSize/1000d),
                "Raised degree ink is included in the composed extent.");
            TestAssert.True(measured.Glyphs[0].X>=degree[0].X && measured.Rules[0].X==measured.Glyphs[1].X,
                "Degree kerns shift root, radicand and overbar together.");
            TestAssert.True(Math.Abs(degree[0].X-1.2d)<1e-9 &&
                Math.Abs(measured.Glyphs[0].X-(degree[0].X+degree.Sum(g=>g.Advance)-3d))<1e-9,
                "Signed kerns use parent design units, retaining their overlap rather than child-size scaling.");
            var larger=radical with { Degree=radical.Degree with { ArgumentProperties=new(1,false) } };
            TestAssert.True(DocxMathLayout.TryGetRuns(source with { Content=new([larger]) },CancellationToken.None,out var adjusted) &&
                adjusted[1].ScriptLevel==1,"Signed argument sizing adjusts the role's starting level through the shared rule.");
        }
    }

    public static void MathFontRadicalAuthoredControlsKeepPerNodeFontsSizesAndChildMetrics()
    {
        var small=RadicalResource();var large=RadicalResource();
        var original=(DocxMathRadical)RadicalEquation(12d).Content.Children[0];
        var a=original with { ControlText=new("",8d,"008000",false,false,false,null,"TestFont") { Italic=true },ControlFontFamily="Small" };
        var b=original with { ControlText=new("",20d,"000000",false,false,false,null,"TestFont"),ControlFontFamily="Large" };
        var source=RadicalEquation(12d) with { Content=new([a,Row("+"),b]) };
        TestAssert.True(DocxMathLayout.TryMeasure(source,_=>small,CancellationToken.None,out var box,out var reason,
            resolveControlFont:root=>ReferenceEquals(root,a)?small:large),reason??"Independent control nodes own their own implicit font resources.");
        DocxMathBox measured=TestAssert.NotNull(box);var roots=measured.Glyphs.Where(g=>g.SourceCodePoint==0x221A).ToArray();
        TestAssert.True(roots.Length==2 && roots[0].Font==small && roots[1].Font==large &&
            Math.Abs(roots[0].FontSize-8.04d)<1e-9 && Math.Abs(roots[1].FontSize-20.04d)<1e-9,
            "Each authored control keeps its glyph resource and export size; no first-root ownership leaks to siblings.");
        TestAssert.True(roots.All(g=>g.TextShear==0d) && measured.Glyphs.Where(g=>g.SourceCodePoint!=0x221A).All(g=>g.FontSize==12d),
            "Italic control flags do not shear mathematical root symbols or rescale authored children.");
        TestAssert.True(!DocxMathLayout.TryMeasure(source,_=>small,CancellationToken.None,out var missing,out _,
            resolveControlFont:root=>ReferenceEquals(root,a)?small:null) && missing is null,
            "A missing explicit glyph owner cannot silently adopt a sibling or first child resource.");
        foreach(var control in new[]{a.ControlText! with { Underline=true },a.ControlText! with { Hidden=true },a.ControlText! with { Bold=true }})
            TestAssert.True(!DocxMathLayout.TryMeasure(source with { Content=new([a with { ControlText=control }]) },_=>small,
                CancellationToken.None,out _,out _),"Unqualified decorative/hidden/bold controls retain the shared formatting fallback.");
    }

    public static void MathFontRadicalNormalChildrenKeepIndependentParentGlyphsAndControlColor()
    {
        var parent=RadicalResource();
        var text=new PdfFontResource("Text",PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),"B+C".Select(c=>(int)c),CancellationToken.None));
        var child=new DocxMathRun(new("B+C",20d,"FF0000",false,false,false,null,"TestFont"),null,null) { NormalTextValue=true };
        var radical=new DocxMathRadical(new([child]),new([]),true)
            { ControlText=new("",12d,"000000",false,false,false,null,"TestFont") };
        var source=new DocxEquation(new([radical]),0,0,true,null,null) { ParentFontSize=12d };
        TestAssert.True(!DocxMathLayout.TryMeasure(source,_=>text,CancellationToken.None,out _,out _,parent.Font.Font),
            "Metrics alone cannot encode a parent root glyph in a child text-face resource.");
        TestAssert.True(DocxMathLayout.TryMeasure(source,_=>text,CancellationToken.None,out var box,out var reason,parent.Font.Font,_=>parent),
            reason??"A glyph-bearing parent owns the root independently of the normal-text face.");
        DocxMathBox measured=TestAssert.NotNull(box);
        TestAssert.True(measured.Glyphs[0].Font==parent && measured.Glyphs.Skip(1).All(g=>g.Font==text),
            "Root and radicand retain their independently prepared physical font resources.");
        TestAssert.True(measured.Glyphs[0].Color==default(Lokad.OoxPdf.Pptx.RgbColor) && measured.Rules[0].Color==default(Lokad.OoxPdf.Pptx.RgbColor) &&
            measured.Glyphs.Skip(1).All(g=>g.Color?.Red==255 && g.Color?.Green==0 && g.Color?.Blue==0),
            "Inherited black control color cannot adopt the child's authored red text.");
        var graphics=new PdfGraphicsBuilder();DocxMathBoxPainter.Paint(measured,graphics,20d,50d,CancellationToken.None);
        using var output=new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d,150d,graphics.ToString(),[parent,text])]), new OoxConversionLimits(), diagnosticSink: null,CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length>0,"Both ownership lanes retain valid glyph encodings and resources.");
    }

    public static void MathFontRadicalBoxesKeepParentMetricsSelectedGlyphsAndOwnedRules()
    {
        var resource=RadicalResource();
        foreach(double childSize in new[]{8d,20d})
        {
            DocxEquation equation=RadicalEquation(childSize);
            TestAssert.True(DocxMathLayout.TryMeasure(equation,_=>resource,CancellationToken.None,out var box,out var reason),
                reason??"Expected a ready-made owned radical box.");
            DocxMathBox measured=TestAssert.NotNull(box);
            TestAssert.Equal(4,measured.Glyphs.Count);TestAssert.Equal(1,measured.Rules.Count);
            var root=measured.Glyphs[0];
            TestAssert.True(root.SourceCodePoint==0x221A && root.FontSize==12d && root.OriginalGlyph==(childSize==8d?130:128),
                "Parent metrics retain the12pt implicit root and select a larger owned glyph for taller child ink.");
            TestAssert.True(measured.Glyphs.Skip(1).All(g=>Math.Abs(g.FontSize-OfficePdfTextEmissionProfile.FontSize(childSize))<1e-9),
                "Radicand glyphs retain their independently authored export size.");
            double inkTop=measured.Glyphs.Skip(1).Max(g=>700d*g.FontSize/1000d);
            TestAssert.True(measured.Rules[0].Y-inkTop>=80d*12d/1000d-1e-9,
                "The overbar remains above all child ink by at least the parent's display gap.");
            TestAssert.True(DocxMathLayout.TryGetLineMetrics(measured,CancellationToken.None,out double above,out _) &&
                Math.Abs(above-measured.AboveBaseline-120d*12d/1000d)<1e-9,
                "An explicit parent owns one leading term even when child math glyphs are larger.");
            var graphics=new PdfGraphicsBuilder();DocxMathBoxPainter.Paint(measured,graphics,20d,50d,CancellationToken.None);
            using var output=new MemoryStream();
            PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d,150d,graphics.ToString(),[resource])]), new OoxConversionLimits(), diagnosticSink: null,CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
            TestAssert.True(output.Length>0,"Root variants and the bar retain valid glyph/encoding/resource ownership.");
        }
    }

    public static void MathFontRadicalRendersStoredHiddenDegreeWithTheRadicand()
    {
        var resource = RadicalResource();
        var equation = RadicalEquation(12d);
        var root = (DocxMathRadical)equation.Content.Children[0];
        var bookmark = new DocxMathBookmark("1", "StoredDegree");
        var degree = Row("C") with { Bookmarks = [new(bookmark, 0)] };
        var hidden = root with { Degree = degree };
        var stored = equation with { Content = new([hidden]) };
        var projected = equation with { Content = new([root with { Radicand = new([degree, root.Radicand]) }]) };
        TestAssert.True(DocxMathLayout.TryGetRuns(stored, default, out var runs) && runs.Count == 2 &&
            ReferenceEquals(runs[0].Run, degree.Children[0]) && ReferenceEquals(runs[0].ControlOwners.Single(), hidden),
            "Font discovery retains the degree's run and the original radical owner in source order.");
        TestAssert.True(DocxMathLayout.TryMeasure(stored, _ => resource, default, out var actual, out _) && actual is not null,
            "A hidden radical degree with literal content can be measured.");
        TestAssert.True(DocxMathLayout.TryMeasure(projected, _ => resource, default, out var expected, out _) && expected is not null,
            "The explicit radicand provides a same-size control.");
        var glyphs = actual!.Glyphs;
        TestAssert.True(glyphs.Count == 5 && ReferenceEquals(glyphs[0].ControlOwner, hidden) &&
            glyphs.Skip(1).SequenceEqual(expected!.Glyphs.Skip(1)) && actual.Rules.SequenceEqual(expected.Rules) &&
            actual.BookmarkPoints.SequenceEqual(expected.BookmarkPoints) && actual.BookmarkPoints.Count == 1,
            "The radical retains its owner, both operands and the bookmark under the same overbar.");
    }

    public static void MathFontRadicalBoxesKeepDegreeAssemblyEncodingAndCancellationFallbacks()
    {
        var resource=RadicalResource();DocxEquation source=RadicalEquation(12d);
        var radical=(DocxMathRadical)source.Content.Children[0];
        foreach(var invalid in new[]{radical with { DegreeHidden=false },
            radical with { Degree=Row("B") with { ArgumentProperties=new(-1,false) } },
            radical with { Degree=new([radical]) },
            radical with { HasUnsupportedProperties=true },radical with { Radicand=new([source.Content.Children[0]]) }})
            TestAssert.True(!DocxMathLayout.TryMeasure(source with { Content=new([invalid]) },_=>resource,CancellationToken.None,out var box,out _) && box is null,
                "Unsupported degree/properties/deeper structures keep the complete radical fallback.");
        TestAssert.True(!DocxMathLayout.TryMeasure(RadicalEquation(100d),_=>resource,CancellationToken.None,out var large,out _) && large is null,
            "An assembly-only height cannot publish the largest inadequate ready-made glyph.");
        var missing=new PdfFontResource("Missing",PdfEmbeddedFont.Create(resource.Font.Font,"B+C".Select(c=>(int)c),CancellationToken.None));
        TestAssert.True(!DocxMathLayout.TryMeasure(source,_=>missing,CancellationToken.None,out var absent,out _) && absent is null,
            "A selected variant needs its own encoded CID before publishing the box.");
        using var cancelled=new CancellationTokenSource();cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(()=>DocxMathLayout.TryMeasure(source,_=>resource,cancelled.Token,out _,out _));
    }

    public static void MathFontRadicalAliasesKeepAuthoredUnicodeInEitherSourceOrder()
    {
        XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace m="http://schemas.openxmlformats.org/officeDocument/2006/math";
        foreach(bool rootFirst in new[]{true,false})
        {
            string fixture=Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,"..","..","..","Cases","docx-omml-radical-display-large20.docx"));
            using ZipArchive archive=ZipFile.OpenRead(fixture);
            var parts=new Dictionary<string,byte[]>();
            foreach(var entry in archive.Entries){using var input=entry.Open();using var data=new MemoryStream();input.CopyTo(data);parts.Add(entry.FullName,data.ToArray());}
            XElement document=XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
            XElement root=document.Descendants(m+"rad").Single();
            XElement run=root.Element(m+"e")!.Element(m+"r")!;run.Element(m+"t")!.Value="B+C";
            XElement props=run.Element(m+"rPr")??new XElement(m+"rPr");if(props.Parent is null)run.AddFirst(props);
            props.RemoveNodes();props.Add(new XElement(m+"sty",new XAttribute(m+"val","p")));
            XElement rootParagraph=root.Ancestors(w+"p").First();
            XElement alias=new(w+"p",new XElement(m+"oMathPara",new XElement(m+"oMath",new XElement(m+"r",
                new XElement(m+"rPr",new XElement(m+"sty",new XAttribute(m+"val","p"))),new XElement(m+"t","\u009F")))));
            if(rootFirst)rootParagraph.AddAfterSelf(alias);else rootParagraph.AddBeforeSelf(alias);
            parts["word/document.xml"]=System.Text.Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting));
            string path=TestFixtures.WriteTempPackage(".docx",parts);
            try
            {
                DocxDocument source=DocxTests.ReadDocx(path,OoxPdfDocxMarkupMode.Final);
                var renderer=new DocxRenderer(new RadicalFontResolver(RadicalFontBytes()),OoxPdfDocxMarkupMode.Final,OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
                string text=string.Concat(renderer.RenderPagesAsync(source,null,CancellationToken.None).ToBlockingEnumerable().Select(DocxPageFootnoteNumberingTests.DecodeText));
                TestAssert.True(text.Contains('\u009F'),"Authored Unicode must survive an implicit-root variant alias in either source order.");
                TestAssert.True(!text.Contains('\u221A'),"An unresolved glyph/Unicode alias keeps root fallback instead of changing the authored source mapping.");
            }
            finally{File.Delete(path);}
        }
    }

    private sealed class RadicalFontResolver(byte[] bytes):IFontResolver
    {
        public FontFaceResolution Resolve(FontRequest request)=>new(request.FamilyName,"TestFont",new FontStyleKey(HasMathTable:true),
            new MemoryFontProgramSource("test:radical-alias",bytes),false);
    }

    private static DocxEquation RadicalEquation(double size)=>new(new([new DocxMathRadical(
        new([new DocxMathRun(new("B+C",size,null,false,false,false,null,"TestFont"),"p",null)]),new([]),true)]),0,0,true,null,null)
        { ParentFontSize=12d };

    private static PdfFontResource RadicalResource()
    {
        OpenTypeFont font=OpenTypeFont.Load(RadicalFontBytes());
        return new("Root",PdfEmbeddedFont.CreateForGlyphMappings(font,
            new[]{(font.MapCodePoint('B'),(int)'B'),(font.MapCodePoint('+'),(int)'+'),(font.MapCodePoint('C'),(int)'C'),((ushort)130,0x221A),((ushort)128,0x221A)},CancellationToken.None));
    }

    private static byte[] RadicalFontBytes()
    {
        byte[] math=Constants();Array.Resize(ref math,254);
        void Set(int at,ushort value)=>BinaryPrimitives.WriteUInt16BigEndian(math.AsSpan(at),value);
        Set(12,50);Set(222,65);
        Set(8,224);Set(224+2,12);Set(224+6,1);Set(224+10,18);Set(224+12,1);Set(224+14,1);Set(224+16,130);
        Set(224+18+2,2);Set(224+18+4,130);Set(224+18+6,1000);Set(224+18+8,128);Set(224+18+10,2000);
        foreach((OpenTypeMathConstant field,ushort value) in new[]{(OpenTypeMathConstant.RadicalVerticalGap,(ushort)50),
            (OpenTypeMathConstant.RadicalDisplayStyleVerticalGap,(ushort)80),(OpenTypeMathConstant.RadicalRuleThickness,(ushort)40),
            (OpenTypeMathConstant.RadicalExtraAscender,(ushort)40)})Set(18+(int)field*4,value);
        byte[] cmap=new byte[52];
        void U16(int at,ushort value)=>BinaryPrimitives.WriteUInt16BigEndian(cmap.AsSpan(at),value);
        void U32(int at,uint value)=>BinaryPrimitives.WriteUInt32BigEndian(cmap.AsSpan(at),value);
        U16(2,1);U16(4,3);U16(6,10);U32(8,12);U16(12,12);U32(16,40);U32(24,2);
        U32(28,0x20);U32(32,0x9F);U32(36,1);U32(40,0x221A);U32(44,0x221A);U32(48,130);
        return TestFontBuilder.ReplaceTable(TestFontBuilder.CreateMathFont(math),"cmap",cmap);
    }

    public static void MathFontStructuredSequencesRetainIndependentChildrenAndRules()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation child = Fraction();
        var fraction = (DocxMathFraction)child.Content.Children[0];
        var scripts = new DocxMathScripts(Row("B"), null, Row("C"));
        var source = child with { Content = new([Row("A+"), fraction, Row("+"), scripts, Row("+"), fraction, Row("+B")]) };
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, CancellationToken.None, out var box, out var reason),
            reason ?? "A supported sequence must not inherit the former single-structure guard.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.Equal("A+A+BC+BC+A+BC+B", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        TestAssert.Equal(2, measured.Rules.Count);
        TestAssert.True(measured.Rules[0].X + measured.Rules[0].Width < measured.Rules[1].X,
            "Independent child rules retain distinct source positions in the sequence.");
        TestAssert.True(DocxMathLayout.TryMeasure(child with { Content = new([scripts]) }, _ => resource,
            CancellationToken.None, out var scriptBox, out _), "Expected the independently measured script.");
        TestAssert.True(measured.Glyphs.Single(g => g.SourceCodePoint == 'C' && g.FontSize < 12d).BaselineY ==
            TestAssert.NotNull(scriptBox).Glyphs[1].BaselineY,
            "The script role retains its independently measured style/baseline, including zero-shift synthetic metrics.");
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
        using var output = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(300d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length > 0, "All composed glyphs/rules retain valid owned PDF resources.");
    }

    public static void MathFontStructuredSequencesConsumeParentLeadingOnceForNormalChildren()
    {
        OpenTypeFont parent = OpenTypeFont.Load(TestFontBuilder.CreateMathFont(Constants()));
        var text = new PdfFontResource("Text1", PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(),
            "A+BC".Select(c => (int)c), CancellationToken.None));
        DocxMathRow Normal(string value) => new([new DocxMathRun(new(value, 12d, null, false, false, false, null, "TestFont"),
            null, null) { NormalTextValue = true }]);
        var fraction = new DocxMathFraction(Normal("A+B"), Normal("C"), "bar");
        var one = new DocxEquation(new([fraction]), 0, 0, true, null, null) { ParentFontSize = 12d };
        var source = one with { Content = new([fraction, Normal("+"), fraction]) };
        TestAssert.True(DocxMathLayout.TryMeasure(one, _ => text, CancellationToken.None, out var child, out _, parent), "Expected existing normal-child fraction.");
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => text, CancellationToken.None, out var box, out _, parent), "Expected normal-child sequence.");
        TestAssert.True(DocxMathLayout.TryGetLineMetrics(TestAssert.NotNull(child), CancellationToken.None, out double expectedAbove, out double expectedHeight) &&
            DocxMathLayout.TryGetLineMetrics(TestAssert.NotNull(box), CancellationToken.None, out double actualAbove, out double actualHeight) &&
            Math.Abs(actualAbove - expectedAbove) < 1e-9 && Math.Abs(actualHeight - expectedHeight) < 1e-9,
            "Side-by-side boxes consume one parent-leading/occupied line frame, not one term per fraction.");
        TestAssert.True(box!.ParentMetrics is { } owner && ReferenceEquals(owner.Font, parent) && box.Glyphs.All(g => g.Font == text),
            "The hidden parent metric owner survives independently of actual text-face glyph resources.");
    }

    public static void MathFontScriptRowsUseEquationSpacingWithoutChangingChildMetrics()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxMathRow Sized(string text) => new([new DocxMathRun(new(text, 20d, null, false, false, false, null, "TestFont"), "p", null)]);
        var scripts = new DocxMathScripts(Sized("B"), null, Sized("C"));
        DocxEquation child = Fraction() with { Content = new([scripts]), ParentFontSize = 12d };
        DocxMathRow prefix = Row("A+");
        TestAssert.True(DocxMathRowLayout.TryMeasure(prefix, _ => resource, CancellationToken.None, out var first, out _), "Expected literal prefix.");
        TestAssert.True(DocxMathLayout.TryMeasure(child, _ => resource, CancellationToken.None, out var basis, out _), "Expected authored20pt child.");
        TestAssert.True(DocxMathLayout.TryMeasure(child with { Content = new([prefix, scripts]) }, _ => resource,
            CancellationToken.None, out var box, out _), "Expected mixed-size structured row.");
        DocxMathBox measured = TestAssert.NotNull(box), standalone = TestAssert.NotNull(basis);
        TestAssert.True(Math.Abs(measured.Glyphs[2].X - TestAssert.NotNull(first).AdvanceWidth - 8d * 12d / 18d) < 1e-9,
            "Both sides of the binary boundary use the equation's12pt spacing, independently of20pt child glyphs.");
        TestAssert.True(measured.Glyphs[2].FontSize == standalone.Glyphs[0].FontSize &&
            measured.Glyphs[3].FontSize == standalone.Glyphs[1].FontSize &&
            measured.Glyphs[3].BaselineY == standalone.Glyphs[1].BaselineY,
            "Equation glue cannot rescale or reposition the already measured script role internally.");
    }

    public static void MathLiteralOperatorsKeepGlyphsAndUseOrdinarySpacing()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxMathRow Read(string flag, string character = "+") => DocxMathParser.Read(XElement.Parse($"""
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
              <m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>A</m:t></m:r>
              <m:r><m:rPr>{flag}<m:sty m:val="p"/></m:rPr><m:t>{character}</m:t></m:r>
              <m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>B</m:t></m:r>
            </m:oMath>
            """), (_, text) => new DocxTextRun(text, 18d, null, false, false, false, null, "TestFont"), default);
        DocxMathBox Measure(DocxMathRow row)
        {
            TestAssert.True(DocxMathRowLayout.TryMeasure(row, _ => resource, default, out var box, out var reason),
                reason ?? "Expected a renderable math row.");
            return TestAssert.NotNull(box);
        }

        var ordinary = Measure(Read(""));
        TestAssert.True(ordinary.Glyphs[1].X > ordinary.Glyphs[0].Advance &&
            ordinary.Glyphs[2].X > ordinary.Glyphs[1].X + ordinary.Glyphs[1].Advance,
            "The ordinary binary operator adds space on both sides.");
        foreach (string flag in new[] { """<m:lit m:val="0"/>""", """<m:lit m:val="false"/>""" })
        {
            var disabled = Measure(Read(flag));
            TestAssert.True(disabled.Glyphs.SequenceEqual(ordinary.Glyphs), "An explicit off flag preserves the operator.");
        }
        foreach (string flag in new[] { "<m:lit/>", """<m:lit m:val="1"/>""" })
        {
            var literal = Measure(Read(flag));
            TestAssert.Equal("A+B", string.Concat(literal.Glyphs.Select(glyph => char.ConvertFromUtf32(glyph.SourceCodePoint))));
            TestAssert.Equal(ordinary.Glyphs[1].OriginalGlyph, literal.Glyphs[1].OriginalGlyph);
            TestAssert.Equal(literal.Glyphs[0].Advance, literal.Glyphs[1].X);
            TestAssert.Equal(literal.Glyphs[1].X + literal.Glyphs[1].Advance, literal.Glyphs[2].X);
            TestAssert.Equal(0, literal.InlineBreakAfterGlyphs.Count);
        }
        TestAssert.True(DocxMathRowLayout.TryGetRenderCodePoints(Read("<m:lit/>", "-"), default, out var points, out _) &&
            points.Contains('-') && !points.Contains(0x2212), "A literal hyphen keeps its authored glyph identity.");
        foreach (string flag in new[] { """<m:lit m:val="unknown"/>""", "<m:lit/><m:lit/>" })
        {
            TestAssert.True(!DocxMathRowLayout.TryGetRenderCodePoints(Read(flag), default, out _, out _),
                "Malformed literal declarations retain the diagnosed fallback.");
        }
    }

    public static void MathFontScriptRowsRetainChildStylesBaselinesAndSourceOwners()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        foreach (bool superscript in new[] { true, false })
        {
            var scripts = new DocxMathScripts(Row("B"), superscript ? null : Row("C"), superscript ? Row("C") : null);
            DocxEquation child = Fraction() with { Content = new([scripts]) };
            DocxEquation source = child with { Content = new([Row("A+"), scripts, Row("+B")]) };
            TestAssert.True(DocxMathLayout.TryGetRuns(source, CancellationToken.None, out var runs) &&
                runs.Count == 4 && runs[0].ScriptLevel == 0 && runs[1].ScriptLevel == 0 &&
                runs[2].ScriptLevel == 1 && runs[3].ScriptLevel == 0,
                "Literal siblings and base retain text style while the script role retains script style.");
            TestAssert.True(DocxMathLayout.TryMeasure(child, _ => resource, CancellationToken.None, out var basis, out _), "Expected existing script box.");
            TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, CancellationToken.None, out var box, out var reason),
                reason ?? "One supported script must compose alongside literal atoms.");
            DocxMathBox measured = TestAssert.NotNull(box), scriptBox = TestAssert.NotNull(basis);
            TestAssert.Equal("A+BC+B", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
            for (int i = 0; i < scriptBox.Glyphs.Count; i++)
            {
                var expected = scriptBox.Glyphs[i]; var actual = measured.Glyphs[i + 2];
                TestAssert.True(actual.Font == expected.Font && actual.FontSize == expected.FontSize &&
                    actual.OriginalGlyph == expected.OriginalGlyph && actual.BaselineY == expected.BaselineY,
                    "Composition cannot change the already qualified child's glyph/style/baseline ownership.");
            }
            TestAssert.True(measured.AdvanceWidth > scriptBox.AdvanceWidth && measured.Width >= measured.AdvanceWidth,
                "Literal siblings extend logical advance while occupied ink remains bounded by the stored frame.");
            var graphics = new PdfGraphicsBuilder();
            DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
            using var output = new MemoryStream();
            PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
            TestAssert.True(output.Length > 0, "The composed row retains valid source encodings/resources.");
        }
    }

    public static void MathFontScriptRowsKeepUnknownDeeperFallbackAndCancellation()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        var scripts = new DocxMathScripts(Row("B"), null, Row("C"));
        DocxEquation source = Fraction() with { Content = new([Row("A+"), scripts]) };
        foreach (var content in new[] { new DocxMathRow([Row("A+"), scripts with { HasUnsupportedProperties = true }]),
            new DocxMathRow([Row("A+"), scripts with { Base = new([scripts]) }]) })
            TestAssert.True(!DocxMathLayout.TryGetRuns(source with { Content = content }, CancellationToken.None, out _) &&
                !DocxMathLayout.TryMeasure(source with { Content = content }, _ => resource, CancellationToken.None, out var box, out _) && box is null,
                "Unknown/deeper structures retain the complete source fallback.");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(source, _ => resource, cancelled.Token, out _, out _));
    }

    public static void MathFontFractionRowsShareBinaryBoundarySpacingAndRetainSourceOrder()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation child = Fraction();
        var fraction = (DocxMathFraction)child.Content.Children[0];
        DocxMathRow before = Row("A+"), after = Row("+B");
        var source = child with { Content = new([before, fraction, after]), ParentFontSize = 12d };
        TestAssert.True(DocxMathLayout.TryMeasure(child, _ => resource, CancellationToken.None, out var basis, out _), "Expected existing fraction.");
        TestAssert.True(DocxMathRowLayout.TryMeasure(before, _ => resource, CancellationToken.None, out var first, out _), "Expected standalone prefix.");
        TestAssert.True(DocxMathRowLayout.TryMeasure(after, _ => resource, CancellationToken.None, out var last, out _), "Expected standalone suffix.");
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, CancellationToken.None, out var box, out var reason),
            reason ?? "Existing source atoms and one fraction must form a shared row.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.Equal("A+A+BC+B", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        DocxMathBox firstBox = TestAssert.NotNull(first), fractionBox = TestAssert.NotNull(basis), lastBox = TestAssert.NotNull(last);
        double standalone = firstBox.AdvanceWidth + fractionBox.AdvanceWidth + lastBox.AdvanceWidth;
        TestAssert.True(Math.Abs(measured.AdvanceWidth - standalone - 16d * 12d / 18d) < 1e-9,
            "A binary operator around an ordinary fraction receives the shared four-unit glue on both sides, without unary boundary reclassification.");
        TestAssert.Equal(1, measured.Rules.Count);
        TestAssert.True(measured.Rules[0].X > firstBox.AdvanceWidth && measured.Rules[0].Width == fractionBox.Rules[0].Width,
            "The child rule keeps its width while moving with its source-owned row position.");
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
        using var output = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length > 0, "Shared row encodings/resources must remain valid.");
    }

    public static void MathFontFractionRowsKeepDeeperStructureFallbackCancellationAndWorkBounds()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children[0];
        source = source with { Content = new([Row("A+"), fraction]) };
        var deeper = source with { Content = new([Row("A+"), fraction with { Numerator = new([fraction]) }]) };
        TestAssert.True(!DocxMathLayout.TryGetRuns(deeper, CancellationToken.None, out _) &&
            !DocxMathLayout.TryMeasure(deeper, _ => resource, CancellationToken.None, out var box, out _) && box is null,
            "Unsupported deeper structures cannot publish partial formula text.");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(source, _ => resource, cancelled.Token, out _, out _));
    }

    public static void MathFontFractionScriptBasesRetainChildRulesRolesAndSelectedStyles()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children[0];
        foreach (bool display in new[] { true, false })
        foreach (string type in new[] { "bar", "noBar" })
        {
            var scripts = new DocxMathScripts(new([fraction with { TypeValue = type }]), Row("B"), Row("B"));
            source = source with { Display = display, Content = new([scripts]) };
            TestAssert.True(DocxMathLayout.TryGetRuns(source, CancellationToken.None, out var runs), "Expected typed nested-base discovery.");
            TestAssert.True(runs.Count == 4 && runs[0].ScriptLevel == (display ? 0 : 1) && runs[2].ScriptLevel == 1,
                "Base fraction arguments inherit the equation style while script arguments own script style.");
            TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, CancellationToken.None, out var box, out var reason),
                reason ?? "The existing boxes must compose without dropping the base.");
            DocxMathBox measured = TestAssert.NotNull(box);
            TestAssert.Equal("A+BCBB", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
            TestAssert.Equal(type == "bar" ? 1 : 0, measured.Rules.Count);
            TestAssert.True(measured.Glyphs[^2].BaselineY <= measured.Glyphs[3].BaselineY &&
                measured.Glyphs[^1].BaselineY >= measured.Glyphs[0].BaselineY &&
                measured.Glyphs[^2].BaselineY < measured.Glyphs[^1].BaselineY,
                "Nested-base scripts retain their lower/upper roles; zero minimum-drop constants permit equal child baselines.");
            var graphics = new PdfGraphicsBuilder();
            DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
            using var output = new MemoryStream();
            PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
            TestAssert.True(output.Length > 0, "Nested glyphs and rules must retain valid owned resources/encodings.");
        }
    }

    public static void MathFontFractionScriptBasesRetainDeeperFallbackCancellationAndWorkBounds()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children[0];
        var scripts = new DocxMathScripts(new([fraction]), null, Row("B"));
        source = source with { Content = new([scripts]) };
        var deeper = source with { Content = new([scripts with
            { Base = new([fraction with { Numerator = new([fraction]) }]) }]) };
        TestAssert.True(!DocxMathLayout.TryGetRuns(deeper, CancellationToken.None, out _) &&
            !DocxMathLayout.TryMeasure(deeper, _ => resource, CancellationToken.None, out var box, out _) && box is null,
            "The bounded first nesting grammar cannot admit deeper structures through recursive composition.");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(source, _ => resource, cancelled.Token, out _, out _));
    }

    public static void MathFontNoBarStacksKeepSeparatedSourceRolesWithoutPaintingARule()
    {
        byte[] constants = Constants(thickness: -1);
        Set(OpenTypeMathConstant.StackTopDisplayStyleShiftUp, 600);
        Set(OpenTypeMathConstant.StackBottomDisplayStyleShiftDown, 400);
        Set(OpenTypeMathConstant.StackDisplayStyleGapMin, 1800);
        var resource = Resource(TestFontBuilder.CreateMathFont(constants));
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children[0];
        source = source with { Content = new([fraction with { TypeValue = "noBar" }]) };
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => resource, CancellationToken.None, out var box, out var reason),
            reason ?? "Stack metrics do not depend on an unused fraction-rule thickness.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.Equal(0, measured.Rules.Count);
        TestAssert.Equal("A+BC", string.Concat(measured.Glyphs.Select(g => char.ConvertFromUtf32(g.SourceCodePoint))));
        double bottomOfTop = double.PositiveInfinity, topOfBottom = double.NegativeInfinity;
        foreach (DocxMathGlyphPlacement glyph in measured.Glyphs)
        {
            TestAssert.True(resource.Font.Font.TryGetGlyphBounds(glyph.OriginalGlyph, out var bounds), "Expected source ink.");
            double scale = glyph.FontSize / resource.Font.Font.UnitsPerEm;
            if (glyph.SourceCodePoint == 'C') topOfBottom = glyph.BaselineY + bounds.YMax * scale;
            else bottomOfTop = Math.Min(bottomOfTop, glyph.BaselineY + bounds.YMin * scale);
        }
        TestAssert.True(bottomOfTop - topOfBottom >= 1800d * 12d / resource.Font.Font.UnitsPerEm - 1e-9,
            "The independently stored ink bounds must respect the font's minimum stack gap.");
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
        TestAssert.True(!graphics.ToString().Contains(" re f", StringComparison.Ordinal), "A stack must not acquire a visible fraction bar.");
        using var output = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length > 0, "Owned source encodings/resources must form a valid PDF.");
        void Set(OpenTypeMathConstant field, short value) => BinaryPrimitives.WriteInt16BigEndian(constants.AsSpan(18 + (int)field * 4), value);
    }

    public static void MathFontNoBarStacksRejectInvalidMetricsAndRetainInlineScriptOwnership()
    {
        DocxEquation source = Fraction();
        var fraction = (DocxMathFraction)source.Content.Children[0];
        source = source with { Display = false, Content = new([fraction with { TypeValue = "noBar" }]) };
        var valid = Resource(TestFontBuilder.CreateMathFont(Constants()));
        TestAssert.True(DocxMathLayout.TryMeasure(source, _ => valid, CancellationToken.None, out var box, out _), "Expected inline stack.");
        TestAssert.True(TestAssert.NotNull(box).Glyphs.All(g => Math.Abs(g.FontSize - 8.52d) < 1e-9),
            "Stack children retain the existing parent-owned inline script scale.");
        byte[] invalid = Constants();
        BinaryPrimitives.WriteInt16BigEndian(invalid.AsSpan(18 + (int)OpenTypeMathConstant.StackGapMin * 4), -1);
        var bad = Resource(TestFontBuilder.CreateMathFont(invalid));
        TestAssert.True(!DocxMathLayout.TryMeasure(source, _ => bad, CancellationToken.None, out box, out _)
            && box is null, "Invalid stack metrics cannot publish a partial box.");
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(source, _ => valid, cancelled.Token, out _, out _));
    }

    public static void MathFontNormalFractionChildrenRetainParentConstantsAndLeadingWithoutChildMathTables()
    {
        OpenTypeFont parent = OpenTypeFont.Load(TestFontBuilder.CreateMathFont(Constants()));
        OpenTypeFont text = TestFontBuilder.LoadTestFont();
        var child = new PdfFontResource("Text1", PdfEmbeddedFont.Create(text, "A+BC".Select(c => (int)c), CancellationToken.None));
        DocxMathRow Normal(string value) => new([new DocxMathRun(new(value, 12d, null, false, false, false, null, "TestFont"),
            null, null) { NormalTextValue = true }]);
        var equation = new DocxEquation(new([new DocxMathFraction(Normal("A+B"), Normal("C"), null)]), 0, 0, false, null, null)
            { ParentFontSize = 12d };
        TestAssert.True(!DocxMathLayout.TryMeasure(equation, _ => child, CancellationToken.None, out _, out _),
            "Text faces cannot invent parent MATH fraction constants.");
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => child, CancellationToken.None, out var box, out var reason, parent),
            reason ?? "A separately owned parent supplies script scale and fraction constants.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.True(measured.Glyphs.All(glyph => ReferenceEquals(glyph.Font, child) && Math.Abs(glyph.FontSize - 8.52d) < 1e-9),
            "Scaled normal text retains its text-face subset and ordinary glyphs.");
        TestAssert.True(DocxMathLayout.TryGetLineMetrics(measured, CancellationToken.None, out double above, out _),
            "Parent-owned leading survives composition even when no child has MATH.");
        TestAssert.True(Math.Abs(above - measured.AboveBaseline - 120d * 12d / parent.UnitsPerEm) < 1e-9,
            "The parent font contributes one mathematical leading term, independently of child font tables.");
        TestAssert.True(measured.ParentMetrics is { } owner && ReferenceEquals(owner.Font, parent) && owner.Size == 12d,
            "Font and size remain one typed metric owner.");
    }

    public static void MathFontInlineFractionRetainsParentMetricsAndScaledChildGlyphs()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        TestAssert.True(DocxMathLayout.TryMeasure(Fraction() with { Display = false }, _ => resource, CancellationToken.None,
            out DocxMathBox? box, out string? reason), reason ?? "Expected an inline fraction.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.True(measured.Glyphs.All(glyph => Math.Abs(glyph.FontSize - 8.52d) < 1e-9),
            "Numerator and denominator glyphs own the script-style font size.");
        TestAssert.True(Math.Abs(measured.Rules[0].Thickness - 40d * 12d / resource.Font.Font.UnitsPerEm) < 1e-9,
            "The fraction axis/rule metrics remain owned by the parent math size, independently of child scaling.");
        TestAssert.True(measured.Glyphs.Take(3).All(glyph => glyph.BaselineY > measured.Rules[0].Y + measured.Rules[0].Thickness) &&
            measured.Glyphs[3].BaselineY < measured.Rules[0].Y, "Scaled child roles remain on opposite sides of the parent rule.");
    }

    public static void MathFontFractionConstantsDriveStoredRuleAndChildBaselines()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation equation = Fraction();
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, CancellationToken.None, out DocxMathBox? box, out string? reason),
            reason ?? "Expected a display fraction.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.Equal(4, measured.Glyphs.Count);
        TestAssert.Equal(1, measured.Rules.Count);
        DocxMathRulePlacement rule = measured.Rules[0];
        TestAssert.True(measured.Glyphs.Take(3).All(glyph => glyph.BaselineY > rule.Y + rule.Thickness),
            "The numerator must retain its own baseline above the fraction rule.");
        TestAssert.True(measured.Glyphs[3].BaselineY < rule.Y,
            "The denominator must retain its own baseline below the fraction rule.");
        TestAssert.True(Math.Abs(rule.Thickness - 40d * 12d / resource.Font.Font.UnitsPerEm) < 1e-9,
            "Rule thickness must come from the bounded font MATH constants.");
        TestAssert.True(Math.Abs(rule.Width - measured.Width) < 1e-9,
            "The stored rule must cover the measured child-box width.");
        var graphics = new PdfGraphicsBuilder();
        DocxMathBoxPainter.Paint(measured, graphics, 20d, 50d, CancellationToken.None);
        TestAssert.Contains(" re f", graphics.ToString());
        TestAssert.True(graphics.UsedFontResourceNames.SetEquals(new[] { "Math1" }), "Fraction painting must use the measured font resource.");
        using var output = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([new PdfPage(200d, 150d, graphics.ToString(), [resource])]), new OoxConversionLimits(), diagnosticSink: null, CancellationToken.None, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(output.Length > 0, "Stored fraction geometry must produce a validated PDF.");
    }

    public static void MathFontFractionMissingInvalidOrMixedMetricsKeepWholeBoxFallback()
    {
        DocxEquation equation = Fraction();
        foreach (var font in new[] { TestFontBuilder.LoadTestFont(), OpenTypeFont.Load(TestFontBuilder.CreateMathFont(Constants(-1))) })
        {
            var resource = new PdfFontResource("Math1", PdfEmbeddedFont.Create(font, "A+BC".Select(c => (int)c), CancellationToken.None));
            TestAssert.True(!DocxMathLayout.TryMeasure(equation, _ => resource, CancellationToken.None, out DocxMathBox? box, out _),
                "Absent or invalid MATH metrics cannot publish an approximate fraction box.");
            TestAssert.True(box is null, "A failed fraction cannot retain a partially measured box.");
        }
        var valid = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxMathFraction fraction = (DocxMathFraction)equation.Content.Children[0];
        DocxMathRun denominator = (DocxMathRun)fraction.Denominator.Children[0];
        DocxEquation mixed = equation with { Content = new([fraction with
        { Denominator = new([denominator with { Text = denominator.Text with { FontSize = 10d } }]) }]) };
        TestAssert.True(!DocxMathLayout.TryMeasure(mixed, _ => valid, CancellationToken.None, out _, out _),
            "Unowned mixed-size fraction metrics require an explicit fallback.");
    }

    public static void MathFontFractionTallInkConsumesFontLeadingOnce()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        TestAssert.True(DocxMathLayout.TryMeasure(Fraction(), _ => resource, CancellationToken.None, out DocxMathBox? box, out _),
            "Expected a measured fraction.");
        DocxMathBox measured = TestAssert.NotNull(box);
        TestAssert.True(DocxMathLayout.TryGetLineMetrics(measured, CancellationToken.None, out double above, out double height),
            "Composed fraction line metrics must be finite.");
        double leading = 120d * 12d / resource.Font.Font.UnitsPerEm;
        TestAssert.True(Math.Abs(above - measured.AboveBaseline - leading) < 1e-9,
            "Tall composed ink consumes one font-leading term, shared by placement and keep measurement.");
        TestAssert.True(height >= above + measured.BelowBaseline, "The line extent must also contain the denominator.");
    }

    public static void MathFontFractionSourceRolesStylesAndCancellationRemainExplicit()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        DocxEquation equation = Fraction();
        TestAssert.True(DocxMathLayout.TryGetRuns(equation, CancellationToken.None, out IReadOnlyList<DocxMathRunSource> runs),
            "Display fractions must discover their source runs without flattening numerator/denominator roles.");
        TestAssert.Equal("A+BC", string.Concat(runs.Select(source => source.Run.Text.Text)));
        TestAssert.True(DocxMathLayout.TryGetRuns(equation with { Display = false }, CancellationToken.None, out var inline) &&
            inline.All(source => source.ScriptLevel == 1), "Inline fraction arguments retain their script-style ownership.");
        DocxMathFraction fraction = (DocxMathFraction)equation.Content.Children[0];
        foreach (var unsupported in new[] { fraction with { TypeValue = "future" }, fraction with { HasUnsupportedProperties = true },
            fraction with { Numerator = new([fraction]) } })
            TestAssert.True(!DocxMathLayout.TryGetRuns(equation with { Content = new([unsupported]) }, CancellationToken.None, out _),
                "Unsupported fraction type, formatting or nested structure remains explicit.");
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryGetRuns(equation, cancelled.Token, out _));
        TestAssert.Throws<OperationCanceledException>(() => DocxMathLayout.TryMeasure(equation, _ => resource, cancelled.Token, out _, out _));
        TestAssert.True(DocxMathLayout.TryMeasure(equation, _ => resource, CancellationToken.None, out DocxMathBox? box, out _), "Expected valid fraction.");
        TestAssert.Throws<OperationCanceledException>(() => DocxMathBoxPainter.Paint(TestAssert.NotNull(box), new PdfGraphicsBuilder(), 0d, 0d, cancelled.Token));
    }

    public static void MathFontFractionRejectsInvalidSourceControls()
    {
        var resource = Resource(TestFontBuilder.CreateMathFont(Constants()));
        foreach ((string properties, bool accepted) in new[]
        {
            ("<m:fPr><m:type m:val='bar'/></m:fPr>", true),
            ("<m:fPr><m:ctrlPr/></m:fPr>", true),
            ("<m:fPr><m:type m:val='future'/></m:fPr>", false)
        })
        {
            string xml = "<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'><m:f>" + properties +
                "<m:num><m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>A</m:t></m:r></m:num>" +
                "<m:den><m:r><m:rPr><m:sty m:val='p'/></m:rPr><m:t>C</m:t></m:r></m:den></m:f></m:oMath>";
            DocxMathRow row = DocxMathParser.Read(System.Xml.Linq.XElement.Parse(xml),
                (_, text) => new(text, 12d, null, false, false, false, null, "TestFont"), CancellationToken.None);
            TestAssert.Equal(accepted, DocxMathLayout.TryGetRuns(Fraction() with { Content = row }, CancellationToken.None, out _));
            TestAssert.True(row.Children[0] is DocxMathFraction, "Fallback must retain the typed fraction source.");
        }
    }

    private static DocxEquation Fraction() => new(new([new DocxMathFraction(Row("A+B"), Row("C"), null)]), 0, 0, true, "center", null);
    private static DocxMathRow Row(string text) => new([new DocxMathRun(new(text, 12d, null, false, false, false, null, "TestFont"), "p", null)]);
    private static PdfFontResource Resource(byte[] bytes) => new("Math1", PdfEmbeddedFont.Create(OpenTypeFont.Load(bytes), "A+BC".Select(c => (int)c), CancellationToken.None));
    private static byte[] Constants(short thickness = 40)
    {
        byte[] bytes = new byte[224];
        BinaryPrimitives.WriteUInt16BigEndian(bytes, 1);
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(4), 10);
        BinaryPrimitives.WriteInt16BigEndian(bytes.AsSpan(10), 73);
        Set(OpenTypeMathConstant.AxisHeight, 250);
        Set(OpenTypeMathConstant.MathLeading, 120);
        Set(OpenTypeMathConstant.FractionRuleThickness, thickness);
        Set(OpenTypeMathConstant.FractionNumeratorDisplayStyleShiftUp, 700);
        Set(OpenTypeMathConstant.FractionDenominatorDisplayStyleShiftDown, 500);
        Set(OpenTypeMathConstant.FractionNumDisplayStyleGapMin, 100);
        Set(OpenTypeMathConstant.FractionDenomDisplayStyleGapMin, 100);
        Set(OpenTypeMathConstant.FractionNumeratorShiftUp, 500);
        Set(OpenTypeMathConstant.FractionDenominatorShiftDown, 400);
        Set(OpenTypeMathConstant.FractionNumeratorGapMin, 100);
        Set(OpenTypeMathConstant.FractionDenominatorGapMin, 100);
        return bytes;
        void Set(OpenTypeMathConstant field, short value) => BinaryPrimitives.WriteInt16BigEndian(bytes.AsSpan(18 + (int)field * 4), value);
    }
}
