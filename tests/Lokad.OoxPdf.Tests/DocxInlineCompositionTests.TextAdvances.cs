using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text.Json;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineCompositionSourceAdvancesMatchIndependentWord()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent controls use installed Windows font metrics.");
        string folder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "CompositionProbes"));
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "source-text-advances-office-lines.json")));
        foreach (var row in references.RootElement.GetProperty("Rows").EnumerateArray())
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string id = row.GetProperty("Id").GetString()!;
            string input = Path.Combine(folder, id + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            var document = DocxTests.ReadDocx(input, mode);
            var owners = document.Paragraphs.SelectMany(p => p.Runs).ToArray();
            var renderer = new DocxRenderer(null, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var lines = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).GroupBy(show => show.Y)
                .OrderByDescending(group => group.Key).Select(group =>
                    (Baseline: group.Key, Text: string.Concat(group.Select(show => show.Text)).Trim())).ToArray();
            var expected = row.GetProperty("Lines").EnumerateArray().ToArray();
            TestAssert.Equal(expected.Length, lines.Length);
            for (int index = 0; index < expected.Length; index++)
            {
                TestAssert.Equal(expected[index].GetProperty("Text").GetString(), lines[index].Text);
                TestAssert.True(Math.Abs(lines[0].Baseline - lines[index].Baseline - expected[index].GetProperty("Gap").GetDouble()) < .15d,
                    "Source thresholds retain independent Word line gaps: " + id);
            }
            var segments = renderer.InspectTextEmission(document).Lines.SelectMany(line => line.Segments)
                .Where(segment => !segment.IsTerminalLineSpace).ToArray();
            double firstY = segments.Max(segment => segment.BaselineY);
            double end = segments.Where(segment => Math.Abs(segment.BaselineY - firstY) < .01d)
                .Max(segment => segment.X + segment.AdvanceProfile.PlannedEmittedAdvance);
            TestAssert.True(Math.Abs(end - row.GetProperty("FirstLineEnd").GetDouble()) < .1d,
                "Source advances and physical glyph size retain the independent first-line endpoint: " + id);
            TestAssert.True(owners.Zip(document.Paragraphs.SelectMany(p => p.Runs)).All(pair => ReferenceEquals(pair.First, pair.Second)),
                "Measurement and emission cannot replace parsed source owners.");
        }
    }

    public static void DocxInlineCompositionSourceAdvancesShareMeasurementAndEmissionWithoutMutatingRuns()
    {
        var document = ReadMutation("CompositionProbes/overwide-word-default", OoxPdfDocxMarkupMode.Final, false, false);
        var run = document.Paragraphs[0].Runs[0];
        var resolver = new TestFaceFontResolver();
        var plan = DocxFontPlan.Create(document, resolver, default);
        var measurer = DocxFontPlanTextMeasurer.CreateAsync(plan, resolver.Resolve(new FontRequest("Calibri", false, false)), default,
            resolver, resolveSourceAdvances: true).GetAwaiter().GetResult();
        double nominal = measurer.MeasureText(run, "AB", 12d);
        var met = run with { KerningMinimumHalfPointsValue = "16" };
        var metPlan = new DocxFontPlan(plan.Runs.Select(item => ReferenceEquals(item.Run, run) ? item with { Run = met } : item).ToArray());
        var metMeasurer = DocxFontPlanTextMeasurer.CreateAsync(metPlan, resolver.Resolve(new FontRequest("Calibri", false, false)), default,
            resolver, resolveSourceAdvances: true).GetAwaiter().GetResult();
        TestAssert.True(Math.Abs(nominal - metMeasurer.MeasureText(met, "AB", 12d) - .6d) < .00001d,
            "The real synthetic -50-unit pair follows the source threshold in measurement.");
        foreach (var source in new[] { run, met })
        {
            var emission = DocxTextEmissionPlanner.CreateForEmissionSegment(source, 12d, 0d,
                DocxTextStateCharacterSpacingSource.None, false, false);
            TestAssert.Equal(source.KerningMinimumHalfPointsValue == "16", emission.PairKerningEnabled);
            TestAssert.Equal(12d, emission.NominalAdvanceFontSize!.Value);
            TestAssert.True(source.PairKerningEnabled && !source.UseLogicalSizeForPdfAdvances,
                "Resolved rendering purposes leave raw/derived eligibility state unchanged.");
        }
    }

    public static void DocxInlineCompositionMixedCoverageBoundariesKeepOwnedGlyphAdvances()
    {
        const string han = "\U00020000";
        const string family = "Primary face";
        const double fontSize = 12d, spacing = .5d;
        byte[] primary = TestFontBuilder.CreateTestFont();
        byte[] fallback = primary.ToArray();
        // Repoint the test font's supplementary cmap entry to a Han scalar
        // covered only by the East Asian fallback chain.
        int cmap = TestFontBuilder.GetTableRange(fallback, "cmap").Offset;
        int format12 = cmap + checked((int)BinaryPrimitives.ReadUInt32BigEndian(fallback.AsSpan(cmap + 16)));
        int lastGroup = format12 + 16 + (checked((int)BinaryPrimitives.ReadUInt32BigEndian(fallback.AsSpan(format12 + 12))) - 1) * 12;
        TestAssert.Equal(0x1F600u, BinaryPrimitives.ReadUInt32BigEndian(fallback.AsSpan(lastGroup)));
        BinaryPrimitives.WriteUInt32BigEndian(fallback.AsSpan(lastGroup), 0x20000u);
        BinaryPrimitives.WriteUInt32BigEndian(fallback.AsSpan(lastGroup + 4), 0x20000u);
        TestAssert.Equal((ushort)0, OpenTypeFont.Load(primary).MapCodePoint(0x20000));
        TestAssert.True(OpenTypeFont.Load(fallback).MapCodePoint(0x20000) != 0, "The fallback covers the supplementary source glyph.");

        var resolver = new FontTests.FamilyFontResolver(new Dictionary<string, byte[]>
        {
            [family] = primary,
            ["MS Mincho"] = fallback
        }, family);
        var runs = new[] { "A", "B", han }.Select((text, index) =>
            new DocxTextRun(text, fontSize, null, false, false, false, null, family)
            {
                SourceRunIndex = index,
                CharacterSpacingPoints = spacing,
                KerningMinimumHalfPointsValue = "16"
            }).ToArray();
        var paragraph = DocxTests.CreateFontPlanParagraph(runs);
        var document = DocxTests.CreateFontPlanDocument([paragraph], new DocxFontCatalog([], DocxThemeFonts.Empty));
        var plan = DocxFontPlan.Create(document, resolver, default);
        var measurer = DocxFontPlanTextMeasurer.CreateAsync(plan, null, default, resolver, resolveSourceAdvances: true)
            .GetAwaiter().GetResult();
        double widthA = measurer.MeasureText(runs[0], "A", fontSize);
        double widthB = measurer.MeasureText(runs[1], "B", fontSize);
        double widthHan = measurer.MeasureText(runs[2], han, fontSize);

        foreach (double scale in new[] { 1d, .8d })
        {
            IDocxTextMeasurer scaled = scale == 1d ? measurer : new DocxRenderer.ScaledDocxTextMeasurer(measurer, scale, scale);
            TestAssert.True(DocxLayoutEngine.TryMeasureOrderedInlineContent(paragraph, null, scaled,
                fontSize, 100d, 100d, 10d, 14d, scale, default, out var lines, allowStaticFallback: true),
                "Ordinary static text keeps its ordered source boundaries.");
            var line = TestAssert.NotNull(lines).Single();
            var fragments = line.Fragments.Where(fragment => fragment.Source is DocxInlineText).ToArray();
            TestAssert.Equal("AB" + han, string.Concat(fragments.SelectMany(fragment => fragment.Text).Select(span => span.Text)));
            TestAssert.True(fragments.Select(fragment => ((DocxInlineText)fragment.Source).Run)
                .SequenceEqual(runs, ReferenceEqualityComparer.Instance), "Each scalar retains its actual source owner.");
            TestAssert.True(Math.Abs(fragments[1].LeadingAdvance - scale * (spacing - .6d)) < .000001d,
                "The real primary-face AB pair kerns across matching source runs.");
            TestAssert.True(Math.Abs(fragments[2].LeadingAdvance - scale * spacing) < .000001d,
                "The cross-face boundary retains authored spacing without kerning or a foreign fallback lookup.");
            TestAssert.True(Math.Abs(line.Advance - scale * (widthA + widthB + widthHan + 2d * spacing - .6d)) < .000001d,
                "The composed line uses both prepared face advances.");
        }
    }

    public static void DocxInlineCompositionSourceAdvancesRetainUnownedShiftedAndMarkerPurposes()
    {
        var run = new DocxTextRun("AB", 11d, null, false, false, false, null, "Calibri") { SourceRunIndex = 0 };
        foreach (var fallback in new[] { run with { SourceRunIndex = -1 }, run with { VerticalAlignmentValue = "superscript" },
            run with { VerticalAlignmentValue = "subscript" }, run with { IsAutomaticNoteReferenceMarker = true },
            run with { IsAutomaticNoteStoryMarker = true }, run with { KerningMinimumHalfPointsValue = "bad" } })
            TestAssert.Equal(new DocxTextAdvances(true, false), DocxTextAdvances.Resolve(fallback));
        TestAssert.Equal(new DocxTextAdvances(false, true), DocxTextAdvances.Resolve(run));
        TestAssert.Equal(new DocxTextAdvances(false, true), DocxTextAdvances.Resolve(run with {
            PairKerningEnabled = false, KerningMinimumHalfPointsValue = "16" }));
    }

    public static void DocxInlineCompositionSourceAdvancesKeepPhysicalKerningThresholds()
    {
        var source = new DocxTextRun("AB", 12d, null, false, false, false, null, "Calibri") { SourceRunIndex = 0 };
        foreach (var (threshold, enabled) in new[] { ("0pt", false), ("1pc", true), ("12.125pt", false), ("13pt", false) })
        {
            var run = source with { KerningMinimumHalfPointsValue = threshold };
            TestAssert.Equal(new DocxTextAdvances(enabled, true), DocxTextAdvances.Resolve(run));
            TestAssert.Equal(threshold, run.KerningMinimumHalfPointsValue);
        }
        var fractional = source with { FontSize = 12.125d, KerningMinimumHalfPointsValue = "12.125pt" };
        TestAssert.Equal(new DocxTextAdvances(true, true), DocxTextAdvances.Resolve(fractional));
        foreach (string value in new[] { "-1pt", "+12pt", "16383.5001pt" })
            TestAssert.Equal(new DocxTextAdvances(true, false), DocxTextAdvances.Resolve(source with { KerningMinimumHalfPointsValue = value }));
        TestAssert.Equal(new DocxTextAdvances(false, true), DocxTextAdvances.Resolve(source with { KerningMinimumHalfPointsValue = "16383.5pt" }));
    }
}
