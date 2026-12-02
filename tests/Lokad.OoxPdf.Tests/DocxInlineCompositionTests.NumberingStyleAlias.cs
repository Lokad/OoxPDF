using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxNumberingStyleAliasPreservesRenderedMarkersAndPageOwnership()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var directDiagnostics = new List<OoxPdfDiagnostic>();
        var aliasDiagnostics = new List<OoxPdfDiagnostic>();
        var direct = ReadNumberingStyleAlias("direct", directDiagnostics.Add);
        var alias = ReadNumberingStyleAlias("reciprocal", aliasDiagnostics.Add);
        var before = renderer.RenderPagesAsync(direct, directDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
        var after = renderer.RenderPagesAsync(alias, aliasDiagnostics.Add, default).ToBlockingEnumerable().ToArray();
        AssertMathContentControlPages(before, after);
        TestAssert.True(directDiagnostics.SequenceEqual(aliasDiagnostics), "The alias retains the direct report's diagnostics.");

        string[] directText = before.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
        string[] aliasText = after.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
        foreach (int i in new[] { 1, 2, 3 })
            TestAssert.True(aliasText.Count(text => Regex.IsMatch(text, $@"{i}\.\s*Acceptance item {i}:")) == 1,
                "The generated marker paints with its corresponding authored item.");
        int controlPage = Array.FindIndex(directText, text => text.Contains("Review section 7.", StringComparison.Ordinal));
        TestAssert.True(controlPage >= 0, "The rendered direct control retains section seven.");
        TestAssert.Equal(controlPage, Array.FindIndex(aliasText, text => text.Contains("Review section 7.", StringComparison.Ordinal)));
        TestAssert.True(after.Sum(page => page.Images.Sum(image =>
                Regex.Matches(page.Content, "/" + Regex.Escape(image.ResourceName) + @"\s+Do\b").Count)) >= 4 &&
            after.Sum(page => page.Annotations.Count) > 0,
            "The complete report retains composed pictures and navigation.");
    }

    public static void DocxNumberingStyleAliasKeepsOuterOverridesAndUnresolvedFallbacks()
    {
        AssertLabels("reciprocal", ["1.", "2.", "3."]);
        AssertLabels("outer-start", ["7.", "8.", "9."]);
        AssertLabels("outer-level", ["7)", "8)", "9)"]);
        AssertLabels("target-override", []);
        AssertLabels("no-backlink", []);

        static void AssertLabels(string form, string[] expected)
        {
            var labels = DocxBlockTraversal.EnumerateBodyParagraphs(ReadNumberingStyleAlias(form))
                .Select(paragraph => paragraph.ListLabel).OfType<DocxListLabel>().ToArray();
            TestAssert.True(labels.Select(label => label.Text).SequenceEqual(expected),
                "Numbering-style alias labels match the selected owner for " + form + ".");
            TestAssert.True(labels.All(label => label.NumberId == "1"), "The concrete list keeps the original paragraph owner.");
        }
    }

    private static DocxDocument ReadNumberingStyleAlias(string form, Action<OoxPdfDiagnostic>? diagnosticSink = null) =>
        ReadMutation("Composition/composed-static-cell-report", OoxPdfDocxMarkupMode.Final, false, false,
            diagnosticSink: diagnosticSink, packageChange: form == "direct" ? null : zip =>
            {
                XNamespace w = OoxNamespaces.WordprocessingNamespace;
                const string styleId = "PortfolioAcceptanceNumbering";
                EditPart(zip, "word/numbering.xml", numbering =>
                {
                    var owner = numbering.Elements(w + "abstractNum").Single();
                    var direct = numbering.Elements(w + "num").Single();
                    var target = new XElement(direct);
                    target.SetAttributeValue(w + "numId", "2");
                    if (form == "target-override") target.Add(Override());
                    numbering.Add(target);
                    if (form != "no-backlink") owner.Element(w + "lvl")!.AddBeforeSelf(Value("styleLink", styleId));
                    direct.AddBeforeSelf(new XElement(w + "abstractNum", new XAttribute(w + "abstractNumId", "1"),
                        Value("numStyleLink", styleId)));
                    direct.Element(w + "abstractNumId")!.SetAttributeValue(w + "val", "1");
                    if (form is "outer-start" or "outer-level")
                    {
                        var levelOverride = Override();
                        if (form == "outer-level")
                        {
                            var level = new XElement(owner.Element(w + "lvl")!);
                            level.Element(w + "lvlText")!.SetAttributeValue(w + "val", "%1)");
                            levelOverride.Add(level);
                        }
                        direct.Add(levelOverride);
                    }
                });
                EditPart(zip, "word/styles.xml", styles => styles.Add(
                    new XElement(w + "style", new XAttribute(w + "type", "numbering"), new XAttribute(w + "styleId", styleId),
                        Value("name", "Portfolio Acceptance Numbering"), new XElement(w + "pPr",
                            new XElement(w + "numPr", Value("numId", "2"))))));

                XElement Override() => new(w + "lvlOverride", new XAttribute(w + "ilvl", "0"), Value("startOverride", "7"));
                XElement Value(string name, string value) => new(w + name, new XAttribute(w + "val", value));
            });

    private static void EditPart(ZipArchive zip, string name, Action<XElement> change)
    {
        var entry = zip.GetEntry(name)!;
        XDocument xml;
        using (var input = entry.Open()) xml = XDocument.Load(input);
        change(xml.Root!);
        entry.Delete();
        using var output = zip.CreateEntry(name).Open();
        xml.Save(output);
    }
}
