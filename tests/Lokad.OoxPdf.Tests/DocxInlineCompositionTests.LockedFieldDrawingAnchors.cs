using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxLockedComplexResultKeepsLineRelativePicture()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        const string instruction = " REF StoredPicture ";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage direct = Render("direct", out var directDiagnostics);
        var picture = direct.Images.Single();
        TestAssert.Contains("/" + picture.ResourceName + " Do", direct.Content);
        TestAssert.Equal(0, directDiagnostics.Count);
        foreach (string form in new[] { "simple", "complex" })
        {
            PdfPage page = Render(form, out var diagnostics);
            TestAssert.Equal(direct.Content, page.Content);
            TestAssert.True(picture.Image.HasIdenticalContent(page.Images.Single().Image),
                "The locked result retains the same authored raster and placed line boundary.");
            TestAssert.Equal(0, diagnostics.Count);
        }

        foreach (string form in new[] { "instruction", "unlocked", "unclosed", "hidden" })
        {
            PdfPage page = Render(form, out _);
            TestAssert.Equal(0, page.Images.Count);
            TestAssert.Contains("Before", DocxPageFootnoteNumberingTests.DecodeText(page));
            TestAssert.Contains("After", DocxPageFootnoteNumberingTests.DecodeText(page));
        }

        PdfPage Render(string form, out List<OoxPdfDiagnostic> diagnostics)
        {
            var source = ReadMutation("docx-picture-rotated-anchor", mode, false, false, (xml, w, _) =>
            {
                XNamespace wp = WordprocessingDrawingNamespace;
                XElement anchor = xml.Descendants(wp + "anchor").Single();
                anchor.Element(wp + "positionV")!.SetAttributeValue("relativeFrom", "line");
                XElement run = anchor.Ancestors(w + "r").First();
                if (form == "simple")
                {
                    var field = new XElement(w + "fldSimple", new XAttribute(w + "instr", instruction),
                        new XAttribute(w + "fldLock", "true"));
                    run.AddBeforeSelf(field);
                    run.Remove();
                    field.Add(run);
                }
                else if (form != "direct")
                {
                    run.AddBeforeSelf(Marker("begin", locked: form != "unlocked"),
                        new XElement(w + "r", new XElement(w + "instrText",
                            new XAttribute(XNamespace.Xml + "space", "preserve"), instruction)));
                    if (form == "instruction") run.AddAfterSelf(Marker("separate"), Marker("end"));
                    else
                    {
                        run.AddBeforeSelf(Marker("separate"));
                        if (form != "unclosed") run.AddAfterSelf(Marker("end"));
                    }
                    if (form == "hidden")
                        run.AddFirst(new XElement(w + "rPr", new XElement(w + "vanish")));
                }

                XElement Marker(string kind, bool locked = false) => new(w + "r", new XElement(w + "fldChar",
                    new XAttribute(w + "fldCharType", kind), locked ? new XAttribute(w + "fldLock", "true") : null));
            });
            diagnostics = [];
            return renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
        }
    }
}
