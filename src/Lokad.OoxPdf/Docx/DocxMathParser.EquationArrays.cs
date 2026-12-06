using System.Text;
using System.Xml.Linq;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathParser
{
    private const int MaxEquationArrayRows = 64;

    private static DocxMathEquationArray? ReadEquationArray(XElement element,
        IReadOnlyDictionary<XElement, DocxMathNode> nodes, Func<XElement, string, DocxTextRun> readRun, CancellationToken token)
    {
        if (element.Attributes().Any(a => !a.IsNamespaceDeclaration) || !HasOnlyWhitespaceText(element)) return null;
        var properties = element.Elements().Where(IsProperty).Take(2).ToArray();
        XElement? control = null;
        if (properties.Length != 0)
        {
            var property = properties[0];
            if (properties.Length != 1 || property.Name != MathNamespace + "eqArrPr" ||
                property.Attributes().Any(a => !a.IsNamespaceDeclaration) || !HasOnlyWhitespaceText(property)) return null;
            var children = property.Elements().Take(2).ToArray();
            if (children.Length != 0)
            {
                if (children.Length != 1 || children[0].Name != MathNamespace + "ctrlPr" || !HasKnownControl(children[0])) return null;
                control = children[0];
            }
        }
        var rows = new List<DocxMathAlignedRow>();
        foreach (var child in ContentChildren(element))
        {
            token.ThrowIfCancellationRequested();
            if (rows.Count == MaxEquationArrayRows || child.Name != MathNamespace + "e" ||
                child.Attributes().Any(a => !a.IsNamespaceDeclaration) || !HasOnlyWhitespaceText(child) ||
                nodes[child] is not DocxMathRow { HasSupportedProperties: true } row) return null;
            int glyphIndex = 0, anchorIndex = -1;
            foreach (var node in row.Children)
            {
                token.ThrowIfCancellationRequested();
                if (node is not DocxMathRun { HasUnsupportedProperties: false } run) return null;
                if (run.AlignsEquationArrayRow)
                {
                    if (anchorIndex >= 0 || !Rune.TryGetRuneAt(run.Text.Text, 0, out Rune rune) || Rune.IsWhiteSpace(rune)) return null;
                    anchorIndex = glyphIndex;
                }
                // Literal math measurement emits one placement per source rune.
                foreach (var _ in run.Text.Text.EnumerateRunes())
                {
                    token.ThrowIfCancellationRequested();
                    glyphIndex++;
                }
            }
            if (anchorIndex < 0) return null;
            rows.Add(new(row, anchorIndex));
        }
        if (rows.Count == 0) return null;
        var text = readRun(control ?? element, string.Empty);
        return new(rows) { ControlText = text, ControlFontFamily = ControlFontFamily(control, text) };
    }
}
