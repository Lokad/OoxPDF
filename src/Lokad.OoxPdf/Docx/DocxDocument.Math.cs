namespace Lokad.OoxPdf.Docx;

// Boundaries refer to the existing prose indices. Mathematics does not become
// a prose run or change ownership of fields, notes, bookmarks or pictures.
// Expected equation payloads in the selected view, including malformed display
// wrappers that must keep an unsupported diagnostic.
internal sealed record DocxEquationPartSource(string PartName, int SourceCount, IReadOnlyList<DocxBodyElement> BodyElements)
{
    public IReadOnlyList<DocxFloatingDrawing> FloatingDrawings { get; init; } = [];
}

internal enum DocxMathDisplayAlignment { CenterGroup, Center, Left, Right }

internal sealed record DocxEquation(
    DocxMathRow Content,
    int TextRunIndex,
    int SourceRunIndex,
    bool Display,
    string? AlignmentValue,
    DocxRevisionInfo? Revision)
{
    // Discovery hint only; eligibility still verifies actual retained source owners.
    public bool HasRunRevisions { get; init; }
    // A finite partial range contains this formula without an explicit paired owner.
    public bool HasUnresolvedMoveOwnership { get; init; }
    public double? ParentFontSize { get; init; }
    public bool Cramped { get; init; }
    public DocxMathLimitSettings LimitSettings { get; init; } = DocxMathLimitSettings.Empty;
    public string? DefaultAlignmentValue { get; init; }
    // Local provenance stays distinct from the document default. Unknown global
    // values retain the previous row-centered approximation; unknown local
    // values keep their existing unsupported-equation fallback.
    public string? EffectiveAlignmentValue => AlignmentValue ?? (DefaultAlignmentValue is
        null or "centerGroup" or "center" or "left" or "right" ? DefaultAlignmentValue : "center");
}

internal abstract record DocxMathNode
{
    public DocxHyperlinkSpan? Hyperlink { get; init; }
}

internal sealed record DocxMathArgumentProperties(int? Size, bool HasUnsupportedProperties);
internal sealed record DocxMathBookmark(string? Id, string? Name);
internal readonly record struct DocxMathBookmarkBoundary(DocxMathBookmark Source, int ChildIndex);
internal sealed record DocxMathRow(IReadOnlyList<DocxMathNode> Children) : DocxMathNode
{
    public IReadOnlyList<DocxMathBookmarkBoundary> Bookmarks { get; init; } = [];
    public DocxMathArgumentProperties? ArgumentProperties { get; init; }
    public bool HasKnownArgumentProperties => ArgumentProperties is { HasUnsupportedProperties: false };
    public bool HasSupportedProperties => ArgumentProperties is null or { HasUnsupportedProperties: false, Size: null or 0 };
}
internal sealed record DocxMathRun(DocxTextRun Text, string? MathStyleValue, string? ScriptValue) : DocxMathNode
{
    // UTF-16 boundaries in the printable run, including the start and end.
    public IReadOnlyList<int> WordJoinerOffsets { get; init; } = [];
    public bool? NormalTextValue { get; init; }
    public bool NormalText => NormalTextValue == true;
    public bool LiteralText { get; init; }
    public bool HasUnsupportedProperties { get; init; }
    public string? ExplicitFontFamily { get; init; }
    public bool AlignsEquationArrayRow { get; init; }
}
internal sealed record DocxMathFraction(DocxMathRow Numerator, DocxMathRow Denominator, string? TypeValue) : DocxMathNode, IDocxMathControl
{
    public static bool IsIndivisibleType(string? type) => type is null or "bar" or "noBar" or "skw";

    public bool HasUnsupportedProperties { get; init; }
    // Empty arguments still have the authored control's metric/ink purpose.
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
    public double? ControlFontSize { get; init; }
}
internal sealed record DocxMathScripts(DocxMathRow Base, DocxMathRow? Subscript, DocxMathRow? Superscript) : DocxMathNode, IDocxMathControl
{
    public bool Prescript { get; init; }
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathBorderBox(DocxMathRow Base) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathHiddenPhantom(DocxMathRow Base) : DocxMathNode;
internal enum DocxMathDecorationKind { Accent, Overbar, Underbar }
internal sealed record DocxMathDecoration(DocxMathRow Base, DocxMathDecorationKind Kind, int? Mark) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathGroupCharacter(DocxMathRow Base, int? Mark, bool Above) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathLimit(DocxMathRow Base, DocxMathRow Label, bool Upper) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal interface IDocxMathControl
{
    DocxTextRun? ControlText { get; }
    string? ControlFontFamily { get; }
}
internal sealed record DocxMathRadical(DocxMathRow Radicand, DocxMathRow Degree, bool? DegreeHidden) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathDelimiter(IReadOnlyList<DocxMathRow> Arguments) : DocxMathNode, IDocxMathControl
{
    public string? BeginCharacterValue { get; init; }
    public string? EndCharacterValue { get; init; }
    public string? SeparatorCharacterValue { get; init; }
    public string BeginCharacter => BeginCharacterValue ?? "(";
    public string EndCharacter => EndCharacterValue ?? ")";
    public string SeparatorCharacter => SeparatorCharacterValue ?? "|";
    public bool? GrowValue { get; init; }
    public string? ShapeValue { get; init; }
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathNary(DocxMathRow Body, DocxMathRow Subscript, DocxMathRow Superscript) : DocxMathNode, IDocxMathControl
{
    public string? CharacterValue { get; init; }
    public string Character => CharacterValue ?? "\u222B";
    public string? LimitLocationValue { get; init; }
    public bool? GrowValue { get; init; }
    public bool? SubscriptHiddenValue { get; init; }
    public bool? SuperscriptHiddenValue { get; init; }
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathChild(string ElementName, string NamespaceName, DocxMathNode Content);
internal sealed record DocxMathMatrixRow(IReadOnlyList<DocxMathRow> Cells) : DocxMathNode
{
    public bool HasUnsupportedProperties { get; init; }
}
internal sealed record DocxMathMatrixColumn(int? CountValue, string? JustificationValue, bool HasUnsupportedProperties);
internal sealed record DocxMathAlignedRow(DocxMathRow Content, int AnchorGlyphIndex);
internal sealed record DocxMathEquationArray(IReadOnlyList<DocxMathAlignedRow> Rows) : DocxMathNode, IDocxMathControl
{
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathMatrix(IReadOnlyList<DocxMathMatrixRow> Rows) : DocxMathNode, IDocxMathControl
{
    public IReadOnlyList<DocxMathMatrixColumn>? ColumnGroups { get; init; }
    public string? BaseJustificationValue { get; init; }
    public uint? MinimumColumnWidthTwips { get; init; }
    public uint? ColumnGapRuleValue { get; init; }
    public uint? ColumnGapValue { get; init; }
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathFunction(DocxMathRow Name, DocxMathRow Argument) : DocxMathNode, IDocxMathControl
{
    public bool HasUnsupportedProperties { get; init; }
    public DocxTextRun? ControlText { get; init; }
    public string? ControlFontFamily { get; init; }
}
internal sealed record DocxMathUnsupported(string ElementName, string NamespaceName,
    IReadOnlyList<DocxMathChild> Children) : DocxMathNode;
