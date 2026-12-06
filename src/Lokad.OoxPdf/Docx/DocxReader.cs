using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

// Reader pipeline stages (entry: Core.Read; each file owns one stage):
//   1. Package (Core.cs): main-part resolution plus relationship maps.
//   2. Settings plus markup profile (Core.cs): document settings plus markup context.
//   3. Probes (Probes.cs): comment-anchor inventory plus unsupported-feature diagnostics.
//   4. Catalogs (Styles.cs, TableStyles.cs, Numbering.cs, font loading): style, numbering and font sets.
//   5. Sections (Sections.cs): section breaks plus page settings.
//   6. Body (Body.cs dispatch): paragraphs, runs and fields (Paragraphs.cs plus Fields plus Spacing) plus tables (Tables.cs).
//   7. Stories (Stories.cs): headers, footers, related and comment stories.
//   8. Markup predicates (Markup.cs): revision containers, markers and info, consumed inline by body readers.
//   Shared: Records.cs resolved-property bags travel between stages.
//   Assembly: Core.Read tail builds the DocxDocument from stage outputs.
internal sealed partial class DocxReader
{
    // Preserve Word's implicit Normal fallback when document paragraph defaults
    // are absent. A declared default owner supplies single spacing instead;
    // explicit/inherited line tokens resolve before either fallback.
    private const double WordImplicitNormalAutoLineSpacingFactor = 278d / 240d;

    private sealed class DocxComplexFieldState
    {
        public DocxComplexFieldState(int sourceRunIndex, int textRunIndex, int textLengthStart, int nestingDepth,
            bool locked, bool unclosed, bool usesOriginalInstruction, DocxCounterFormat? counterFormat)
        {
            SourceRunIndex = sourceRunIndex;
            TextRunIndex = textRunIndex;
            TextLengthStart = textLengthStart;
            NestingDepth = nestingDepth;
            PreserveStoredResult = locked || unclosed;
            HasLockedResult = locked && !unclosed;
            UsesOriginalInstruction = usesOriginalInstruction;
            CounterFormat = counterFormat;
        }

        public StringBuilder Instruction { get; } = new();
        public int SourceRunIndex { get; private set; }
        public int InstructionSourceRunIndex { get; set; } = -1;
        public int TextRunIndex { get; private set; }
        public int TextLengthStart { get; private set; }
        public int NestingDepth { get; }
        public bool PreserveStoredResult { get; }
        public bool HasLockedResult { get; }
        public bool BeganInPreviousFragment { get; private set; }
        public bool UsesOriginalInstruction { get; }
        public DocxCounterFormat? CounterFormat { get; }
        public bool SuppressInstructionOperandPaint { get; init; }
        public bool HasSeparate { get; set; }
        public bool InResult { get; set; }
        public bool HasCachedResult { get; set; }
        public bool RendersCachedResult { get; set; }
        public bool PlaceholderEmitted { get; set; }
        public bool CounterReplacedByOuterField { get; set; }
        public DocxTextRun? PendingPlaceholder { get; set; }
        public int InstructionRunCount { get; set; }
        public int ResultRunCount { get; set; }
        public XElement? RefBookmarkBegin { get; set; }
        public (FieldLink Destination, int SeparatorRun, bool StartsAtRunBoundary, int FirstTextRun, int LinkCount, int FieldCount, bool IsRef)?
            LinkResult { get; set; }
        public (IList<DocxFieldReference> References, int Index)? PublishedReference { get; set; }

        public void ContinueInNextFragment()
        {
            BeganInPreviousFragment = true;
            LinkResult = null;
            RefBookmarkBegin = null;
            if (PublishedReference is not null) return;
            // These positions belong to the new fragment. Keep the pending
            // counter's formatting until its instruction is confirmed there.
            SourceRunIndex = 0;
            InstructionSourceRunIndex = -1;
            TextRunIndex = 0;
            TextLengthStart = 0;
            if (PendingPlaceholder is { } pending)
                PendingPlaceholder = pending with { SourceRunIndex = -1 };
        }

        public void EnsureTextSpan(int textRunIndex, int textLengthStart)
        {
            if (ResultRunCount == 0 && !PlaceholderEmitted && !RendersCachedResult)
            {
                TextRunIndex = textRunIndex;
                TextLengthStart = textLengthStart;
            }
        }
    }

    private const string MainDocumentContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    private const string StylesRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    private const string NumberingRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    private const string HeaderRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
    private const string FooterRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
    private const string SettingsRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
    private const string FontTableRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable";
    private const string ThemeRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
    private const string CommentsRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    private const string CommentsExtendedRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
    private const string FootnotesRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
    private const string EndnotesRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
    private const double WordAutomaticParagraphSpacingPoints = 14d;

}
