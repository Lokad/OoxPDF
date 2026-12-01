using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    internal readonly record struct DocxMarkupBalloonRgb(byte Red, byte Green, byte Blue);

    private readonly record struct DocxRevisionMarkupPalette(
        DocxMarkupBalloonRgb FillRgb,
        DocxMarkupBalloonRgb StrokeRgb,
        DocxMarkupBalloonRgb TitleRgb);

    private readonly record struct DocxRevisionBalloonCaption(
        string Title, string Body, DocxRevisionMarkupPalette Palette, int SummaryPartCount);

    private readonly record struct DocxCommentThreadBalloonMetrics(
        int WithDateCount,
        int ResolvedCount,
        int OpenCount,
        int ReplyCount);

    private sealed record DocxMarkupBalloonArea(
        string Side,
        double X,
        double Width,
        double ConnectorX);

    private sealed record DocxMarkupBalloonCandidate(
        DocxMarkupBalloonKind Kind,
        string Title,
        string Body,
        string? WordCompatibleTitle,
        string? WordCompatibleBody,
        double AnchorY,
        double AnchorConnectorX,
        int Sequence,
        DocxMarkupBalloonRgb FillRgb,
        DocxMarkupBalloonRgb StrokeRgb,
        DocxMarkupBalloonRgb TitleRgb,
        DocxMarkupBalloonRgb BodyRgb,
        int CandidateCount,
        int CommentCandidateCount,
        int RevisionCandidateCount,
        DocxCommentThreadBalloonMetrics ThreadMetrics,
        int BodySummaryPartCount,
        int WordCompatibleBodySummaryPartCount)
    {
        public DocxMarkupBalloonCandidate(DocxRevisionBalloonCaption caption, double anchorY,
            double sourceX, double sourceWidth, int sequence, double? connectorX = null,
            string? formattingPreview = null, bool titleOnly = false)
            : this(
                DocxMarkupBalloonKind.Revision, caption.Title, caption.Body,
                titleOnly ? caption.Body : formattingPreview is null ? caption.Title : "Formatted: ",
                titleOnly ? string.Empty : formattingPreview ?? caption.Body,
                anchorY, connectorX ?? sourceX + Math.Max(0d, sourceWidth) * 0.5d, sequence,
                caption.Palette.FillRgb, caption.Palette.StrokeRgb, caption.Palette.TitleRgb,
                new DocxMarkupBalloonRgb(0, 0, 0),
                CandidateCount: 1, CommentCandidateCount: 0, RevisionCandidateCount: 1,
                ThreadMetrics: default,
                BodySummaryPartCount: caption.SummaryPartCount, WordCompatibleBodySummaryPartCount: caption.SummaryPartCount)
        {
        }

        public DocxCellRevisionBalloonSource? WordCompatibleCellSource { get; init; }
        public string? MarginCommentText { get; init; }
        public DocxCellRevisionBalloonSource? WordCompatibleCellLastSource { get; init; }
        public double? WordCompatibleAnchorDepthPoints { get; init; }
        // An explicit printed frame top can own placement independently of
        // the changed source line or cell center retained by the connector.
        public double? WordCompatiblePlacementTopY { get; init; }
        // A footer balloon occupies the printed paper lane, independently of
        // the main-body admission boundary. Null retains the body-lane bound.
        public double? WordCompatiblePlacementBottomY { get; init; }
        public DocxMarkupBalloonRgb? WordCompatibleStrokeRgb { get; init; }
        public DocxRunFontResource? WordCompatibleBodyResource { get; init; }
        public double? WordCompatibleBodyLineHeightEm { get; init; }
        public DocxRunFontResource? WordCompatibleTerminalResource { get; init; }
        public IReadOnlyList<DocxMarkupBalloonBodyPart>? WordCompatibleBodyParts { get; init; }
        public IReadOnlyList<DocxMarkupBalloonParagraph>? WordCompatibleParagraphs { get; init; }
        public DocxMarkupMixedTerminalParagraph? WordCompatibleMixedTerminal { get; init; }
    }

    private sealed record DocxMarkupBalloonLaneBand(
        int Index,
        IReadOnlyList<(DocxMarkupBalloonCandidate Candidate, double Height, double PreferredTop, DocxUniformBalloonRow[]? CommentRows)> Candidates,
        double TopLimit,
        double MinimumTop,
        int CandidateCount);

    private sealed record DocxMarkupBalloonBodyPart(string Text, DocxRunFontResource Resource);

    private sealed record DocxMarkupBalloonParagraph(DocxMarkupBalloonBodyPart Body, DocxRunFontResource Mark);

    private sealed record DocxMarkupBalloonPlacement(
        DocxMarkupBalloonKind Kind,
        string Side,
        string Title,
        string Body,
        string? WordCompatibleTitle,
        string? WordCompatibleBody,
        double X,
        double Y,
        double Width,
        double Height,
        double AnchorY,
        double AnchorConnectorX,
        double BalloonConnectorX,
        bool AnchorConnectorClamped,
        DocxMarkupBalloonRgb FillRgb,
        DocxMarkupBalloonRgb StrokeRgb,
        DocxMarkupBalloonRgb TitleRgb,
        DocxMarkupBalloonRgb BodyRgb,
        bool IsOverflowSummary,
        int CandidateCount,
        int CommentCandidateCount,
        int RevisionCandidateCount,
        DocxCommentThreadBalloonMetrics ThreadMetrics,
        int BodySummaryPartCount,
        int WordCompatibleBodySummaryPartCount,
        int? OverflowStartIndex,
        int? OverflowEndIndex,
        int LaneBandIndex,
        int LaneBandCandidateCount)
    {
        public DocxMarkupBalloonRgb? WordCompatibleStrokeRgb { get; init; }
        public DocxUniformBalloonRow[]? MarginCommentRows { get; init; }
        public DocxRunFontResource? WordCompatibleBodyResource { get; init; }
        public double? WordCompatibleBodyLineHeightEm { get; init; }
        public DocxRunFontResource? WordCompatibleTerminalResource { get; init; }
        public IReadOnlyList<DocxMarkupBalloonBodyPart>? WordCompatibleBodyParts { get; init; }
        public IReadOnlyList<DocxMarkupBalloonParagraph>? WordCompatibleParagraphs { get; init; }
        public DocxMarkupMixedTerminalParagraph? WordCompatibleMixedTerminal { get; init; }

        public DocxMarkupBalloonPlacementSnapshot ToSnapshot(int pageIndex)
        {
            return new DocxMarkupBalloonPlacementSnapshot(
                pageIndex,
                Kind.ToValueString(),
                Side,
                X,
                Y,
                Width,
                Height,
                AnchorY,
                IsOverflowSummary,
                AnchorConnectorX,
                BalloonConnectorX,
                AnchorConnectorClamped,
                CandidateCount,
                CommentCandidateCount,
                RevisionCandidateCount,
                ThreadMetrics.WithDateCount,
                ThreadMetrics.ResolvedCount,
                ThreadMetrics.OpenCount,
                ThreadMetrics.ReplyCount,
                BodySummaryPartCount,
                WordCompatibleBodySummaryPartCount,
                0, // Reply metadata does not create printed separator lines.
                OverflowStartIndex,
                OverflowEndIndex,
                LaneBandIndex,
                LaneBandCandidateCount);
        }
    }
}
