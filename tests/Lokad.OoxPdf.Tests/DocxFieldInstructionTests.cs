using System.Xml.Linq;
using System.Text;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxFieldInstructionTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    public static void DocxComputedFieldCachesUseResultOwnershipAcrossRunBoundaries()
    {
        foreach (var mode in Modes)
        foreach (string opcode in new[] { "PAGE", "NUMPAGES" })
        foreach (string cache in new[] { "stale", "7stale", "7", "Ⅶ", "1,234", "" })
        foreach (string shape in new[] { "separate", "split-cache", "packed" })
        {
            var nodes = Field([opcode], shape == "split-cache" ? null : cache).ToList();
            if (shape == "split-cache") nodes.InsertRange(nodes.Count - 1, cache.Select(c => Run(c.ToString())));
            nodes.Add(Run(" 42"));
            XElement[] source = shape == "packed"
                ? [new XElement(W + "r", nodes.SelectMany(run => run.Elements()).Select(child => new XElement(child)))]
                : nodes.ToArray();
            var paragraph = Read([.. source, new XElement(M + "oMath", new XElement(M + "r", new XElement(M + "t", "x")))], mode)
                .Paragraphs.Single();
            TestAssert.Equal("{" + opcode + "} 42", string.Concat(paragraph.Runs.Select(run => run.Text)));
            var field = paragraph.FieldReferences.Single();
            TestAssert.True(field.UsesPlaceholder && !field.RendersCachedResult && field.HasSeparate &&
                field.HasCachedResult == (cache.Length != 0), "Computed values replace their own cache, not following authored numbers.");
            TestAssert.True(paragraph.InlineContent is not null, "Stale spelling cannot invalidate an ordered paragraph's source.");
            TestAssert.Equal(1, DocxMathParagraphPolicy.GetPreparationEquations(paragraph, hasPageInputs: true).Count);
        }
    }

    public static void DocxComputedFieldCacheOwnersKeepStoredLocksAndNestedResults()
    {
        foreach (var mode in Modes)
        {
            foreach (string opcode in new[] { "PAGE", "NUMPAGES", "REF Target" })
            foreach (bool packed in new[] { false, true })
            {
                var nodes = Field([opcode], "stored7").ToList();
                nodes[0].Element(W + "fldChar")!.SetAttributeValue(W + "fldLock", "true");
                nodes.Add(Run(" 42"));
                XElement[] source = packed
                    ? [new XElement(W + "r", nodes.SelectMany(run => run.Elements()).Select(child => new XElement(child)))]
                    : nodes.ToArray();
                var paragraph = Read(source, mode).Paragraphs.Single();
                TestAssert.Equal("stored7 42", string.Concat(paragraph.Runs.Select(run => run.Text)));
                TestAssert.True(paragraph.FieldReferences.Single() is { HasCachedResult: true, RendersCachedResult: true, UsesPlaceholder: false },
                    "A lock retains its stored result and does not inherit another counter's replacement policy.");
            }
            var outer = Field(["REF Outer"], null, end: false).ToList();
            outer.Add(Run("Outer "));
            outer.AddRange(Field(["PAGE"], "stale7"));
            outer.Add(Run(" end"));
            outer.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));
            outer.Add(Run(" 42"));
            var nested = Read(outer.ToArray(), mode).Paragraphs.Single();
            TestAssert.Equal("Outer {PAGE} end 42", string.Concat(nested.Runs.Select(run => run.Text)));
            TestAssert.True(nested.FieldReferences.Single(f => f.Kind == DocxFieldKind.Page) is { UsesPlaceholder: true, RendersCachedResult: false },
                "A nested computed result discards only its own cached text.");
            TestAssert.True(nested.FieldReferences.Single(f => f.Kind == DocxFieldKind.Other) is { HasCachedResult: true, RendersCachedResult: true },
                "The enclosing stored field keeps its visible source result.");
        }
    }

    public static void DocxClosedInstructionOnlyIfDoesNotPaintOperandCaches()
    {
        foreach (var mode in Modes)
        foreach (var (packed, wrapper) in new (bool, string?)[] {
            (false, null), (true, null), (false, "sdt"), (false, "customXml")
        })
        {
            var nested = Field([" IF "], null, separate: false, end: false).ToList();
            var property = Field([" DOCPROPERTY Label "], "INSTRUCTION OPERAND").ToArray();
            property[3].Element(W + "t")!.Name = W + "instrText";
            nested.AddRange(property);
            nested.AddRange(Field([" PAGE "], "284"));
            nested.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));

            var spans = new List<XElement> { Run("BEFORE ") };
            spans.AddRange(Field([" IF "], null, separate: false, end: false));
            spans.AddRange(nested);
            spans.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));
            spans.AddRange(Field([" PAGE "], "987"));
            spans.AddRange(Field([" IF a = b "], " CACHED IF RESULT"));
            spans.Add(Run(" AFTER"));
            if (wrapper is not null)
            {
                var operand = property[3];
                int operandIndex = spans.IndexOf(operand);
                spans[operandIndex] = wrapper == "sdt"
                    ? new XElement(W + "sdt", new XElement(W + "sdtContent", operand))
                    : new XElement(W + "customXml", new XAttribute(W + "element", "operand"), operand);
            }
            XElement[] source = packed
                ? [new XElement(W + "r", spans.SelectMany(run => run.Elements()))]
                : spans.ToArray();

            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = Read(source, mode, diagnosticSink: diagnostics.Add);
            var paragraph = document.Paragraphs.Single();
            TestAssert.Equal("BEFORE {PAGE} CACHED IF RESULT AFTER", string.Concat(paragraph.Runs.Select(run => run.Text)));
            TestAssert.Equal(1, paragraph.FieldReferences.Count(field => field.Kind == DocxFieldKind.Page && field.UsesPlaceholder));
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_COMPLEX_FIELD"),
                "A text-only IF without a result still uses the unsupported-field fallback.");

            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                    : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var paint = DocxPageFootnoteNumberingTests.DecodeText(page);
            TestAssert.Contains("BEFORE 1 CACHED IF RESULT AFTER", paint);
            TestAssert.DoesNotContain("INSTRUCTION OPERAND", paint);
        }
    }

    public static void DocxComputedFieldResultsKeepAutomaticNoteOwners()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool simple in new[] { false, true })
        foreach (string note in new[] { "footnote", "endnote" })
        foreach (bool packed in new[] { false, true })
        {
            var reference = new XElement(W + (note + "Reference"), new XAttribute(W + "id", 2));
            var cached = Run("Stored text");
            if (packed) cached.Add(reference);
            XElement[] stored = packed ? [cached] : [cached, new XElement(W + "r", reference)];
            XElement[] field = simple
                ? new[] { new XElement(W + "fldSimple", new XAttribute(W + "instr", " PAGE "), stored) }
                : [.. Field([" PAGE "], null, end: false), .. stored,
                    new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")))];
            var paragraph = Read([Run("Before "), .. field, Run(" After.")], mode).Paragraphs.Single();
            var owner = paragraph.InlineReferences.Single();
            TestAssert.Equal("2", owner.Id);
            TestAssert.Equal(note == "footnote" ? DocxRelatedStoryKind.Footnote : DocxRelatedStoryKind.Endnote, owner.Kind);
            TestAssert.True(owner.DisplayRun?.IsAutomaticNoteReferenceMarker == true,
                "The note retains its generated reference marker and source owner.");
            string expected = note == "footnote" ? "1" : "i";
            TestAssert.Equal($"Before {{PAGE}}{expected} After.", string.Concat(paragraph.Runs.Select(run => run.Text)));
        }
    }

    public static void DocxComputedFieldResultsKeepAttachedCustomNoteMarks()
    {
        foreach (var mode in Modes)
        foreach (bool simple in new[] { false, true })
        foreach (bool locked in new[] { false, true })
        foreach (var (symbol, expectedMark) in new[] { (false, "*"), (true, "a"), (false, "\U0001D538") })
        {
            var mark = new XElement(W + "r", new XElement(W + "footnoteReference",
                new XAttribute(W + "id", 2), new XAttribute(W + "customMarkFollows", "1")));
            if (symbol)
            {
                mark.AddFirst(new XElement(W + "rPr", new XElement(W + "caps")));
                mark.Add(new XElement(W + "sym", new XAttribute(W + "font", "DejaVu Sans"),
                    new XAttribute(W + "char", "0061")), new XElement(W + "t", "stale"));
            }
            else
            {
                mark.Add(new XElement(W + "t", expectedMark + "stale"));
            }
            XElement[] field = simple
                ? [new XElement(W + "fldSimple", new XAttribute(W + "instr", " PAGE "), mark)]
                : [.. Field([" PAGE "], null, end: false), mark,
                    new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")))];
            if (locked)
                (simple ? field[0] : field[0].Element(W + "fldChar")!).SetAttributeValue(W + "fldLock", "1");
            var following = new XElement(W + "r", new XElement(W + "footnoteReference", new XAttribute(W + "id", 3)));
            var paragraph = Read([.. field, following], mode).Paragraphs.Single();
            var custom = paragraph.InlineReferences[0];
            TestAssert.Equal(expectedMark, custom.CustomMarkText!);
            TestAssert.True(custom.DisplayRun is null, "The preserved literal mark does not acquire automatic numbering.");
            var owners = DocxCustomNoteMarkerOwners.IndexSourceRuns(paragraph.Runs, default);
            TestAssert.True(DocxCustomNoteMarkerOwners.TryGetSourceRun(custom, owners, out var literal) &&
                literal.LiteralNoteMarkerOffset == custom.TextOffsetInRun,
                "The mark has an exact source owner even when the computed counter shares its boundary.");
            if (symbol) TestAssert.Equal("DejaVu Sans", literal!.FontFamily!);
            TestAssert.Equal("1", paragraph.InlineReferences[1].DisplayText!);
            string cachedSuffix = symbol ? "STALE" : "stale";
            string expected = locked ? $"{expectedMark}{cachedSuffix}1" : $"{{PAGE}}{expectedMark}1";
            TestAssert.Equal(expected, string.Concat(paragraph.Runs.Select(run => run.Text)));
        }
    }

    public static void DocxComputedOuterFieldsSuppressNestedCountersInTheirReplacedResult()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool simple in new[] { false, true })
        foreach (bool acrossBreak in new[] { false, true })
        {
            var source = new List<XElement> { Run("Before ") };
            source.AddRange(Field([" PAGE "], null, end: false));
            source.Add(Run("91"));
            if (acrossBreak)
                source.Add(new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page"))));
            if (simple)
                source.Add(new XElement(W + "fldSimple", new XAttribute(W + "instr", " NUMPAGES "), Run("73")));
            else
                source.AddRange(Field([" NUMPAGES "], "73"));
            source.Add(new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end"))));
            source.Add(Run(" after 42"));

            DocxDocument document = Read(source.ToArray(), mode);
            TestAssert.Equal("Before {PAGE} after 42", string.Concat(document.Paragraphs.SelectMany(p => p.Runs).Select(run => run.Text)));
            var fields = document.Paragraphs.SelectMany(p => p.FieldReferences).ToArray();
            TestAssert.True(fields.Single(field => field.Kind == DocxFieldKind.Page) is { UsesPlaceholder: true, HasCachedResult: true },
                "The computed outer field owns one replacement.");
            TestAssert.True(fields.Single(field => field.Kind == DocxFieldKind.NumPages) is { UsesPlaceholder: false, HasCachedResult: true, RendersCachedResult: false },
                "The nested field retains its source and neither a generated nor a stored value paints.");

            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, null, default)
                .ToBlockingEnumerable()
                .Select(page => string.Concat(DocxPageFootnoteNumberingTests.DecodeText(page).Where(character => !char.IsWhiteSpace(character))))
                .ToArray();
            TestAssert.Equal(acrossBreak ? 2 : 1, pages.Length);
            TestAssert.Equal(acrossBreak ? "Before1" : "Before1after42", pages[0]);
            if (acrossBreak)
                TestAssert.Equal("after42", pages[1]);
        }
    }

    public static void DocxFieldInstructionSplittingPreservesCompleteOpcodesAndCachedValues()
    {
        foreach (var mode in Modes)
        foreach (string opcode in new[] { "PAGEREF Target", "NUMPAGESX" })
        foreach (int split in Enumerable.Range(1, opcode.Length - 1))
        {
            var paragraph = Read([.. Field([" " + opcode[..split], opcode[split..] + " "], "2")], mode).Paragraphs.Single();
            TestAssert.Equal("2", string.Concat(paragraph.Runs.Select(run => run.Text)));
            TestAssert.True(paragraph.Runs.All(run => run.FieldKind is null), "A partial opcode must not publish a dynamic counter.");
            var field = paragraph.FieldReferences.Single();
            TestAssert.Equal(DocxFieldKind.Other, field.Kind);
            TestAssert.Equal(" " + opcode + " ", field.Instruction);
            TestAssert.Equal(2, field.InstructionRunCount);
            TestAssert.True(field.HasCachedResult && field.RendersCachedResult && !field.UsesPlaceholder,
                "Cached results belong to the complete opcode, independently of instruction-run boundaries.");
        }
    }

    public static void DocxUnownedInstructionTextRetainsAuthoredTextAndLinks()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;

            var literal = Render(W + "t");
            var fieldText = Render(W + "instrText");
            TestAssert.Equal("BeforePAGE4729afterREFAnchor!", Compact(fieldText.Text));
            TestAssert.Equal(literal.Text, fieldText.Text);
            TestAssert.Equal(literal.Link, fieldText.Link);

            (string Text, PdfLinkAnnotation Link) Render(XName textElement)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var link = new XElement(W + "hyperlink", new XAttribute(W + "anchor", "Target"),
                    new XElement(W + "r", Text(W + "t", "Before"), Text(textElement, " PAGE ")));
                var sameRun = new XElement(W + "r", Text(W + "t", " after "),
                    Text(textElement, "REF Anchor"), Text(W + "t", "!"));
                var document = Read([link, Run("4729"), sameRun],
                    mode, target: true, diagnosticSink: diagnostics.Add);
                TestAssert.Equal(0, diagnostics.Count);
                TestAssert.Equal(0, document.Paragraphs[0].FieldReferences.Count);
                var pages = new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, null, default)
                    .ToBlockingEnumerable().ToArray();
                TestAssert.Equal(2, pages.Length);
                var annotation = pages[0].Annotations.Single();
                TestAssert.Equal(1, annotation.Destination!.Value.PageIndex);
                return (DocxPageFootnoteNumberingTests.DecodeText(pages[0]), annotation);
            }
        }

        static XElement Text(XName name, string value) => new(name, new XAttribute(XNamespace.Xml + "space", "preserve"), value);
        static string Compact(string text) => string.Concat(text.Where(character => !char.IsWhiteSpace(character)));
    }

    public static void DocxLiteralDeletedInstructionTextFollowsDeletedTextVisibility()
    {
        foreach (var mode in Modes)
        {
            var literal = Render("delText");
            var instruction = Render("delInstrText");
            TestAssert.Equal(mode is OoxPdfDocxMarkupMode.Original or OoxPdfDocxMarkupMode.AllMarkup
                ? "BeforeDeletedwords4729after" : "Before4729after",
                string.Concat(instruction.Text.Where(character => !char.IsWhiteSpace(character))));
            TestAssert.Equal(literal.Text, instruction.Text);
            TestAssert.Equal(literal.Content, instruction.Content);

            (string Text, string Content) Render(string name)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = Read([Run("Before "), Revision("del", 1, RunText(name, "Deleted words ")), Run("4729 after")],
                    mode, diagnosticSink: diagnostics.Add);
                TestAssert.Equal(0, source.Paragraphs[0].FieldReferences.Count);
                TestAssert.Equal(0, diagnostics.Count);
                var page = RenderRevisionPages(source, mode)[0];
                return (DocxPageFootnoteNumberingTests.DecodeText(page), page.Content);
            }
        }
    }

    public static void DocxFieldRevisionCodesSelectViewAndKeepLockedResults()
    {
        foreach (var mode in Modes)
        {
            bool showsDeleted = mode is OoxPdfDocxMarkupMode.Original or OoxPdfDocxMarkupMode.AllMarkup;
            foreach (bool locked in new[] { false, true })
            {
                var deleted = Revision("del", 1, Marker("begin", locked), RunText("delInstrText", " PAGE "),
                    Marker("separate"), RunText("delText", "7811 "), Marker("end"));
                AssertField([deleted], showsDeleted ? DocxFieldKind.Page : null,
                    showsDeleted ? locked ? "7811" : "1" : "", computes: showsDeleted && !locked);
            }

            bool original = mode == OoxPdfDocxMarkupMode.Original;
            var former = Revision("del", 1, RunText("delInstrText", " PA"), RunText("delInstrText", "GE "));
            var current = Revision("ins", 2, RunText("instrText", " NUM"), RunText("instrText", "PAGES "));
            AssertField([Marker("begin"), former, current, Marker("separate"), Run("7811 "), Marker("end")],
                original ? DocxFieldKind.Page : DocxFieldKind.NumPages, original ? "1" : "2", computes: true);
            AssertField([Marker("begin"), former, current, Marker("end")],
                original ? DocxFieldKind.Page : DocxFieldKind.NumPages, original ? "1" : "2", computes: true);

            void AssertField(XElement[] contents, DocxFieldKind? expected, string visibleResult, bool computes)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = Read([Run("Before "), .. contents, Run(" 4729 after")], mode,
                    target: true, diagnosticSink: diagnostics.Add);
                TestAssert.Equal(0, diagnostics.Count);
                var fields = source.Paragraphs[0].FieldReferences;
                if (expected.HasValue)
                {
                    var field = fields.Single();
                    TestAssert.Equal(expected.Value, field.Kind);
                    TestAssert.Equal(computes, field.UsesPlaceholder);
                }
                else
                {
                    TestAssert.Equal(0, fields.Count);
                }
                PdfPage[] pages = RenderRevisionPages(source, mode);
                TestAssert.Equal(2, pages.Length);
                string actual = string.Concat(DocxPageFootnoteNumberingTests.DecodeText(pages[0]).Where(c => !char.IsWhiteSpace(c)));
                TestAssert.Equal("Before" + visibleResult + "4729after", actual);
            }
        }

        static XElement Marker(string kind, bool locked = false) => new(W + "r",
            new XElement(W + "fldChar", new XAttribute(W + "fldCharType", kind),
                locked ? new XAttribute(W + "fldLock", "1") : null));
    }

    private static PdfPage[] RenderRevisionPages(DocxDocument document, OoxPdfDocxMarkupMode mode)
    {
        var geometry = mode == OoxPdfDocxMarkupMode.AllMarkup
            ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
            : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
        return new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
            .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
    }

    private static XElement Revision(string kind, int id, params XElement[] runs) =>
        new(W + kind, new XAttribute(W + "id", id), new XAttribute(W + "author", "Reviewer"), runs);

    private static XElement RunText(string kind, string value) =>
        new(W + "r", new XElement(W + kind, new XAttribute(XNamespace.Xml + "space", "preserve"), value));

    public static void DocxFieldInstructionBoundariesConfirmRealCountersAndKeepFollowingNumbers()
    {
        foreach (var mode in Modes)
        foreach (string opcode in new[] { "PAGE", "NUMPAGES" })
        foreach (bool separate in new[] { true, false })
        {
            var source = Field(opcode.Select(character => character.ToString()).ToArray(), separate ? "9" : null, separate);
            var paragraph = Read([.. source, Run(" 42")], mode).Paragraphs.Single();
            TestAssert.Equal("{" + opcode + "} 42", string.Concat(paragraph.Runs.Select(run => run.Text)));
            TestAssert.Equal(opcode == "PAGE" ? DocxFieldKind.Page : DocxFieldKind.NumPages, paragraph.Runs[0].FieldKind!.Value);
            var field = paragraph.FieldReferences.Single();
            TestAssert.True(field.UsesPlaceholder && !field.RendersCachedResult, "A completed real counter retains dynamic substitution.");
            TestAssert.Equal(opcode.Length, field.InstructionRunCount);
            TestAssert.Equal(separate, field.HasSeparate);
            TestAssert.Equal(separate, field.HasCachedResult);
        }
    }

    public static void DocxFieldInstructionRequiresCompleteNameAndKeepsSwitches()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in Modes)
        {
            DocxDocument document = Read([
                new XElement(W + "fldSimple", new XAttribute(W + "instr", " PAGE2 "), Run("Simple cache")),
                Run(" 42 "),
                .. Field([" NUMPAGES", "_ARCHIVE "], "Complex cache"),
                Run(" 73 "),
                new XElement(W + "fldSimple", new XAttribute(W + "instr", @" PAGE\* MERGEFORMAT "), Run("29")),
                Run(" / "),
                .. Field([" NUMPAGES", @" \* MERGEFORMAT "], "87")
            ], mode);
            var fields = document.Paragraphs.Single().FieldReferences;
            var stored = fields.Where(field => field.Kind == DocxFieldKind.Other).ToArray();
            TestAssert.Equal(2, stored.Length);
            TestAssert.True(stored.All(field => field.HasCachedResult && field.RendersCachedResult && !field.UsesPlaceholder),
                "Unknown complete names retain their stored result.");
            TestAssert.True(fields.Where(field => field.UsesPlaceholder).Select(field => field.Kind)
                .SequenceEqual([DocxFieldKind.Page, DocxFieldKind.NumPages]),
                "A formatting switch still delimits a recognized counter.");

            var geometry = mode == OoxPdfDocxMarkupMode.AllMarkup
                ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
            var page = new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, null, default)
                .ToBlockingEnumerable().Single();
            string actual = string.Concat(DocxPageFootnoteNumberingTests.DecodeText(page)
                .Where(character => !char.IsWhiteSpace(character)));
            TestAssert.Equal("Simplecache42Complexcache731/1", actual);
        }
    }

    public static void DocxFieldInstructionSplittingKeepsOrderedMathAndLinks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool split in new[] { false, true })
        {
            var code = split ? new[] { " PAGE", "REF Target " } : new[] { " PAGEREF Target " };
            var link = new XElement(W + "hyperlink", new XAttribute(W + "anchor", "Target"), Field(code, "2"));
            var math = new XElement(M + "oMath", new XElement(M + "r", new XElement(M + "t", "x")));
            var document = Read([Run("Reference "), link, Run(" end "), math], mode, target: true);
            var paragraph = document.Paragraphs[0];
            TestAssert.Equal("Reference 2 end ", string.Concat(paragraph.Runs.Select(run => run.Text)));
            TestAssert.Equal(1, paragraph.Equations.Count);
            TestAssert.True(paragraph.InlineContent is not null && paragraph.Hyperlinks.Count == 1,
                "Cached field results retain ordered inline source and hyperlink ownership.");
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, geometry)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            string text = string.Concat(pages.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true))
                .Select(show => show.Text));
            TestAssert.Contains("Reference2endx", string.Concat(text.Normalize(NormalizationForm.FormKC)
                .Where(character => !char.IsWhiteSpace(character))));
            TestAssert.True(pages[0].Annotations.Any(annotation => annotation.Destination?.PageIndex == 1),
                "The cached cross-reference retains its internal link.");
        }
    }

    public static void DocxSimpleBookmarkFieldPreservesCellLinkAndAdjacentMath() => CheckBookmarkFieldEncoding(complex: false);

    public static void DocxComplexBookmarkFieldPreservesCellLinkAndAdjacentMath() => CheckBookmarkFieldEncoding(complex: true);

    public static void DocxRefHyperlinkSwitchPreservesCachedCellResultAndDestination()
    {
        const string fixture = "CompositionProbes/math-fields-simple-cell";
        const string north = "CacheNorth";
        const string south = "CacheSouth";
        const string ordinaryCode = " REF CacheNorth ";
        const string linkCode = @" REF CacheNorth \h ";
        const string formattedLinkCode = @" REF CacheNorth \h \* MERGEFORMAT ";
        const string leadingFormatLinkCode = " ref CacheNorth \\*\tmergeformat \\H ";
        const string characterFormattedLinkCode = @" REF CacheNorth \h \* CHARFORMAT ";
        const string leadingCharacterFormatLinkCode = " ref CacheNorth \\*\tcharformat \\H ";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);

        var ordinary = Render(ordinaryCode);
        var explicitLink = Render(ordinaryCode, existingAnchor: north);
        var outer = Render(ordinaryCode, existingAnchor: south);
        var expected = explicitLink.Page.Annotations.Single();
        TestAssert.True(expected.Destination is { PageIndex: 0 }, "The direct control links to the North paragraph start.");
        TestAssert.True(expected != outer.Page.Annotations.Single(), "The outer hyperlink owns a different bookmark.");
        TestAssert.Equal(0, ordinary.Page.Annotations.Count);
        foreach (bool complex in new[] { false, true })
        {
            foreach (string instruction in new[] { linkCode, formattedLinkCode, leadingFormatLinkCode,
                characterFormattedLinkCode, leadingCharacterFormatLinkCode })
            {
                var linkedField = Render(instruction, complex: complex);
                TestAssert.Equal(expected, linkedField.Page.Annotations.Single());
                AssertSamePaint(linkedField);
            }

            foreach (string instruction in new[] { formattedLinkCode, characterFormattedLinkCode })
            {
                var insideOuterLink = Render(instruction, existingAnchor: south, complex: complex);
                TestAssert.Equal(outer.Page.Annotations.Single(), insideOuterLink.Page.Annotations.Single());
                AssertSamePaint(insideOuterLink);
            }

            foreach (var fallback in new[]
            {
                Render(@" REF CacheNorth \h \x ", complex: complex),
                Render(@" REF CacheNorth \* MERGEFORMAT ", complex: complex),
                Render(@" REF CacheNorth \* CHARFORMAT ", complex: complex),
                Render(@" REF CacheNorth \h \h \* MERGEFORMAT ", complex: complex),
                Render(@" REF CacheNorth \* MERGEFORMAT \h \* MERGEFORMAT ", complex: complex),
                Render(@" REF CacheNorth \* CHARFORMAT \h \* CHARFORMAT ", complex: complex),
                Render(@" REF CacheNorth \* MERGEFORMAT \h \* CHARFORMAT ", complex: complex),
                Render(@" REF CacheNorth \h \* CHARFORMATX ", complex: complex),
                Render(@" REF MissingBookmark \h ", complex: complex),
                Render(linkCode, nestedInField: true, complex: complex),
            })
            {
                TestAssert.Equal(0, fallback.Page.Annotations.Count);
                AssertSamePaint(fallback);
            }
        }

        var nonTextResult = Render(linkCode, complex: true, nonTextResult: true);
        TestAssert.Equal(0, nonTextResult.Page.Annotations.Count);
        TestAssert.Equal("ratetimeratetime", ReadMath(nonTextResult.Page));

        string visible = DocxPageFootnoteNumberingTests.DecodeText(ordinary.Page).Normalize(NormalizationForm.FormKC);
        TestAssert.Equal(2, visible.Split("North", StringSplitOptions.None).Length - 1);
        TestAssert.Equal(2, visible.Split("South", StringSplitOptions.None).Length - 1);
        TestAssert.Equal("ratetimeratetime", ReadMath(ordinary.Page));
        AssertSamePaint(explicitLink);
        AssertSamePaint(outer);

        const string pageRef = " PAGEREF CacheNorth ";
        const string linkedPageRef = @" PAGEREF CacheNorth \h ";
        const string savedPage = "47";
        var plainPageRef = Render(pageRef, savedResult: savedPage);
        var directPageRef = Render(pageRef, existingAnchor: north, savedResult: savedPage);
        var outerPageRef = Render(pageRef, existingAnchor: south, savedResult: savedPage);
        TestAssert.Equal(0, plainPageRef.Page.Annotations.Count);
        TestAssert.Contains(savedPage, DocxPageFootnoteNumberingTests.DecodeText(plainPageRef.Page));
        var expectedPageLink = directPageRef.Page.Annotations.Single();
        var expectedOuterLink = outerPageRef.Page.Annotations.Single();
        TestAssert.True(expectedPageLink.Destination is { PageIndex: 0 } && expectedPageLink != expectedOuterLink,
            "The saved folio differs from the physical page, and the enclosing link owns a different bookmark.");
        foreach (bool complex in new[] { false, true })
        {
            foreach (string instruction in new[] { linkedPageRef, @" PAGEREF CacheNorth \h \* CHARFORMAT ",
                @" PAGEREF CacheNorth \* CHARFORMAT \h " })
            {
                var linked = Render(instruction, complex: complex, savedResult: savedPage);
                TestAssert.Equal(expectedPageLink, linked.Page.Annotations.Single());
                AssertSamePaint(linked, plainPageRef);
            }

            var enclosed = Render(linkedPageRef, existingAnchor: south, complex: complex, savedResult: savedPage);
            TestAssert.Equal(expectedOuterLink, enclosed.Page.Annotations.Single());
            AssertSamePaint(enclosed, plainPageRef);

            var invalid = Render(@" PAGEREF CacheNorth \h \x ", complex: complex, savedResult: savedPage);
            TestAssert.Equal(0, invalid.Page.Annotations.Count);
            AssertSamePaint(invalid, plainPageRef);
        }
        var plainComplexPageRef = Render(pageRef, complex: true, savedResult: savedPage);
        TestAssert.Equal(0, plainComplexPageRef.Page.Annotations.Count);
        AssertSamePaint(plainComplexPageRef, plainPageRef);

        const string savedPosition = "above";
        var plainPosition = Render(ordinaryCode, savedResult: savedPosition);
        var directPosition = Render(ordinaryCode, existingAnchor: north, savedResult: savedPosition);
        var expectedPositionLink = directPosition.Page.Annotations.Single();
        TestAssert.True(expectedPositionLink.Destination is { PageIndex: 0 },
            "The direct control links the saved position text to the source bookmark on page 1.");
        TestAssert.Contains(savedPosition, DocxPageFootnoteNumberingTests.DecodeText(plainPosition.Page));
        TestAssert.Equal("ratetimeratetime", ReadMath(plainPosition.Page));
        AssertSamePaint(directPosition, plainPosition);
        foreach (string opcode in new[] { "REF", "PAGEREF" })
        {
            string instruction = $" {opcode} {north} ";
            var simplePosition = Render(instruction + @"\h \p ", savedResult: savedPosition);
            var complexPosition = Render(instruction + @"\P \H ", complex: true, savedResult: savedPosition);
            foreach (var linked in new[] { simplePosition, complexPosition })
            {
                TestAssert.Equal(expectedPositionLink, linked.Page.Annotations.Single());
                AssertSamePaint(linked, plainPosition);
            }

            var noLinkSwitch = Render(instruction + @"\p ", savedResult: savedPosition);
            var duplicatePositionSwitch = Render(instruction + @"\p \h \P ", complex: true, savedResult: savedPosition);
            foreach (var fallback in new[] { noLinkSwitch, duplicatePositionSwitch })
            {
                TestAssert.Equal(0, fallback.Page.Annotations.Count);
                AssertSamePaint(fallback, plainPosition);
            }
        }

        static string ReadMath(PdfPage page) => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).Select(show => show.Text))
            .Normalize(NormalizationForm.FormKC);

        void AssertSamePaint((PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) actual,
            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics)? baseline = null)
        {
            var expectedPaint = baseline ?? ordinary;
            TestAssert.Equal(expectedPaint.Page.Content, actual.Page.Content);
            TestAssert.True(expectedPaint.Diagnostics.SequenceEqual(actual.Diagnostics),
                "Bookmark navigation preserves the diagnostic disposition of the saved text and nearby equations.");
        }

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string instruction, string? existingAnchor = null,
            bool nestedInField = false, bool complex = false, bool nonTextResult = false, string? savedResult = null)
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (source, word, math) =>
            {
                var field = source.Descendants(word + "fldSimple")
                    .Single(item => (string?)item.Attribute(word + "instr") == ordinaryCode);
                field.SetAttributeValue(word + "instr", instruction);
                if (savedResult is not null)
                    field.Descendants(word + "t").Single().Value = savedResult;
                XElement[] nodes = [field];
                if (complex)
                {
                    var markers = Field([instruction], cached: null).ToArray();
                    var result = field.Elements().Select(run => new XElement(run)).ToList();
                    if (nonTextResult)
                    {
                        var equation = field.ElementsAfterSelf(math + "oMath").First();
                        equation.Remove();
                        result.Add(equation);
                    }
                    nodes = [.. markers[..^1], .. result, markers[^1]];
                }
                if (existingAnchor is not null)
                    field.ReplaceWith(new XElement(word + "hyperlink", new XAttribute(word + "anchor", existingAnchor), nodes));
                else if (nestedInField)
                    field.ReplaceWith(new XElement(word + "fldSimple", new XAttribute(word + "instr", ordinaryCode), nodes));
                else if (complex)
                    field.ReplaceWith(nodes);
            }, diagnosticSink: diagnostics.Add);
            return (renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single(), diagnostics);
        }
    }

    public static void DocxPackedComplexBookmarkFieldOwnsOnlyCompleteCellLabelRun()
    {
        const string fixture = "CompositionProbes/math-authored-row-linked-prose-cell";
        const string bookmark = "RowCalculation";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);

        var split = Render(false, false);
        var expectedLink = split.Annotations.Single();
        TestAssert.True(expectedLink.Destination is not null, "The split field must link to the calculation bookmark.");
        foreach (var (packStart, packEnd) in new[] { (true, false), (false, true), (true, true) })
        {
            var packed = Render(packStart, packEnd);
            TestAssert.Equal(split.Content, packed.Content);
            TestAssert.Equal(expectedLink, packed.Annotations.Single());
        }

        const string prefix = "Outside prefix ";
        const string suffix = " outside suffix";
        AssertOutsideTextStaysUnlinked(Render(true, false, prefix: prefix), prefix);
        AssertOutsideTextStaysUnlinked(Render(false, true, suffix: suffix), suffix);

        PdfPage Render(bool packStart, bool packEnd, string? prefix = null, string? suffix = null)
        {
            var source = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var link = xml.Descendants(w + "hyperlink").Single(item => (string?)item.Attribute(w + "anchor") == bookmark);
                var label = new XElement(link.Elements(w + "r").Single());
                var markers = Field([" HYPERL", "INK \\l \"RowCalculation\" "], cached: null).ToArray();
                if (packStart) label.Element(w + "t")!.AddBeforeSelf(markers[^2].Elements());
                if (packEnd) label.Add(markers[^1].Elements());
                if (prefix is not null) label.Element(w + "fldChar")!.AddBeforeSelf(Run(prefix).Elements());
                if (suffix is not null) label.Add(Run(suffix).Elements());
                link.ReplaceWith(markers[..^2], packStart ? null : markers[^2], label, packEnd ? null : markers[^1]);
            });
            return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
        }

        static void AssertOutsideTextStaysUnlinked(PdfPage page, string outsideText)
        {
            string text = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Select(show => show.Text));
            TestAssert.Contains(outsideText.Trim(), text);
            TestAssert.Contains("Reference row.", text);
            TestAssert.Equal(0, page.Annotations.Count);
        }
    }

    private static void CheckBookmarkFieldEncoding(bool complex)
    {
        const string fixture = "CompositionProbes/math-authored-row-linked-prose-cell";
        const string bookmark = "RowCalculation";
        const string bookmarkCode = " HYPERLINK \\l \"RowCalculation\" ";
        const string address = "https://example.org/other.docx";
        const string externalCode = " HYPERLINK \"" + address + "\" ";
        const string externalBookmark = "\\l \"RowCalculation\" ";
        const string screenTip = "\\o \"Open the calculation\" ";
        const string targetFrame = "\\t \"_blank\" ";
        const string mergeFormat = "\\* MERGEFORMAT ";
        const string charFormat = "\\* CHARFORMAT ";
        (string Instruction, bool Links, bool Closed)[] encodingControls = complex
            ? [(bookmarkCode, false, false)]
            : [(" hyperlink \"\" \\L RowCalculation ", true, true)];
        (string Instruction, bool Links, bool Closed)[] cases =
        [
            (bookmarkCode, true, true),
            (bookmarkCode + screenTip, true, true),
            (bookmarkCode + targetFrame, true, true),
            (" HYPERLINK \\T \"_self\" \\l \"RowCalculation\" ", true, true),
            (bookmarkCode + "\\n", true, true),
            (" HYPERLINK \\N \\l \"RowCalculation\" ", true, true),
            (bookmarkCode + screenTip + targetFrame + mergeFormat, true, true),
            (bookmarkCode + mergeFormat, true, true),
            (" HYPERLINK \\*\tmergeformat " + screenTip + "\\l \"RowCalculation\" ", true, true),
            (bookmarkCode + charFormat, true, true),
            (" HYPERLINK \\*\tcharformat " + screenTip + "\\l \"RowCalculation\" ", true, true),
            (" hyperlink \"\" \\L RowCalculation \\O \"Open the calculation\" ", true, true),
            (" hyperlink \"\" \\O \"Open the calculation\" \\L RowCalculation ", true, true),
            (" HYPERLINK " + screenTip + "\\l \"RowCalculation\" ", true, true),
            (bookmarkCode + screenTip + screenTip, false, true),
            (" HYPERLINK " + screenTip + "\\l \"RowCalculation\" " + screenTip, false, true),
            (" HYPERLINK " + screenTip + "\\l \"RowCalculation\" \\l \"Other\" ", false, true),
            (" HYPERLINK " + screenTip, false, true),
            (bookmarkCode + "\\o \"Incomplete tip ", false, true),
            (bookmarkCode + targetFrame + targetFrame, false, true),
            (bookmarkCode + "\\n \\N", false, true),
            (bookmarkCode + "\\n " + targetFrame, false, true),
            (bookmarkCode + targetFrame + "\\n", false, true),
            (bookmarkCode + "\\n \"_blank\"", false, true),
            (" HYPERLINK \\n\\l \"RowCalculation\" ", false, true),
            (bookmarkCode + "\\t ", false, true),
            (bookmarkCode + "\\t \"\" ", false, true),
            (bookmarkCode + mergeFormat + mergeFormat, false, true),
            (bookmarkCode + charFormat + charFormat, false, true),
            (bookmarkCode + mergeFormat + charFormat, false, true),
            (bookmarkCode + "\\* \"MERGEFORMAT\" ", false, true),
            (bookmarkCode + "\\* MERGEFORMATX ", false, true),
            (" HYPERLINK \"other.docx\" " + externalBookmark, false, true),
            (" HYPERLINK \"file:///reports/other.docx\" " + externalBookmark, false, true),
            (" HYPERLINK \"https://example.org/bad address\" " + externalBookmark, false, true),
            (externalCode + externalBookmark + externalBookmark, false, true),
            .. encodingControls
        ];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, geometry);
            var baseline = Render(null);
            var expected = baseline.Page.Annotations.Single();
            TestAssert.True(expected.Destination is not null, "The authored hyperlink must resolve to the calculation bookmark.");
            string equation = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(baseline.Page,
                usePageCoordinates: true, honorActualText: false,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).Select(show => show.Text))
                .Normalize(NormalizationForm.FormKC);
            TestAssert.Equal("x+2y", equation);

            foreach (var (instruction, links, closed) in cases)
            {
                var result = Render(instruction, closed);
                var owner = DocxBlockTraversal.EnumerateBodyParagraphs(result.Source.BodyElements)
                    .Single(paragraph => paragraph.FieldReferences.Count != 0);
                var field = owner.FieldReferences.Single();
                TestAssert.Equal(instruction, field.Instruction);
                TestAssert.True(field.RendersCachedResult && !field.UsesPlaceholder,
                    "The bookmark field keeps its cached text and source metadata.");
                TestAssert.Equal(baseline.Page.Content, result.Page.Content);
                TestAssert.True(baseline.Diagnostics.SequenceEqual(result.Diagnostics), "Changing only the link owner keeps its diagnostics.");
                if (links) TestAssert.Equal(expected, result.Page.Annotations.Single());
                else TestAssert.Equal(0, result.Page.Annotations.Count);
            }

            foreach (var (instruction, uri) in new[]
            {
                (externalCode, address),
                (" HYPERLINK " + address + " ", address),
                (externalCode + externalBookmark, address + "#RowCalculation"),
                (externalCode + externalBookmark + screenTip + targetFrame + mergeFormat, address + "#RowCalculation"),
                (externalCode + externalBookmark + charFormat, address + "#RowCalculation"),
            })
            {
                var result = Render(instruction);
                TestAssert.Equal(baseline.Page.Content, result.Page.Content);
                TestAssert.Equal(PdfLinkAnnotation.ToUri(expected.X, expected.Y, expected.Width, expected.Height, uri),
                    result.Page.Annotations.Single());
                TestAssert.True(baseline.Diagnostics.SequenceEqual(result.Diagnostics),
                    "The field preserves the cached label and its diagnostic context.");
            }

            const string missingBookmark = "\\l \"NotAnInternalBookmark\" ";
            foreach (string instruction in new[] { " HYPERLINK " + screenTip + missingBookmark,
                " HYPERLINK " + missingBookmark + screenTip, externalCode })
            {
                var nested = Render(instruction, preserveOuterLink: true);
                TestAssert.Equal(baseline.Page.Content, nested.Page.Content);
                TestAssert.Equal(expected, nested.Page.Annotations.Single());
                TestAssert.True(baseline.Diagnostics.SequenceEqual(nested.Diagnostics), "The explicit link owns its cached label.");
            }

            (DocxDocument Source, PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string? instruction,
                bool closed = true, bool preserveOuterLink = false)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, instruction is null ? null : (xml, w, _) =>
                {
                    var link = xml.Descendants(w + "hyperlink").Single(item => (string?)item.Attribute(w + "anchor") == bookmark);
                    var content = link.Nodes().ToArray();
                    Action<object?[]> replace = preserveOuterLink ? link.ReplaceNodes : link.ReplaceWith;
                    if (complex)
                    {
                        var markers = Field([instruction[..7], instruction[7..]], cached: null).ToArray();
                        replace([markers[..^1], content, closed ? markers[^1] : null]);
                    }
                    else replace([new XElement(w + "fldSimple", new XAttribute(w + "instr", instruction), content)]);
                }, diagnosticSink: diagnostics.Add);
                return (source, renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single(), diagnostics);
            }
        }
    }

    public static void DocxFieldInstructionUnclosedCountersKeepOrderedSourceFallback()
    {
        var math = new XElement(M + "oMath", new XElement(M + "r", new XElement(M + "t", "x")));
        var unclosed = Read([math, .. Field(["PAGE"], null, separate: false, end: false)],
            OoxPdfDocxMarkupMode.Final).Paragraphs.Single();
        TestAssert.True(unclosed.Runs.All(run => run.Text.Length == 0), "Unclosed code must not synthesize a counter.");
        TestAssert.Equal(1, unclosed.Equations.Count);
        TestAssert.Equal(0, unclosed.FieldReferences.Count);

        var closed = Read([new XElement(math), .. Field(["PAGE"], null, separate: false)],
            OoxPdfDocxMarkupMode.Final).Paragraphs.Single();
        TestAssert.Equal("{PAGE}", closed.Runs.Single().Text);
        TestAssert.True(closed.InlineContent?.OfType<DocxInlineText>().Any(item => item.Run.FieldKind == DocxFieldKind.Page) == true,
            "A matching end must publish the late counter run into ordered source.");
        TestAssert.True(closed.FieldReferences.Single().UsesPlaceholder, "The closed field retains its dynamic identity.");
    }

    public static void DocxFieldInstructionSplitNumericSwitchKeepsPublishedOwner()
    {
        foreach (var mode in Modes)
        {
            foreach (var (switchText, locked, expected) in new[]
            {
                (@"\* roman", false, "iv"),
                (@"\* ROMAN", false, "IV"),
                ("\\* \"roman\"", false, "iv"),
                ("\\* \"ROMAN\"", false, "IV"),
                ("\\* \"ROMAN", false, "4"),
                ("\\* \"ROMAN\" \\* roman", false, "4"),
                ("\\* \"ROMAN\"", true, "stored"),
                (@"\* Roman", false, "IV"),
                (@"\* rOmAn", false, "4"),
                (@"\* ROMAN \* roman", false, "4"),
                (@"\* ROMAN \* Ordinal", false, "4"),
                (@"\* ROMAN", true, "stored"),
                (@"\* ALPHABETIC", false, "D"),
                (@"\* alphabetic", false, "d"),
                (@"\* ArabicDash", false, "- 4 -"),
                (@"\* ArabicDash", true, "stored")
            })
                Check(mode, @"\* MERGEFORMAT", switchText, locked, expected);

            Check(mode, @"\* CHARFORMAT", @"\* ROMAN", false, "IV");
            Check(mode, @"\* roman", @"\* Charformat", false, "iv");
            Check(mode, @"\* CHARFORMAT", @"\* ROMAN \* charformat", false, "4");
            Check(mode, @"\* MERGEFORMAT", @"\* ROMAN \* CHARFORMAT", false, "4");
            Check(mode, @"\* CHARFORMAT", @"\* ROMAN", true, "stored");
        }

        static void Check(OoxPdfDocxMarkupMode mode, string firstSwitch, string remainingSwitches, bool locked, string expected)
        {
            var field = Field([" PAGE ", firstSwitch + " ", remainingSwitches + " "], "stored").ToArray();
            if (locked) field[0].Element(W + "fldChar")!.SetAttributeValue(W + "fldLock", "true");
            var source = Read([Run("Before "), .. field,
                new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page"))), Run("After")], mode);
            var paragraph = source.Paragraphs.First();
            var run = paragraph.Runs.Single(item => item.Text == (locked ? "stored" : "{PAGE}"));
            TestAssert.Equal(expected, DocxFieldText.Resolve(run, run.Text, new DocxPageNumber(1, 3), null));
            var reference = paragraph.FieldReferences.Single();
            TestAssert.Equal(!locked, reference.UsesPlaceholder);
            TestAssert.Equal(locked, reference.RendersCachedResult);
            TestAssert.Equal("After", string.Concat(source.Paragraphs.Last().Runs.Select(item => item.Text)));
        }
    }

    public static void DocxFieldInstructionAlphabeticTotalRepeatsLettersAfterZ()
    {
        foreach (var (instruction, expected) in new[]
        {
            (@"NUMPAGES \* ALPHABETIC", "BB"),
            (@"NUMPAGES \* alphabetic", "bb"),
            (@"NUMPAGES \* alphabetic \* CHARFORMAT", "bb")
        })
        {
            var field = new XElement(W + "fldSimple", new XAttribute(W + "instr", instruction), Run("stored"));
            var run = Read([field], OoxPdfDocxMarkupMode.Final).Paragraphs.Single().Runs.Single();
            TestAssert.Equal(DocxFieldKind.NumPages, run.FieldKind);
            TestAssert.Equal(expected, DocxFieldText.Resolve(run, run.Text, null, 28));
        }
    }

    private static IEnumerable<XElement> Field(string[] instruction, string? cached, bool separate = true, bool end = true)
    {
        yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "begin")));
        foreach (string part in instruction)
            yield return new XElement(W + "r", new XElement(W + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), part));
        if (separate)
            yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "separate")));
        if (cached is not null) yield return Run(cached);
        if (end) yield return new XElement(W + "r", new XElement(W + "fldChar", new XAttribute(W + "fldCharType", "end")));
    }

    private static DocxDocument Read(XElement[] content, OoxPdfDocxMarkupMode mode, bool target = false,
        Action<OoxPdfDiagnostic>? diagnosticSink = null)
    {
        var body = new XElement(W + "body", new XElement(W + "p", content));
        if (target) body.Add(new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "pageBreakBefore")),
            new XElement(W + "bookmarkStart", new XAttribute(W + "id", "1"), new XAttribute(W + "name", "Target")),
            Run("Target"), new XElement(W + "bookmarkEnd", new XAttribute(W + "id", "1"))));
        body.Add(new XElement(W + "sectPr", new XElement(W + "pgSz", new XAttribute(W + "w", 12240), new XAttribute(W + "h", 15840))));
        string path = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>",
            ["_rels/.rels"] = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"main\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
            ["word/document.xml"] = new XElement(W + "document", body).ToString()
        });
        using FileStream input = File.OpenRead(path);
        return new DocxReader().Read(OoxPackage.Open(input, CancellationToken.None), diagnosticSink, CancellationToken.None, mode);
    }

    private static XElement Run(string text) => new(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
    private static readonly OoxPdfDocxMarkupMode[] Modes = Enum.GetValues<OoxPdfDocxMarkupMode>();
}
