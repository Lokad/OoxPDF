# Rendering scope

Lokad.OoxPdf renders static DOCX and PPTX content. Support is bounded by the rules
below; it does not imply complete Office compatibility. Diagnostics identify many
fallbacks, but visible content and geometry must also be checked independently.

## Input and PDF output

- Reads OOXML ZIP relationships, content types, themes and supported markup-
  compatibility alternatives with bounded archive/XML/image/font processing.
- Supports ordinary Transitional DOCX/PPTX. Common Strict DOCX content uses the
  existing pipeline with `OOXML_STRICT_DIALECT` / Partial; Strict PPTX is unsupported.
- Produces deterministic PDF 1.7 with embedded/subset TrueType fonts, Unicode maps,
  raster pictures, supported vector paint, transparency and hyperlink annotations.
- Does not produce tagged PDF, PDF/A or PDF/UA, document outlines, interactive
  forms, scripts, encryption or embedded source files. See [architecture](Architecture.md).

## DOCX

| Area | Supported surface | Important limits |
|---|---|---|
| Text | Paragraph/run styles, common formatting, tab positioning, Latin wrapping, alignment, spacing, lists and supported fonts. An explicit `w:cs` on a text run selects its complex-script face, weight, slant and size. | Absolute alignment tabs fall back to a space. Phonetic guides retain base text and omit the pronunciation annotation. Both fallbacks emit warnings. Tab leaders and bar tab decorations are omitted. General complex-script shaping is unsupported. Word typography remains approximate. |
| Lists | Decimal/padded decimal, Roman 1–3999, Latin letters, referenced-level formats, overrides, legal decimal references, suppressed markers and Word's abstract-level and section restart rules | Unknown formats use decimal fallback. Locale alphabets are unqualified. |
| Pagination | Page/column breaks, section frames, supported keep/widow rules, repeated table headers and page fields | Compatible sections can share a page across a column start when their grids and page-level settings agree. A page-relative, nonwrapping picture after a later authored page start can preserve this placement. Other mixed sections, oversized/fragmented content and complex page ownership retain restrictions. |
| Tables | Fixed grids, supported widths, merges, borders, padding, vertical alignment, nested tables and mixed cell content. Page break before on the opening paragraph of a body row's first cell starts that row on a new page. Eligible automatic-height rows can continue at measured boundaries while keeping complete equation lines and fitting child tables intact. | Automatic sizing is approximate. Explicit widths can extend past the page edge and be cropped. Exact heights keep their clips, and complex rows have limited fragmentation. Unmatched vertical-merge continuations render as ordinary cells. |
| Pictures and boxes | Inline and anchored pictures and text boxes with supported positioning, transforms and clipping. Measured body, cell, header and footer lines can position eligible no-wrap drawings. Rectangular side exclusions support eligible line-anchored body pictures. Complete rows can combine body and cell exclusions in scaled Review. | Wrap that changes anchor ownership and some fragmented rows use fallback placement. Clear cell pictures can use an approximation. Nested inline boxes remain limited. |
| Stories | Section-selected headers/footers, footnotes/endnotes, supported fields and navigation | Note continuation/numbering eligibility is restricted; general note-row fragmentation is unsupported. |
| Review | Final, Original, SimpleMarkup and AllMarkup, supported revisions, comment indicators and balloons | Word print fitting, mixed balloon collision and custom-paper Review placement remain approximate. |
| Navigation | External links and supported bookmark/note targets using placed content, including body-level bookmarks around paragraphs and tables | Some unplaced or fragmented owners remain unsupported. |

Comment text wraps in preserved and reserved margins when space permits.
Crowded margins use compact previews and overflow summaries.

Supported inline text, equations and pictures retain source order through body,
table and supported static-story containers. Bookmarks, links and supported
revision metadata preserve their owners. Eligible header and footer paragraphs
with automatic line spacing share the same-style contextual spacing rule.
Inline bidirectional embeddings and
overrides retain supported children in source order with an approximation warning,
including when Word writes the wrapper inside an equation.
An authored complex-script theme can supply the font for its script slot.
Across style levels, later face and theme declarations take precedence in the
same font slot. Unavailable theme faces retain the existing font fallback.
Run colors resolve declared Word theme slots through the document's color map.
Theme tints, shades and unresolved slots use the saved literal color.
A direct numbering-style reference with a matching definition link reuses the
definition’s list format and keeps the referring list’s overrides.
External picture clicks can use the drawing frame or the selected picture's
nonvisual properties. Click regions follow the supported painted frame.
Stretched DrawingML pictures map their source crop into the authored fill
rectangle and clip paint to the picture frame. Rectangular drawings accept a
solid sRGB, scRGB, preset, HSL or document theme backing with opacity independent
of the image.
Solid paragraph shading uses its explicit foreground color.
Simple inline VML shapes and rectangles can display a stored picture. Grouped
VML rectangles and authored outlines on rectangles use the unsupported fallback.
Unrotated rectangular DrawingML text boxes support direct solid backing and opacity.
Inline text boxes can also stretch an authored picture behind their text.
An explicitly unpainted text box outline contributes no inset.
Paragraph-relative drawings follow the first placed fragment across page and
column breaks. A standalone display equation can own a floating picture.
Supported page-owned anchors can align inside or outside their page, margin or
column frame according to physical page parity.
The wrapping element's valid distances override the anchor's distances. Rectangular
wrap bounds include authored effect extents.
Other combinations of supported objects can still have layout limitations.

Table-wide center and right alignment use the owning container for ordinary
left-to-right tables. Direct properties override table styles, including
cell borders authored as `start` or `end`. Mixed row alignment, joined table
fragments and right-to-left table layout remain approximate.
A single effective conditional vertical alignment applies across its table row.
Direct cell alignment takes precedence. Conflicting conditions resolve per cell.
Conditional cell margins also apply across their row when the selected styles
agree for that side. Direct margins take precedence, including explicit zero.
Competing conditional values fall back to the row's existing margin for that side.
An agreed conditional no-wrap flag applies across its row. Cell flags take
precedence, and conflicting conditional flags resolve per cell.
The first row's width exception sets the table's preferred width. A zero
preferred width uses automatic sizing.
Standalone tables also apply the first row's indent and fixed-layout exceptions
to the whole grid.
Horizontal cell spacing follows the row properties, then the table-property
exception, then the table or style default. Vertical spacing and the exact
border interactions remain approximate.
An authored row height without a rule is a minimum height.
Eligible exact- and minimum-height body rows taller than a fresh page can
continue across pages under their authored height rule. An unsplittable
exact row can extend below the PDF page, and the converter reports text
emitted past that edge.
In an ordinary unmerged cell, direct `w:hideMark` suppresses the empty
final line and preserves preceding text and spacing, cell padding, and row
heights. Empty locked page counters and nonpainting clear paragraph shading
preserve the empty-marker layout in a supported hidden end marker or terminal
mark after a nested table. A bookmark follows the cell's insertion point,
including in a split row.
On a continuation, a fitting unsplittable body row can take precedence over a
repeated heading when there is room for the row alone.
Unequal sections use their explicit column widths and gaps. A fitting
unsplittable row can skip a narrower column when its content exceeds that
column's frame. A measured split row continues in columns that preserve its
grid widths. Reflow of one row across different widths remains unsupported.
In stable single-column sections, measured split rows account for the selected
header and footer on each continuation page.
Within eligible automatic-height rows, tall child tables can continue between
individually measured rows that fit the page, including rows with solid borders.
Nested headings render once in source order. Fitting groups of child rows stay
together when linked by a keep or vertical merge. Oversized keeps start on a
fresh page and continue between complete rows or merged spans. In a continuing
child table, a terminal keep can carry the last child group with the following
measured paragraph in the same outer cell when both fit, including after the
group continues across pages. A measured pair that exceeds a fresh page
continues in source order using the ordinary paragraph break rules. Oversized
merge spans can continue between complete child rows when the restart row
contains all of the merged cell's content and its edges use supported solid borders. The
restart paints the content once. Shading and borders follow the page fragments.
Consecutive paragraphs before or after a child table use the cell's normal
keep rules. A preceding kept paragraph can share a page with the first
measured group of its child table when their frames fit. Oversized first
groups retain their page boundary and the source order. Unmeasured geometry
and keeps without a measured successor still limit fragmentation.
Fully visible unrotated pictures in complete child rows keep their click targets
on the continuation page.

In eligible automatic-height cells, fitting inline text boxes can stay intact
across row continuations and move with adjacent paragraphs in a keep group.
Oversized boxes with measured child geometry can continue between complete
lines, pictures and tables. A picture and its intersecting text share a
continuation window. Fitting child tables stay together. An overheight table
can continue between complete measured row groups inside the authored box.
Fitting vertical merges stay together. An overheight solid-bordered merge
can continue when its restart contains all of the merged cell's content.
The restart paints the content once. Shading and borders follow the page windows.
An oversized stacked box can continue independently of the measured line
above it when their measured frames are disjoint.
Unmeasured children and row groups that cannot fit a page use the ordinary
fragment fallback.

Symbol runs retain printable BMP character codes and their declared font.
Malformed or nonprinting symbol payloads use a diagnosed replacement character;
font/glyph availability still controls whether the authored symbol can be painted.

Native equations support bounded common OMML: runs, bar, skewed and linear
fractions, no-bar stacks, scripts, roots, delimiters, n-ary operators and
supported arrays/matrices. Plain grouping boxes preserve their operands.
Stored literal content in hidden n-ary limits uses Word's visible argument roles.
Mathematical runs use OMML styling. Normal-text equation runs retain Word run
bold and italic formatting.
Standalone accents and bars are unsupported. Structural
pieces can use PDF ActualText. Literal math operators keep their symbols and use
ordinary spacing. Visible phantoms with transparent operator spacing and unchanged
dimensions use the ordinary math layout. Supported equations also render in placed floating
text boxes, within their authored and ancestor clips. Placement, baselines, line breaks, large operators
and font-dependent geometry remain approximate. Unsupported constructs/placements
are diagnosed and can be omitted. Discretionary hyphens inside equations stay
invisible. Word joiners stay invisible and suppress adjacent operator breaks
within an equation. Math
fonts and coverage matter.

Floating charts, SmartArt, OLE, macros, external images and general Word field
execution are unsupported. Supported counters are computed; other fields retain
usable stored results rather than executing arbitrary instructions.
Stored `HYPERLINK` fields can link to internal bookmarks or absolute HTTP
and HTTPS addresses. An authored address can carry a `\l` fragment.
`REF <bookmark> \h` can link stored text to an internal target.
These fields accept one `\* MERGEFORMAT` switch. `HYPERLINK` also accepts one
quoted `\o` ScreenTip and one `\t` target frame. The `\n` new-window switch
preserves internal bookmark navigation in PDF.
Complex fields require complete result runs within a paragraph. Other hyperlink
instructions keep their stored results.
An external hyperlink includes its authored anchor as a URI fragment.
`PAGE` follows section restarts and decimal, dashed decimal, Roman or repeated Latin-letter
section formatting. Letter values from 1 through 832 use the A–Z alphabet
and repeat the letter after each cycle (A–Z, AA–ZZ, and so on).
Longer letter runs fall back to decimal.
Roman numerals support values from 1 through 3999.
`NUMPAGES` reports the number of physical pages.
Explicit `\* ROMAN` and `\* roman` switches format supported live `PAGE`
and `NUMPAGES` values from 1 through 3999. `\* Arabic` selects decimal.
Explicit `\* ALPHABETIC` and `\* alphabetic` use the same repeated-letter
rule for live `PAGE` and `NUMPAGES` values from 1 through 832.
`PAGE \* ArabicDash` formats a number such as `- 21 -`.
Computed fields preserve footnote and endnote references while replacing the
stored text. Automatic note marks can link to placed notes containing only
an inline picture. An attached custom mark consisting of one Unicode character
stays visible and can link to its note when the renderer identifies its
source run and resolves a font with that character. Explicit Word symbols
retain their selected font.
Endnote placement uses the document-wide setting and defaults to document end.
PAGE respects supported starts and restarts across ordinary next-page
sections and next-column sections that open a physical page. Supported odd- and
even-page starts also honor restarts whose number matches the requested parity,
including some footnote and endnote continuations. Header and footer parity
follows the displayed number. NUMPAGES and PDF link destinations use physical
page numbering. Blank fillers inserted for section parity count toward NUMPAGES.
With default document note numbering, explicit continuous section note
numbering allows the same next-column placement as an omitted restart.
PAGE restarts in continuous sections or shared-page next-column sections,
conflicting parity, chapter-prefixed numbering and other section formats
remain outside this support.
Decimal starts at zero work under the ordinary section rules. The special
`NUMPAGES` adjustment for zero-numbered title pages remains unsupported.

## PPTX

- Uses authored slide dimensions and absolute shape/group transforms, supported
  slide/layout/master inheritance, themes, text, bullets, tables, pictures,
  fills, strokes, transparency and external/internal hyperlinks.
  An explicit master color-map selection uses the slide's owning master map.
  Direct run clicks take precedence over defaults authored in the same paragraph.
  First, Previous, Next and Last Slide clicks target emitted PDF pages.
  Numbered clicks follow the authored slide numbers, including gaps for
  hidden slides. Missing targets, Last Slide Viewed and End Show report
  an unsupported hyperlink action.
- Decimal list markers in slide shapes support plain digits, periods and
  parentheses. Nested lists keep a separate sequence for each level.
- Signed stretch offsets move raster and SVG picture fills within their
  authored masks. Source cropping and the picture frame retain their own bounds.
  Source outsets leave space beyond the sampled image. An authored solid shape
  fill paints beneath the picture within the same mask.
  Shapes can use the selected opaque solid slide background as their fill.
  Shape-local stretched picture fills honor `rotWithShape="0"` at quarter
  and half turns. The clip rotates with the shape while the fill keeps its
  orientation in the enclosing frame.
- A picture with an omitted or empty transform can use the frame from its
  matching indexed slide-layout placeholder. A slide shape with a local fill and no
  transform can paint in its inherited placeholder frame. Grouped shapes
  honor inherited solid fill and explicit no-fill. Two explicitly zero child
  extents use unit scale and preserve the group's position, rotation and flip.
- DrawingML text uses authored and inherited default tab spacing, explicit left
  stops and right-aligned fields that fit on one line. Text-body list styles
  supply default paragraph properties when a level has no style. Center and
  decimal stops and right-aligned fields that need to wrap use approximate placement.
- Shape text honors explicitly enabled spacing before the first paragraph and
  after the last paragraph when aligning the text box. `upright` suppresses
  transform rotation while preserving the authored writing direction.
  For horizontal writing, a literal custom text rectangle inside the shape
  controls flow and explicit clipping. Guide-based and extended rectangles
  use the shape bounds fallback.
- Heart-shaped picture fills use the DrawingML silhouette and stretch or crop
  the image within its curved bounds.
- Solid opaque cylinders preserve the authored rim depth, lighter top face
  and curved outline.
- Solid opaque folded corners and bevels preserve their inset faces and
  seams with approximate face shading.
- Shapes resolve supported linear gradients from theme fill styles. Authored
  local fills take precedence.
- Solid rectangle outlines honor centered and inset pen alignment. Inset
  alignment keeps the original fill and text frame.
- Straight connectors with a visible zero-width line paint a device hairline,
  including connectors with arrow ends.
- Right-arrow fills, outlines, clips and shadows use the authored shaft and
  head adjustments. Chevron, cross and trapezoid contours use their authored
  insets, triangle contours use their authored apex position, and pentagons
  use the authored horizontal guide with the preset vertical proportions.
  Decision flowchart shapes use the diamond contour.
  Five-point star contours use the authored inner radius and the preset scale
  ratios. Crescents use the authored thickness for vector fill and outline.
  Left braces retain their authored notch and open outline.
  Block arcs use the authored sweep and thickness for their vector contours.
  Ordinary ring shapes retain their authored inner hole for vector paint.
- Horizontal table rows can grow to fit text. A merged cell's measured height
  applies across its full row span. Following rows keep their declared heights
  in tightly framed tables. Default side borders follow the measured rows.
  Cell-level `vert` and `vert270` use the existing rotated text layout when
  the text body provides no writing direction.
  Authored clipping
  remains supported, and `PPTX_TABLE_CELL_TEXT_CLIPPED` reports completely
  omitted cell text. DrawingML right-to-left grids position logical columns
  from the right edge, including merged cells and their borders.
- Solid fills and uniform-alpha linear gradients use slide, layout and
  master background precedence, including theme fill references.
  Other referenced paints, mixed-alpha gradients and title-relative
  gradients use the inherited fallback and report a warning when selected.
- Shapes and pictures can use the owning theme's outer shadow. An explicit
  local effect list or effect container takes precedence, including an empty list.
  Blurred shadows follow supported polygon and rounded rectangle contours at bounded resolution.
- Highlights and explicit bullet colors retain supported DrawingML colors and
  opacity transforms. Follow-text bullet opacity retains the current opaque
  fallback; its Office behavior is uncalibrated.
- Renders cached-data bar/column, line, area, pie/doughnut, scatter, bubble and radar
  charts, including supported axes, labels, legends and explicit styles. Scatter
  and bubble plots use ordinal X positions when X is omitted or authored as text.
  A chart's source-format color map applies within that chart.
  Numeric chart-side caches supply the plotted values. Embedded workbooks provide
  source provenance and row/column visibility. A chart or axis title with an
  empty cache can use the saved text of a single local cell. Formula-only series
  require chart-side caches. Supported Value From Cells labels use
  their chart-side string caches, including under an ignorable namespace
  declaration. A field with a missing cache keeps its saved text.
  An empty numeric format section omits its numeric component. Pie and
  doughnut percentages honor supported explicitly unlinked formats.
  Bar gap and overlap, doughnut hole size and bubble scale accept equivalent
  whole-percent numeric values and percent literals.
  Generated horizontal bar, scatter, bubble and area labels retain hard
  breaks in the shared rich-text path.
- Complete unique nonnegative series orders resolve within a plot. Missing,
  negative, duplicate or malformed orders retain XML sibling order, preserving
  series identities, explicit styles and data.
- Measured automatic legend/label placement preserves supported names and keys.
  Left and right radar legends render when their entries fit inside the chart frame.
  Non-overlay legends need a separate band, and an authored plot stays in place.
  Per-entry deletion, text color and opacity use legend display order for
  ordinary line, bar and column series when the source order agrees. This
  includes bar and column combinations with ordinary line plots and a scatter
  plot with its own top and right numeric axes. Text metrics use the shared
  legend style.
  Pie and doughnut legends support per-entry deletion, text color and opacity
  when their category indices match the displayed slots.
  Automatic right bar legends reserve plot space when their names would cross the
  physical page and the chart itself fits. Authored manual, overlay and off-page
  placement retain their constraints and clipping.
- Font metrics, text overflow, automatic chart scales, point colors, dense/manual
  charts, rich label wrapping and exact Office geometry remain approximate.
  Automatic 100% bar and column stacks preserve both signs and scale each
  category by its total magnitude. Authored nonnegative value bounds can
  clip negative segments while retaining their data labels. The converter
  reports `PPTX_CHART_PERCENT_STACK_CLIPPED` for these omissions. Chart and
  axis titles with valid paired manual coordinates size to their text. A
  manual extent or an explicitly-modeled position outside its allowed range
  falls back to default placement.
  Titles report `PPTX_CHART_TITLE_TEXT_CLIPPED` when visible embedded glyphs extend
  beyond their vertical clip. When clipped title text requests an ellipsis,
  the warning reports the unavailable marker.
- Source text clips follow shape placement when the transformed frame remains an
  exact rectangle. General oblique text crops retain approximate placement.
- Stock/surface/3D charts, SmartArt, OLE, audio/video, animation and transitions
  are unsupported and may be omitted with diagnostics.

## Images, fonts and remaining correctness gaps

PNG, supported JPEG/BMP and a bounded SVG subset share managed rendering. Ordinary
SVG text, including plain spans with identifiers or descriptive metadata, can become glyph outlines.
Spans with `display:none` contribute neither glyphs nor spacing.
Visible display declarations preserve plain span layout.
Plain spans with hidden visibility retain their advances. Descendant visibility
can restore ink at its original placement.
Equivalent quoting and spacing in font-family lists preserve a single label.
Different family lists across visible characters retain the diagnosed fallback.
Full-opacity spans keep their glyphs. Zero-opacity spans retain their advances
and suppress all descendant ink.
Plain labels and spans follow inherited `xml:space` and single-line CSS
`white-space` declarations. Local CSS takes precedence. Preserved spaces
and no-break spaces retain their advance at label edges. CSS forced lines
and preserved tab stops remain unsupported.
One plain label uses the text anchor of its first positioned character.
Plain spans can supply that anchor without introducing a new text chunk.
Soft break markers and word joiners add no ink or advance to single-line SVG labels.
Unmapped characters in hidden spans retain the selected face's missing-glyph
advance while visible neighbors still paint.
Plain spans and links also retain glyph paint with explicit `inherit` or `unset`
for font family, size, style, weight, color, fill and fill opacity.
A label can take its font and size from a span that supplies its advancing
characters. Relative sizes follow the parent font size. Hidden characters
still take space, and mixed advance metrics retain the diagnosed fallback.
The glyph owners supply one shared effective fill for the label. Unpainted glyphs
retain their advances, and a span can supply all visible ink. Active strokes and
different visible fills retain the diagnosed fallback.
Hidden and fully transparent spans retain their text advance regardless of fill or stroke.
Nonpainting strokes preserve the glyph fill, including when a span resets
an inherited stroke or declares stroke styling without painting a stroke.
Plain spans can also use default spacing, font variant, font stretch, text decoration,
horizontal left-to-right writing and alphabetic baseline settings.
Complex SVG text, filters, masks/blends and
unsupported constructs retain limitations. TrueType outlines embed; CFF faces
require an embeddable fallback. Missing glyphs use diagnosed replacement.
Local SVG gradient templates reuse the authored stops and their source colors.
Same-document SVG `use` references can reuse supported shapes, labels and groups,
including artwork inside link wrappers. Placement, inherited paint and label
typography follow each use site. Nested paint definitions retain their source colors.
Titles, descriptions, metadata and foreign namespace elements preserve reuse
of neighboring supported geometry.
Inline `transform:none` and numeric `matrix(...)` with the default coordinate
system override the geometry's presentation transform.
Symbol targets and external documents retain the diagnosed fallback. A nested
reference or `foreignObject` inside a reused group is diagnosed and skipped.
Supported neighboring shapes and labels keep their paint.
Supported user-space linear and radial gradients accept absolute CSS lengths.
Zero-radius radial gradients use the final stop's color and opacity.
SVG labels accept gradients that resolve to a single color and opacity.
A fully transparent constant gradient stroke preserves the label's fill.
Explicit `initial` and `unset` on `stop-color` restore black.
Missing or wrong-type local paint references use the authored fallback color or `none`.
SVG link wrappers preserve transforms on their shapes and text. Plain links
within a label preserve its glyphs and advances. Transform declarations on
plain text descendants leave the label's geometry intact. Those descendants
keep their paint with `tabindex` or `pointer-events`. Embedded SVG link
actions retain an unsupported-content diagnostic. SVG labels keep their natural
spacing for a standalone `lengthAdjust` attribute. All-zero rotations preserve
label paint. The closest span with coordinates for the first addressable
character supplies each initial absolute coordinate and relative offset.
Explicit `textLength`
requests keep the diagnosed fallback. Numeric opacity on SVG roots, groups
and link wrappers composes their children as a group for both presentation
attributes and inline style. Numeric and percentage opacity values clamp to the
fully transparent and fully opaque endpoints.
Explicit `inherit` on a shape, label or container uses its parent's opacity.
Plain spans can share one fractional opacity scope across all visible glyphs
of a label. Independently translucent fragments keep the diagnosed fallback.
SVG paint accepts numeric `rgb()` and `rgba()` colors, `hsl()` and `hsla()`,
three-, four-, six- and eight-digit hex colors, and the `transparent` keyword.
Hues accept unitless degrees or the CSS units `deg`, `grad`, `rad`, and `turn`.
Color alpha combines with separate opacity properties.
Supported inline style declarations honor `!important` precedence, including
zero opacity on SVG roots and groups. `unset` follows inheritance for supported
paint, visibility and font properties. `initial` resets inherited fill, stroke
and stroke width to their defaults. `initial` and `unset` restore full
opacity on SVG objects and gradient stops.
An SVG `font-size` reset restores the default for the label and its relative descendants.
An explicit `font-stretch` of `100%` preserves the label at its normal width.
Equivalent numeric spellings of integer SVG font weights from 100 through 900 keep the same face.
Basic shape geometry, stroke widths, dash lengths and dash offsets accept viewport percentages.
Rectangle coordinates, dimensions and corner radii also accept percentages in
supported nested viewports that coincide with the outer one.
These lengths and fixed viewport dimensions also accept absolute CSS units.
Rectangle, circle and ellipse geometry accepts these lengths in inline styles.
For an SVG root without a viewBox, a fixed width or height attribute can supply
the dimension when its inline value cannot be parsed.
An unparseable duplicate inline geometry declaration leaves an earlier usable
value in effect. An unparseable declaration also cannot gain precedence through
`!important`.
Supported SVG labels accept viewport percentages, em and absolute units in
single-value x, y, dx and dy attributes. A dx or dy list can supply one initial
offset followed by zeros. Later absolute positions or nonzero relative offsets
retain the diagnosed fallback.
Absolute units also work in font size.
Plain spans retain the label when their explicit kerning settings preserve its
kerning behavior. Mixed kerning within a label remains unsupported.
The same language may be repeated on a plain span with `lang` or `xml:lang`.
Changes of language within a label remain unsupported.
Plain spans accept default clipping, masking and filtering declarations.
Active clips, masks and filters on SVG labels remain outside this subset.
Line elements use stroke paint and ignore fill declarations.
Object opacity can compose a visible fill with a supported linear-gradient stroke.
Translucent solid strokes retain the fill beneath them.
Rectangles and ellipses resolve an automatic radius from the other radius.
SVG paths accept absolute and relative cubic and quadratic Bézier commands,
including smooth forms. An unsupported command reports a warning and stops the
path at that command. A solid stroke can retain the preceding supported segments.

Supported embedded SVG picture references survive ignorable namespace declarations.
DOCX conversion uses the resolved vector. PPTX conversion prefers a usable
authored raster preview and composes picture opacity with supported SVG opacity.
Unsupported SVG picture recoloring keeps the original colors with
`PPTX_UNSUPPORTED_IMAGE_RECOLOR` / Original image. Raster recoloring remains available.

Known consequential or unresolved cases include partially clipped compressed
standalone cell equations; severe displacement on some custom-paper Review pages;
constrained exact-height/overflowing picture and table crops; and unsupported note
fragmentation. Retained long/top/manual legend geometry failures also remain.
Whole-page visual gates still fail for some readable DOCX documents. These are
not waived by extraction success or green unit tests.

Office application-view calibration is unfinished. Cached Office exports,
source-semantic checks, native paint inspection and whole-page image comparisons
provide different evidence. A passing image score must not hide missing words,
labels or pictures.
