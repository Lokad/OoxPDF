# Rendering scope

Lokad.OoxPdf renders static DOCX and PPTX content. Use the supported features and
limits below to decide whether it fits your documents. Check important documents
for both visible content and layout. Diagnostics describe known fallbacks.

## Input and PDF output

- Reads Transitional DOCX and PPTX, including package relationships, themes and
  supported markup-compatibility alternatives. Common Strict DOCX content uses
  the same pipeline and reports `OOXML_STRICT_DIALECT`. Strict PPTX is unsupported.
- Produces deterministic PDF 1.7 with embedded or subset TrueType fonts, Unicode
  maps, raster and vector paint, transparency and hyperlinks.
- Tagged PDF, PDF/A, PDF/UA, document outlines, interactive forms, scripts,
  encryption and embedded source files are unsupported. See [architecture](Architecture.md).

## DOCX

In ordinary body flow, a complete right-tab field too wide to align before
its stop falls back to wrapped prose without that tab's leader. Earlier
fitting tabs keep their positions and leaders.
Plain body paragraphs with a shared left indent use margin-relative
authored tab stops for both fit and paint.
Fixed floating textboxes clip an ordinary, untransformed PNG or JPEG at
its authored extent when it occupies a left-aligned paragraph by itself
or sits alone on the line after a terminal soft break.

| Area | Supported | Limits |
| --- | --- | --- |
| Text and lists | Styles, common formatting, Latin wrapping, line breaks within supported Han, Kana and precomposed Hangul text, tab positioning, dot, hyphen, middle-dot, underscore and heavy leaders before text, fitting terminal dot leaders and underscore signature lines in plain body paragraphs, numbering and section restarts | Word typography and leader glyph paint are approximate. A fitting center or right positional tab without a leader between plain text runs in a single-line header follows the printed margins. Other positional tabs fall back to a space. Phonetic guides keep their base text. Other trailing leaders, non-dot leaders in paragraphs with inline math or media, bar tab decorations and general complex-script shaping are unsupported. |
| Pagination | Sections, page and column breaks, supported keep and widow rules, repeated table headings and page fields. A horizontal lines-only grid sets the pitch of ordinary body lines and blank marks in an unscaled single column. Plain single-spaced body text can use a lines-and-characters grid for spacing and first-line indents. Exact lines and paragraphs that opt out retain their own line spacing. | Mixed sections and competing page owners are approximate. Full character-grid snapping and grid placement for complex body content, keep groups and static stories have limited support. Vertical body sections use horizontal flow with `DOCX_SECTION_TEXT_DIRECTION`. Their vertical-relative anchors can be omitted. Some mixed-paper documents can use the wrong sheet size or show footers that Word omits. A lone inline picture near the page limit can move to a separate page earlier than in Word. Reflow of a split row across columns of different widths is unsupported. |
| Tables | Fixed grids, widths, merges, borders, spacing, alignment, nested tables and mixed cell content. Fitting authored AutoFit widths can share tracks across overlapping spans. | AutoFit, right-to-left layout and some border interactions are approximate. Conflicting widths in merged rows can shift columns and change text wrapping. In a later body column, an AutoFit table can narrow to keep measured cell content on the page. Other overwide tables can still clip. Cells with `lrTbV` or `tbV` use horizontal flow with an unrotated East Asian text fallback. Unmatched vertical-merge continuations render as ordinary cells. |
| Pictures and text boxes | Inline and anchored content with supported 2D transforms, rectangular wrapping and clipping. Rectangular DrawingML text boxes support solid and picture fills. A supported full-width square-wrapped body rectangle retains its opaque fill and follows its empty anchor onto a fresh page when earlier text cannot fit below the rectangle's wrap band. Supported anchored rectangles can use opaque, two-stop horizontal or vertical gradients with linear color interpolation. Direct horizontal DrawingML header rules with a solid stroke at unit print scale paint in their authored layer when the stroke fits in the margin. In compatibility mode 15, page-positioned solid rectangles in headers can wrap single-line text beside or below the rectangle within the header frame. At unit print scale, supported untransformed behind-text header pictures align their centers or bottoms to the occupied body bounds. Direct top-and-bottom body rectangles can reinstate the following paragraph's before-spacing when their measured anchor and following line remain on the same page. Plain zero-offset rectangles can move with their owner line to the next compatible body page. Square and rectangular tight wraps use the clear side interval for the owner and following lines. Stretched pictures honor authored fill insets. Supported legacy Word body frames use measured or exact heights with side wrapping or full-width clearance. Exact-height side-wrapped frames can use fixed page or margin offsets. Eligible page-relative frames can use measured height and top-and-bottom wrapping. A single exact-height frame can fill its full backing with solid paragraph shading. | Wrap that changes anchor ownership, nested boxes and complex fragmentation have limited support. Legacy text frames use ordinary flow if the anchor or ink cannot fit, or if a fixed frame conflicts with a positioned table. DrawingML picture camera effects, other connector forms and standalone shapes such as braces are unsupported. Direct unpainted VML textboxes with a plain rectangular frame, explicit margin offsets and zero insets use anchored placement. Simple inline VML shapes and rectangles can display a stored image. Canonical inline VML right arrows keep their authored size and solid paint. Plain direct VML image files share the stored PNG, JPEG and BMP path, including image-data crop. Grouping, external sources, and unsupported placement or appearance use fallback. |
| Equations | Common OMML runs, fractions, scripts, roots, delimiters, n-ary operators, groups and supported arrays or matrices | Placement, line breaks and font-dependent geometry are approximate. Supported display decorations include accents over single glyphs, bars over literal operands, and explicit over/under grouping marks over literal rows. Wide circumflex and vector render over supported literal rows. A non-growing display operator with stacked limits can use the largest validated fixed variant when the font has no adequate variant or assembly. Overwide equations and unsupported constructs may be omitted with diagnostics. |
| Stories, Review and navigation | Headers, footers, footnotes, endnotes, supported field results, external links, bookmarks, Final, Original, SimpleMarkup and AllMarkup | Note continuation and fragmentation have restrictions. Inline text boxes in note paragraphs are ignored. Crowded comment margins use compact previews and summaries. Word print fitting and custom-paper Review placement remain approximate. |

- Inline text, equations and pictures retain source order in supported body, cell
  and static-story layouts. Bookmarks, links and supported revision metadata
  retain their owners. Inline bidirectional overrides and embeddings preserve
  source order and report an approximation.
- A standalone PNG or JPEG in an ordinary fixed-width cell retains its
  authored size and clips at the cell. Plain rectangular inline text boxes
  with explicit `noAutofit` use the authored height as their child viewport.
- Native math can compose a default four-sided border around literal text or
  simple right scripts. The border dimensions are approximate. A hidden
  literal phantom preserves its measured space without painting its glyphs.
  Custom border sides, strikes and zeroed phantom dimensions retain fallback.
- Math runs with a default style support Latin letters in script, Fraktur,
  double-struck, sans-serif and monospace when the math font has the glyphs.
  Display equations can center literal upper and lower limits, including a
  lower limit attached to a function name. Placement uses font math metrics.
  In ordinary single-column body flow, an overwide row of supported display
  operators can wrap between complete groups at authored em spaces. The
  continuation geometry is approximate.
- `DOCX_CLIPPED_BODY_TABLE_ROW` reports text placed below the page in an
  unsplit body row. It also reports fully lost embedded text glyphs and
  ordinary inline raster pictures past a horizontal page edge in complete,
  directly owned body cells, whole equation rules past that edge in directly
  painted body rows, and equation glyphs clipped vertically in directly owned
  complete automatic-height body cells.
- A lone display equation in a complete, top-aligned automatic body cell can
  move down to preserve its ink under compressed line spacing when it fits
  inside the existing clip. The adjustment keeps the row size and neighboring
  cell placement.
- Explicit complex-script font properties and theme slots participate in run
  styling. Symbol runs use their declared font. Font and glyph availability still
  control paint. Numbering supports decimal, padded decimal, Roman, Latin
  letters and referenced levels. Unknown formats fall back to decimal.
- Explicitly enabled solid Word page backgrounds paint beneath page content.
  Direct RGB and resolved theme tints are supported. VML and complex
  backgrounds keep their existing fallback. Saved Word PDFs may omit the
  background depending on the export environment.
- A fitting plain body line can stay above the page margin when only its
  extra automatic line spacing extends below it.
- Direct single, thick and double bottom borders on isolated body lines can
  paint across the paragraph frame with automatic, exact or minimum line
  spacing. Exact-line rules require clearance below the measured text ink.
  The border and authored gap stay with the line during page admission.
  A single bottom rule on
  a plain one-line header paints when its full band fits above the body margin.
  An isolated exact single-line body paragraph can paint a double box with
  matching double or single side rails. The authored distances stay with the line.
  Inherited borders, nonmatching sides and boxes that cannot fit a fresh
  body frame retain the existing fallback.
  A complete same-sheet group of exact single-line body paragraphs can also
  paint matching direct top, between, and bottom borders in double and triple
  styles. Matching five-side double borders also paint a complete box, with
  the inner rails interrupted at the gaps in the between borders.
  Supported compound styles are thin-thick small-gap and medium-gap,
  thick-thin medium-gap and large-gap, and thin-thick-thin small-gap and
  large-gap. Automatic lines, groups crossing a page, and other border sets
  retain fallback.
- Supported paragraph-anchored pictures with top-and-bottom wrap clear their
  own text line. A zero-offset picture in a plain body paragraph can keep its
  anchor above the paragraph's before-spacing. Opening pictures in plain
  headers and footers reserve the measured height in body pagination.
  Fixed top-and-bottom drawing bands reserve the resolved after-spacing
  for a fitting single-line body paragraph. A deferred paragraph carries
  its remaining before-spacing below the drawing.
  A fitting rectangle at the occupied bottom of its exact owner line can
  remain with that line while following text advances to the next page.
  An eligible plain keep-with-next chain reserves the same rectangle before
  admitting its paragraphs together. A fitting no-wrap rectangle can paint
  from an otherwise empty body paragraph with a hidden paragraph mark. The
  rectangle shares a fitting successor's line top or stays on the outgoing
  page before an explicit paragraph page break. It can also follow an
  immediately adjacent kept paragraph that needs a fresh matching page
  when that paragraph's measured text clears the rectangle.
  An eligible no-wrap rectangle in a direct body table cell follows the
  visible line into its row fragment and can paint below that fragment.
  An eligible right- and bottom-aligned square can extend an automatic body
  row when it fits inside the borders, the right margins agree, and the
  existing text stays clear. The measured text stays in place.
  Square-wrapped opening pictures can split plain static text across both sides
  when it fits on the existing row.
  Eligible column-relative square pictures and fixed textboxes wrap an opening
  body paragraph through both measured side intervals. Ordinary line breaks
  can resume in the second interval when space remains.
  Eligible fixed text-relative frames reserve their authored height when text
  wraps above and below them. Side-wrapped frames can move with a plain
  following paragraph to the next column on the same page.
  An explicitly sized single-letter body drop cap wraps adjacent exact-spaced
  lines when its authored height and measured glyph fit. Other drop caps
  use ordinary paragraph flow.
  An otherwise supported direct inline rectangle in body text is omitted
  with `DOCX_UNSUPPORTED_INLINE_RECTANGLE_EFFECT` when it has an unsupported
  DrawingML effect list.
  Plain no-wrap body rectangles support page-relative inside and outside
  alignment using physical sheet parity. Edge clearance uses half the
  corresponding header or footer distance and is approximate.
- Direct table properties override styles. The first row can supply preferred
  width, indent and layout to a standalone table. Supported rows and nested
  tables continue at measured boundaries. A height without a rule is a minimum.
  Simple single-row body tables with positive cell spacing and uniform solid
  rules can paint separate table and cell borders. Automatic width grows to
  contain the gaps. A preferred width reserves the gaps inside its perimeter.
  A matching single-row percentage-width table can paint inside the parent
  cell's measured text box when the complete parent row fits.
  Simple body tables with uniform spacing can keep whole rows across pages,
  with separate cell rules and uniform full-column merges. Continuations
  use a smaller gap at each physical page edge.
  Complete body tables with explicit page offsets can sit beside the body or
  clear its leading blank lines. Eligible direct header tables with explicit
  page offsets paint at their own positions and clear the full width of each
  covered body column. A clear neighboring column remains available. When all
  columns are exhausted, the sheet can still admit its first visible body line.
  Eligible direct footer tables support page offsets and vertical offsets from
  the top margin. Body text resumes below a middle-of-page footer and its
  clearance when room remains. A lower footer table reserves space in the
  columns it covers. Partial-column wraps and physically overlapping static
  tables use flow fallback. Effective direct body positions that fall back report
  `DOCX_FLOATING_TABLE_FLOW_FALLBACK`.
  Eligible oversized body rows can continue under their declared exact or minimum
  rule. In a multicolumn body, an oversized declared kept row with overflowing
  content can start on the next physical page. Its overflow can be clipped.
  In eligible body tables, keep-with-next on the first paragraph of the first
  cell can move declared-height rows together. A fitting group of these rows
  can also start fresh before an oversized terminal minimum-height row.
- Pictures and links follow the supported placed frame. Floating DrawingML
  drawings marked hidden consume no paint or wrap space. Fitting child tables and
  text boxes can stay together. Eligible oversized objects can continue at
  measured boundaries. Unmeasured or overlapping fragments use layout fallbacks.
  A stock VML textbox with one plain paragraph can use a solid backing and
  top-and-bottom wrap. If the measured frame cannot fit or keep its page owner,
  the textbox text stays in body flow.
  Fixed, unpainted floating textboxes with zero insets can paint an isolated
  opening paragraph rule and reserve its spacing inside the box.
  Centered standard VML rules in blank body paragraphs paint across their
  authored width or the available line width when the source width is zero.
  Anchored VML shapes inside text boxes and footnotes can be omitted.
  Plain DrawingML inline picture frames use whole-twip heights for line fit and
  paint. Pictures with missing media keep their layout space.
  Eligible automatic-spacing and minimum-height body lines reserve space for
  raised or lowered pictures. Signed offsets follow the drawing run's
  resolved formatting, including inherited character styles.
  Eligible pictures in exact-spaced body lines and complete body table rows
  retain the offset and clip to the line slot. Fixed inline body textboxes
  use their own viewport. Direct inline VML PNGs in exact body lines retain
  the offset and full paint, as in Word on Windows. Plain opaque,
  unstroked DrawingML rectangles in ordinary body paragraphs paint in the
  foreground. Drawings in exact body lines with math can keep baseline placement.
  Plain wrapped foreground pictures with page-relative offsets can fit within
  the physical page at unit print scale.
- `PAGE`, `NUMPAGES` and supported note counters update. `PAGE` follows eligible
  section starts and restarts. `NUMPAGES` counts physical pages, including parity
  fillers. Decimal, dashed decimal and supported Roman and repeated-letter kinds
  render. Roman covers 1–3999 and repeated letters cover 1–832. An eligible
  continuous section can restart numbering when its title story opens a new
  sheet and its body frame and numbering format match. Other continuous
  restarts, conflicting parity and the zero-numbered title-page adjustment
  remain unsupported.
- At a supported change from two columns to one, a plain page-bottom footnote
  can continue on two tracks with its authored notice and continuation rule.
  Table rows and their attached footnotes can move together to a different
  page than in Word.
- Consecutive empty continuous-section markers that share a body frame stop
  consuming room at the bottom of the occupied page. Visible content and
  section changes keep their normal placement rules.
- A page-started section of plain text in two equal columns can balance its
  last sheet and resume full-width text in a continuous section with the
  same sheet geometry and static stories. A fitting same-sheet band of
  two equal columns keeps the blank mark of a supported explicit column
  break in its authored column before resuming full-width text.
- Supported legacy paragraph frames use the text-relative vertical anchor
  when the source omits it. Direct body frames keep run-level page and column
  breaks out of body flow unless `showBreaksInFrames` is enabled. Paragraph-level
  page breaks retain their normal behavior. Fitting plain no-wrap footer frames
  with an authored page position paint independently of the ordinary footer
  reserve. Within the footer band, a plain wrapped frame can retain a fitting
  side slot or move the ordinary line below a blocked slot with the same top.
  A supported frame entering the ordinary slot from above can move that line
  to an earlier complete slot. A plain wrapped page-positioned footer can
  paint above the ordinary band when the measured frame clears both the
  body and the ordinary footer. An opening square-wrapped header paragraph can
  paint in its authored page frame beside clear header content. Other placements use
  ordinary flow.
- At unit print scale in compatibility mode 15, eligible flow tables in
  footers center their top border on the row edge. The body reserves room
  for the part of the border above that edge.
- `DOCX_CLIPPED_BODY_TEXT` and `DOCX_CLIPPED_STATIC_STORY_TEXT` report measured
  embedded glyphs in direct body, header or footer paragraphs that fall wholly
  outside the sheet.
  Oversized headers and footers can lose lines at the sheet edge or overlap
  body text.
  - A plain `SECTIONPAGES` field in a direct body paragraph or a single-line
    header or footer can update when the source section's physical page span
    is known and the new decimal total has the same measured advance in the
    existing font. Locked fields and other layouts retain usable saved values.
- Stored `HYPERLINK` results can link to bookmarks and absolute HTTP(S) addresses.
  An authored anchor becomes a URI fragment. Supported switches include `\l`,
  `\o`, `\t` and `\n`. `REF <bookmark> \h` and `PAGEREF <bookmark> \h` can
  link stored text to a bookmark. These three fields retain the saved format
  with one `\* MERGEFORMAT` or `\* CHARFORMAT` switch. Complex fields need
  complete result runs within a paragraph.
- General field execution, external images, floating charts, SmartArt, OLE and
  macros are unsupported. Other fields can retain usable saved results.
- Alternate-format blocks such as imported HTML are omitted with
  `DOCX_UNSUPPORTED_ALT_CHUNK`. Convert them to ordinary Word paragraphs
  before conversion to include their content.

## PPTX

| Area | Supported | Limits |
| --- | --- | --- |
| Slide geometry | Authored dimensions, shape and group transforms, slide/layout/master inheritance, and matching indexed picture placeholders | Presets, custom geometry, fills and effects use supported subsets. General oblique text clipping and some nested group transforms are approximate. |
| Text and navigation | Shape and table text, supported tabs, spacing, decimal lists, slide-number fields, hyperlinks and supported text-color selectors. Ordinary single-column rectangular frames support quarter-turned block centering and lay out fixed character bullets clear of left-aligned text with zero or positive first-line indent. | Ordinary horizontal rectangles retain the first lines for ellipsis overflow, including when a group only moves them. Center and decimal tabs, wrapped right tabs and other overflow geometry are approximate. Centered text near a slide edge can clip or lose glyphs, even in an unrotated rectangle. Missing slide targets and unsupported show actions are diagnosed. |
| Tables | Merged cells, row sizing, borders, clipping, vertical text and right-to-left grids. Direct linear gradients paint within ordinary cells of unrotated standalone tables. A complete standalone grid sets the physical table width and its link bounds. Ordinary horizontal cells flow text at full cell width and can opt into horizontal overflow when wrapping is enabled. Fitting one-slot Latin WordArt in a standalone single-column table keeps the authored row height and paints upright glyphs. | Fully omitted cell text can report `PPTX_TABLE_CELL_TEXT_CLIPPED`. Exact PowerPoint paint for horizontal cell overflow is unverified. |
| Pictures and shapes | Supported source crops, signed stretch and outset, masked fills, solid backing, theme paint and outer shadows. Stretched group picture fills paint when the group and shape share a frame and texture orientation. Opaque cross patterns fill untransformed slide rectangles. | Distinct group picture frames, group tiles, mixed-alpha gradients, unsupported referenced paints and most unsupported picture recoloring use fallbacks. Supported diagonal shape patterns with two fully transparent colors leave the underlying content visible. Other diagonal shape patterns use opaque paint. PowerPoint parity for pattern opacity remains unverified. |
| Charts | Cached bar, column, line, area, pie, doughnut, scatter, bubble and radar series, with supported axes, labels, legends and styles | Automatic scales, point colors, dense and manual charts, rich label wrapping and exact Office geometry are approximate. Stock, surface and 3D charts are unsupported. |

Within one nonuniform group, supported text-free vector shapes and their links
use the turned scale axes for local angles in [45°, 135°) and [225°, 315°).
Uniform wrappers with zero or half-turn rotation preserve this placement
when their outer frame matches the parent's child frame. The wrapper can
use a different origin for its children.
Other inner rotations combined with nonuniform group scaling are approximate,
including an inner quarter-turn. Shape paint and hyperlink regions can shift
or shrink. Shape paint can clip at the slide edge.

- A usable inherited placeholder frame can place a picture or shape with no local
  frame. Ordinary rectangular placeholders can inherit horizontal text-block
  centering. Local and inherited paint follow slide, layout, master and group
  ownership. An explicit no-fill clears inherited solid backing. Supported
  quarter- and half-turn fills can keep their authored orientation inside a
  rotating shape mask. A shape requesting the slide background can sample
  its opaque solid or supported linear gradient at the shape's slide position.
  Stretched embedded raster backgrounds paint from the selected slide, layout
  or master. Background style references resolve embedded images in the theme
  part. Tiling and shape sampling of picture backgrounds use diagnosed
  fallbacks.
  A shape inheriting a supported linear gradient clips the paint to its own
  contour while the gradient spans the group frame.
- An explicit scaled linear gradient follows the aspect ratio of an unrotated,
  unreflected direct slide rectangle. Office color interpolation is approximate.
- For direct slide shapes and pictures, an explicit fixed outer-shadow direction
  stays in slide coordinates when the object rotates or flips. Grouped shadow direction is approximate.
- A direct non-placeholder outline without a style owner uses mapped `bg1`
  when its fill is omitted. A zero width paints a hairline. An omitted width
  uses 0.75 points. An empty line on an unfilled rectangle or solid-filled
  chevron leaves the contour unstroked. An explicit no-fill suppresses the outline.
  Ordinary unrotated slide rectangles, rounded rectangles and ellipses can
  paint opaque horizontal or vertical gradients on centered single outlines.
  Other gradient outlines use diagnosed fallbacks.
- In ordinary rectangular shapes, fitting WordArt stacks of Latin letters and
  digits paint upright from the authored left or right inset. Links follow the
  glyphs. The fitting stack pitch is approximate. Square wrapping can use
  upright columns with measured font cells for unbroken Latin letters and
  digits that fit on the slide. Fitting unbroken paragraphs with wrapping
  disabled each start a new measured column. A fitting left-edge column
  with wrapping disabled and default spacing can stack different sizes of
  the same face upright, using each size's pitch and the widest cell for
  alignment. Spaced, mixed-face and cropped stacks use fallback placement.
- Fitting Latin letters and digits in Mongolian writing mode start at the
  physical left and top insets of a simple shape. Wrapped Latin text can use
  the same origin in ordinary, top-aligned rectangular shapes. It keeps its
  rotation, break spaces and links. Mongolian script uses fallback placement.
- Fitting Latin text in East Asian vertical writing mode follows the physical
  right and top insets in ordinary, top-aligned rectangular shapes.
- Direct run clicks take precedence over defaults authored in the same paragraph.
  First, Previous, Next and Last Slide actions use emitted pages. Numbered links
  use authored numbers, including gaps for hidden slides. Slide-number fields
  and ordinary runs can choose their authored text paint for a clickable label.
- In a complete table grid, an ordinary cell outside any declared merge span
  keeps its content and links when it carries stray merge flags.
- `PPTX_SHAPE_TEXT_CLIPPED` reports measured glyph ink crossing the top or bottom
  edge of a slide in untransformed shape text with an embedded font.
- Chart-side numeric caches supply plotted values. Embedded workbooks preserve
  source visibility and can supply a saved single-cell chart or axis title.
  Formula-only series need chart-side caches. Value From Cells labels use
  available string caches and fall back to saved text. Complete, unique,
  nonnegative series orders apply within each plot. Other orders use XML order.
- Authored scatter markers apply to their source point index. Series legend
  keys continue to describe the series marker.
- Measured legends preserve supported names and keys. A bottom series legend
  follows bar-lane order for a single clustered horizontal plot with ordinary
  category direction and no indexed overrides. Authored manual and overlay
  placement can clip or overlap. Selected 100% bar and column stacks preserve
  both signs. Authored value bounds can clip negative segments and report
  `PPTX_CHART_PERCENT_STACK_CLIPPED`. Clipped chart titles can report
  `PPTX_CHART_TITLE_TEXT_CLIPPED`.
- SmartArt, OLE, audio, video, transitions and animations are unsupported.

## Images, fonts and remaining correctness gaps

- Managed rendering handles PNG, supported JPEG and BMP, and a bounded SVG
  subset. An EMF that contains a single opaque, full-frame RGB bitmap copy
  can use the raster path. TIFF and general vector EMF remain unsupported.
  TrueType outlines embed. CFF faces need an embeddable fallback.
  Missing glyphs use diagnosed replacement. See [font resolution](Fonts.md).
- SVG supports common shapes and Bézier paths, transforms, solid paint, supported
  linear and radial gradients, same-document reuse and group opacity. A path
  with an unsupported command can retain its preceding paint. External
  references, symbol targets, active masks, filters and blend modes are limited
  or unsupported.
- Positive SVG `pathLength` values calibrate non-percentage dash lengths and
  offsets on supported paths. Zero or unusable lengths keep the unscaled stroke
  with a diagnostic.
- Plain single-line SVG labels can become glyph outlines. Supported spans keep
  whitespace, advances, inherited text styling and common opacity and visibility
  behavior. Mixed glyph metrics, independent translucent fragments, complex
  position lists, `textLength`, active strokes and advanced text effects can
  use diagnosed fallbacks. Embedded SVG link actions are unsupported.
- DOCX uses supported SVG vectors, including recognized ignorable extension
  references. PPTX prefers an authored raster preview when usable. Unsupported
  SVG recoloring preserves the original paint with
  `PPTX_UNSUPPORTED_IMAGE_RECOLOR`. Raster recoloring remains available.

Compressed equations in automatic-height cells can lose part of a glyph and
report a row clipping diagnostic.
Overwide fixed tables can clip text or place a picture wholly outside the page.
A near-fit picture-only line with expanded automatic spacing can advance to the
next page in cases where Word keeps the picture on the current page.
Other known gaps
include exact-height clipping, displacement on some custom-paper Review pages,
note fragmentation and some long, top or manual legend placements. Some
readable DOCX documents still fail the strict image comparisons.

Office application-view calibration is unfinished. Retained Office exports,
source controls, native paint inspection and whole-page comparisons cover
different aspects of correctness. Verify words, labels and pictures independently
of image scores.
