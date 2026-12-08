Write release packages, symbols and checksums directly into ignored
`artifacts/nuget/`, without a per-release subfolder.

Keep the workspace near a loose 5 GB cap. Check infrequently with
`pwsh tools/MeasureWorkspaceFootprint.ps1`; purge stale artifacts/worktrees while
preserving inputs, useful evidence, uncommitted work and Git history.

## Safe Managed Library

The shipped `src/Lokad.OoxPdf` library must remain entirely safe managed code.
Do not use unsafe C#, raw pointers, unchecked memory-access APIs such as
`Unsafe.ReadUnaligned` or `LoadUnsafe`, or native interop, even for optimization
or protection. Native interop includes P/Invoke, COM and native-library loading.
Keep `<AllowUnsafeBlocks>false</AllowUnsafeBlocks>` explicit in the library project.

Safe span-based operations and bounds-checked SIMD are allowed. Separate native
validation tools, including the PDFium rasterizer, remain outside the library.

## Repo Map

- `src/Lokad.OoxPdf`: dependency-free library and PDF/OOXML renderers.
- `src/Lokad.OoxPdf.Cli`: local CLI wrapper.
- `tests/Lokad.OoxPdf.Tests`: dependency-free console test runner and fixtures.
- `tools/`: validation scripts and helper tools.
- `tools/vendor/`: local validation binaries only, never library dependencies.
- `visual-cases/`: public visual case manifests.
- `private-cases/`: ignored local-only private manifests and inputs.
- `artifacts/`: ignored generated validation output.
- `docs/`: public documentation.

## Tools

- `tools/TestRasterizePdfPaths.ps1`: check spaced paths, failure/timeout and stale raster refusal with an existing tool; never builds.
- `tools/TestVisualReportComparison.ps1`: check zero/finite metrics, required recall and legacy reports; never builds or renders.
- `tools/TestReferenceDerivative.ps1`, `TestReferenceWorkerPaths.ps1`, `TestAffectedTestReporting.ps1`: focused cache/worker/report mechanics without builds or Office.
- `tools/TestOfficeReferenceOwnership.ps1`, `TestOfficeImageReference.ps1`: Office ownership policy and image/view cache checks with managed controls; no Office, native calls or builds.
- `tools/TestCliDiagnosticsPublication.ps1`: check frozen CLI diagnostics publication through aliases and file links; never builds. Direct library checks live in `PublicApiTests.PublicationLinks.cs` under the selected test TFM.
- `tools/BuildQualificationArtifact.ps1`: build/freeze an explicit committed linked worktree and revision; absolute projects prevent accidental root builds. Reuse the frozen artifact for qualification and transfer.
- Its `-ReuseRuntimeDirectory` mode builds only the updated harness with unchanged production/build inputs and existing public fixtures. Added fixtures enter a new snapshot; qualified runtime assets stay byte-identical and report joins still require identical complete input sets.
- `tools/TestQualificationTransfer.ps1`: check transfer alias ownership, preflight and failure cleanup with synthetic files; never builds or converts.
- `tools/NewFrozenAllocationRuntime.ps1`: self-test the probe with a frozen library
  and font. Use `-ProbePath` for an existing build or derive a probe for a separately
  frozen library.
- `tools/AuditCompositionContent.py`: screen frozen public portfolio prose and simple math against Office; retain unresolved extraction and visual failures.
- `tools/ScreenPdfInk.py`: screen pinned PDF glyph ink with exact native font-program binding and rectangle clips; retain unknowns. PyMuPDF/fontTools validation only; no builds, conversions or Office. `tools/TestPdfInk.py` checks font-name collisions and clip/identity handling.
- `tools/CompareCompositionPortfolio.ps1`: compare frozen outputs against pinned Office caches; reuse identical comparisons or verified complete raster derivatives.
- `tools/MeasureCompositionPortfolio.ps1`: use a frozen ActualText-aware inspector; `-ReuseCandidateDirectory` reinspects pinned PDFs without conversion.

- `tools/ExportCompositionReferences.ps1`: export or reuse pinned Office references by manifest and optional DOCX preset.
- Its `-ReferenceKind OfficeImage` pilot captures direct Office images alongside a secondary PDF. Comparisons use the same explicit kind and separate reports; captures remain uncalibrated until checked against the application view.
- `tools/NewParentRegressionRuntime.ps1`: prepare parent regressions with independent owned public-input copies; reject unowned or linked output directories.
- `tools/RunDocxAffectedTests.ps1`: run capabilities or selectors once per method on a frozen assembly. Declare understood skips with `-ExpectedSkip`. At broader milestones, `-AllDocx` covers the DOCX groups and named shared tests.
- Its `-FastGroup` option adds fast groups to a capability union once per method; capability skips stay strict, and group-only environment skips remain reported.
- The console owns test scratch. The wrapper removes its empty temporary directory after a passing gate and keeps retained scratch.
- `tools/JoinQualificationTestReports.ps1`: join reviewed harness repairs from a manifest after checking unchanged production source, runtime assets, public inputs and complete exact-test coverage; retain failed attempts.
- `tools/JoinCompositionPortfolio.ps1`: join measured outcomes from one runtime. Copy PDFs, diagnostics, logs and pinned text operations. Reuse comparisons from the source runs.
- `tools/SummarizeDocxTableCellGeometry.ps1`: supplement raw graphics gates with source-backed table-cell clip mapping and unresolved counts.
- `tools/SummarizeDocxInlineFrameGeometry.py`: compare pinned math/prose origins, picture rectangles and textbox frames; retain per-axis residuals and Office thresholds (PyMuPDF validation only).
- `tools/CheckVisualCase.ps1`: run a public visual case; `-CliPath <qualified.dll> -SkipBuild` reuses a frozen CLI without building.
- `tools/CheckVisualFamily.ps1`: run or list a public visual capability family; accepts the same frozen `-CliPath` and `-SkipBuild` binding.
- `tools/CompareVisualReports.ps1`: compare two visual family reports for regressions.
- `tools/ValidateVisualCases.ps1`: validate public visual case/family naming, coverage, and manifest integrity.
- `tools/NewDocxMarkupReferenceRequest.ps1`: create public/private-safe DOCX markup reference request bundles and import templates.
- `tools/ImportDocxMarkupReferenceCache.ps1`: import trusted DOCX markup Office reference PDFs into the ignored reference cache.
- `tools/RunDocxMarkupReferenceGate.ps1`: audit or run cached Office-reference gates for DOCX markup visual cases.
- `tools/CompareCachedDocxMarkupReference.ps1`: compare DOCX markup candidate PDFs against cached Office references; use CliPath/DocxInspectorPath/SkipBuild for frozen qualification.
- `tools/CheckPrivateCase.ps1`: run a private, ignored visual case.
- `tools/SummarizePrivateCase.ps1`: summarize ignored private-case metrics without document content.
- `tools/InventoryPptxSlides.ps1`: count authored PPTX features in private mode, including hidden slides. Use `-InspectorPath -SkipBuild` with the frozen inspector.
- `tools/RenderReference.ps1`: render Office reference output through COM.
- `tools/RasterizePdf.ps1`: rasterize PDFs through local PDFium.
- `tools/InspectPdf.ps1`: inspect Office/candidate PDF objects and streams.
- `tools/InspectPptxText.ps1`: inspect PPTX glyph layout/emission; `-FontDirectory` binds explicit fonts, text is omitted by default.
- `tools/ComparePdfTextOperations.ps1`: compare inspected PDF text matrices and spacing.
- `tools/ComparePptxTextEmission.ps1`: compare Office PDF text operations to candidate PPTX glyph-run emission.
- `tools/ComparePdfGraphicsOperations.ps1`: compare inspected PDF path/clip/stroke/fill geometry.
- `tools/ClassifyPdfChartGraphics.ps1`: classify inspected PDF graphics operations into chart-like structures.
- `tools/ClassifyPdfChartText.ps1`: classify inspected PDF text operations relative to derived chart plot boxes.
- `tools/NewOfficeVisualFixtures.ps1`: regenerate Office-authored public fixtures.
- `tools/NewSyntheticFixtures.ps1`: regenerate synthetic fixtures.
- `tools/TestZipPackage.ps1`: check fixture ZIP identity, ordinal names and UTF-8 payloads; no build or render.
- `tools/NewVisualCase.ps1`: scaffold a visual case.
- `tools/CheckPrivateDocxMarkup.ps1`: candidate-only DOCX markup check for private cases (no Office/COM).
- `tools/InspectDocx.ps1`: dump DOCX layout/mode inspection JSON; accepts InspectorPath/SkipBuild and an expected library hash.
  Read `Blocks`, `TableAdjacency` and `StyleCatalog` in `structure-snapshot.json`.
- `tools/ComparePdfTextLineStarts.ps1`: compare PDF text line starts (helper used by CheckVisualCase).
- `tools/RenderCachedReference.ps1`: render cached Office reference PDFs (helper for cache-only gates).
- `tools/SummarizePdfGraphicsOperations.ps1`: summarize PDF graphics-operation rollups across runs.
- `tools/NewChartProbeFixtures.ps1`: generate chart probe fixtures (doughnut/sparse/labels/axis-titles/legends).
- `tools/NewTypographyProbeFixtures.ps1`: generate typography probe fixtures.
- `tools/NewDocxMarkupCommentFixtures.ps1`: generate DOCX markup comment fixtures.
- `tools/NewDocxMarkupLinkFieldFixtures.ps1`: generate DOCX markup link/field fixtures.
- `tools/NewDocxMarkupMarginFixtures.ps1`: generate DOCX markup margin fixtures.
- `tools/NewDocxPrivateGroundedFixture.ps1`: generate a public synthetic fixture grounded in a private case (anonymized).
- `tools/Lokad.OoxPdf.VisualDiff`: compare reference and candidate PNGs.
- `tools/Lokad.OoxPdf.PdfiumRasterizer`: dependency-free PDFium P/Invoke rasterizer.
- `tools/Lokad.OoxPdf.PdfInspect`: dependency-free PDF object/stream inspector.
- `tools/Lokad.OoxPdf.PptxInspect`: dependency-free PPTX text/glyph-run inspector.

Use `--test-set <file.json>` for a JSON array of exact method names in one run.
`tools/RunQualificationTests.py` runs that array on an existing frozen artifact
on Windows or Ubuntu and binds the test report to its inputs. Use
`--portable-environment` with an existing binding for pinned portable fonts.
Exact test and conversion receipts record that binding and verify the fonts
before and after execution.
Use `--expected-skips <file.json>` for selected method names mapped to their
exact environment skip reasons. At least one selected test must pass.
For a freeze outside the workspace, pass its absolute path and
`--runtime-identity-sha256 <hash>` to the exact test or replay command.
Use the SDK pinned in `global.json` (.NET 11 RC3, prerelease). Projects target
`net10.0;net11.0`; select `-f net11.0` for console development and extensive tests.
Build/visual/package scripts accept `-Framework net10.0` for compatibility checks
and default to `net11.0`. Frozen artifacts record one framework each; transfer,
report joins and derived runtimes use that pinned framework. Historical identities
without a framework field are net10-only.
Keep runner TMP/TEMP in its ignored artifact directory. For frozen CLI checks,
set `OOXPDF_TEST_CLI_ASSEMBLY` to that artifact's CLI. Qualify existing package bytes with
`tools/TestPackageSmoke.ps1 -PackagePath <nupkg> -Framework <tfm> -ExpectedLibrarySha256 <qualified hash>`.
Its `-InspectOnly -PackagePath <nupkg> -ExpectedLibrarySha256 <hash>` mode checks
all declared framework build identities and package docs without build/restore or
consumer execution. `tools/TestPackageInspection.ps1` covers coherent, mixed and
single-framework packages with an existing dual-framework package; never builds.
Package consumers discard build/restore caches on success. Keep inputs, PDFs and
summaries; retain caches on failure or cleanup refusal.
Reuse the same archive and hash on another platform. For multiple frameworks,
pass the framework and hash arrays in matching order.
Unit tests can also be filtered by capability group with `--group`, for example:
`dotnet run --project tests/Lokad.OoxPdf.Tests -f net11.0 -- --group pptx-typography --skip-slow`.

## Private Mode

Use private mode for documents that must not be versioned or made public. Put manifests and inputs under ignored `private-cases/`, run `pwsh tools/CheckPrivateCase.ps1 -Case private-cases/<case>.json`, and review ignored outputs under `artifacts/private-visual/`. The script rejects tracked files, paths outside `private-cases/`, and unsafe case IDs. Public notes must be anonymized: record feature gaps, not private text, screenshots, filenames, or document contents.

## CI

Anonymous GitHub API calls are capped at 60/hour: space CI status checks minutes apart, never poll in a tight loop.
