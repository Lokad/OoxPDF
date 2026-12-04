# Lokad.OoxPdf

Convert `.pptx` presentations and `.docx` documents to PDF in **.NET 10 and .NET 11**.
The library is safe managed code with no runtime dependencies, Office automation
or native libraries. Office and PDFium are used only by separate validation tools.

The documentation describes the **0.3.0** API. See the
[changelog](CHANGELOG.md), [migration guide](docs/Migration.md) and
[supported scope and limitations](docs/Capabilities.md).

## Usage

Install from a configured feed that offers 0.3.0.

```powershell
dotnet add package Lokad.OoxPdf --version 0.3.0
```

For a staged package, use the checkout’s local feed. Replace `<checkout>` with
the absolute path to the checkout.

```powershell
dotnet add package Lokad.OoxPdf --version 0.3.0 --source "<checkout>/artifacts/nuget"
```

Convert a DOCX or PPTX file from your application.

```csharp
using Lokad.OoxPdf;

OoxPdfConverter.Convert("input.docx", "output.pdf", new OoxPdfOptions
{
    DiagnosticSink = diagnostic => Console.Error.WriteLine(
        $"{diagnostic.Id}: {diagnostic.Message}")
});
```

Inspect diagnostics for content that was simplified or omitted. Complex layout,
typography and charts remain approximate.

File and stream overloads support cooperative cancellation. File output publishes
atomically; caller-owned streams stay open. Discard partial output after a
failure. Stream input requires an explicit `OoxPdfOptions.InputKind`.

## Fonts

The default resolver reads installed Windows fonts. For Linux or a portable
deployment, supply `OoxPdfOptions.FontResolver` with packaged or custom fonts.
Missing fonts affect glyph coverage, wrapping and pagination. See
[font setup and HTTP font packs](docs/Fonts.md).

## CLI

From a checkout with the SDK pinned in `global.json`:

```powershell
dotnet run --project src/Lokad.OoxPdf.Cli -f net11.0 -- convert input.docx output.pdf --diagnostics diagnostics.json --strict
```

With `--strict`, exit code `3` means the PDF was produced with warnings or errors.

## Documentation

- [Usage, diagnostics and review views](docs/Usage.md)
- [Capabilities and limitations](docs/Capabilities.md)
- [Fonts](docs/Fonts.md) and [hosting contracts](docs/Hosting.md)
- [Architecture and PDF output](docs/Architecture.md)
- [API migration](docs/Migration.md)
