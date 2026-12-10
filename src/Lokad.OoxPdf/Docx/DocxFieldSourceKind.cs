namespace Lokad.OoxPdf.Docx;

/// <summary>
/// Provenance of a DOCX field reference: which field syntax produced it.
/// Simple fields carry an instruction attribute. Complex fields use separate
/// instruction and result runs. A legacy page number block is a single run child.
/// </summary>
internal enum DocxFieldSourceKind
{
    Simple,
    ComplexInstruction,
    PageNumberBlock
}
