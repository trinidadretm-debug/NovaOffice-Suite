using System.Text;
using System.Windows.Documents;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Texto plano de un párrafo con la correspondencia inversa a posiciones del documento.
/// Lo usan la ortografía, la autocorrección y la búsqueda para pasar de "carácter 15" a un TextPointer.
/// Los objetos incrustados (imágenes) cuentan como U+FFFC y los saltos de línea como '\n'.
/// </summary>
public sealed class ParagraphTextMap
{
    private readonly List<(int Offset, TextPointer Pointer, int Length)> _segments;

    private ParagraphTextMap(Paragraph paragraph, string text, List<(int, TextPointer, int)> segments)
    {
        Paragraph = paragraph;
        Text = text;
        _segments = segments;
    }

    public Paragraph Paragraph { get; }
    public string Text { get; }

    public static ParagraphTextMap Build(Paragraph paragraph, bool skipDeletedChanges = false)
    {
        var sb = new StringBuilder();
        var segments = new List<(int, TextPointer, int)>();
        var nav = paragraph.ContentStart;
        var end = paragraph.ContentEnd;
        while (nav is not null && nav.CompareTo(end) < 0)
        {
            switch (nav.GetPointerContext(LogicalDirection.Forward))
            {
                case TextPointerContext.Text:
                    var run = nav.GetTextInRun(LogicalDirection.Forward);
                    var deleted = skipDeletedChanges && nav.Parent is Run { Tag: Model.TrackedChange { Kind: Model.TrackedChangeKind.Delete } };
                    if (!deleted)
                    {
                        segments.Add((sb.Length, nav, run.Length));
                        sb.Append(run);
                    }
                    nav = nav.GetPositionAtOffset(run.Length, LogicalDirection.Forward);
                    break;
                case TextPointerContext.EmbeddedElement:
                    sb.Append('￼');
                    nav = nav.GetNextContextPosition(LogicalDirection.Forward);
                    break;
                case TextPointerContext.ElementStart when nav.GetAdjacentElement(LogicalDirection.Forward) is LineBreak:
                    sb.Append('\n');
                    nav = nav.GetNextContextPosition(LogicalDirection.Forward);
                    break;
                default:
                    nav = nav.GetNextContextPosition(LogicalDirection.Forward);
                    break;
            }
        }
        return new ParagraphTextMap(paragraph, sb.ToString(), segments);
    }

    /// <summary>Posición del documento para un desplazamiento de carácter en <see cref="Text"/>.</summary>
    public TextPointer PointerAt(int offset)
    {
        if (_segments.Count == 0) return Paragraph.ContentStart;
        foreach (var (start, pointer, length) in _segments)
        {
            if (offset >= start && offset <= start + length)
                return pointer.GetPositionAtOffset(offset - start, LogicalDirection.Forward) ?? pointer;
        }
        // Dentro de un objeto incrustado o salto: se usa el segmento siguiente o el final.
        var next = _segments.FirstOrDefault(s => s.Offset >= offset);
        return next.Pointer ?? Paragraph.ContentEnd;
    }

    /// <summary>Desplazamiento de carácter de una posición, o -1 si no está en texto de este párrafo.</summary>
    public int OffsetOf(TextPointer pointer)
    {
        if (pointer.CompareTo(Paragraph.ContentStart) <= 0) return 0;
        if (pointer.CompareTo(Paragraph.ContentEnd) >= 0) return Text.Length;

        // Se recorre el párrafo igual que en Build: así funciona también cuando el cursor está
        // entre etiquetas (justo después del cierre de un Run, como queda al escribir).
        foreach (var (start, segPointer, length) in _segments)
        {
            if (segPointer.CompareTo(pointer) >= 0) return start;
            var segEnd = segPointer.GetPositionAtOffset(length, LogicalDirection.Forward) ?? segPointer;
            if (pointer.CompareTo(segEnd) <= 0) return start + segPointer.GetOffsetToPosition(pointer);
        }
        return Text.Length;
    }

    public TextRange Range(int start, int length) => new(PointerAt(start), PointerAt(start + length));
}
