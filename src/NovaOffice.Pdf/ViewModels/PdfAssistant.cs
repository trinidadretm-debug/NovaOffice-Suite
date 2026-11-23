using System.Windows;
using System.Windows.Media;
using NovaOffice.Core.Modules;
using NovaOffice.Pdf.Engine.Editing;
using NovaOffice.Pdf.Engine.Pdfium;

namespace NovaOffice.Pdf.ViewModels;

/// <summary>
/// El asistente de IA en NovaPDF: texto del documento (resumen y preguntas), correcciones y traducción
/// en el mismo sitio de cada texto (se conserva el diseño de la página). Lo que la IA escribe se guarda
/// como nota en la página. Cada cambio es un paso de deshacer.
/// </summary>
public sealed class PdfAssistant(PdfDocument document, PdfViewModel vm) : IAssistantTarget, IPdfAssistantTarget
{
    private List<(int Page, int Index)>? _segments;

    public bool HasTextSelection => vm.Viewer.SelectedText.Trim().Length > 0;
    public bool CanReplaceSelection => false;

    public string GetSelectedText() => vm.Viewer.SelectedText.Trim();

    public string GetDocumentText(int maxChars)
    {
        var text = PdfDocumentOps.ExtractText(document.Pdfium);
        return text.Length > maxChars ? text[..maxChars] : text;
    }

    public void InsertText(string text) => AddNote("Asistente de IA", text);

    public void ReplaceSelection(string text) =>
        throw new NotSupportedException("En un PDF el texto de la IA se añade como nota (botón Insertar). Para cambiar un texto de la página use Editar o Traducir.");

    public void AddNote(string title, string text)
    {
        var page = Math.Clamp(vm.CurrentPage, 0, document.Pdfium.PageCount - 1);
        var size = document.Pdfium.GetPageSize(page);
        document.ApplyPdfium("Nota de la IA", d => PdfAnnotator.AddNote(d, page, new Point(size.Width - 44, 24), text, title, Color.FromRgb(0x7F, 0xD4, 0xFF)));
    }

    private IEnumerable<int> Pages(bool selectionOnly) =>
        selectionOnly ? new[] { Math.Clamp(vm.Viewer.SelectionPage >= 0 ? vm.Viewer.SelectionPage : vm.CurrentPage, 0, document.Pdfium.PageCount - 1) }
                      : Enumerable.Range(0, document.Pdfium.PageCount);

    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly)
    {
        var applied = 0;
        var pages = Pages(selectionOnly).ToList();
        document.ApplyPdfium("Correcciones de la IA", d =>
        {
            foreach (var correction in corrections)
            foreach (var page in pages)
            {
                var target = PdfiumEditing.ListObjects(d, page).FirstOrDefault(o => o.Kind == PdfObjectKind.Text && o.Text.Contains(correction.Original, StringComparison.Ordinal));
                if (target is null) continue;
                var index = target.Text.IndexOf(correction.Original, StringComparison.Ordinal);
                PdfiumEditing.EditText(d, page, target.Index, target.Text[..index] + correction.Replacement + target.Text[(index + correction.Original.Length)..]);
                applied++;
                break;
            }
        });
        return applied;
    }

    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly)
    {
        _segments = new();
        var result = new List<string>();
        foreach (var page in Pages(selectionOnly))
        foreach (var obj in PdfiumEditing.ListObjects(document.Pdfium, page))
        {
            if (obj.Kind != PdfObjectKind.Text || !obj.Text.Any(char.IsLetter)) continue;
            _segments.Add((page, obj.Index));
            result.Add(obj.Text);
        }
        return result;
    }

    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly)
    {
        if (_segments is null || _segments.Count != translated.Count) throw new InvalidOperationException("El PDF cambió durante la traducción. Vuelva a traducir.");
        var segments = _segments.Select((s, i) => (s.Page, s.Index, Text: AssistantSegments.Strip(translated[i]))).ToList();
        document.ApplyPdfium("Traducir", d =>
        {
            // De mayor a menor índice: si un texto cambia de fuente se recoloca al final y no altera los anteriores.
            foreach (var (page, index, text) in segments.OrderBy(s => s.Page).ThenByDescending(s => s.Index))
                if (text.Trim().Length > 0) PdfiumEditing.EditText(d, page, index, text);
        });
        _segments = null;
    }
}
