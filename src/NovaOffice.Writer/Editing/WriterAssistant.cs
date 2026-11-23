using System.Text;
using System.Windows.Controls;
using System.Windows.Documents;
using NovaOffice.Core.Modules;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Lo que el asistente de IA puede hacer en NovaWriter. Cada cambio se agrupa con BeginChange/EndChange,
/// así es un único paso que se deshace con Ctrl+Z.
/// </summary>
public sealed class WriterAssistant : IAssistantTarget
{
    private readonly RichTextBox _rtb;
    private readonly WriterDocumentModel _model;
    private readonly Action _changed;
    private List<List<Run>>? _segments;

    public WriterAssistant(RichTextBox rtb, WriterDocumentModel model, Action changed)
    {
        _rtb = rtb;
        _model = model;
        _changed = changed;
    }

    public bool HasTextSelection => !_rtb.Selection.IsEmpty;
    public bool CanReplaceSelection => true;

    public string GetSelectedText() => _rtb.Selection.Text.Trim('\r', '\n');

    public string GetDocumentText(int maxChars)
    {
        var sb = new StringBuilder();
        foreach (var p in WriterDocumentModel.AllParagraphs(_model.Document.Blocks))
        {
            var text = WriterDocumentModel.PlainText(p);
            if (text.Trim().Length == 0) continue;
            sb.AppendLine(text);
            if (sb.Length >= maxChars) break;
        }
        return sb.Length > maxChars ? sb.ToString(0, maxChars) : sb.ToString();
    }

    private void Change(Action action)
    {
        _rtb.BeginChange();
        try { action(); }
        finally { _rtb.EndChange(); }
        _changed();
    }

    public void InsertText(string text)
    {
        Change(() =>
        {
            var at = _rtb.Selection.End;
            var paragraph = at.Paragraph;
            // Varios párrafos: se insertan como párrafos nuevos tras el actual.
            if (text.Contains('\n') && paragraph is not null && WriterDocumentModel.PlainText(paragraph).Trim().Length > 0)
            {
                at = paragraph.ContentEnd;
                text = "\r\n" + text;
            }
            var range = new TextRange(at, at) { Text = text.Replace("\r\n", "\n").Replace("\n", "\r\n") };
            _rtb.Selection.Select(range.Start, range.End);
        });
    }

    public void ReplaceSelection(string text) =>
        Change(() =>
        {
            var start = _rtb.Selection.Start.GetPositionAtOffset(0, LogicalDirection.Backward) ?? _rtb.Selection.Start;
            _rtb.Selection.Text = text.Replace("\r\n", "\n").Replace("\n", "\r\n");
            _rtb.Selection.Select(start, _rtb.Selection.End);
        });

    private IEnumerable<Paragraph> Scope(bool selectionOnly)
    {
        var all = WriterDocumentModel.AllParagraphs(_model.Document.Blocks).Where(p => !WriterDocumentModel.IsInsideToc(p));
        if (!selectionOnly || _rtb.Selection.IsEmpty) return all.ToList();
        var start = _rtb.Selection.Start;
        var end = _rtb.Selection.End;
        return all.Where(p => p.ContentEnd.CompareTo(start) >= 0 && p.ContentStart.CompareTo(end) <= 0).ToList();
    }

    public int ApplyCorrections(IReadOnlyList<TextCorrection> corrections, bool selectionOnly)
    {
        var applied = 0;
        var pending = corrections.ToList();
        Change(() =>
        {
            foreach (var paragraph in Scope(selectionOnly))
            {
                if (pending.Count == 0) break;
                var map = ParagraphTextMap.Build(paragraph, skipDeletedChanges: true);
                foreach (var correction in pending.ToList())
                {
                    var index = map.Text.IndexOf(correction.Original, StringComparison.Ordinal);
                    if (index < 0) continue;
                    map.Range(index, correction.Original.Length).Text = correction.Replacement;
                    pending.Remove(correction);
                    applied++;
                    map = ParagraphTextMap.Build(paragraph, skipDeletedChanges: true);
                }
            }
        });
        return applied;
    }

    public IReadOnlyList<string> GetTranslationSegments(bool selectionOnly)
    {
        _segments = new List<List<Run>>();
        var result = new List<string>();
        foreach (var paragraph in Scope(selectionOnly))
        {
            var runs = StyleSet.Descendants(paragraph.Inlines).OfType<Run>()
                .Where(r => r.Text.Length > 0 && r.Tag is not TrackedChange { Kind: TrackedChangeKind.Delete }).ToList();
            if (runs.Count == 0 || runs.All(r => r.Text.Trim().Length == 0)) continue;
            _segments.Add(runs);
            result.Add(AssistantSegments.Encode(runs.Select(r => r.Text).ToList()));
        }
        return result;
    }

    public void ApplyTranslation(IReadOnlyList<string> translated, bool selectionOnly)
    {
        if (_segments is null || _segments.Count != translated.Count || _segments.Any(s => s.Any(r => r.Parent is null)))
            throw new InvalidOperationException("El documento cambió durante la traducción. Vuelva a traducir.");
        var segments = _segments;
        Change(() =>
        {
            for (var i = 0; i < segments.Count; i++)
            {
                var parts = AssistantSegments.Decode(translated[i], segments[i].Count);
                for (var k = 0; k < segments[i].Count; k++) segments[i][k].Text = parts[k];
            }
        });
        _segments = null;
    }
}
