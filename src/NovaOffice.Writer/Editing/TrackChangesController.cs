using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>
/// Control de cambios: con él activo, lo que se escribe queda marcado como inserción
/// (subrayado de color) y lo que se borra no desaparece, sino que se marca como eliminación
/// (tachado). Cada cambio se puede aceptar o rechazar, uno a uno o todos.
/// </summary>
public sealed class TrackChangesController
{
    private static readonly Color[] AuthorColors =
    {
        Color.FromRgb(0xC0, 0x1C, 0x28), Color.FromRgb(0x1A, 0x5F, 0xB4), Color.FromRgb(0x26, 0x80, 0x3A),
        Color.FromRgb(0x8E, 0x24, 0xAA), Color.FromRgb(0xC2, 0x5E, 0x00),
    };

    private readonly RichTextBox _rtb;
    private readonly WriterDocumentModel _model;
    private readonly Func<string> _author;

    public TrackChangesController(RichTextBox rtb, WriterDocumentModel model, Func<string> author)
    {
        _rtb = rtb;
        _model = model;
        _author = author;
    }

    /// <summary>
    /// Engancha la captura de teclado. Se llama después de crear la autocorrección para que
    /// ésta vea cada palabra antes de que el control de cambios inserte el carácter.
    /// </summary>
    public void AttachInputHandlers()
    {
        _rtb.PreviewTextInput += OnPreviewTextInput;
        _rtb.PreviewKeyDown += OnPreviewKeyDown;
        DataObject.AddPastingHandler(_rtb, OnPasting);
    }

    public bool Enabled
    {
        get => _model.TrackChanges;
        set => _model.TrackChanges = value;
    }

    public event EventHandler? ChangesUpdated;

    public static void MarkRun(Run run, TrackedChange change)
    {
        run.Tag = change;
        run.Foreground = new SolidColorBrush(AuthorColor(change.Author));
        run.TextDecorations = change.Kind == TrackedChangeKind.Insert ? TextDecorations.Underline : TextDecorations.Strikethrough;
    }

    public static Color AuthorColor(string author) =>
        AuthorColors[(int)((uint)StringComparer.OrdinalIgnoreCase.GetHashCode(author) % AuthorColors.Length)];

    private TrackedChange NewChange(TrackedChangeKind kind) => new(kind, _author(), DateTime.Now);

    // ─────────────────────────────── Captura de la edición ───────────────────────────────

    private void OnPreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        if (!Enabled || e.Handled || string.IsNullOrEmpty(e.Text) || e.Text == "\r" || e.Text == "\b") return;
        e.Handled = true;
        InsertTracked(e.Text);
    }

    private void OnPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (!Enabled || e.Handled) return;
        if (e.Key == Key.Space && (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Alt)) == 0)
        {
            // El espacio no llega como PreviewTextInput en un RichTextBox.
            e.Handled = true;
            InsertTracked(" ");
            return;
        }
        if (e.Key != Key.Back && e.Key != Key.Delete) return;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return; // Ctrl+Supr: comportamiento normal

        var selection = _rtb.Selection;
        TextPointer start, end;
        if (!selection.IsEmpty)
        {
            start = selection.Start;
            end = selection.End;
        }
        else if (e.Key == Key.Back)
        {
            end = _rtb.CaretPosition;
            start = end.GetNextInsertionPosition(LogicalDirection.Backward);
            if (start is null) return;
        }
        else
        {
            start = _rtb.CaretPosition;
            end = start.GetNextInsertionPosition(LogicalDirection.Forward);
            if (end is null) return;
        }

        // Unir párrafos no se registra como cambio: se deja el comportamiento normal.
        if (start.Paragraph != end.Paragraph && selection.IsEmpty) return;

        e.Handled = true;
        _rtb.BeginChange();
        try
        {
            var caretTarget = e.Key == Key.Back ? start.GetPositionAtOffset(0, LogicalDirection.Backward)! : end.GetPositionAtOffset(0, LogicalDirection.Forward)!;
            MarkDeleted(start, end);
            _rtb.Selection.Select(caretTarget, caretTarget);
        }
        finally
        {
            _rtb.EndChange();
        }
        ChangesUpdated?.Invoke(this, EventArgs.Empty);
    }

    private void OnPasting(object sender, DataObjectPastingEventArgs e)
    {
        if (!Enabled) return;
        if (e.DataObject.GetData(DataFormats.UnicodeText) is not string text) return;
        e.CancelCommand();
        var lines = text.Replace("\r\n", "\n").Split('\n');
        _rtb.BeginChange();
        try
        {
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0) EditingCommands.EnterParagraphBreak.Execute(null, _rtb);
                if (lines[i].Length > 0) InsertTracked(lines[i]);
            }
        }
        finally
        {
            _rtb.EndChange();
        }
    }

    public void InsertTracked(string text)
    {
        _rtb.BeginChange();
        try
        {
            if (!_rtb.Selection.IsEmpty)
            {
                var start = _rtb.Selection.Start;
                var end = _rtb.Selection.End.GetPositionAtOffset(0, LogicalDirection.Forward)!;
                MarkDeleted(start, end);
                _rtb.Selection.Select(end, end);
            }

            var caret = _rtb.CaretPosition.GetInsertionPosition(LogicalDirection.Forward);
            var me = _author();
            if (caret.Parent is Run { Tag: TrackedChange { Kind: TrackedChangeKind.Insert } own } && own.Author == me)
            {
                var anchor = caret.GetPositionAtOffset(0, LogicalDirection.Backward)!;
                anchor.InsertTextInRun(text);
                var after = anchor.GetPositionAtOffset(text.Length, LogicalDirection.Forward)!;
                _rtb.Selection.Select(after, after);
            }
            else
            {
                var template = caret.Parent as Run ?? caret.GetAdjacentElement(LogicalDirection.Backward) as Run;
                var run = new Run(text, caret);
                CopyCharacterFormatting(template, run);
                MarkRun(run, NewChange(TrackedChangeKind.Insert));
                _rtb.Selection.Select(run.ContentEnd, run.ContentEnd);
            }
        }
        finally
        {
            _rtb.EndChange();
        }
        ChangesUpdated?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Marca como eliminado el rango (o lo borra de verdad si era una inserción propia).</summary>
    public void MarkDeleted(TextPointer start, TextPointer end)
    {
        var runs = RunsIn(start, end).ToList();
        if (runs.Count == 0)
        {
            new TextRange(start, end).Text = "";
            return;
        }

        var me = _author();
        foreach (var run in runs)
        {
            var segStart = Max(start, run.ContentStart);
            var segEnd = Min(end, run.ContentEnd);
            if (segStart.CompareTo(segEnd) >= 0) continue;

            if (run.Tag is TrackedChange { Kind: TrackedChangeKind.Delete }) continue;
            if (run.Tag is TrackedChange { Kind: TrackedChangeKind.Insert } ins && ins.Author == me)
            {
                new TextRange(segStart, segEnd).Text = "";
                RemoveIfEmpty(run);
                continue;
            }

            var text = new TextRange(segStart, segEnd).Text;
            var insertion = segStart.GetPositionAtOffset(0, LogicalDirection.Backward)!;
            new TextRange(segStart, segEnd).Text = "";
            var deleted = new Run(text, insertion.GetInsertionPosition(LogicalDirection.Forward));
            CopyCharacterFormatting(run, deleted);
            MarkRun(deleted, NewChange(TrackedChangeKind.Delete));
            RemoveIfEmpty(run);
        }
    }

    private static void RemoveIfEmpty(Run run)
    {
        if (run.Text.Length > 0) return;
        switch (run.Parent)
        {
            case Paragraph p: p.Inlines.Remove(run); break;
            case Span s: s.Inlines.Remove(run); break;
        }
    }

    private IEnumerable<Run> RunsIn(TextPointer start, TextPointer end) =>
        WriterDocumentModel.AllInlines(_model.Document.Blocks).OfType<Run>()
            .Where(r => r.Tag is not FootnoteReference && r.ContentStart.CompareTo(end) < 0 && r.ContentEnd.CompareTo(start) > 0);

    private static TextPointer Max(TextPointer a, TextPointer b) => a.CompareTo(b) >= 0 ? a : b;
    private static TextPointer Min(TextPointer a, TextPointer b) => a.CompareTo(b) <= 0 ? a : b;

    private static void CopyCharacterFormatting(Run? from, Run to)
    {
        if (from is null) return;
        foreach (var dp in new[] { TextElement.FontFamilyProperty, TextElement.FontSizeProperty, TextElement.FontWeightProperty,
                     TextElement.FontStyleProperty, TextElement.BackgroundProperty, Inline.BaselineAlignmentProperty })
        {
            var local = from.ReadLocalValue(dp);
            if (local != DependencyProperty.UnsetValue) to.SetValue(dp, local);
        }
    }

    // ─────────────────────────────── Revisión ───────────────────────────────

    public IReadOnlyList<Run> AllChanges() =>
        WriterDocumentModel.AllInlines(_model.Document.Blocks).OfType<Run>().Where(r => r.Tag is TrackedChange).ToList();

    private IEnumerable<Run> ChangesInScope(bool all)
    {
        var changes = AllChanges();
        if (all || _rtb.Selection.IsEmpty)
        {
            if (all) return changes;
            var caret = _rtb.CaretPosition;
            return changes.Where(r => r.ContentStart.CompareTo(caret) <= 0 && r.ContentEnd.CompareTo(caret) >= 0).Take(1);
        }
        var sel = _rtb.Selection;
        return changes.Where(r => r.ContentStart.CompareTo(sel.End) < 0 && r.ContentEnd.CompareTo(sel.Start) > 0);
    }

    public int Accept(bool all) => Resolve(all, accept: true);
    public int Reject(bool all) => Resolve(all, accept: false);

    private int Resolve(bool all, bool accept)
    {
        var targets = ChangesInScope(all).ToList();
        if (targets.Count == 0) return 0;
        _rtb.BeginChange();
        try
        {
            foreach (var run in targets)
            {
                if (run.Tag is not TrackedChange change) continue;
                var keep = accept == (change.Kind == TrackedChangeKind.Insert);
                if (keep)
                {
                    run.Tag = null;
                    run.ClearValue(TextElement.ForegroundProperty);
                    run.ClearValue(Inline.TextDecorationsProperty);
                }
                else
                {
                    run.Text = "";
                    RemoveIfEmpty(run);
                }
            }
        }
        finally
        {
            _rtb.EndChange();
        }
        ChangesUpdated?.Invoke(this, EventArgs.Empty);
        return targets.Count;
    }

    /// <summary>Selecciona el cambio siguiente (o anterior) al cursor.</summary>
    public bool GoTo(bool next)
    {
        var changes = AllChanges();
        var caret = next ? _rtb.Selection.End : _rtb.Selection.Start;
        var target = next
            ? changes.FirstOrDefault(r => r.ContentStart.CompareTo(caret) >= 0) ?? changes.FirstOrDefault()
            : changes.LastOrDefault(r => r.ContentEnd.CompareTo(caret) <= 0) ?? changes.LastOrDefault();
        if (target is null) return false;
        _rtb.Selection.Select(target.ContentStart, target.ContentEnd);
        target.BringIntoView();
        _rtb.Focus();
        return true;
    }
}
