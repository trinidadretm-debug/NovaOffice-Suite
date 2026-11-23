using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>Comentarios anclados a texto. El resaltado lo dibuja <see cref="AnnotationAdorner"/>.</summary>
public sealed class CommentsController
{
    private readonly RichTextBox _rtb;
    private readonly WriterDocumentModel _model;
    private readonly Func<string> _author;

    public CommentsController(RichTextBox rtb, WriterDocumentModel model, Func<string> author)
    {
        _rtb = rtb;
        _model = model;
        _author = author;
    }

    public DocComment? Selected { get; set; }

    public event EventHandler? CommentsChanged;

    /// <summary>Crea un comentario sobre la selección (o la palabra bajo el cursor).</summary>
    public DocComment Add(string text = "")
    {
        var sel = _rtb.Selection;
        TextPointer start = sel.Start, end = sel.End;
        if (sel.IsEmpty && sel.Start.Paragraph is { } p)
        {
            var map = ParagraphTextMap.Build(p);
            var offset = Math.Max(0, map.OffsetOf(sel.Start));
            var s = offset;
            var e = offset;
            while (s > 0 && char.IsLetterOrDigit(map.Text[s - 1])) s--;
            while (e < map.Text.Length && char.IsLetterOrDigit(map.Text[e])) e++;
            if (e > s)
            {
                start = map.PointerAt(s);
                end = map.PointerAt(e);
            }
        }

        var comment = new DocComment(_model.NextCommentId(), _author(), DateTime.Now, text,
            start.GetPositionAtOffset(0, LogicalDirection.Forward)!,
            end.GetPositionAtOffset(0, LogicalDirection.Backward)!);
        _model.Comments.Add(comment);
        Selected = comment;
        CommentsChanged?.Invoke(this, EventArgs.Empty);
        return comment;
    }

    public void Delete(DocComment comment)
    {
        _model.Comments.Remove(comment);
        if (Selected == comment) Selected = null;
        CommentsChanged?.Invoke(this, EventArgs.Empty);
    }

    public void DeleteAll()
    {
        _model.Comments.Clear();
        Selected = null;
        CommentsChanged?.Invoke(this, EventArgs.Empty);
    }

    public void Reveal(DocComment comment)
    {
        Selected = comment;
        _rtb.Selection.Select(comment.Start, comment.End);
        (comment.Start.Paragraph as FrameworkContentElement)?.BringIntoView();
        CommentsChanged?.Invoke(this, EventArgs.Empty);
    }

    public bool GoTo(bool next)
    {
        if (_model.Comments.Count == 0) return false;
        var ordered = _model.Comments.OrderBy(c => c.Start, Comparer<TextPointer>.Create((a, b) => a.CompareTo(b))).ToList();
        var caret = next ? _rtb.Selection.End : _rtb.Selection.Start;
        var target = next
            ? ordered.FirstOrDefault(c => c.Start.CompareTo(caret) > 0) ?? ordered[0]
            : ordered.LastOrDefault(c => c.End.CompareTo(caret) < 0) ?? ordered[^1];
        Reveal(target);
        return true;
    }

    public DocComment? CommentAt(TextPointer pointer) =>
        _model.Comments.FirstOrDefault(c => c.Start.CompareTo(pointer) <= 0 && c.End.CompareTo(pointer) >= 0);
}

/// <summary>
/// Capa de dibujo sobre el editor: subrayado ondulado rojo (ortografía) y azul (gramática/estilo)
/// y resaltado de los textos comentados.
/// </summary>
public sealed class AnnotationAdorner : System.Windows.Documents.Adorner
{
    private static readonly Pen SpellingPen = MakePen(Color.FromRgb(0xE0, 0x1B, 0x24));
    private static readonly Pen GrammarPen = MakePen(Color.FromRgb(0x1C, 0x71, 0xD8));
    private static readonly Brush CommentBrush = Freeze(new SolidColorBrush(Color.FromArgb(0x55, 0xFF, 0xD5, 0x4F)));
    private static readonly Brush SelectedCommentBrush = Freeze(new SolidColorBrush(Color.FromArgb(0x99, 0xFF, 0xB3, 0x00)));
    private readonly RichTextBox _rtb;

    public AnnotationAdorner(RichTextBox rtb) : base(rtb)
    {
        _rtb = rtb;
        IsHitTestVisible = false;
    }

    public Func<IEnumerable<(TextPointer Start, TextPointer End, bool Grammar)>>? Squiggles { get; set; }
    public Func<IEnumerable<(TextPointer Start, TextPointer End, bool Selected)>>? Highlights { get; set; }

    private static Pen MakePen(Color c)
    {
        var pen = new Pen(new SolidColorBrush(c), 1.1);
        pen.Freeze();
        return pen;
    }

    private static Brush Freeze(Brush b)
    {
        b.Freeze();
        return b;
    }

    protected override void OnRender(DrawingContext dc)
    {
        var height = _rtb.ActualHeight;
        if (Highlights is not null)
        {
            foreach (var (start, end, selected) in Highlights())
            foreach (var rect in LineRects(start, end, height))
                dc.DrawRectangle(selected ? SelectedCommentBrush : CommentBrush, null, rect);
        }

        if (Squiggles is not null)
        {
            foreach (var (start, end, grammar) in Squiggles())
            foreach (var rect in LineRects(start, end, height))
                DrawWave(dc, rect.Left, rect.Right, rect.Bottom - 1, grammar ? GrammarPen : SpellingPen);
        }
    }

    /// <summary>Rectángulo de cada línea que ocupa el rango.</summary>
    private static IEnumerable<Rect> LineRects(TextPointer start, TextPointer end, double maxHeight)
    {
        var current = start;
        for (var guard = 0; guard < 200 && current.CompareTo(end) < 0; guard++)
        {
            var nextLine = current.GetLineStartPosition(1);
            var segmentEnd = nextLine is null || nextLine.CompareTo(end) > 0 ? end : nextLine;
            var r1 = current.GetCharacterRect(LogicalDirection.Forward);
            var endPointer = segmentEnd == nextLine ? segmentEnd.GetInsertionPosition(LogicalDirection.Backward) : segmentEnd;
            var r2 = endPointer.GetCharacterRect(LogicalDirection.Backward);
            if (r1.IsEmpty || r2.IsEmpty) yield break;
            if (r1.Bottom < 0) { if (nextLine is null) yield break; current = nextLine; continue; }
            if (r1.Top > maxHeight) yield break;

            var right = Math.Abs(r2.Top - r1.Top) < 2 ? r2.Left : r1.Left + 4;
            if (right > r1.Left + 0.5) yield return new Rect(new Point(r1.Left, r1.Top), new Point(right, r1.Bottom));
            if (nextLine is null || nextLine.CompareTo(end) >= 0) yield break;
            current = nextLine;
        }
    }

    private static void DrawWave(DrawingContext dc, double x1, double x2, double y, Pen pen)
    {
        if (x2 - x1 < 2) return;
        var geometry = new StreamGeometry();
        using (var ctx = geometry.Open())
        {
            ctx.BeginFigure(new Point(x1, y), false, false);
            var up = true;
            for (var x = x1 + 2; x <= x2; x += 2)
            {
                ctx.LineTo(new Point(x, up ? y - 2 : y), true, true);
                up = !up;
            }
        }
        geometry.Freeze();
        dc.DrawGeometry(null, pen, geometry);
    }
}
