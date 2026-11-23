using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Editing;

/// <summary>Notas al pie: marca numerada en el texto y texto de la nota en el panel inferior de la página.</summary>
public static class FootnoteController
{
    public static Run CreateMarker(int id, string number) => new(number)
    {
        Tag = new FootnoteReference(id),
        BaselineAlignment = BaselineAlignment.Superscript,
        FontSize = Units.PtToDip(8),
    };

    public static Footnote Insert(RichTextBox rtb, WriterDocumentModel model)
    {
        var id = model.NextFootnoteId();
        rtb.BeginChange();
        Run marker;
        try
        {
            var position = rtb.Selection.End.GetInsertionPosition(LogicalDirection.Forward);
            marker = CreateMarker(id, "0");
            switch (position.Parent)
            {
                case Run run:
                    // Se parte el Run en dos y la marca queda en medio.
                    var after = new Run(new TextRange(position, run.ContentEnd).Text);
                    new TextRange(position, run.ContentEnd).Text = "";
                    CopyLocal(run, after);
                    var inlines = run.Parent is Span span ? span.Inlines : ((Paragraph)run.Parent).Inlines;
                    inlines.InsertAfter(run, marker);
                    if (after.Text.Length > 0) inlines.InsertAfter(marker, after);
                    break;
                case Paragraph p:
                    p.Inlines.Add(marker);
                    break;
                default:
                    (position.Paragraph ?? AppendParagraph(model)).Inlines.Add(marker);
                    break;
            }
            rtb.Selection.Select(marker.ContentEnd, marker.ContentEnd);
        }
        finally
        {
            rtb.EndChange();
        }

        var footnote = new Footnote(id, "", marker);
        model.Footnotes.Add(footnote);
        model.RenumberFootnotes();
        return footnote;
    }

    public static void Delete(RichTextBox rtb, WriterDocumentModel model, Footnote footnote)
    {
        rtb.BeginChange();
        try
        {
            switch (footnote.Marker.Parent)
            {
                case Paragraph p: p.Inlines.Remove(footnote.Marker); break;
                case Span s: s.Inlines.Remove(footnote.Marker); break;
            }
        }
        finally
        {
            rtb.EndChange();
        }
        model.Footnotes.Remove(footnote);
        model.RenumberFootnotes();
    }

    private static Paragraph AppendParagraph(WriterDocumentModel model)
    {
        var p = model.NewParagraph(StyleSet.NormalId);
        model.Document.Blocks.Add(p);
        return p;
    }

    private static void CopyLocal(Run from, Run to)
    {
        foreach (var dp in new[] { TextElement.FontFamilyProperty, TextElement.FontSizeProperty, TextElement.FontWeightProperty,
                     TextElement.FontStyleProperty, TextElement.ForegroundProperty, TextElement.BackgroundProperty, Inline.TextDecorationsProperty })
        {
            var local = from.ReadLocalValue(dp);
            if (local != DependencyProperty.UnsetValue) to.SetValue(dp, local);
        }
        to.Tag = from.Tag;
    }
}
