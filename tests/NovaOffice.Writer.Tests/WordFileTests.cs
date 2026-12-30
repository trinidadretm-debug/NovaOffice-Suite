using System.Windows;
using System.Windows.Documents;
using NovaOffice.Tests.Shared;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;

namespace NovaOffice.Writer.Tests;

public class WordFileTests
{
    [Fact]
    public void Un_documento_de_Word_se_abre_y_se_guarda_sin_cambios() => Sta.Run(() =>
    {
        var first = DocxReader.Read(ForeignFile.Docx());
        Check(first);
        Check(DocxReader.Read(DocxWriter.ToBytes(first)));
    });

    private static void Check(WriterDocumentModel m)
    {
        var blocks = m.Document.Blocks.ToList();
        Assert.Equal(PaperKind.A4, m.PageSetup.Paper);
        Assert.Equal(1701 / 15.0, m.PageSetup.MarginLeft, 1);
        var heading = Assert.IsType<Paragraph>(blocks[0]);
        Assert.Equal(StyleSet.Heading1Id, WriterProps.GetStyleId(heading));
        Assert.Equal("Informe", WriterDocumentModel.PlainText(heading));
        var text = Assert.IsType<Paragraph>(blocks[1]);
        Assert.Equal("Texto partido en control", WriterDocumentModel.PlainText(text));
        Assert.Equal("partido", string.Concat(StyleSet.Descendants(text.Inlines).OfType<Run>().Where(r => r.FontWeight == FontWeights.Bold).Select(r => r.Text)));
        Assert.Equal(TextMarkerStyle.Decimal, Assert.IsType<List>(blocks[2]).MarkerStyle);
        Assert.InRange(((Table)blocks[3]).Columns.Sum(c => c.Width.Value), 560, m.PageSetup.ContentWidth - 1.9);
        var rows = Assert.IsType<Table>(blocks[3]).RowGroups[0].Rows;
        Assert.Equal(new[] { 2, 1, 1 }, rows.SelectMany(r => r.Cells).Select(c => c.ColumnSpan));
        Assert.Equal("y", new TextRange(rows[1].Cells[1].ContentStart, rows[1].Cells[1].ContentEnd).Text.Trim());
    }
}
