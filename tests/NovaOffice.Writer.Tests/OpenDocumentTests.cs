using System.Windows;
using System.Windows.Documents;
using NovaOffice.Core.Storage;
using NovaOffice.Tests.Shared;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;
using NovaOffice.Writer.Templates;

namespace NovaOffice.Writer.Tests;

public class OpenDocumentTests
{
    [Fact]
    public void Abre_un_texto_de_LibreOffice() => Sta.Run(() =>
    {
        var m = OdtReader.Read(ForeignFile.Odt());
        var blocks = m.Document.Blocks.ToList();
        Assert.Equal("Muestra", m.Title);
        Assert.Equal((PaperKind.A4, PageOrientation.Landscape), (m.PageSetup.Paper, m.PageSetup.Orientation));
        Assert.Equal("Encabezado", m.HeaderFooter.HeaderText);
        Assert.Equal("Página " + HeaderFooter.PageField, m.HeaderFooter.FooterText);

        var heading = Assert.IsType<Paragraph>(blocks[0]);
        Assert.Equal(StyleSet.Heading1Id, WriterProps.GetStyleId(heading));
        Assert.Equal("Capítulo uno", WriterDocumentModel.PlainText(heading));

        var text = Assert.IsType<Paragraph>(blocks[1]);
        Assert.Equal(TextAlignment.Center, text.TextAlignment);
        Assert.Equal(96, text.Margin.Left, 1);
        Assert.StartsWith("Hola mundo   fin", WriterDocumentModel.PlainText(text));
        var bold = text.Inlines.OfType<Run>().Single(r => r.Text == "mundo");
        Assert.Equal(FontWeights.Bold, bold.FontWeight);
        Assert.Equal(Units.PtToDip(14), bold.FontSize, 2);
        Assert.Equal("La nota", Assert.Single(m.Footnotes).Text);

        var third = Assert.IsType<Paragraph>(blocks[2]);
        Assert.Equal("https://example.org/", third.Inlines.OfType<Hyperlink>().Single().NavigateUri.ToString());
        Assert.Single(third.Inlines.OfType<InlineUIContainer>());

        var list = Assert.IsType<List>(blocks[3]);
        Assert.Equal((TextMarkerStyle.Decimal, 3, 2), (list.MarkerStyle, list.StartIndex, list.ListItems.Count));
        Assert.Single(list.ListItems.FirstListItem.Blocks.OfType<List>());

        var table = Assert.IsType<Table>(blocks[4]);
        Assert.Equal(2, table.Columns.Count);
        Assert.Equal(2, table.RowGroups[0].Rows[0].Cells.Single().ColumnSpan);

        // Y se guarda como .docx sin perder el texto.
        var again = DocxReader.Read(DocxWriter.ToBytes(m));
        Assert.Contains("mundo", new TextRange(again.Document.ContentStart, again.Document.ContentEnd).Text);
        Assert.Single(again.Footnotes);
    });

    [Fact]
    public void Los_textos_dañados_fallan_con_un_error_claro() => Sta.Run(() =>
    {
        var problems = PackageFuzz.Run(ForeignFile.Odt(), 250, b => OdtReader.Read(b));
        Assert.True(problems.Count == 0, string.Join("\n", problems.Take(15)));
    });

    [Theory]
    [InlineData("writer.contrato")]
    [InlineData("writer.curriculum")]
    public void Lo_que_guarda_NovaWriter_no_da_avisos_de_perdida(string template) => Sta.Run(() =>
        Assert.Empty(OfficeLossScanner.Scan(new MemoryStream(DocxWriter.ToBytes(WriterTemplates.Create(template))), ".docx")));
}
