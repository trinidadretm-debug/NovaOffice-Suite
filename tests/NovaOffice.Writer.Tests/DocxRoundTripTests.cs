using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NovaOffice.Writer.Editing;
using NovaOffice.Writer.IO;
using NovaOffice.Writer.Model;
using Xunit.Abstractions;

namespace NovaOffice.Writer.Tests;

public class DocxRoundTripTests
{
    private readonly ITestOutputHelper _output;

    public DocxRoundTripTests(ITestOutputHelper output) => _output = output;

    private static byte[] TinyPng()
    {
        var bmp = new RenderTargetBitmap(4, 4, 96, 96, PixelFormats.Pbgra32);
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen()) dc.DrawRectangle(Brushes.OrangeRed, null, new Rect(0, 0, 4, 4));
        bmp.Render(visual);
        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bmp));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        return ms.ToArray();
    }

    /// <summary>Documento con todas las funciones de NovaWriter.</summary>
    private static WriterDocumentModel BuildRichDocument()
    {
        var m = WriterDocumentModel.CreateBlank();
        m.Document.Blocks.Clear();
        m.Title = "Informe de reparaciones";
        m.Author = "Ana Pérez";

        m.Document.Blocks.Add(m.NewParagraph(StyleSet.TitleId, "Informe de reparaciones"));
        m.Document.Blocks.Add(TocBuilder.CreateSection(m, Array.Empty<TocEntry>()));
        m.Document.Blocks.Add(m.NewParagraph(StyleSet.Heading1Id, "1. Resumen"));

        var p = m.NewParagraph(StyleSet.NormalId);
        m.Document.Blocks.Add(p);
        p.Inlines.Add(new Run("Texto normal, "));
        p.Inlines.Add(new Run("negrita") { FontWeight = FontWeights.Bold });
        p.Inlines.Add(new Run(", "));
        p.Inlines.Add(new Run("cursiva roja") { FontStyle = FontStyles.Italic, Foreground = Brushes.Red });
        p.Inlines.Add(new Run(", "));
        p.Inlines.Add(new Run("resaltado") { Background = Brushes.Yellow, FontSize = Units.PtToDip(14) });
        p.Inlines.Add(new Run(" y "));
        p.Inlines.Add(new Run("subrayado") { TextDecorations = TextDecorations.Underline });
        p.Inlines.Add(new Run(" "));
        p.Inlines.Add(new Hyperlink(new Run("enlace")) { NavigateUri = new Uri("https://example.org/") });
        p.TextAlignment = TextAlignment.Justify;
        StyleSet.ApplyLineSpacing(p, 1.5);

        // Lista multinivel
        var list = new List { MarkerStyle = TextMarkerStyle.Decimal };
        list.ListItems.Add(new ListItem(m.NewParagraph(StyleSet.NormalId, "Primero")));
        var second = new ListItem(m.NewParagraph(StyleSet.NormalId, "Segundo"));
        var nested = new List { MarkerStyle = TextMarkerStyle.LowerLatin };
        nested.ListItems.Add(new ListItem(m.NewParagraph(StyleSet.NormalId, "Segundo-a")));
        second.Blocks.Add(nested);
        list.ListItems.Add(second);
        m.Document.Blocks.Add(list);

        var bullets = new List { MarkerStyle = TextMarkerStyle.Disc };
        bullets.ListItems.Add(new ListItem(m.NewParagraph(StyleSet.NormalId, "Viñeta")));
        m.Document.Blocks.Add(bullets);

        // Tabla
        var table = new Table();
        table.Columns.Add(new TableColumn { Width = new GridLength(200) });
        table.Columns.Add(new TableColumn { Width = new GridLength(100) });
        var group = new TableRowGroup();
        table.RowGroups.Add(group);
        foreach (var (a, b) in new[] { ("Equipo", "Costo"), ("Inversor", "RD$ 12,500") })
        {
            var row = new TableRow();
            row.Cells.Add(new TableCell(m.NewParagraph(StyleSet.NormalId, a)));
            row.Cells.Add(new TableCell(m.NewParagraph(StyleSet.NormalId, b)));
            group.Rows.Add(row);
        }
        m.Document.Blocks.Add(table);

        // Imagen y forma
        var imageParagraph = m.NewParagraph(StyleSet.NormalId);
        imageParagraph.Inlines.Add(ImageFactory.CreateInline(TinyPng(), "image/png", 120, 80));
        imageParagraph.Inlines.Add(new InlineUIContainer(ShapeFactory.Create(new ShapeData(ShapeKind.Star, "#FFC000", "#7F6000", 60, 60))));
        m.Document.Blocks.Add(imageParagraph);

        // Salto de página + cita
        var quote = m.NewParagraph(StyleSet.QuoteId, "Una cita después del salto de página.");
        quote.BreakPageBefore = true;
        m.Document.Blocks.Add(quote);

        // Control de cambios
        var tracked = m.NewParagraph(StyleSet.NormalId);
        m.Document.Blocks.Add(tracked);
        tracked.Inlines.Add(new Run("Base "));
        var ins = new Run("insertado");
        TrackChangesController.MarkRun(ins, new TrackedChange(TrackedChangeKind.Insert, "Luis", new DateTime(2026, 11, 20, 10, 0, 0)));
        tracked.Inlines.Add(ins);
        var del = new Run("borrado");
        TrackChangesController.MarkRun(del, new TrackedChange(TrackedChangeKind.Delete, "Luis", new DateTime(2026, 11, 20, 10, 5, 0)));
        tracked.Inlines.Add(del);

        // Comentario y nota al pie
        var commented = m.NewParagraph(StyleSet.NormalId);
        m.Document.Blocks.Add(commented);
        var target = new Run("revisar este precio");
        commented.Inlines.Add(new Run("Por favor "));
        commented.Inlines.Add(target);
        commented.Inlines.Add(new Run(" antes del viernes."));
        m.Comments.Add(new DocComment(1, "Ana Pérez", new DateTime(2026, 11, 21, 9, 0, 0), "¿Incluye ITBIS?",
            target.ContentStart.GetPositionAtOffset(0, LogicalDirection.Forward)!, target.ContentEnd.GetPositionAtOffset(0, LogicalDirection.Backward)!));
        var marker = FootnoteController.CreateMarker(1, "1");
        commented.Inlines.Add(marker);
        m.Footnotes.Add(new Footnote(1, "Precio vigente en noviembre de 2026.", marker));
        m.RenumberFootnotes();

        m.Document.Blocks.Add(m.NewParagraph(StyleSet.Heading2Id, "1.1 Detalle"));

        m.PageSetup = new PageSetup { Paper = PaperKind.A4, Orientation = PageOrientation.Landscape, MarginLeft = 72, Columns = 2 };
        m.HeaderFooter = new HeaderFooter { HeaderText = "Taller NovaTech", FooterText = "Confidencial", PageNumbers = PageNumberPosition.FooterRight };
        return m;
    }

    [Fact]
    public void El_docx_generado_es_valido_segun_el_esquema_de_Office()
    {
        Sta.Run(() =>
        {
            var bytes = DocxWriter.ToBytes(BuildRichDocument());
            using var ms = new MemoryStream(bytes);
            using var doc = WordprocessingDocument.Open(ms, false);
            var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(doc).ToList();
            foreach (var e in errors) _output.WriteLine($"{e.Part?.Uri} {e.Path?.XPath}: {e.Description}");
            Assert.Empty(errors);
        });
    }

    [Fact]
    public void Ida_y_vuelta_conserva_contenido_y_formato()
    {
        Sta.Run(() =>
        {
            var original = BuildRichDocument();
            var m = DocxReader.Read(DocxWriter.ToBytes(original));

            var paragraphs = WriterDocumentModel.AllParagraphs(m.Document.Blocks).ToList();
            Assert.Contains(paragraphs, p => WriterProps.GetStyleId(p) == StyleSet.TitleId && WriterDocumentModel.PlainText(p) == "Informe de reparaciones");
            Assert.Contains(paragraphs, p => WriterProps.GetStyleId(p) == StyleSet.Heading1Id && WriterDocumentModel.PlainText(p) == "1. Resumen");

            var runs = WriterDocumentModel.AllInlines(m.Document.Blocks).OfType<Run>().ToList();
            Assert.Equal(FontWeights.Bold, runs.First(r => r.Text == "negrita").FontWeight);
            var red = runs.First(r => r.Text == "cursiva roja");
            Assert.Equal(FontStyles.Italic, red.FontStyle);
            Assert.Equal(Colors.Red, ((SolidColorBrush)red.Foreground).Color);
            var highlighted = runs.First(r => r.Text == "resaltado");
            Assert.Equal(Colors.Yellow, ((SolidColorBrush)highlighted.Background).Color);
            Assert.Equal(14, Units.DipToPt(highlighted.FontSize), 1);
            Assert.Contains(runs.First(r => r.Text == "subrayado").TextDecorations, d => d.Location == TextDecorationLocation.Underline);

            var link = WriterDocumentModel.AllInlines(m.Document.Blocks).OfType<Hyperlink>().Single();
            Assert.Equal("https://example.org/", link.NavigateUri.ToString());

            var justified = paragraphs.First(p => WriterDocumentModel.PlainText(p).StartsWith("Texto normal"));
            Assert.Equal(TextAlignment.Justify, justified.TextAlignment);
            Assert.Equal(1.5, m.Styles.LineSpacingOf(justified), 2);

            var lists = m.Document.Blocks.OfType<List>().ToList();
            Assert.Equal(2, lists.Count);
            Assert.Equal(TextMarkerStyle.Decimal, lists[0].MarkerStyle);
            var nested = lists[0].ListItems.ElementAt(1).Blocks.OfType<List>().Single();
            Assert.Equal(TextMarkerStyle.LowerLatin, nested.MarkerStyle);
            Assert.Equal("Segundo-a", WriterDocumentModel.PlainText((Paragraph)nested.ListItems.First().Blocks.First()));
            Assert.Equal(TextMarkerStyle.Disc, lists[1].MarkerStyle);

            var table = m.Document.Blocks.OfType<Table>().Single();
            var cells = table.RowGroups[0].Rows.SelectMany(r => r.Cells).Select(c => WriterDocumentModel.PlainText((Paragraph)c.Blocks.First())).ToList();
            Assert.Equal(new[] { "Equipo", "Costo", "Inversor", "RD$ 12,500" }, cells);

            var containers = WriterDocumentModel.AllInlines(m.Document.Blocks).OfType<InlineUIContainer>().ToList();
            Assert.Contains(containers, c => c.Child is Image { Tag: ImageData } img && Math.Abs(img.Width - 120) < 1);
            Assert.Contains(containers, c => c.Child is FrameworkElement { Tag: ShapeData { Kind: ShapeKind.Star } });

            Assert.Contains(paragraphs, p => p.BreakPageBefore && WriterProps.GetStyleId(p) == StyleSet.QuoteId);

            var ins = runs.Single(r => r.Text == "insertado");
            Assert.Equal(TrackedChangeKind.Insert, ((TrackedChange)ins.Tag).Kind);
            Assert.Equal("Luis", ((TrackedChange)ins.Tag).Author);
            Assert.Equal(TrackedChangeKind.Delete, ((TrackedChange)runs.Single(r => r.Text == "borrado").Tag).Kind);

            var comment = Assert.Single(m.Comments);
            Assert.Equal("¿Incluye ITBIS?", comment.Text);
            Assert.Equal("Ana Pérez", comment.Author);
            Assert.Equal("revisar este precio", comment.Quote);

            var footnote = Assert.Single(m.Footnotes);
            Assert.Equal("Precio vigente en noviembre de 2026.", footnote.Text);
            Assert.Equal(1, footnote.Number);

            Assert.NotNull(TocBuilder.FindToc(m));
            Assert.Equal(PaperKind.A4, m.PageSetup.Paper);
            Assert.Equal(PageOrientation.Landscape, m.PageSetup.Orientation);
            Assert.Equal(72, m.PageSetup.MarginLeft, 0);
            Assert.Equal(2, m.PageSetup.Columns);
            Assert.Equal("Taller NovaTech", m.HeaderFooter.HeaderText);
            Assert.Equal("Confidencial", m.HeaderFooter.FooterText);
            Assert.Equal(PageNumberPosition.FooterRight, m.HeaderFooter.PageNumbers);
            Assert.Equal("Informe de reparaciones", m.Title);
        });
    }

    [Fact]
    public void Plantilla_dotx_y_formatos_txt_rtf()
    {
        Sta.Run(() =>
        {
            var model = BuildRichDocument();
            using (var ms = new MemoryStream(DocxWriter.ToBytes(model, asTemplate: true)))
            using (var doc = WordprocessingDocument.Open(ms, false))
                Assert.Equal(WordprocessingDocumentType.Template, doc.DocumentType);

            var text = PlainFormats.Decode(PlainFormats.WriteText(model));
            Assert.Contains("Texto normal, negrita", text);
            Assert.Contains("1. Primero", text);
            Assert.Contains("Equipo\tCosto", text);
            Assert.DoesNotContain("borrado", text);

            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
            var fromText = PlainFormats.ReadText(System.Text.Encoding.GetEncoding(1252).GetBytes("Línea uno\r\nLínea dos"));
            Assert.Equal(2, fromText.Document.Blocks.Count);
            Assert.Equal("Línea uno", WriterDocumentModel.PlainText((Paragraph)fromText.Document.Blocks.FirstBlock));

            var rtf = PlainFormats.ReadRtf(PlainFormats.WriteRtf(model));
            Assert.Contains("negrita", new TextRange(rtf.Document.ContentStart, rtf.Document.ContentEnd).Text);
        });
    }

    [Fact]
    public void Abre_documentos_de_Word_con_estilos_localizados_y_campos()
    {
        Sta.Run(() =>
        {
            // Documento "estilo Word en español": styleId "Ttulo1" con nombre interno "heading 1",
            // campos complejos PAGE en el pie y numeración con abstractNum.
            using var ms = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                var styles = main.AddNewPart<StyleDefinitionsPart>();
                styles.Styles = new DocumentFormat.OpenXml.Wordprocessing.Styles(
                    new DocumentFormat.OpenXml.Wordprocessing.Style(
                        new DocumentFormat.OpenXml.Wordprocessing.StyleName { Val = "heading 1" },
                        new DocumentFormat.OpenXml.Wordprocessing.StyleRunProperties(new DocumentFormat.OpenXml.Wordprocessing.FontSize { Val = "40" }))
                    { Type = DocumentFormat.OpenXml.Wordprocessing.StyleValues.Paragraph, StyleId = "Ttulo1" });
                var footer = main.AddNewPart<FooterPart>();
                footer.Footer = new DocumentFormat.OpenXml.Wordprocessing.Footer(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("Página ") { Space = SpaceProcessingModeValues.Preserve }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Begin }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldCode(" PAGE ")),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Separate }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("3")),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.End })));
                main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(new DocumentFormat.OpenXml.Wordprocessing.Body(
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties(new DocumentFormat.OpenXml.Wordprocessing.ParagraphStyleId { Val = "Ttulo1" }),
                        new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("Capítulo"))),
                    new DocumentFormat.OpenXml.Wordprocessing.SectionProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.FooterReference { Type = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues.Default, Id = main.GetIdOfPart(footer) })));
            }

            var m = DocxReader.Read(ms.ToArray());
            var heading = (Paragraph)m.Document.Blocks.FirstBlock;
            Assert.Equal(StyleSet.Heading1Id, WriterProps.GetStyleId(heading));
            Assert.Equal(20, Units.DipToPt(heading.FontSize), 1);
            Assert.Equal("Página {PAGE}", m.HeaderFooter.FooterText);
        });
    }

    [Fact]
    public void Archivo_danado_da_un_error_claro()
    {
        Sta.Run(() => Assert.Throws<InvalidDataException>(() => DocxReader.Read(new byte[] { 1, 2, 3, 4 })));
    }
}
